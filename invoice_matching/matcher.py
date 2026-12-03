"""Excel ve PDF dosyalarını hızlı ve güvenli biçimde eşleştiren çekirdek."""

from __future__ import annotations

import re
import unicodedata
from dataclasses import replace
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from openpyxl.utils import get_column_letter

from config import AMOUNT_COLUMN, DATE_COLUMN, REFERENCE_MARKER
from models import ExcelOccurrence, ExcelScanResult, ExcelUnmatched, MatchingPlan, PdfRecord, PlanItem
from pdf_validation import (
    account_name_similarity, extract_amounts, extract_invoice_dates, extract_pdf_account_name,
    format_amount, normalize_account_name, normalize_amount, normalize_date, preferred_amounts, read_pdf_text,
)


_LETTERS = r"A-Za-zÇĞİÖŞÜçğıöşü"
# Hücre metninde harf veya rakamla başlayan, sonunda en az altı rakam bulunan
# fatura adaylarını yakalar. 4KE..., AHE..., GIB... gibi adlar desteklenir.
_INVOICE_RE = re.compile(
    rf"(?<![{_LETTERS}0-9])([{_LETTERS}0-9]{{2,}})[\s/_-]*(\d{{6,}})(?!\d)",
    re.IGNORECASE,
)
_NUMBER_ONLY_RE = re.compile(r"(?<!\d)(\d{6,})(?!\d)")
_REFERENCE_RE = re.compile(
    rf"^(?P<sheet>.+?)\.{re.escape(REFERENCE_MARKER)}\.(?P<number>\d{{3}})$",
    re.IGNORECASE,
)
_ALREADY_NAMED_PDF_RE = re.compile(
    rf"^(?P<sheet>.+?)\.{re.escape(REFERENCE_MARKER)}\.(?P<number>\d{{3}})\.pdf$",
    re.IGNORECASE,
)


def normalize_invoice_number(value: object) -> str:
    """Büyük/küçük harf ve istenen ayraç farklarını kaldırır."""

    if value is None:
        return ""
    text = str(value).strip().upper()
    return re.sub(r"[-\s/_.]", "", text)


def extract_invoice_numbers(value: object) -> list[str]:
    """Excel hücresindeki olası fatura numaralarını normalize ederek döndürür."""

    if value is None:
        return []
    text = str(value)
    results: list[str] = []
    for prefix, number in _INVOICE_RE.findall(text):
        candidate = normalize_invoice_number(f"{prefix}{number}")
        if candidate and candidate not in results:
            results.append(candidate)
    if not results:
        for number in _NUMBER_ONLY_RE.findall(text):
            candidate = normalize_invoice_number(number)
            if candidate and candidate not in results:
                results.append(candidate)
    return results


def extract_invoice_number(filename: object) -> str:
    """MDT formatı olmayan PDF adını olduğu gibi fatura numarası kabul eder."""

    name = Path(str(filename or "")).name
    if name.lower().endswith(".pdf"):
        name = name[:-4]
    return normalize_invoice_number(name)


def is_already_named_pdf(path: Path) -> bool:
    return _ALREADY_NAMED_PDF_RE.fullmatch(path.name) is not None


def _load_for_scan(path: Path, data_only: bool):
    options = {"data_only": data_only}
    if path.suffix.lower() == ".xlsm":
        options["keep_vba"] = True
    return load_workbook(path, **options)


def _reference_value(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _normalize_header(value: object) -> str:
    text = str(value or "").strip().casefold().replace("\u0131", "i")
    text = unicodedata.normalize("NFKD", text)
    text = "".join(character for character in text if not unicodedata.combining(character))
    return " ".join(text.split())


_HEADER_ALIASES = {
    "invoice": {"fatura no", "fatura numarasi", "belge no"},
    "description": {"aciklama", "aciklama metni"},
    "amount": {"tutar"},
    "account": {"hesap adi", "hesap ismi", "cari adi", "cari unvani", "firma adi", "firma", "unvan", "musteri adi"},
    "date": {"tarih"},
}
_REFERENCE_HEADERS = {"referans", "ref", "referans no", "referans numarasi"}


def find_reference_columns(workbook, sheet_name: str | None = None) -> tuple[dict[str, int], dict[str, int]]:
    """Find the unique reference header in the first 20 rows of each selected sheet."""
    columns: dict[str, int] = {}
    header_rows: dict[str, int] = {}
    for worksheet in workbook.worksheets:
        if sheet_name is not None and worksheet.title != sheet_name:
            continue
        hits: dict[int, int] = {}
        for row_number in range(1, min(worksheet.max_row, 20) + 1):
            for column_number in range(1, worksheet.max_column + 1):
                if _normalize_header(worksheet.cell(row_number, column_number).value) in _REFERENCE_HEADERS:
                    hits.setdefault(column_number, row_number)
        if not hits:
            raise ValueError(f"Referans sütunu bulunamadı. Sheet: {worksheet.title}")
        if len(hits) > 1:
            locations = ", ".join(
                f"{get_column_letter(column)}{row}"
                for column, row in sorted(hits.items())
            )
            raise ValueError(
                f"Birden fazla Referans sütunu bulundu. Sheet: {worksheet.title}; "
                f"başlıklar: {locations}"
            )
        column, row = next(iter(hits.items()))
        columns[worksheet.title] = column
        header_rows[worksheet.title] = row
    return columns, header_rows


def _find_header_columns(sheet) -> tuple[int | None, dict[str, int]]:
    best_row: int | None = None
    best_columns: dict[str, int] = {}
    scan_rows = min(sheet.max_row, 50)
    for row_number in range(1, scan_rows + 1):
        columns: dict[str, int] = {}
        for column_number in range(1, sheet.max_column + 1):
            header = _normalize_header(sheet.cell(row_number, column_number).value)
            for field, aliases in _HEADER_ALIASES.items():
                if header in aliases and field not in columns:
                    columns[field] = column_number
        if len(columns) > len(best_columns):
            best_row, best_columns = row_number, columns
    return best_row, best_columns


def _add_invoice_values(index: dict[str, list[ExcelOccurrence]], raw_value: object, occurrence: ExcelOccurrence) -> None:
    for invoice_number in extract_invoice_numbers(raw_value):
        index.setdefault(invoice_number, []).append(replace(occurrence, invoice_number=invoice_number))


def scan_excel(workbook_path: Path, sheet_name: str | None = None) -> ExcelScanResult:
    """Scan selected sheets, preferring recognized headers over legacy columns."""

    workbook_path = Path(workbook_path)
    formula_workbook = _load_for_scan(workbook_path, data_only=False)
    value_workbook = _load_for_scan(workbook_path, data_only=True)
    invoice_index: dict[str, list[ExcelOccurrence]] = {}
    invoice_number_index: dict[str, list[ExcelOccurrence]] = {}
    description_index: dict[str, list[ExcelOccurrence]] = {}
    fallback_index: dict[str, list[ExcelOccurrence]] = {}
    all_text_index: dict[str, list[ExcelOccurrence]] = {}
    existing_references: set[str] = set()
    amount_occurrences: list[ExcelOccurrence] = []
    reference_columns: dict[str, int] = {}
    reference_header_rows: dict[str, int] = {}
    reference_counts: dict[str, int] = {}

    try:
        reference_columns, reference_header_rows = find_reference_columns(formula_workbook, sheet_name)
        fallback_index_column = column_index_from_string("H")
        for formula_sheet, value_sheet in zip(formula_workbook.worksheets, value_workbook.worksheets):
            current_sheet_name = formula_sheet.title
            if sheet_name is not None and current_sheet_name != sheet_name:
                continue
            reference_index = reference_columns[current_sheet_name]
            header_row, header_columns = _find_header_columns(value_sheet)
            invoice_column = header_columns.get("invoice")
            description_column = header_columns.get("description", fallback_index_column)
            date_column = header_columns.get("date", column_index_from_string(DATE_COLUMN))
            amount_column = header_columns.get("amount", column_index_from_string(AMOUNT_COLUMN))
            account_column = header_columns.get("account")

            for row_number in range(1, formula_sheet.max_row + 1):
                if row_number == header_row:
                    continue
                reference = _reference_value(formula_sheet.cell(row_number, reference_index).value)
                if reference:
                    existing_references.add(reference)
                    if _REFERENCE_RE.fullmatch(reference):
                        reference_counts[current_sheet_name] = reference_counts.get(current_sheet_name, 0) + 1

                excel_invoice_number = value_sheet.cell(row_number, invoice_column).value if invoice_column else None
                description = value_sheet.cell(row_number, description_column).value
                account_name = value_sheet.cell(row_number, account_column).value if account_column else None
                h_value = value_sheet.cell(row_number, fallback_index_column).value
                sort_value = "" if h_value is None else str(h_value)
                excel_date = value_sheet.cell(row_number, date_column).value
                expected_amount = value_sheet.cell(row_number, amount_column).value
                occurrence = ExcelOccurrence(
                    "", current_sheet_name, row_number, reference, sort_value, excel_date, expected_amount,
                    str(excel_invoice_number or "").strip(), str(account_name or "").strip(),
                    str(description or "").strip(),
                )
                amount_occurrences.append(occurrence)
                _add_invoice_values(invoice_number_index, excel_invoice_number, occurrence)
                _add_invoice_values(description_index, description, occurrence)
                _add_invoice_values(fallback_index, h_value, occurrence)
                for cell in value_sheet[row_number]:
                    if isinstance(cell.value, str) and cell.value.strip():
                        _add_invoice_values(all_text_index, cell.value, occurrence)

        for index in (invoice_number_index, description_index, fallback_index):
            for invoice_number, occurrences in index.items():
                invoice_index.setdefault(invoice_number, occurrences)
    finally:
        formula_workbook.close()
        value_workbook.close()

    return ExcelScanResult(
        invoice_index,
        existing_references,
        amount_occurrences,
        invoice_number_index,
        description_index,
        fallback_index,
        all_text_index,
        reference_columns,
        reference_header_rows,
        reference_counts,
    )


def scan_existing_pdf_references(pdf_directory: Path) -> set[str]:
    """Return MDT references already occupied by PDF filenames."""
    references: set[str] = set()
    for path in Path(pdf_directory).iterdir():
        if path.is_file() and (match := _ALREADY_NAMED_PDF_RE.fullmatch(path.name)):
            references.add(f"{match.group('sheet')}.{REFERENCE_MARKER}.{match.group('number')}")
    return references


def scan_excel_reference_stats(
    workbook_path: Path, sheet_name: str | None = None,
) -> tuple[set[str], dict[str, int]]:
    """Read every MDT cell in each dynamically detected reference column."""
    workbook_path = Path(workbook_path)
    workbook = _load_for_scan(workbook_path, data_only=False)
    references: set[str] = set()
    counts: dict[str, int] = {}
    try:
        reference_columns, _ = find_reference_columns(workbook, sheet_name)
        for worksheet in workbook.worksheets:
            if sheet_name is not None and worksheet.title != sheet_name:
                continue
            reference_index = reference_columns[worksheet.title]
            for row_number in range(1, worksheet.max_row + 1):
                reference = _reference_value(worksheet.cell(row_number, reference_index).value)
                if _REFERENCE_RE.fullmatch(reference):
                    references.add(reference)
                    counts[worksheet.title] = counts.get(worksheet.title, 0) + 1
    finally:
        workbook.close()
    return references, counts


def scan_excel_references(workbook_path: Path, sheet_name: str | None = None) -> set[str]:
    """Read MDT references from each detected reference column."""
    return scan_excel_reference_stats(workbook_path, sheet_name)[0]


def scan_pdfs(pdf_directory: Path) -> list[PdfRecord]:
    """Normal PDF'leri tarar; MDT ile adlandırılmış eski PDF'leri dışarıda bırakır."""

    pdf_directory = Path(pdf_directory)
    records: list[PdfRecord] = []
    for path in sorted(pdf_directory.iterdir(), key=lambda item: item.name.casefold()):
        if path.is_file() and path.suffix.lower() == ".pdf" and not is_already_named_pdf(path):
            records.append(PdfRecord(path, extract_invoice_number(path.name)))
    return records


def find_matches(pdf: PdfRecord, invoice_index: dict[str, list[ExcelOccurrence]]) -> list[ExcelOccurrence]:
    return invoice_index.get(pdf.invoice_number, [])
_CONTENT_TOKEN_RE = re.compile(
    rf"(?<![{_LETTERS}0-9])([{_LETTERS}]+(?:[\s/_-]*\d+)+|\d(?:[\s/_-]*\d){{5,}})(?![{_LETTERS}0-9])",
    re.IGNORECASE,
)
_LABEL_RE = re.compile(
    r"\b(?:fatura\s*(?:numaras[ıi]|no)|belge\s*no|invoice\s*no)\b\s*:?",
    re.IGNORECASE,
)


def extract_labeled_invoice_values(text: str) -> list[tuple[str, str]]:
    """Read values immediately after invoice labels, retaining the PDF spelling."""
    results: list[tuple[str, str]] = []
    seen: set[str] = set()
    lines = text.splitlines()
    for index, line in enumerate(lines):
        label = _LABEL_RE.search(line)
        if not label:
            continue
        segments = [line[label.end():]]
        if index + 1 < len(lines):
            segments.append(lines[index + 1])
        for segment in segments:
            candidate = _CONTENT_TOKEN_RE.search(segment)
            if not candidate or segment[:candidate.start()].strip(" :#-\t"):
                continue
            raw = candidate.group(0).strip()
            if normalize_date(raw):
                continue
            normalized = normalize_invoice_number(raw)
            if normalized and normalized not in seen:
                seen.add(normalized)
                results.append((raw, normalized))
            break
    return results


def extract_labeled_invoice_numbers(text: str) -> list[str]:
    return [normalized for _, normalized in extract_labeled_invoice_values(text)]


def _read_pdf_for_match(path: Path) -> str:
    try:
        return read_pdf_text(path)
    except Exception:
        return ""


def _dedupe_occurrences(occurrences) -> list[ExcelOccurrence]:
    unique: dict[tuple[str, int], ExcelOccurrence] = {}
    for occurrence in occurrences:
        unique.setdefault((occurrence.sheet_name, occurrence.row_number), occurrence)
    return list(unique.values())


def _filename_match_is_ambiguous(
    occurrences: list[ExcelOccurrence], filename_number: str,
) -> bool:
    """Flag cross-sheet or conflicting invoice-record hits for user selection."""
    if len({row.sheet_name for row in occurrences}) > 1:
        return True

    explicit_invoice_ids = []
    for row in occurrences:
        values = extract_invoice_numbers(row.excel_invoice_number)
        if values:
            explicit_invoice_ids.append(set(values))
    if explicit_invoice_ids and any(
        filename_number not in identifiers or identifiers - {filename_number}
        for identifiers in explicit_invoice_ids
    ):
        return True
    if explicit_invoice_ids:
        return False

    h_values = {_text_sort_key(row.sort_value) for row in occurrences if row.sort_value.strip()}
    if len(h_values) > 1:
        return True
    if not h_values:
        descriptions = {_text_sort_key(row.description) for row in occurrences if row.description.strip()}
        if len(descriptions) > 1:
            return True
    return False


def resolve_pdf_matches(
    pdf: PdfRecord,
    excel_scan: ExcelScanResult,
) -> tuple[list[ExcelOccurrence], str, list[str]]:
    """Try invoice column, description, then legacy H for filename and PDF numbers."""

    text = _read_pdf_for_match(pdf.path)
    content_numbers = extract_labeled_invoice_numbers(text)
    indexes = (
        excel_scan.invoice_number_index,
        excel_scan.description_index,
        excel_scan.fallback_index,
    )
    # Prefer the number explicitly printed beside an invoice label.
    if len(content_numbers) == 1:
        for index in (*indexes, excel_scan.all_text_index):
            if matches := index.get(content_numbers[0], []):
                return _dedupe_occurrences(matches), "PDF İÇERİĞİ", content_numbers
    filename_matches = _dedupe_occurrences(
        occurrence
        for index in indexes
        for occurrence in index.get(pdf.invoice_number, [])
    )
    if not filename_matches:
        filename_matches = _dedupe_occurrences(
            excel_scan.all_text_index.get(pdf.invoice_number, [])
        )
    if filename_matches:
        return filename_matches, "DOSYA ADI", content_numbers
    return [], "", content_numbers


def get_existing_reference(occurrences: list[ExcelOccurrence]) -> str:
    """Aynı faturanın tüm satırlarında tek mevcut ref varsa onu döndürür."""

    references = {occurrence.reference for occurrence in occurrences if occurrence.reference}
    return next(iter(references)) if len(references) == 1 else ""


def _existing_references(occurrences: list[ExcelOccurrence]) -> set[str]:
    return {occurrence.reference for occurrence in occurrences if occurrence.reference}


def used_mdt_numbers(references: set[str]) -> dict[str, list[int]]:
    """Numbers occupied by real Excel O references or existing MDT PDFs."""
    numbers: dict[str, set[int]] = {}
    for reference in references:
        match = _REFERENCE_RE.fullmatch(reference)
        if match:
            numbers.setdefault(match.group("sheet"), set()).add(int(match.group("number")))
    return {sheet: sorted(values) for sheet, values in numbers.items()}


def generate_next_reference(sheet_name: str, used_references: set[str]) -> str:
    """Reserve the number after the highest MDT number already used for this sheet."""
    used_numbers = {
        int(match.group("number")) for reference in used_references
        if (match := _REFERENCE_RE.fullmatch(reference))
        and match.group("sheet").casefold() == sheet_name.casefold()
    }
    number = max(used_numbers, default=0) + 1
    if number > 999:
        raise ValueError(f"{sheet_name} sheet'i için 999 referans sınırı doldu")
    reference = f"{sheet_name}.{REFERENCE_MARKER}.{number:03d}"
    used_references.add(reference)
    return reference


def _is_reference_candidate(item: PlanItem) -> bool:
    if item.manual_decision == "ATLA" or not item.new_reference:
        return False
    if item.status not in {"EŞLEŞTİ", "MEVCUT REF", "KESİN EŞLEŞME - TUTAR + TARİH", "MANUEL EŞLEŞME - HESAP ADI"}:
        return False
    return (item.verification_status in {"DOĞRULANDI", "KULLANICI SEÇTİ"}
            or item.manual_decision == "ONAY")


def _text_sort_key(value: object) -> str:
    """H hücrelerini Türkçe/büyük-küçük harf farklarını azaltarak sıralar."""

    text = unicodedata.normalize("NFKD", str(value or "")).casefold().replace("ı", "i")
    return "".join(character for character in text if not unicodedata.combining(character))


def _item_sort_key(item: PlanItem) -> tuple[int, str, int, str]:
    """Planları eşleşen H hücresi değerlerine göre A-Z sıralar."""

    if item.occurrences:
        return (
            0,
            min(_text_sort_key(occurrence.sort_value) for occurrence in item.occurrences),
            min(occurrence.row_number for occurrence in item.occurrences),
            item.pdf.path.name.casefold(),
        )
    return (1, "", 0, item.pdf.path.name.casefold())


def _amount_date_fallback(pdf: PdfRecord, rows: list[ExcelOccurrence]):
    """Find exact signed-amount matches and same-magnitude sign conflicts."""
    text = _read_pdf_for_match(pdf.path)
    amounts = set(preferred_amounts(text))
    absolute_amounts = {abs(value) for value in amounts}
    dates = extract_invoice_dates(text)
    amount_rows: list[ExcelOccurrence] = []
    sign_conflict_rows: list[ExcelOccurrence] = []
    for row in rows:
        value = normalize_amount(row.expected_amount)
        if value is None:
            continue
        exact_amount = next((candidate for candidate in amounts if candidate == value), None)
        if exact_amount is not None:
            amount_rows.append(replace(row, matched_pdf_amount=format_amount(exact_amount)))
        elif abs(value) in absolute_amounts:
            matched_amount = next(candidate for candidate in amounts if abs(candidate) == abs(value))
            sign_conflict_rows.append(replace(row, matched_pdf_amount=format_amount(matched_amount)))
    date_rows = [row for row in amount_rows if normalize_date(row.excel_date) in dates]
    sign_conflict_rows = [row for row in sign_conflict_rows if normalize_date(row.excel_date) in dates]
    return text, amount_rows, date_rows, sign_conflict_rows


def _account_name_candidates(pdf_name: str, rows: list[ExcelOccurrence]) -> list[ExcelOccurrence]:
    """Offer plausible name matches for manual review; names never establish a sure match."""
    ranked = []
    normalized_pdf = normalize_account_name(pdf_name)
    if not normalized_pdf:
        return []
    for row in rows:
        score = account_name_similarity(pdf_name, row.account_name)
        # Remove common legal suffixes before comparing; require meaningful remaining content.
        if len(normalized_pdf.replace(" ", "")) >= 5 and score >= 0.68:
            ranked.append((score, row))
    ranked.sort(key=lambda pair: (-pair[0], pair[1].sheet_name.casefold(), pair[1].row_number))
    return [row for _, row in ranked]


def _candidate_sort_key(row: ExcelOccurrence, pdf_date_values, pdf_amount_values, pdf_invoice, pdf_account):
    excel_date = normalize_date(row.excel_date)
    excel_amount = normalize_amount(row.expected_amount)
    date_match = bool(excel_date and excel_date in pdf_date_values)
    exact_amount = bool(excel_amount is not None and excel_amount in pdf_amount_values)
    absolute_amount = bool(excel_amount is not None and abs(excel_amount) in {abs(v) for v in pdf_amount_values})
    row_invoice = normalize_invoice_number(row.excel_invoice_number or row.invoice_number)
    invoice_match = bool(row_invoice and pdf_invoice and row_invoice == pdf_invoice)
    account_score = account_name_similarity(pdf_account, row.account_name)
    return (-int(date_match), -int(exact_amount), -int(absolute_amount), -int(invoice_match), -account_score, row.sheet_name.casefold(), row.row_number)


def create_plan(
    pdfs: list[PdfRecord],
    excel_scan: ExcelScanResult,
    pdf_directory: Path,
) -> MatchingPlan:
    """Eşleşme planı oluşturur; hiçbir Excel/PDF değişikliği yapmaz."""

    items: list[PlanItem] = []
    used_references = (
        set(excel_scan.existing_references)
        | scan_existing_pdf_references(pdf_directory)
    )

    for pdf in pdfs:
        occurrences, match_source, content_numbers = resolve_pdf_matches(pdf, excel_scan)
        # Number matches qualify independently of amount and account name.
        # Keep E-date matches when available; retain other hits for suspicious review.
        if occurrences:
            pdf_dates = extract_invoice_dates(_read_pdf_for_match(pdf.path))
            dated_occurrences = [
                row for row in occurrences
                if normalize_date(row.excel_date) in pdf_dates
            ]
            if dated_occurrences:
                occurrences = dated_occurrences
        sheets = sorted({occurrence.sheet_name for occurrence in occurrences})
        item = PlanItem(
            pdf=pdf,
            occurrences=occurrences,
            pdf_filename_number=pdf.invoice_number,
            pdf_content_invoice_number=" | ".join(content_numbers),
            match_source=match_source,
        )
        item.expected_pdf_number = pdf.path.stem
        item.pdf_invoice_number = " | ".join(raw for raw, _ in extract_labeled_invoice_values(_read_pdf_for_match(pdf.path)))
        item.match_method = (
            "PDF DOSYA ADI" if match_source == "DOSYA ADI"
            else "PDF İÇİ FATURA NO" if match_source == "PDF İÇERİĞİ"
            else ""
        )
        filename_collision = False
        matched_number = (
            pdf.invoice_number if match_source == "DOSYA ADI"
            else content_numbers[0] if len(content_numbers) == 1 else ""
        )
        if match_source and len(occurrences) > 1 and _filename_match_is_ambiguous(
            occurrences, matched_number,
        ):
            filename_collision = True
            item.amount_date_candidates = list(occurrences)
            item.exact_match_candidate_count = len(occurrences)
            item.sheet = ", ".join(sorted({row.sheet_name for row in occurrences}))
            item.occurrences = []
            item.status = "ADAY SE\u00c7\u0130M\u0130 BEKL\u0130YOR"
            item.detail = "PDF numarası birden fazla kayıtla eşleşti; aynı faturaya ait uygun satırları seçin"
            item.verification_status = "SE\u00c7\u0130M BEKL\u0130YOR"


        if match_source == "DOSYA ADI":
            item.h_column_match = "EVET"
            item.invoice_number_check = "PDF DOSYA ADI -> EXCEL E\u015eLE\u015eT\u0130"

        elif len(content_numbers) > 1:
            item.h_column_match = "HAYIR"
            item.invoice_number_check = "B\u0130RDEN FAZLA PDF ADAYI"
            item.status = "\u015e\u00dcPHEL\u0130"
            item.detail = "PDF i\u00e7inde birden fazla farkl\u0131 fatura no aday\u0131 bulundu; otomatik se\u00e7im yap\u0131lmad\u0131"
        elif match_source == "PDF \u0130\u00c7ER\u0130\u011e\u0130":
            item.h_column_match = "EVET"
            item.invoice_number_check = "PDF \u0130\u00c7ER\u0130\u011e\u0130 -> EXCEL E\u015eLE\u015eT\u0130"
        else:
            item.h_column_match = "HAYIR"
            item.invoice_number_check = "BULUNAMADI"

        # Amount/date recovery is strictly a fallback after both invoice-number paths fail.
        if not occurrences and not filename_collision:
            text, amount_rows, date_rows, sign_conflict_rows = _amount_date_fallback(pdf, excel_scan.amount_occurrences)
            item.exact_match_candidate_count = len(date_rows) + len(sign_conflict_rows)
            pdf_amounts = preferred_amounts(text)
            if pdf_amounts:
                item.found_pdf_amount = " / ".join(dict.fromkeys(format_amount(value) for value in pdf_amounts))
            item.pdf_account_name = extract_pdf_account_name(text)
            if sign_conflict_rows:
                candidate_rows = date_rows + sign_conflict_rows
                candidate_rows.sort(key=lambda row: _candidate_sort_key(
                    row, extract_invoice_dates(text), pdf_amounts,
                    content_numbers[0] if len(content_numbers) == 1 else "", item.pdf_account_name,
                ))
                item.match_method = "TUTAR + TARİH KURTARMA"
                item.amount_date_candidates = candidate_rows
                item.amount_check = "MUTLAK DEĞER EŞLEŞMESİ"
                item.excel_amount = " / ".join(
                    format_amount(normalize_amount(row.expected_amount)) for row in candidate_rows
                )
                item.date_check = "DOĞRULANDI"
                item.status = "ŞÜPHELİ - MUTLAK TUTAR EŞLEŞMESİ"
                item.detail = "Tutarın mutlak değeri ve tarih eşleşiyor ancak işaret farklı; kullanıcı kararı gerekli"
                item.verification_status = "ŞÜPHELİ"
                item.suspicion_reasons = ["Mutlak tutar eşleşiyor ancak işaret farklı"]
            elif date_rows:
                item.match_method = "TUTAR + TARİH KURTARMA"
                date_rows.sort(key=lambda row: _candidate_sort_key(
                    row, extract_invoice_dates(text), pdf_amounts,
                    content_numbers[0] if len(content_numbers) == 1 else "", item.pdf_account_name,
                ))
                item.amount_date_candidates = date_rows
                item.amount_check = "TAM EŞLEŞME"
                item.excel_amount = " / ".join(
                    format_amount(normalize_amount(row.expected_amount)) for row in date_rows
                )
                item.date_check = "DOĞRULANDI"
                if len(date_rows) == 1:
                    occurrences = date_rows
                    item.occurrences = occurrences
                    item.found_pdf_amount = date_rows[0].matched_pdf_amount
                    item.status = "KESİN EŞLEŞME - TUTAR + TARİH"
                    item.detail = "PDF tutarı ve tarihi Excel'de tek satırla tam eşleşti"
                    item.verification_status = "DOĞRULANDI"
                    item.suspicion_reasons = []
                    item.sheet = date_rows[0].sheet_name
                else:
                    item.status = "ADAY SEÇİMİ BEKLİYOR"
                    item.detail = "Tutar ve tarih birden fazla Excel satırıyla eşleşti; seçim gerekli"
                    item.verification_status = "SEÇİM BEKLİYOR"
            elif item.pdf_account_name and (name_rows := _account_name_candidates(item.pdf_account_name, excel_scan.amount_occurrences)):
                item.amount_date_candidates = name_rows
                item.match_method = "HESAP ADI ADAYI (MANUEL ONAY GEREKL\u0130)"
                item.status = "ADAY SE\u00c7\u0130M\u0130 BEKL\u0130YOR"
                item.detail = "PDF firma ad\u0131 benzer Excel sat\u0131rlar\u0131n\u0131 buldu; kullan\u0131c\u0131 se\u00e7imi ve APPLY onay\u0131 gerekli"
                item.verification_status = "SE\u00c7\u0130M BEKL\u0130YOR"
                item.exact_match_candidate_count = len(name_rows)
            elif amount_rows:
                item.match_method = "TUTAR + TARİH KURTARMA"
                item.status = "ŞÜPHELİ - TUTAR EŞLEŞİYOR, TARİH UYUŞMUYOR"
                item.detail = "PDF tutarı Excel L sütunuyla tam eşleşti ancak E tarihi eşleşmedi"
                item.verification_status = "ŞÜPHELİ"
                item.suspicion_reasons = ["Tutar eşleşiyor ancak tarih uyuşmuyor"]
                item.amount_check = "TAM EŞLEŞME"
                item.excel_amount = " / ".join(
                    format_amount(normalize_amount(row.expected_amount)) for row in amount_rows
                )
                item.date_check = "DOĞRULANAMADI"
            elif text:
                item.match_method = "TUTAR + TARİH KURTARMA"
                item.status = "BULUNAMADI"
                item.detail = "Tam tutar eşleşmesi bulunamadı; tutar yakınlık bilgisi gösterilecek"
                valid_excel_amounts = [
                    abs(value) for row in excel_scan.amount_occurrences
                    if (value := normalize_amount(row.expected_amount)) is not None
                ]
                if pdf_amounts and valid_excel_amounts:
                    difference, pdf_value, excel_value = min(
                        ((abs(pdf_value - excel_value), pdf_value, excel_value)
                         for pdf_value in pdf_amounts for excel_value in valid_excel_amounts),
                        key=lambda candidate: candidate[0],
                    )
                    item.amount_check = (
                        "EN YAKIN DEĞER" if excel_value and difference / excel_value <= 0.10
                        else "UZAK DEĞER"
                    )
                    item.excel_amount = format_amount(excel_value)
                    item.found_pdf_amount = format_amount(pdf_value)
                    item.amount_detail = "Yakınlık bilgisi; eşleştirme veya Excel güncellemesi için kullanılmadı"
                else:
                    item.amount_check = "KONTROL EDİLEMEDİ"

        display_rows = occurrences or item.amount_date_candidates
        if display_rows:
            item.excel_invoice_number = " / ".join(dict.fromkeys(
                row.excel_invoice_number or row.invoice_number
                for row in display_rows
                if row.excel_invoice_number or row.invoice_number
            ))
            item.excel_account_name = " / ".join(dict.fromkeys(
                row.account_name for row in display_rows if row.account_name
            ))

        if not occurrences:
            if item.status not in {"ŞÜPHELİ", "ŞÜPHELİ - TUTAR EŞLEŞİYOR, TARİH UYUŞMUYOR", "ADAY SEÇİMİ BEKLİYOR", "ŞÜPHELİ - MUTLAK TUTAR EŞLEŞMESİ"}:
                item.status = "BULUNAMADI"
                item.detail = (
                    "PDF içindeki fatura no H sütununda bulunamadı"
                    if content_numbers
                    else "Excel indeksinde dosya adı veya PDF içeriğiyle eşleşme bulunamadı"
                )
        elif item.status == "KESİN EŞLEŞME - TUTAR + TARİH":
            item.sheet = occurrences[0].sheet_name
            existing_references = _existing_references(occurrences)
            if len(existing_references) > 1:
                item.old_reference = ", ".join(sorted(existing_references))
                item.status = "REFERANS ÇAKIŞMASI"
                item.detail = "Aynı satır için farklı mevcut referanslar bulundu"
            elif existing_references:
                item.old_reference = next(iter(existing_references))
                item.new_reference = item.old_reference
            if item.status != "REFERANS ÇAKIŞMASI":
                item.status = "KESİN EŞLEŞME - TUTAR + TARİH"
                item.verification_status = "DOĞRULANDI"
        elif filename_collision:
            # Preserve the existing selection flow for ambiguous number matches.
            pass
        elif len(sheets) > 1:
            item.sheet = ",".join(sheets)
            item.status = "AMBIGUOUS / BİRDEN FAZLA SHEET"
            item.detail = "Aynı fatura birden fazla sheet'te bulundu"
        else:
            item.sheet = sheets[0]
            existing_references = _existing_references(occurrences)
            if len(existing_references) > 1:
                item.old_reference = ", ".join(sorted(existing_references))
                item.status = "REFERANS ÇAKIŞMASI"
                item.detail = "Aynı faturanın satırlarında farklı mevcut referanslar var"
            elif existing_references:
                item.old_reference = next(iter(existing_references))
                item.new_reference = item.old_reference
                item.status = "MEVCUT REF"
                item.detail = "Mevcut referans korundu; boş satırlar aynı ref ile doldurulabilir"
            else:
                item.status = "YENİ REF BEKLİYOR"
                item.detail = "Yeni referans Excel satır sırasına göre planlanacak"

        items.append(item)

    items.sort(key=_item_sort_key)
    return MatchingPlan(
        items,
        [],
        used_references,
        dict(excel_scan.reference_columns),
        dict(excel_scan.reference_header_rows),
    )


def reconcile_references(plan: MatchingPlan) -> None:
    """Recompute provisional references after validation and user decisions."""
    used = set(plan.used_references)
    eligible: list[PlanItem] = []
    for item in plan.items:
        if not item.occurrences or item.manual_decision == "ATLA":
            item.new_reference = ""
            continue
        existing = _existing_references(item.occurrences)
        if existing:
            # Existing Excel references are never renumbered.
            continue
        item.new_reference = ""
        if item.status not in {
            "YENİ REF BEKLİYOR", "EŞLEŞTİ", "KESİN EŞLEŞME - TUTAR + TARİH",
            "MANUEL EŞLEŞME - HESAP ADI",
        }:
            continue
        if item.verification_status in {"DOĞRULANDI", "KULLANICI SEÇTİ"} or item.manual_decision == "ONAY":
            eligible.append(item)

    # A duplicate PDF target is not a committed invoice and consumes no number.
    by_invoice: dict[tuple[str, str], list[PlanItem]] = {}
    for item in eligible:
        number = item.pdf_content_invoice_number if item.match_source == "PDF İÇERİĞİ" else item.pdf.invoice_number
        by_invoice.setdefault((item.sheet.casefold(), number), []).append(item)
    duplicates = {
        id(item) for group in by_invoice.values() if len(group) > 1 for item in group
    }
    for item in sorted(eligible, key=_item_sort_key):
        if id(item) in duplicates:
            item.status = "DOSYA ADI ÇAKIŞMASI"
            item.detail = "Aynı faturaya birden fazla PDF planlandı"
            continue
        try:
            item.new_reference = generate_next_reference(item.sheet, used)
        except ValueError as error:
            item.status = "REFERANS LİMİTİ"
            item.detail = str(error)
            continue
        if item.status == "YENİ REF BEKLİYOR":
            item.status = "EŞLEŞTİ"
            item.detail = "Yeni referans planlandı; tüm eşleşen satırlara uygulanacak"
        if item.target_path is not None and item.target_path != item.pdf.path and item.target_path.exists():
            used.remove(item.new_reference)
            item.new_reference = ""
            item.status = "DOSYA ADI ÇAKIŞMASI"
            item.detail = "Hedef dosya zaten var"

    targets: dict[Path, list[PlanItem]] = {}
    for item in plan.items:
        if _is_reference_candidate(item) and item.target_path is not None:
            targets.setdefault(item.target_path.resolve(), []).append(item)
    for target, items in targets.items():
        if len(items) > 1:
            for item in items:
                item.status = "DOSYA ADI ÇAKIŞMASI"
                item.detail = f"Aynı hedefe birden fazla PDF planlandı: {target.name}"
                if item.new_reference not in plan.used_references:
                    item.new_reference = ""


def count_excel_updates(plan: MatchingPlan) -> int:
    cells: set[tuple[str, int]] = set()
    for item in plan.items:
        if _is_reference_candidate(item):
            for occurrence in item.occurrences:
                if not occurrence.reference:
                    cells.add((occurrence.sheet_name, occurrence.row_number))
    return len(cells)


def count_pdf_renames(plan: MatchingPlan) -> int:
    return sum(
        1
        for item in plan.items
        if _is_reference_candidate(item)
        and item.target_path is not None
        and item.target_path.resolve() != item.pdf.path.resolve()
    )
