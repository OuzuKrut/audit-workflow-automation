"""PDF metin, tutar ve tarih doğrulama yardımcıları."""

from __future__ import annotations

import re
import unicodedata
from difflib import SequenceMatcher
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

try:
    import pymupdf as fitz
except ImportError:
    import fitz

from openpyxl.utils.datetime import from_excel

from models import MatchingPlan, PlanItem


_DATE_TOKEN_RE = re.compile(
    r"(?<!\d)(\d{1,4}\s*[./-]\s*\d{1,2}\s*[./-]\s*\d{1,4})(?!\d)"
)
_AMOUNT_TOKEN_RE = re.compile(
    r"(?<![\w])(?:₺\s*)?(-?(?:\d{1,3}(?:[.,\s]\d{3})+|\d+)[.,]\d{2})(?!\d)"
)
_CANDIDATE_STATUSES = {"EŞLEŞTİ", "MEVCUT REF"}
_CENT = Decimal("0.01")
_AMOUNT_TOLERANCE = Decimal("0.10")
_ACCOUNT_LABEL_RE = re.compile(r"(?:hesap\s*(?:ad[\u0131i]|ism[\u0131i])|account\s*name)\s*[:#-]?\s*(.*)", re.IGNORECASE)


def normalize_identifier(value: object) -> str:
    """PDF/Excel numaralarında ayraç ve harf büyüklüğü farklarını kaldırır."""

    text = "" if value is None else str(value)
    text = text.upper().replace("İ", "I").replace("ı", "I")
    return re.sub(r"[\s\-/_\.]+", "", text)


def normalize_date(value: object) -> date | None:
    """Excel veya PDF tarihini gerçek gün/ay/yıl değerine dönüştürür."""

    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            converted = from_excel(value)
            return converted.date() if isinstance(converted, datetime) else converted
        except (TypeError, ValueError, OverflowError):
            return None

    text = str(value).strip()
    text = re.sub(r"\s*([./-])\s*", r"\1", text)
    parts = re.split(r"[./-]", text)
    if len(parts) != 3 or not all(part.isdigit() for part in parts):
        return None

    first, second, third = (int(part) for part in parts)
    if len(parts[0]) == 4:
        year, month, day = first, second, third
    elif len(parts[2]) == 4:
        day, month, year = first, second, third
    else:
        return None
    try:
        return date(year, month, day)
    except ValueError:
        return None


def format_date(value: object) -> str:
    normalized = normalize_date(value)
    return normalized.strftime("%d.%m.%Y") if normalized else (str(value).strip() if value not in (None, "") else "")


def _date_sort_key(value: date) -> str:
    return value.isoformat()


def extract_dates(text: str) -> set[date]:
    dates: set[date] = set()
    for token in _DATE_TOKEN_RE.findall(text):
        parsed = normalize_date(token)
        if parsed:
            dates.add(parsed)
    return dates


_INVOICE_DATE_LABEL_RE = re.compile(r"\bfatura\s+tarihi\b\s*:?", re.IGNORECASE)


def extract_invoice_date(text: str) -> tuple[str, date | None]:
    """Read only the date attached to Fatura Tarihi, preserving its PDF spelling."""
    lines = text.splitlines()
    for index, line in enumerate(lines):
        label = _INVOICE_DATE_LABEL_RE.search(line)
        if not label:
            continue
        fragments = [line[label.end():]]
        if index + 1 < len(lines):
            fragments.append(lines[index + 1])
        for fragment in fragments:
            match = _DATE_TOKEN_RE.search(fragment)
            if match and not fragment[:match.start()].strip(" :\t"):
                raw = match.group(1).strip()
                return raw, normalize_date(raw)
    return "", None


def extract_invoice_dates(text: str) -> set[date]:
    _, value = extract_invoice_date(text)
    return {value} if value else set()


def read_pdf_text(path: Path) -> str:
    """PDF metnini OCR kullanmadan PyMuPDF ile okur."""

    document = fitz.open(path)
    try:
        return "\n".join(page.get_text("text") for page in document).strip()
    finally:
        document.close()


def normalize_amount(value: object) -> Decimal | None:
    """Türkçe/ABD binlik ve ondalık ayraçlarını aynı Decimal değere çevirir."""

    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, Decimal):
        return value.quantize(_CENT, rounding=ROUND_HALF_UP)
    if isinstance(value, (int, float)):
        try:
            return Decimal(str(value)).quantize(_CENT, rounding=ROUND_HALF_UP)
        except InvalidOperation:
            return None

    text = str(value).strip().replace("₺", "").replace("TL", "").replace("tl", "")
    text = re.sub(r"\s+", "", text)
    text = re.sub(r"[^\d,.-]", "", text)
    if not text or not re.search(r"\d", text):
        return None

    last_comma = text.rfind(",")
    last_dot = text.rfind(".")
    if last_comma >= 0 and last_dot >= 0:
        decimal_separator = "," if last_comma > last_dot else "."
        thousands_separator = "." if decimal_separator == "," else ","
        text = text.replace(thousands_separator, "")
        text = text.replace(decimal_separator, ".")
    elif last_comma >= 0:
        digits_after = len(text) - last_comma - 1
        if digits_after == 2:
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif last_dot >= 0:
        digits_after = len(text) - last_dot - 1
        if digits_after == 2:
            text = text.replace(",", "")
        else:
            text = text.replace(".", "")

    try:
        return Decimal(text).quantize(_CENT, rounding=ROUND_HALF_UP)
    except InvalidOperation:
        return None


def format_amount(value: Decimal | None) -> str:
    if value is None:
        return ""
    text = f"{value.quantize(_CENT, rounding=ROUND_HALF_UP):,.2f}"
    return text.replace(",", "X").replace(".", ",").replace("X", ".")


def extract_amounts(text: str) -> list[Decimal]:
    values: list[Decimal] = []
    for match in _AMOUNT_TOKEN_RE.finditer(text):
        value = normalize_amount(match.group(1))
        if value is not None:
            # Aynı tutarın PDF içinde birden fazla geçmesi ayrı adaylardır.
            values.append(value)
    return values


def _amount_label_key(line: str) -> str:
    text = unicodedata.normalize("NFKD", line.casefold().replace("ı", "i"))
    return "".join(char for char in text if not unicodedata.combining(char))


def extract_amount_groups(text: str) -> tuple[list[Decimal], list[Decimal], list[Decimal]]:
    """Separate table line totals, Mal Hizmet Toplamı and other summary values."""
    lines = text.splitlines()
    keys = [_amount_label_key(line) for line in lines]
    row_header = re.compile(r"\bmal\s+hizmet\s+tutari\b")
    subtotal_header = re.compile(r"\bmal\s+hizmet\s+toplam\s+tutari\b")
    summary_header = re.compile(
        r"\b(?:toplam\s+iskonto|kdv\s+matrahi|hesaplanan\s+kdv|"
        r"hesaplanan\s+kdv\s+tevkifati|tevkifata\s+tabi\s+islem\s+tutari|"
        r"odenecek\s+kdv|vergiler\s+dahil\s+toplam\s+tutar|odenecek\s+tutar)\b"
    )
    row_starts = [i for i, key in enumerate(keys) if row_header.search(key) and not subtotal_header.search(key)]
    # PyMuPDF often places "Mal Hizmet" and "Tutarı" on separate header lines.
    row_starts.extend(
        i + 1 for i in range(len(keys) - 1)
        if re.fullmatch(r"\s*mal\s+hizmet\s*", keys[i])
        and re.match(r"\s*tutari\b", keys[i + 1])
    )
    summary_starts = [i for i, key in enumerate(keys) if subtotal_header.search(key) or summary_header.search(key)]
    if not row_starts and not summary_starts:
        return [], [], extract_amounts(text)

    row_values: list[Decimal] = []
    if row_starts:
        start = min(row_starts)
        end = next((i for i in summary_starts if i > start), len(lines))
        table_lines = lines[start + 1:end]
        markers = [i for i, line in enumerate(table_lines) if re.fullmatch(r"\s*\d{1,3}\s*", line)]
        if markers:
            # Each invoice item ends at the next standalone row number. In the
            # common text order, the final money value in that item is its line total.
            for position, marker in enumerate(markers):
                limit = markers[position + 1] if position + 1 < len(markers) else len(table_lines)
                values = extract_amounts("\n".join(table_lines[marker + 1:limit]))
                if values:
                    row_values.append(values[-1])
        else:
            header_match = row_header.search(keys[start])
            if header_match:
                row_values.extend(extract_amounts(lines[start][header_match.end():]))
            for line in table_lines:
                values = extract_amounts(line)
                if values:
                    row_values.append(values[-1])

    subtotal_values: list[Decimal] = []
    other_values: list[Decimal] = []
    for index in summary_starts:
        is_subtotal = bool(subtotal_header.search(keys[index]))
        values = extract_amounts(lines[index])
        if not values:
            for next_index in range(index + 1, min(index + 3, len(lines))):
                if next_index in summary_starts:
                    break
                values = extract_amounts(lines[next_index])
                if values:
                    break
        if values:
            (subtotal_values if is_subtotal else other_values).append(values[-1])
    return row_values, subtotal_values, other_values


def preferred_amounts(text: str) -> list[Decimal]:
    rows, subtotal, other = extract_amount_groups(text)
    return rows + subtotal + other


def _excel_dates(item: PlanItem) -> list[date]:
    dates: set[date] = set()
    for occurrence in item.occurrences:
        normalized = normalize_date(occurrence.excel_date)
        if normalized:
            dates.add(normalized)
    return sorted(dates, key=_date_sort_key)


def _set_excel_date_display(item: PlanItem) -> list[date]:
    expected_dates = _excel_dates(item)
    raw_values = [
        str(occurrence.excel_date).strip()
        for occurrence in item.occurrences
        if occurrence.excel_date not in (None, "")
    ]
    if expected_dates:
        item.excel_date = " / ".join(value.strftime("%d.%m.%Y") for value in expected_dates)
    elif raw_values:
        item.excel_date = " / ".join(dict.fromkeys(raw_values))
    else:
        item.excel_date = ""
    return expected_dates


def _set_amount_control(item: PlanItem, text: str) -> None:
    expected_rows: list[tuple[object, Decimal | None]] = []
    for occurrence in item.occurrences:
        value = normalize_amount(occurrence.expected_amount)
        expected_rows.append((occurrence, value))

    item.excel_amount = " / ".join(
        format_amount(value) if value is not None else "-"
        for _, value in expected_rows
    )
    item.amount_detail = ""
    row_amounts, subtotal_amounts, other_amounts = extract_amount_groups(text)
    pdf_amounts = row_amounts + subtotal_amounts + other_amounts
    group_labels = (
        ["Satır tutarı"] * len(row_amounts)
        + ["Mal Hizmet Toplam Tutarı"] * len(subtotal_amounts)
        + ["Diğer özet tutarı"] * len(other_amounts)
    )
    item.amount_detail = (
        "Bulunan satır tutarları: " + (" / ".join(map(format_amount, row_amounts)) or "-")
        + " | Mal Hizmet Toplam Tutarı: " + (" / ".join(map(format_amount, subtotal_amounts)) or "-")
    )

    if not expected_rows:
        item.amount_check = "KONTROL EDİLEMEDİ"
        item.found_pdf_amount = ""
        return

    remaining_pdf_amounts = list(zip(pdf_amounts, group_labels))
    result_labels: list[str] = []
    found_values: list[str] = []
    detail_lines: list[str] = []

    for occurrence, excel_value in expected_rows:
        row_label = (
            f"{occurrence.sheet_name} Satır {occurrence.row_number}"
            if len({item_occurrence.sheet_name for item_occurrence, _ in expected_rows}) > 1
            else f"Satır {occurrence.row_number}"
        )

        if excel_value is None:
            result = "KONTROL EDİLEMEDİ"
            found_display = "-"
            detail_lines.append(f"{row_label}: - -> - [{result}]")
            result_labels.append(result)
            found_values.append(found_display)
            continue

        if not remaining_pdf_amounts:
            result = "BULUNAMADI"
            found_display = "-"
            detail_lines.append(
                f"{row_label}: {format_amount(excel_value)} -> - "
                f"[{result}] (PDF adayı kalmadı; tutar tekrar kullanılmadı)"
            )
            result_labels.append(result)
            found_values.append(found_display)
            continue

        nearest_reference = abs(excel_value)
        # Keep tiers separate: a close table amount outranks an exact summary.
        def candidate_key(index):
            value, tier = remaining_pdf_amounts[index]
            difference = abs(abs(value) - nearest_reference)
            close = value == excel_value or abs(value) == nearest_reference or (
                nearest_reference != 0 and difference / nearest_reference <= _AMOUNT_TOLERANCE
            )
            tier_rank = {"Satır tutarı": 0, "Mal Hizmet Toplam Tutarı": 1, "Diğer özet tutarı": 2}[tier]
            if close:
                return (0, tier_rank, 0 if value == excel_value else 1 if abs(value) == nearest_reference else 2,
                        difference, index)
            return (1, difference, tier_rank, 0, index)
        nearest_index = min(range(len(remaining_pdf_amounts)), key=candidate_key)
        pdf_value, source_label = remaining_pdf_amounts.pop(nearest_index)
        difference = abs(pdf_value - nearest_reference)
        found_display = format_amount(pdf_value)

        if pdf_value == excel_value:
            result = "TAM EŞLEŞME"
        elif abs(pdf_value) == abs(excel_value):
            result = "MUTLAK DEĞER EŞLEŞMESİ"
        elif excel_value == 0:
            result = "UZAK DEĞER"
        else:
            difference_ratio = difference / nearest_reference
            result = (
                "EN YAKIN DEĞER"
                if difference_ratio <= _AMOUNT_TOLERANCE
                else "UZAK DEĞER"
            )

        detail_lines.append(
            f"{row_label}: Excel {format_amount(excel_value)} -> PDF {found_display} "
            f"[{result}; {source_label}]"
        )
        result_labels.append(result)
        found_values.append(found_display)

    item.amount_check = " / ".join(result_labels)
    item.found_pdf_amount = " / ".join(found_values)
    item.amount_detail += " | " + " | ".join(detail_lines)


def normalize_account_name(value: object) -> str:
    """Normalize punctuation, case and common Turkish company suffix variations."""
    text = unicodedata.normalize("NFKD", str(value or "").casefold().replace("\u0131", "i"))
    characters = []
    for character in text:
        if unicodedata.combining(character):
            continue
        if character.isalnum() or character.isspace():
            characters.append(character)
    tokens = " ".join("".join(characters).split()).split()
    ignored = {"a", "s", "as", "ltd", "limited", "sti", "sirketi", "san", "sanayi", "tic", "ticaret", "ve"}
    return " ".join(token for token in tokens if token not in ignored)


def extract_pdf_account_name(text: str) -> str:
    """Extract a labeled account/company name without needing an Excel candidate."""
    label = re.compile(
        r"(?:hesap\s*(?:ad[\u0131i]|ism[\u0131i])|account\s*name|"
        r"firma\s*(?:ad[\u0131i]|unvan[\u0131i])?|cari\s*unvan|ticari\s*unvan|"
        r"satici|alici|musteri\s*adi|unvan|seller|supplier)\s*[:#-]?\s*(.*)", re.IGNORECASE
    )
    lines = [line.strip(" :#\t-") for line in text.splitlines()]
    for index, line in enumerate(lines):
        match = label.search(line)
        if not match:
            continue
        candidate = match.group(1).strip(" :#\t-")
        if not candidate and index + 1 < len(lines):
            candidate = lines[index + 1]
        candidate = re.split(
            r"\s{2,}|\s+(?:vkn|tckn|vergi\s*no)\s*:", candidate,
            maxsplit=1, flags=re.IGNORECASE,
        )[0].strip(" :#\t-")
        if candidate:
            return candidate[:200]
    # Some PDFs print the company name without a label. Use legal-form words
    # near the top as a weak signal; downstream matching still requires review.
    legal_form = re.compile(
        r"(?:\ba\.?\s*s\.?\b|\bas\b|\bltd\.?\b|\bsan\.?\b|\btic\.?\b|"
        r"\bsanayi\b|\bticaret\b|\bsirketi\b|\blimited\b)", re.IGNORECASE
    )
    for line in text.splitlines()[:40]:
        candidate = line.strip(" :#\t-")
        if len(candidate) >= 10 and legal_form.search(candidate) and not re.match(
            r"^(?:fatura|invoice|e[- ]?fatura|tarih|date|toplam|total)\b", candidate, re.IGNORECASE
        ):
            return candidate[:200]
    return ""


def account_name_similarity(left: object, right: object) -> float:
    a, b = normalize_account_name(left), normalize_account_name(right)
    if not a or not b:
        return 0.0
    return SequenceMatcher(None, a, b).ratio()


def _labeled_pdf_account_name(text: str) -> str:
    lines = text.splitlines()
    for index, line in enumerate(lines):
        match = _ACCOUNT_LABEL_RE.search(line)
        if not match:
            continue
        candidate = match.group(1).strip(" :#- \t")
        if candidate:
            return candidate
        for following in lines[index + 1:]:
            if following.strip():
                return following.strip()
    return ""


def _set_account_control(item: PlanItem, text: str) -> None:
    expected_names = list(dict.fromkeys(
        occurrence.account_name.strip()
        for occurrence in item.occurrences
        if occurrence.account_name and occurrence.account_name.strip()
    ))
    if not expected_names:
        expected_names = [name.strip() for name in item.excel_account_name.split(" / ") if name.strip()]
    normalized_text = normalize_account_name(text)
    normalized_expected = [(name, normalize_account_name(name)) for name in expected_names]
    normalized_expected = [(name, value) for name, value in normalized_expected if value]
    lines = [line.strip() for line in text.splitlines() if line.strip()]

    for name, normalized in sorted(normalized_expected, key=lambda pair: len(pair[1]), reverse=True):
        if normalized in normalized_text:
            item.pdf_account_name = next(
                (line for line in lines if normalized in normalize_account_name(line)), name
            )
            item.account_check = "HESAP ADI E\u015eLE\u015eT\u0130"
            return

    labeled_candidate = extract_pdf_account_name(text) or _labeled_pdf_account_name(text)
    if labeled_candidate:
        item.pdf_account_name = labeled_candidate
        if normalized_expected and any(
            normalize_account_name(labeled_candidate) in expected
            or expected in normalize_account_name(labeled_candidate)
            for _, expected in normalized_expected
        ):
            item.account_check = "HESAP ADI E\u015eLE\u015eT\u0130"
        else:
            item.account_check = "HESAP ADI UYU\u015eMADI" if normalized_expected else "HESAP ADI BULUNAMADI"
        return

    best_candidate = ""
    best_score = 0.0
    for name, normalized in normalized_expected:
        for line in lines:
            candidate = normalize_account_name(line)
            if len(candidate) < 4:
                continue
            score = SequenceMatcher(None, normalized, candidate).ratio()
            if score > best_score:
                best_score, best_candidate = score, line
    if best_score >= 0.55:
        item.pdf_account_name = best_candidate
        item.account_check = "HESAP ADI UYU\u015eMADI"
    else:
        item.pdf_account_name = ""
        item.account_check = "HESAP ADI BULUNAMADI"


def _set_pdf_information(item: PlanItem, text: str) -> None:
    raw_date, _ = extract_invoice_date(text)
    item.pdf_date = raw_date
    _set_account_control(item, text)


def validate_item(item: PlanItem) -> None:
    """Numara + tarih kararını verir; tutar ve hesap adını bilgi olarak gösterir."""

    item.expected_pdf_number = item.pdf.path.stem
    item.manual_decision = ""
    item.suspicion_reasons = []
    _set_excel_date_display(item)
    try:
        text = read_pdf_text(item.pdf.path)
    except Exception:
        text = ""

    if not text:
        item.pdf_number_check = "KONTROL EDİLEMEDİ"
        item.date_check = "KONTROL EDİLEMEDİ"
        item.amount_check = "BULUNAMADI"
        item.found_pdf_amount = ""
        item.verification_status = "ŞÜPHELİ"
        item.suspicion_reasons = ["PDF metni okunamadı"]
        return

    _set_amount_control(item, text)
    _set_pdf_information(item, text)
    # The filename or content number has already been matched against Excel.
    # Amount and account-name diagnostics do not affect this decision.
    labeled_numbers = [
        normalize_identifier(value)
        for value in item.pdf_content_invoice_number.split(" | ") if value
    ]
    row_numbers = {
        normalize_identifier(row.invoice_number)
        for row in item.occurrences if row.invoice_number
    }
    excel_column_numbers = {
        normalize_identifier(row.excel_invoice_number)
        for row in item.occurrences if row.excel_invoice_number
    }
    matched_row_numbers = excel_column_numbers or row_numbers
    filename_number = normalize_identifier(item.pdf_filename_number or item.pdf.invoice_number)
    if item.match_source == "DOSYA ADI":
        number_match = (
            filename_number in matched_row_numbers
            and (not labeled_numbers or filename_number in labeled_numbers)
        )
    elif item.match_source == "PDF \u0130\u00c7ER\u0130\u011e\u0130":
        number_match = len(labeled_numbers) == 1 and labeled_numbers[0] in matched_row_numbers
    else:
        number_match = False
    number_ok = (
        item.match_source in {"DOSYA ADI", "PDF \u0130\u00c7ER\u0130\u011e\u0130"}
        and item.h_column_match == "EVET"
        and bool(item.occurrences)
        and number_match
    )

    pdf_dates = extract_invoice_dates(text)
    date_ok = bool(item.occurrences) and all(
        normalize_date(row.excel_date) in pdf_dates for row in item.occurrences
    )

    item.pdf_number_check = "DOĞRULANDI" if number_ok else "DOĞRULANAMADI"
    item.date_check = "DOĞRULANDI" if date_ok else "DOĞRULANAMADI"
    if not number_ok:
        item.suspicion_reasons.append("PDF numarası doğrulanamadı")
    if not date_ok:
        item.suspicion_reasons.append("Tarih doğrulanamadı")
    item.verification_status = "DOĞRULANDI" if not item.suspicion_reasons else "ŞÜPHELİ"


def validate_plan(plan: MatchingPlan) -> None:
    for item in plan.items:
        item.expected_pdf_number = item.pdf.path.stem
        if item.status in _CANDIDATE_STATUSES and item.occurrences:
            validate_item(item)
        elif item.match_source in {"DOSYA ADI", "PDF İÇERİĞİ"} and item.occurrences:
            validate_item(item)
        elif item.match_source in {"DOSYA ADI", "PDF İÇERİĞİ"} and item.amount_date_candidates:
            try:
                text = read_pdf_text(item.pdf.path)
            except Exception:
                text = ""
            _set_pdf_information(item, text)
            # Show each candidate's chosen PDF value before the user selects rows.
            from dataclasses import replace
            display_item = PlanItem(pdf=item.pdf, occurrences=item.amount_date_candidates)
            _set_amount_control(display_item, text)
            item.amount_check = display_item.amount_check
            item.found_pdf_amount = display_item.found_pdf_amount
            item.amount_detail = display_item.amount_detail
            displayed_values = display_item.found_pdf_amount.split(" / ")
            item.amount_date_candidates = [
                replace(row, matched_pdf_amount=displayed_values[index]
                        if index < len(displayed_values) else "")
                for index, row in enumerate(item.amount_date_candidates)
            ]
            pdf_dates = extract_invoice_dates(text)
            date_ok = any(
                normalize_date(row.excel_date) in pdf_dates
                for row in item.amount_date_candidates
            )
            labeled_numbers = [
                normalize_identifier(value)
                for value in item.pdf_content_invoice_number.split(" | ") if value
            ]
            candidate_numbers = {
                normalize_identifier(row.invoice_number)
                for row in item.amount_date_candidates if row.invoice_number
            }
            number_ok = not labeled_numbers or (
                len(labeled_numbers) == 1 and labeled_numbers[0] in candidate_numbers
            )
            item.pdf_number_check = "DOĞRULANDI" if number_ok else "DOĞRULANAMADI"
            item.date_check = "SEÇİM BEKLİYOR" if date_ok else "DOĞRULANAMADI"
            item.verification_status = "SEÇİM BEKLİYOR" if date_ok and number_ok else "ŞÜPHELİ"
            item.suspicion_reasons = (
                ([] if number_ok else ["PDF numarası doğrulanamadı"])
                + ([] if date_ok else ["Tarih doğrulanamadı"])
            )
        elif item.status == "KESİN EŞLEŞME - TUTAR + TARİH" and item.occurrences:
            _set_excel_date_display(item)
            try:
                _set_pdf_information(item, read_pdf_text(item.pdf.path))
            except Exception:
                pass
            item.pdf_number_check = "FALLBACK"
            item.date_check = "DOĞRULANDI"
            item.amount_check = "TAM EŞLEŞME"
            item.verification_status = "DOĞRULANDI"
        elif item.match_method.startswith("HESAP ADI ADAYI"):
            _set_excel_date_display(item)
            try:
                text = read_pdf_text(item.pdf.path)
                _set_pdf_information(item, text)
                amounts = extract_amounts(text)
                if amounts:
                    item.found_pdf_amount = " / ".join(dict.fromkeys(format_amount(value) for value in amounts))
            except Exception:
                pass
            item.pdf_number_check = "-"
            item.date_check = "KULLANICI ONAYI GEREKL\u0130"
            item.amount_check = "KULLANICI ONAYI GEREKL\u0130"
            item.verification_status = "SE\u00c7\u0130M BEKL\u0130YOR"
        elif item.match_method == "TUTAR + TARİH KURTARMA":
            _set_excel_date_display(item)
            try:
                _set_pdf_information(item, read_pdf_text(item.pdf.path))
            except Exception:
                pass
            item.pdf_number_check = "-"
            if not item.date_check:
                item.date_check = "-"
            if not item.amount_check:
                item.amount_check = "-"
            if not item.verification_status:
                item.verification_status = "KONTROL EDİLMEDİ"
        else:
            _set_excel_date_display(item)
            item.pdf_number_check = "-"
            item.date_check = "-"
            item.amount_check = "-"
            item.found_pdf_amount = ""
            item.verification_status = "KONTROL EDİLMEDİ"
            item.suspicion_reasons = []
            item.manual_decision = ""
