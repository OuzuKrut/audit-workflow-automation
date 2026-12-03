"""Extract invoice fields from text-based and scanned Turkish PDF invoices."""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re
import shutil
import unicodedata
from typing import Optional

try:
    import pymupdf
except ImportError:
    import fitz as pymupdf


@dataclass
class InvoiceData:
    serial_number: str = ""
    customer_name: str = ""
    invoice_date: Optional[date] = None
    invoice_number: str = ""
    receipt_number: str = ""
    description: str = ""
    amount: Optional[Decimal] = None
    reference: str = ""


def _normalized_with_map(value: str) -> tuple[str, list[int]]:
    output, positions = [], []
    for index, char in enumerate(value):
        char = {"ı": "i", "İ": "I"}.get(char, char)
        for part in unicodedata.normalize("NFKD", char):
            if unicodedata.category(part) != "Mn":
                output.append(part.lower())
                positions.append(index)
    return "".join(output), positions


def _norm(value: str) -> str:
    return _normalized_with_map(value)[0]


def _clean_line(value: str) -> str:
    return " ".join(value.replace("\u00a0", " ").replace("\u200b", "").split())


def _payload_after(raw: str, match: re.Match[str], positions: list[int]) -> str:
    if match.end() >= len(positions):
        return ""
    return re.sub(r"^[\s:：#=–—-]+", "", raw[positions[match.end()]:]).strip()


def _next_value(lines: list[str], index: int, count: int = 2) -> list[str]:
    for next_index in range(index + 1, min(len(lines), index + count + 1)):
        value = _clean_line(lines[next_index])
        if not value:
            continue
        if re.match(
            r"^(?:fatura|invoice|duzenleme|belge|fis|seri|tarih|odenecek|"
            r"vergiler dahil|genel toplam|ettn|vkn|tckn|mersis)\b",
            _norm(value),
        ):
            break
        return [value]
    return []


def _label_payloads(lines: list[str], pattern: str) -> list[str]:
    result = []
    for index, raw in enumerate(lines):
        normalized, positions = _normalized_with_map(raw)
        match = re.search(pattern, normalized)
        if not match:
            continue
        tail = _payload_after(raw, match, positions)
        result.extend([tail] if tail else _next_value(lines, index))
    return result


def _date_from(value: str) -> Optional[date]:
    match = re.search(r"(?<!\d)(\d{4})\s*[-/.]\s*(\d{1,2})\s*[-/.]\s*(\d{1,2})(?!\d)", value)
    if match:
        year, month, day = map(int, match.groups())
    else:
        match = re.search(r"(?<!\d)(\d{1,2})\s*([./-])\s*(\d{1,2})\s*\2\s*(\d{4})(?!\d)", value)
        if not match:
            return None
        day, month, year = int(match.group(1)), int(match.group(3)), int(match.group(4))
    try:
        return date(year, month, day)
    except ValueError:
        return None


def _find_date(lines: list[str]) -> Optional[date]:
    for pattern in (
        r"\bfatura\s*tarihi\b", r"\bduzenleme\s*tarihi\b",
        r"\binvoice\s*date\b", r"\bbelge\s*tarihi\b",
    ):
        for payload in _label_payloads(lines, pattern):
            parsed = _date_from(payload)
            if parsed:
                return parsed
    return None


def _decimal_from(value: str) -> Optional[Decimal]:
    token = re.sub(r"(?i)(?:TL|TRY|₺)$", "", value.strip().replace("\u00a0", "").replace(" ", ""))
    token = re.sub(r"[^0-9,.\-+]", "", token)
    if not token or not re.search(r"\d", token):
        return None
    if "," in token and "." in token:
        token = token.replace(".", "").replace(",", ".") if token.rfind(",") > token.rfind(".") else token.replace(",", "")
    elif "," in token:
        token = token.replace(".", "").replace(",", ".")
    elif token.count(".") > 1:
        parts = token.split(".")
        token = "".join(parts[:-1]) + "." + parts[-1]
    try:
        return Decimal(token)
    except InvalidOperation:
        return None


_AMOUNT_RE = re.compile(r"(?<![\w/])[-+]?(?:\d{1,3}(?:[.\s]\d{3})+|\d+)(?:[,.]\d{2,4})?")


def _amounts_in(value: str) -> list[Decimal]:
    return [amount for match in _AMOUNT_RE.finditer(value) if (amount := _decimal_from(match.group(0))) is not None]


def _find_labeled_amount(lines: list[str], pattern: str, require_vat_included: bool = False) -> Optional[Decimal]:
    found = None
    for index, raw in enumerate(lines):
        normalized, positions = _normalized_with_map(raw)
        match = re.search(pattern, normalized)
        if not match:
            continue
        candidates = [_payload_after(raw, match, positions)]
        candidates.extend(_next_value(lines, index, count=2))
        if require_vat_included:
            context = _norm(" ".join([raw, *candidates]))
            if not any(marker in context for marker in ("kdv dahil", "vergiler dahil", "tax included")):
                continue
        for candidate in candidates:
            amounts = _amounts_in(candidate)
            if amounts:
                found = amounts[-1]
                break
    return found


def _find_labeled_text(lines: list[str], label_pattern: str, value_pattern: str) -> str:
    for payload in _label_payloads(lines, label_pattern):
        match = re.search(value_pattern, payload, flags=re.IGNORECASE)
        if match:
            return match.group(0).strip(" .,:;#")
    return ""
def _buyer_from_lines(lines: list[str]) -> str:
    for pattern in (r"\bsayin\b", r"\balici(?:\s+(?:bilgileri|unvani|adi))?\b"):
        for index, raw in enumerate(lines):
            normalized, positions = _normalized_with_map(raw)
            match = re.search(pattern, normalized)
            if not match:
                continue
            inline = _payload_after(raw, match, positions)
            if inline:
                name, next_index = _clean_line(inline), index + 1
            else:
                candidates = _next_value(lines, index, count=1)
                if not candidates:
                    continue
                name, next_index = candidates[0], index + 2
            if not name:
                continue
            for continuation in lines[next_index:min(len(lines), next_index + 2)]:
                part = _clean_line(continuation)
                n = _norm(part)
                if not part or n == _norm(name):
                    break
                if any(token in n for token in (
                    "vergi dairesi", "vkn", "tckn", "mersis", "e posta", "eposta",
                    "telefon", "tel:", "web sitesi", "ticaret sicil", "mahalle",
                    "cadde", "sokak", "bulvar", "posta kod",
                )) or re.search(r"\b(?:mh|mah|sk|sok|cd|cad)\.?\b", n):
                    break
                if re.match(r"^(?:ltd|limited|a\.?s|anonim|sti|sirketi|sanayi|ticaret)\b", n):
                    name = f"{name} {part}"
                else:
                    break
            return name
    return ""


SUMMARY_MARKERS = (
    "mal / hizmet toplam", "mal/hizmet toplam", "mal hizmet toplam",
    "toplam iskonto", "kdv matrahi", "hesaplanan kdv",
    "vergiler dahil toplam", "odenecek tutar", "genel toplam",
    "tax total", "amount payable",
)


def _is_summary(value: str) -> bool:
    normalized = _norm(value)
    return any(marker in normalized for marker in SUMMARY_MARKERS)


def _is_header(value: str) -> bool:
    normalized = _norm(value).strip(" :")
    headers = (
        "aciklama", "aciklamasi", "malzeme / hizmet aciklamasi",
        "miktar", "birim", "birim fiyat", "iskonto orani", "iskonto tutari",
        "kdv", "kdv orani", "kdv tutari", "diger vergiler", "vergiler",
        "malzeme / hizmet tutari", "mal / hizmet tutari",
        "malzeme / hizmet kodu", "hizmet kodu", "urun kodu", "sira no",
    )
    return normalized in headers or normalized.replace("/", " ").strip() in {
        item.replace("/", " ").strip() for item in headers
    }


def _clean_description(value: str) -> str:
    value = _clean_line(value)
    value = re.sub(r"^\s*\d{1,4}[.)]?\s+", "", value)
    value = re.sub(r"^\s*(?=[A-Z0-9._/-]*\d)[A-Z0-9][A-Z0-9._/-]{4,}\s+(?=.*[A-Za-zÇĞİÖŞÜçğıöşü])", "", value)
    quantity = re.search(
        r"\s+\d+(?:[,.]\d+)?\s*(?:adet|ad|kg|gr|g|ton|lt|l|ml|mt|m|saat|gun|ay|yil|paket|koli|pcs)\b",
        value, flags=re.IGNORECASE,
    )
    if quantity:
        value = value[:quantity.start()]
    else:
        price = re.search(r"\s+\d[\d., ]*\s*(?:TL|TRY|₺)\b", value, flags=re.IGNORECASE)
        if price:
            value = value[:price.start()]
    return _clean_line(value).strip(" \t,;:")


def _is_non_description(value: str) -> bool:
    value = _clean_line(value)
    if not value or _is_header(value) or _is_summary(value):
        return True
    if re.fullmatch(r"[\d\s.,/%+\-]+", value):
        return True
    if re.fullmatch(r"(?i)[\d.,]+\s*(?:TL|TRY|₺)", value):
        return True
    if re.fullmatch(r"(?i)%?\s*\d+(?:[,.]\d+)?\s*%?", value):
        return True
    if re.fullmatch(
        r"(?i)\d+(?:[,.]\d+)?\s*(?:adet|ad|kg|gr|g|ton|lt|l|ml|mt|m|saat|gun|ay|yil|paket|koli|pcs)",
        value,
    ):
        return True
    if re.fullmatch(r"(?i)(?:adet|kg|gr|ton|lt|saat|gun|ay|paket|koli)", value):
        return True
    if len(value.split()) == 1 and re.search(r"\d", value) and re.fullmatch(r"[A-Z0-9._/-]+", value):
        return True
    return bool(re.fullmatch(r"[-–—]+", value))


def _extract_descriptions_from_text(text: str) -> list[str]:
    lines = [_clean_line(line) for line in text.splitlines()]
    lines = [line for line in lines if line]
    header_index = None
    for index, line in enumerate(lines):
        normalized = _norm(line)
        if "aciklama" in normalized or "description" in normalized:
            vicinity = " ".join(_norm(item) for item in lines[max(0, index - 3):index + 1])
            if any(word in vicinity for word in ("hizmet", "malzeme", "urun")) or normalized in {"aciklama", "description"}:
                header_index = index
                break
    if header_index is None:
        return []

    end_index = next((i for i in range(header_index + 1, len(lines)) if _is_summary(lines[i])), len(lines))
    header_end = header_index
    header_tokens = ("miktar", "birim fiyat", "iskonto", "kdv oran", "kdv tutar", "diger vergiler", "malzeme / hizmet tutar")
    for index in range(header_index + 1, min(end_index, header_index + 16)):
        normalized = _norm(lines[index])
        if _is_header(lines[index]) or any(token in normalized for token in header_tokens):
            header_end = index
        else:
            break

    descriptions = []
    for line in lines[header_end + 1:end_index]:
        if _is_non_description(line):
            continue
        cleaned = _clean_description(line)
        if cleaned and not _is_non_description(cleaned):
            descriptions.append(cleaned)
    return descriptions


def _extract_table_descriptions(page, inherited_column: Optional[int]) -> tuple[list[str], Optional[int]]:
    try:
        tables = page.find_tables().tables
    except Exception:
        return [], inherited_column

    output, active_column = [], inherited_column
    for table_index, table in enumerate(tables):
        try:
            rows = table.extract()
        except Exception:
            continue
        if not rows:
            continue

        column, header_row = None, -1
        for row_index, row in enumerate(rows[:4]):
            for column_index, cell in enumerate(row):
                normalized = _norm(cell or "")
                if ("aciklama" in normalized or "description" in normalized) and (
                    any(word in normalized for word in ("hizmet", "malzeme", "urun"))
                    or normalized.strip() in {"aciklama", "description"}
                ):
                    column, header_row = column_index, row_index
                    break
            if column is not None:
                break
        if column is None and table_index == 0 and inherited_column is not None and len(rows) > 1 and len(rows[0]) >= 5 and len(rows[0]) > inherited_column:
            column, header_row = inherited_column, -1
        if column is None:
            continue
        active_column = column

        for row in rows[header_row + 1:]:
            if any(_is_summary(cell or "") for cell in row):
                break
            if column >= len(row):
                continue
            cell = _clean_line(row[column] or "")
            if _is_non_description(cell):
                continue
            cleaned = _clean_description(cell)
            if cleaned and not _is_non_description(cleaned):
                output.append(cleaned)
    return output, active_column


def _ocr_page(page) -> str:
    try:
        import pytesseract
        from PIL import Image

        if not shutil.which("tesseract"):
            for candidate in (
                Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe"),
                Path(r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"),
            ):
                if candidate.exists():
                    pytesseract.pytesseract.tesseract_cmd = str(candidate)
                    break
        pix = page.get_pixmap(matrix=pymupdf.Matrix(1.7, 1.7), colorspace=pymupdf.csGRAY, alpha=False)
        image = Image.frombytes("L", (pix.width, pix.height), pix.samples)
        try:
            return pytesseract.image_to_string(image, lang="tur+eng", config="--oem 1 --psm 6", timeout=30)
        except Exception:
            return pytesseract.image_to_string(image, lang="eng", config="--oem 1 --psm 6", timeout=30)
    except Exception:
        return ""
def parse_invoice(pdf_path: str | Path) -> InvoiceData:
    """Read a PDF into one invoice record; OCR is attempted only on textless pages."""
    path = Path(pdf_path)
    with pymupdf.open(path) as document:
        if document.needs_pass:
            raise ValueError("PDF parola korumalı.")
        pages, page_texts = [], []
        for page in document:
            pages.append(page)
            text = page.get_text("text", sort=True) or ""
            if sum(char.isalnum() for char in text) < 8:
                text = _ocr_page(page)
            page_texts.append(text)

        lines = [_clean_line(line) for line in "\n".join(page_texts).splitlines()]
        lines = [line for line in lines if line]
        descriptions, inherited_column = [], None
        for page, text in zip(pages, page_texts):
            found, inherited_column = _extract_table_descriptions(page, inherited_column)
            descriptions.extend(found if found else _extract_descriptions_from_text(text))

    amount = _find_labeled_amount(lines, r"\bodenecek\s*tutar\b")
    if amount is None:
        amount = _find_labeled_amount(lines, r"\bvergiler\s*dahil\s*toplam(?:\s*tutar)?\b")
    if amount is None:
        amount = _find_labeled_amount(lines, r"\bgenel\s*toplam\b", require_vat_included=True)

    invoice_number = _find_labeled_text(
        lines,
        r"\bfatura\s*(?:no|numarasi|numara|number)\b|\binvoice\s*(?:no|number)\b",
        r"[A-Z0-9][A-Z0-9/-]{3,}",
    )
    if not invoice_number:
        invoice_number = _find_labeled_text(
            lines, r"\bbelge\s*(?:no|numarasi|numara)\b", r"[A-Z0-9][A-Z0-9/-]{3,}"
        )
    receipt_number = _find_labeled_text(
        lines, r"\bfis\s*(?:no|numarasi|numara)\b|\breceipt\s*(?:no|number)\b",
        r"[A-Z0-9][A-Z0-9/-]{1,}",
    )
    serial_number = _find_labeled_text(
        lines, r"\bseri\s*(?:sayisi|no|numarasi|numara)\b", r"[A-Z0-9][A-Z0-9/-]{1,}"
    )
    return InvoiceData(
        serial_number=serial_number,
        customer_name=_buyer_from_lines(lines),
        invoice_date=_find_date(lines),
        invoice_number=invoice_number,
        receipt_number=receipt_number,
        description=", ".join(descriptions),
        amount=amount,
        reference=path.stem,
    )