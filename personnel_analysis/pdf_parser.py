"""PyMuPDF tabanlı, koordinat kullanan SGK hizmet listesi parserı."""

from __future__ import annotations

import json
import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path

try:
    import pymupdf as fitz
except ImportError:
    import fitz

from date_parser import parse_day_month_code, parse_period
from models import PersonRecord, WarningItem


FIELD_ALIASES: dict[str, tuple[str, ...]] = {
    "sno": ("sno", "sıra no", "sirano"),
    "sgk_no": ("sgüvenlikno", "sguvenlikno", "sgkno", "sigortano", "sigortalıno"),
    "first_name": ("adı", "adi", "ad"),
    "last_name": ("soyadı", "soyadi", "soyad"),
    "maiden_name": ("ilksoyadı", "ilksoyadi", "ilksoyad"),
    "wage": ("ücret", "ucret"),
    "bonus": ("ikramiye",),
    "days": ("gün", "gun"),
    "ucg": ("uçg", "ucg"),
    "missing_days": ("eksikgün", "eksikgun", "eksik"),
    "entry_code": ("ggün", "ggun"),
    "exit_code": ("çgün", "cgun"),
    "icn": ("içn", "icn"),
    "egn": ("egn",),
    "occupation_code": ("meslekkod", "meslekkodu", "meslekkodu"),
}


@dataclass
class ParsedFile:
    path: Path
    year: int | None
    month: int | None
    branch: str
    employer_title: str
    workplace_registration_no: str
    document_type: str
    nature: str
    law: str
    page_count: int
    records: list[PersonRecord]
    warnings: list[WarningItem]


def normalize_label(value: str) -> str:
    value = unicodedata.normalize("NFKD", value)
    value = "".join(ch for ch in value if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9çğıöşü]+", "", value.lower()).replace("ç", "c").replace("ğ", "g").replace("ı", "i").replace("ö", "o").replace("ş", "s").replace("ü", "u")


def clean_text(value: str) -> str:
    return re.sub(r"\s+", " ", value or "").strip()


def group_words(words: list[tuple]) -> list[list[tuple]]:
    """PDF kelimelerini y koordinatına göre satırlara ayırır."""
    rows: list[list[tuple]] = []
    for word in sorted(words, key=lambda w: (w[1], w[0])):
        if not word[4].strip():
            continue
        placed = False
        for row in rows:
            if abs(float(row[0][1]) - float(word[1])) <= 3.5:
                row.append(word)
                placed = True
                break
        if not placed:
            rows.append([word])
    for row in rows:
        row.sort(key=lambda w: w[0])
    return rows


def _header_positions(row: list[tuple]) -> dict[str, float]:
    words = [normalize_label(w[4]) for w in row]
    positions: dict[str, float] = {}
    for field, aliases in FIELD_ALIASES.items():
        alias_norms = {normalize_label(alias) for alias in aliases}
        for start in range(len(words)):
            for end in range(start + 1, min(start + 4, len(words) + 1)):
                joined = "".join(words[start:end])
                if joined in alias_norms:
                    positions[field] = (float(row[start][0]) + float(row[end - 1][2])) / 2
                    break
            if field in positions:
                break
    # OCR veya PDF fontları bazı başlıkları bölse bile, SGK sütun sırasındaki
    # boş başlıkların koordinatını komşu başlıklardan çıkarırız.
    if len(positions) >= 2:
        order = list(FIELD_ALIASES)
        known = [(order.index(field), x) for field, x in positions.items()]
        spacings = [(known[j][1] - known[i][1]) / (known[j][0] - known[i][0]) for i in range(len(known)) for j in range(i + 1, len(known)) if known[j][0] > known[i][0]]
        step = sorted(spacings)[len(spacings) // 2] if spacings else 50.0
        for index, field in enumerate(order):
            if field in positions:
                continue
            before = [(idx, x) for idx, x in known if idx < index]
            after = [(idx, x) for idx, x in known if idx > index]
            if before and after:
                left_idx, left_x = before[-1]
                right_idx, right_x = after[0]
                positions[field] = left_x + (right_x - left_x) * (index - left_idx) / (right_idx - left_idx)
            elif before:
                positions[field] = before[-1][1] + step * (index - before[-1][0])
            elif after:
                positions[field] = after[0][1] - step * (after[0][0] - index)
    return positions


def _find_header(rows: list[list[tuple]]) -> tuple[dict[str, float], float]:
    best: dict[str, float] = {}
    best_y = -1.0
    for row in rows:
        positions = _header_positions(row)
        text = normalize_label(" ".join(w[4] for w in row))
        score = len(positions)
        if "ggun" in text and "cgun" in text and ("guvenlik" in text or "sgkno" in text):
            score += 10
        if score > len(best):
            best = positions
            best_y = float(row[0][1])
    return best, best_y


def _assign_to_columns(row: list[tuple], positions: dict[str, float]) -> dict[str, str]:
    if not positions:
        return {}
    ordered = sorted(positions.items(), key=lambda item: item[1])
    boundaries = []
    for index, (_, x) in enumerate(ordered):
        left = -float("inf") if index == 0 else (ordered[index - 1][1] + x) / 2
        right = float("inf") if index == len(ordered) - 1 else (x + ordered[index + 1][1]) / 2
        boundaries.append((left, right))
    values: dict[str, list[str]] = {field: [] for field, _ in ordered}
    for word in row:
        center = (float(word[0]) + float(word[2])) / 2
        for index, (left, right) in enumerate(boundaries):
            if left <= center < right:
                values[ordered[index][0]].append(word[4])
                break
    return {field: clean_text(" ".join(value)) for field, value in values.items()}


def _numeric(value: str, max_digits: int | None = None) -> str:
    digits = re.sub(r"\D", "", value or "")
    if max_digits and len(digits) > max_digits:
        return digits[:max_digits]
    return digits


def _is_data_row(row: list[tuple]) -> bool:
    if not row:
        return False
    first = clean_text(row[0][4]).lstrip("*")
    if not re.fullmatch(r"\d{1,5}", first):
        return False
    text = normalize_label(" ".join(w[4] for w in row))
    rejected = ("toplam", "sigortalihizmetlistesi", "sayfa", "sno")
    return not any(token in text for token in rejected)


def _label_value(text: str, labels: tuple[str, ...]) -> str:
    lines = [clean_text(line) for line in text.splitlines() if clean_text(line)]
    normalized_labels = [normalize_label(label) for label in labels]
    for index, line in enumerate(lines):
        norm = normalize_label(line)
        for label, label_norm in zip(labels, normalized_labels):
            if label_norm in norm:
                tail = re.split(r"[:：]", line, maxsplit=1)
                if len(tail) == 2 and clean_text(tail[1]):
                    return clean_text(tail[1])
                remainder = line[norm.find(label_norm) + len(label_norm) :].strip(" :-")
                if remainder:
                    return clean_text(remainder)
                if index + 1 < len(lines):
                    return lines[index + 1]
    return ""


def _value_after_label(words: list[tuple], labels: tuple[str, ...]) -> str:
    """Üst bilgi etiketinin aynı satırdaki koordinat komşusundan değeri alır."""
    rows = group_words(words)
    aliases = {normalize_label(label) for label in labels}
    for row in rows:
        normalized_words = [normalize_label(w[4]) for w in row]
        for start in range(len(row)):
            for end in range(start + 1, min(start + 5, len(row) + 1)):
                if "".join(normalized_words[start:end]) not in aliases:
                    continue
                values = [clean_text(w[4]) for w in row[end:] if clean_text(w[4]) not in {":", "-"}]
                if values:
                    return clean_text(" ".join(values))
    return ""

def _registration_no(text: str) -> str:
    match = re.search(r"(?:işyeri|isyeri)\s*(?:sicil|sicilno)?\s*(?:no)?\s*[:：-]?\s*([0-9][0-9 .\-/]{8,})", text, re.IGNORECASE)
    if match:
        return re.sub(r"\D", "", match.group(1))
    # SGK PDF'lerinde etiket ve değer farklı koordinat bloklarında olabilir.
    match = re.search(r"(?<!\d)(\d{15,})\s*-\s*\d{2}\s*/\s*\d{3}(?!\d)", text)
    if match:
        return re.sub(r"\D", "", match.group(0))
    return ""


def _detect_branch(path: Path, config: dict) -> str:
    overrides = config.get("file_overrides", {})
    if path.name in overrides:
        return str(overrides[path.name]).strip().upper()
    aliases = config.get("branch_aliases", {})
    stem_upper = path.stem.upper()
    for alias, branch in sorted(aliases.items(), key=lambda item: len(str(item[0])), reverse=True):
        if str(alias).upper() in stem_upper:
            return str(branch).strip().upper()
    for separator in (" - ", " – ", " — "):
        if separator in path.stem:
            candidate = path.stem.split(separator, 1)[0].strip()
            if candidate and len(candidate) <= 60:
                return candidate.upper()
    return "BELİRSİZ ŞUBE"


def load_config(config_path: Path | None = None) -> dict:
    path = config_path or Path(__file__).with_name("config.json")
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}



def _ocr_page_words(page) -> tuple[str, list[tuple]]:
    """OCR'ı tek sayfa ve düşük çözünürlükte çalıştırır."""
    try:
        import pytesseract
        from PIL import Image
    except ImportError as exc:
        raise RuntimeError("OCR için pytesseract ve Pillow kurulmalı.") from exc
    pixmap = page.get_pixmap(dpi=140, alpha=False)
    image = Image.frombytes("RGB", (pixmap.width, pixmap.height), pixmap.samples)
    data = pytesseract.image_to_data(image, lang="tur+eng", config="--psm 6", output_type=pytesseract.Output.DICT)
    scale_x = page.rect.width / max(pixmap.width, 1)
    scale_y = page.rect.height / max(pixmap.height, 1)
    words: list[tuple] = []
    text_values: list[str] = []
    for index, value in enumerate(data.get("text", [])):
        value = clean_text(value)
        if not value:
            continue
        x = float(data["left"][index]) * scale_x
        y = float(data["top"][index]) * scale_y
        w = float(data["width"][index]) * scale_x
        h = float(data["height"][index]) * scale_y
        words.append((x, y, x + w, y + h, value, 0, 0, index))
        text_values.append(value)
    return " ".join(text_values), words
def parse_sgk_pdf(path: str | Path, config: dict | None = None, *, ocr_enabled: bool = False) -> ParsedFile:
    path = Path(path)
    config = config or load_config()
    warnings: list[WarningItem] = []
    records: list[PersonRecord] = []
    branch = _detect_branch(path, config)
    try:
        document = fitz.open(path)
    except Exception as exc:
        warnings.append(WarningItem("BOZUK PDF", f"PDF açılamadı: {exc}", path.name, severity="HATA", branch=branch))
        return ParsedFile(path, None, None, branch, "", "", "", "", "", 0, [], warnings)

    page_texts: list[str] = []
    ocr_words_by_page: dict[int, list[tuple]] = {}
    for page_index, page in enumerate(document):
        page_text = page.get_text("text")
        if not page_text.strip() and ocr_enabled:
            try:
                page_text, ocr_words = _ocr_page_words(page)
                ocr_words_by_page[page_index] = ocr_words
                warnings.append(WarningItem("OCR KULLANILDI", "Metin katmanı bulunamadığı için bu sayfa OCR ile okundu.", path.name, page_index + 1, severity="UYARI", branch=branch))
            except Exception as exc:
                warnings.append(WarningItem("OCR HATASI", str(exc), path.name, page_index + 1, severity="HATA", branch=branch))
        elif not page_text.strip():
            warnings.append(WarningItem("METİN KATMANI YOK", "PDF sayfasında metin katmanı yok; OCR seçilmedi.", path.name, page_index + 1, severity="HATA", branch=branch))
        page_texts.append(page_text)
    all_text = "\n".join(page_texts)
    year, month = parse_period(all_text)
    if year is None or month is None:
        warnings.append(WarningItem("EKSİK DÖNEM", "Yıl-Ay bilgisi PDF metninden bulunamadı.", path.name, severity="HATA", branch=branch))
    first_page_words = document[0].get_text("words") if len(document) else []
    title = _value_after_label(first_page_words, ("İşyeri Ünvanı", "İşyeri Unvanı", "İşyeri Adı")) or _label_value(all_text, ("İşyeri Ünvanı", "İşyeri Unvanı", "İşyeri Adı"))
    registration_no = _registration_no(all_text)
    document_type = _value_after_label(first_page_words, ("Belge Çeşidi", "Belge Cesidi")) or _label_value(all_text, ("Belge Çeşidi", "Belge Cesidi"))
    nature = _value_after_label(first_page_words, ("Mahiyet",)) or _label_value(all_text, ("Mahiyet",))
    law = _value_after_label(first_page_words, ("Kanun",)) or _label_value(all_text, ("Kanun",))
    if not registration_no:
        warnings.append(WarningItem("EKSİK SİCİL", "İşyeri sicil numarası bulunamadı.", path.name, severity="UYARI", branch=branch))

    previous_positions: dict[str, float] = {}
    for page_number, page in enumerate(document, start=1):
        words = ocr_words_by_page.get(page_number - 1) or page.get_text("words")
        rows = group_words(words)
        positions, header_y = _find_header(rows)
        if len(positions) >= 5:
            previous_positions = positions
        elif not previous_positions:
            warnings.append(WarningItem("DESTEKLENMEYEN PDF FORMATI", "Tablo başlıkları koordinatlı metin katmanında bulunamadı.", path.name, page_number, severity="HATA", branch=branch))
            continue
        for row in rows:
            if not _is_data_row(row):
                continue
            if header_y >= 0 and float(row[0][1]) <= header_y + 5:
                continue
            values = _assign_to_columns(row, previous_positions)
            sno = _numeric(values.get("sno", row[0][4]), 5)
            sgk_no = _numeric(values.get("sgk_no", ""))
            first_name = clean_text(values.get("first_name", ""))
            last_name = clean_text(values.get("last_name", ""))
            if not sgk_no or not first_name or not last_name:
                warnings.append(WarningItem("OKUNAMAYAN SATIR", "SGK no, ad veya soyad sütunu güvenilir şekilde ayrıştırılamadı.", path.name, page_number, " ".join(w[4] for w in row), severity="HATA", branch=branch))
                continue
            entry_code = _numeric(values.get("entry_code", ""), 4)
            exit_code = _numeric(values.get("exit_code", ""), 4)
            entry_result = parse_day_month_code(entry_code, year, month)
            exit_result = parse_day_month_code(exit_code, year, month)
            control = "OK"
            for kind, result in (("GİRİŞ TARİHİ", entry_result), ("ÇIKIŞ TARİHİ", exit_result)):
                if not result.valid:
                    control = "HATA"
                    warnings.append(WarningItem("GEÇERSİZ TARİH", f"{kind}: {result.warning}", path.name, page_number, result.raw_value, severity="HATA", branch=branch))
            record = PersonRecord(
                year=year,
                month=month,
                branch=branch,
                employer_title=title,
                workplace_registration_no=registration_no,
                sgk_no=sgk_no,
                first_name=first_name,
                last_name=last_name,
                maiden_name=clean_text(values.get("maiden_name", "")),
                wage=values.get("wage", ""),
                bonus=values.get("bonus", ""),
                days=values.get("days", ""),
                ucg=values.get("ucg", ""),
                missing_days=values.get("missing_days", ""),
                entry_code=entry_code,
                exit_code=exit_code,
                icn=values.get("icn", ""),
                egn=values.get("egn", ""),
                occupation_code=values.get("occupation_code", ""),
                entry_date=entry_result.value,
                exit_date=exit_result.value,
                document_type=document_type,
                nature=nature,
                law=law,
                source_pdf=path.name,
                source_page=page_number,
                source_row=int(sno or 0),
                sno=sno,
                control_status=control,
                raw_line=" ".join(w[4] for w in row),
            )
            records.append(record)
    document.close()
    return ParsedFile(path, year, month, branch, title, registration_no, document_type, nature, law, len(page_texts), records, warnings)
