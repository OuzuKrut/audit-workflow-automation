"""Extract and link upper mortgage rows with their lower property/share rows."""
from dataclasses import asdict, replace
from pathlib import Path
import logging
import re

from models import MortgageRow, Progress, PropertyContext, Table
from pdf_reader import open_pdf, read_page
from property_extractor import extract_property_fields
from table_detector import detect_tables
from utils import join_text, normalize, parse_money


def _cells(table: Table, y0: float, y1: float) -> tuple[dict[str, str], list[str]]:
    result = {}
    issues = []
    if table.cell_boxes:
        boxes = {key: (box[0], y0, box[2], y1) for key, box in table.cell_boxes.items()}
    else:
        ordered = sorted(table.anchors.items(), key=lambda pair: pair[1].x0)
        boxes = {key: (table.boundaries[index], y0, table.boundaries[index + 1], y1)
                 for index, (key, _) in enumerate(ordered)}
    for key, (left, top, right, bottom) in boxes.items():
        words = [word for word in table.page.words
                 if top <= (word.y0 + word.y1) / 2 < bottom
                 and left <= (word.x0 + word.x1) / 2 < right]
        words.sort(key=lambda word: (round(word.y0 / 3) * 3, word.x0))
        result[key] = join_text([word.text for word in words])
    return result, issues


def _lower_bands(table: Table) -> list[tuple[float, float]]:
    if table.row_boxes:
        return [(row["property"][1], row["property"][3]) for row in table.row_boxes]
    left, right = table.boundaries[0], table.boundaries[-1]
    rules = sorted({round(y, 1) for y, x0, x1 in table.page.horizontal_rules
                    if table.data_y + 7 < y < table.end_y - 2 and x0 <= left + 12 and x1 >= right * .72})
    if rules:
        cuts = [table.data_y] + [y + 1 for y in rules if y + 1 < table.end_y] + [table.end_y]
        return [(a, b) for a, b in zip(cuts, cuts[1:]) if b - a > 3]
    return [(table.data_y, table.end_y)]


def _upper_row(table: Table, source: str, property_info: PropertyContext) -> MortgageRow:
    values, issues = _cells(table, table.data_y, table.end_y)
    amount, currency = parse_money(values.get("debt", ""))
    row = MortgageRow(source, table.page.number, property_info=property_info,
                      creditor=values.get("creditor", ""), joint=values.get("joint", ""),
                      amount=amount, currency=currency, interest=values.get("interest", ""),
                      rank=values.get("rank", ""), duration=values.get("duration", ""),
                      establishment=values.get("establishment", ""), issues=issues)
    if values.get("debt") and amount is None:
        row.issues.append("Borç tutarı ayrıştırılamadı")
    if row.joint.strip().casefold() not in {"evet", "hay?r", "hayir", ""}:
        row.issues.append("Musterak Mi hucre tasmasi")
    if row.amount is None and re.search(r"\d", row.joint):
        row.issues.append("Borc bosken Musterak Mi alaninda rakam var")
    if re.search(r"Atakum|\d{2}-\d{2}-\d{4}|\b\d{4}\b", row.duration, re.IGNORECASE):
        row.issues.append("Sure hucresinde komsu tesis bilgisi var")
    return row


def _attach_lower(base: MortgageRow, table: Table) -> list[MortgageRow]:
    rows = []
    for start, stop in _lower_bands(table):
        values, issues = _cells(table, start, stop)
        if not any(values.values()):
            continue
        amount, _ = parse_money(values.get("owner_debt", ""))
        row = replace(base, property=values.get("property", ""), share=values.get("share", ""),
                      owner=values.get("owner", ""), owner_amount=amount,
                      registration=values.get("registration", ""),
                      cancellation=values.get("cancellation", ""), issues=base.issues + issues)
        if values.get("owner_debt") and amount is None:
            row.issues.append("Malik borç tutarı ayrıştırılamadı")
        if values.get("share") and not re.fullmatch(r"\s*\d+\s*/\s*\d+\s*", values["share"]):
            row.issues.append("Hisse pay/payda hucre tasmasi")
        if values.get("registration") and not re.search(r"\d{2}-\d{2}-\d{4}", values["registration"]):
            row.issues.append("Tescil tarih/yevmiye alaninda tam tarih bulunamadi")
        rows.append(row)
    return rows


def _complete(row: MortgageRow) -> MortgageRow:
    if not row.property_info.property_id:
        row.issues.append("Taşınmaz Kimlik No eksik")
    if not row.property_info.block_parcel:
        row.issues.append("Ada/Parsel eksik")
    for key, label in (("creditor", "Alacaklı"), ("amount", "Borç tutarı"),
                       ("currency", "Borç para birimi"), ("property", "Taşınmaz"),
                       ("owner", "Borçlu malik")):
        if getattr(row, key) in (None, ""):
            row.issues.append(f"{label} eksik")
    row.issues = sorted(set(row.issues))
    row.status = "Kontrol Gerekli" if row.issues else "OK"
    return row


def _property_key(info: PropertyContext) -> tuple[str, ...]:
    if info.property_id:
        return ("id", info.property_id)
    return ("facts", info.province_district, info.block_parcel,
            info.neighborhood, info.volume_page, info.main_quality)


def _valid_property(info: PropertyContext) -> bool:
    core = (info.property_id, info.province_district, info.block_parcel, info.main_quality)
    return sum(bool(value.strip()) for value in core) >= 2


def _debug(logger: logging.Logger | None, table: Table, row: MortgageRow) -> None:
    if not logger or row.status == "OK":
        return
    raw = join_text([w.text for w in sorted(table.page.words, key=lambda w: (w.y0, w.x0))
                     if table.title_y <= w.y0 < table.end_y])
    logger.warning("PDF=%s SAYFA=%s TABLO=%s KOORDINATLAR=%s SINIRLAR=%s HAM=%s SONUC=%s",
                   row.source_pdf, table.page.number, table.kind,
                   {key: (w.x0, w.y0, w.x1, w.y1) for key, w in table.anchors.items()},
                   table.boundaries, raw, asdict(row))


def extract_pdf(path: Path, progress, log, debug_logger: logging.Logger | None = None,
                found_before: int = 0, errors_before: int = 0) -> tuple[list[MortgageRow], int, int]:
    rows: list[MortgageRow] = []
    errors = 0
    found = 0
    pending: MortgageRow | None = None
    pending_table: Table | None = None
    pending_has_lower = False
    property_info = PropertyContext()
    staged_property: dict[str, str] = {}
    property_records: dict[tuple[str, ...], tuple[PropertyContext, int]] = {}
    mortgaged_properties: set[tuple[str, ...]] = set()

    def remember_property(info: PropertyContext, page_no: int):
        if _valid_property(info):
            property_records[_property_key(info)] = (info, page_no)

    def flush_pending():
        nonlocal pending, pending_table, pending_has_lower
        if pending and not pending_has_lower:
            pending.issues.append("Eşleşen hisse tablosu bulunamadı")
            finished = _complete(pending)
            rows.append(finished)
            if pending_table:
                _debug(debug_logger, pending_table, finished)
        pending, pending_table, pending_has_lower = None, None, False

    try:
        document = open_pdf(path)
    except Exception as exc:
        log(f"[ERROR] {path.name} açılamadı: {exc}")
        if debug_logger:
            debug_logger.exception("PDF açılamadı: %s", path)
        return rows, 0, 1
    with document:
        total = len(document)
        for page_index in range(total):
            try:
                page = read_page(document[page_index], page_index + 1)
                tables = detect_tables(page)
                property_fields = extract_property_fields(page)
                events = [(field.y, field.x, "property", field) for field in property_fields]
                events += [(table.title_y, -1, "table", table) for table in tables]
                for _, _, event_kind, event in sorted(events, key=lambda item: (item[0], item[1])):
                    if event_kind == "property":
                        field = event
                        if (field.key == "property_id" and property_info.property_id
                                and property_info.property_id != field.value):
                            remember_property(property_info, page.number)
                        if field.key == "zemin_type":
                            staged_property = {field.key: field.value}
                            if property_info.zemin_type and property_info.zemin_type != field.value:
                                property_info = PropertyContext()
                        else:
                            staged_property[field.key] = field.value
                        if field.key == "property_id" and property_info.property_id and property_info.property_id != field.value:
                            # A new identity starts a new context. Replay fields seen before its ID.
                            property_info = PropertyContext(**staged_property)
                        else:
                            property_info = replace(property_info, **{field.key: field.value})
                        continue
                    table = event
                    if table.kind == "upper":
                        flush_pending()
                        if _valid_property(property_info):
                            mortgaged_properties.add(_property_key(property_info))
                        pending = _upper_row(table, path.name, property_info)
                        pending_table = table
                        found += 1
                        staged_property = {}
                    elif pending is not None:
                        lower_rows = _attach_lower(pending, table)
                        if lower_rows:
                            for row in lower_rows:
                                if table.page.number != pending.page_no:
                                    row.issues.append("Hisse tablosu sonraki sayfada eşleştirildi")
                                finished = _complete(row)
                                rows.append(finished)
                                _debug(debug_logger, table, finished)
                                if pending_table and finished.status != "OK":
                                    _debug(debug_logger, pending_table, finished)
                            pending_has_lower = True
                    else:
                        log(f"[WARN] {path.name} - sayfa {page_index + 1}: eşleşmeyen hisse tablosu")
                if property_fields:
                    remember_property(property_info, page.number)
            except Exception as exc:
                errors += 1
                log(f"[ERROR] {path.name} - sayfa {page_index + 1}: ipotek çıkarımı başarısız: {exc}")
                if debug_logger:
                    debug_logger.exception("Sayfa hatası: %s sayfa %s", path, page_index + 1)
                if pending:
                    pending.issues.append("Aradaki sayfa okunamadı")
            progress(Progress(path.name, page_index + 1, total, found_before + found, errors_before + errors))
    flush_pending()
    for key, (info, page_no) in property_records.items():
        if key in mortgaged_properties:
            continue
        rows.append(MortgageRow(path.name, page_no, property_info=info, status="OK"))
    return rows, found, errors
