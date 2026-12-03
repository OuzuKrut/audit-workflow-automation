"""Detect mortgage tables, preferring PyMuPDF table cell geometry."""
from models import PageData, Table, Word
from utils import normalize

UPPER = ("creditor", "joint", "debt", "interest", "rank", "duration", "establishment")
LOWER = ("property", "share", "owner", "owner_debt", "registration", "cancellation")
TOKEN_MAP = {
    "upper": {"ALACAKLI": "creditor", "MUSTEREK": "joint", "BORC": "debt", "FAIZ": "interest", "DERECE": "rank", "SURE": "duration", "TESIS": "establishment"},
    "lower": {"TASINMAZ": "property", "HISSE": "share", "BORCLU": "owner", "TESCIL": "registration", "TERKIN": "cancellation"},
}


def _titles(page: PageData) -> list[tuple[str, float]]:
    out = []
    for word in page.words:
        token = normalize(word.text)
        if token == "IPOTEK":
            out.append(("upper", word.y0))
        elif token == "IPOTEGIN":
            nearby = {normalize(w.text) for w in page.words if abs(w.y0 - word.y0) < 20 and word.x0 <= w.x0 < word.x0 + 380}
            if {"KONULDUGU", "HISSE", "BILGISI"} <= nearby:
                out.append(("lower", word.y0))
    return sorted(set(out), key=lambda pair: pair[1])


def _candidates(page: PageData, kind: str, start: float, stop: float) -> list[tuple[str, Word]]:
    words = [w for w in page.words if start <= w.y0 < stop]
    candidates = [(TOKEN_MAP[kind][normalize(w.text)], w) for w in words if normalize(w.text) in TOKEN_MAP[kind]]
    if kind == "lower":
        for word in words:
            if normalize(word.text) != "BORC":
                continue
            prior = [w for w in words if normalize(w.text) == "MALIK" and abs(w.y0 - word.y0) < 19 and abs(word.x0 - w.x0) < 100]
            if prior:
                candidates.append(("owner_debt", min(prior, key=lambda w: abs(word.x0 - w.x0))))
    return candidates


def _header(page: PageData, kind: str, start: float, stop: float) -> dict[str, Word]:
    candidates = _candidates(page, kind, start, stop)
    best: dict[str, Word] = {}
    best_y = float("inf")
    for _, seed in candidates:
        group = {}
        for key, word in candidates:
            if abs(word.y0 - seed.y0) <= 19 and (key not in group or word.y0 < group[key].y0):
                group[key] = word
        valid = {"creditor", "debt"} <= group.keys() and len(group) >= 4 if kind == "upper" else {"property", "owner"} <= group.keys() and len(group) >= 4
        if valid and (len(group) > len(best) or len(group) == len(best) and seed.y0 < best_y):
            best, best_y = group, seed.y0
    return best


def _boundaries(anchors: dict[str, Word], width: float) -> list[float]:
    ordered = sorted(anchors.values(), key=lambda w: w.x0)
    return [max(0.0, ordered[0].x0 - 4)] + [max(0.0, w.x0 - 4) for w in ordered[1:]] + [width]


def _row_has_data(page: PageData, boxes: dict[str, tuple[float, float, float, float]]) -> bool:
    return any(_inside(page, box) for box in boxes.values())


def _inside(page: PageData, box: tuple[float, float, float, float]) -> bool:
    x0, y0, x1, y1 = box
    return any(x0 <= (w.x0 + w.x1) / 2 < x1 and y0 <= (w.y0 + w.y1) / 2 < y1 for w in page.words)


def _geometry_tables(page: PageData, titles: list[tuple[str, float]]) -> list[Table]:
    found = []
    keys = {"upper": UPPER, "lower": LOWER}
    for grid in page.grids:
        for row_index, (row_bbox, cells, values) in enumerate(grid.rows):
            if len(cells) != len(keys["upper"]) and len(cells) != len(keys["lower"]):
                continue
            for kind in ("upper", "lower"):
                expected = keys[kind]
                if len(cells) != len(expected):
                    continue
                normalized = [normalize(value) for value in values]
                if kind == "upper":
                    match = sum(any(token in val for token in ("ALACAKLI", "MUSTEREK", "BORC", "FAIZ", "DERECE", "SURE", "TESIS")) for val in normalized) >= 5
                else:
                    match = sum(any(token in val for token in ("TASINMAZ", "HISSE", "BORCLU", "MALIK", "TESCIL", "TERKIN")) for val in normalized) >= 5
                if not match:
                    continue
                title_y = next((y for title_kind, y in titles if title_kind == kind and y <= row_bbox[1] + 10 and row_bbox[1] - y < 110), row_bbox[1])
                if kind == "upper" and not any(k == "upper" and abs(y-title_y) < 110 for k, y in titles):
                    continue
                valid_cells = [cell for cell in cells if cell]
                if len(valid_cells) != len(expected):
                    continue
                cell_x = [(cell[0], cell[2]) for cell in valid_cells]
                data_top = row_bbox[3]
                if kind == "upper":
                    lower_title = min((y for k, y in titles if k == "lower" and y > data_top), default=None)
                    # The PDF has no horizontal rule under this row; its drawn outer
                    # frame continues around the following title. Stop at that title.
                    data_bottom = lower_title if lower_title is not None else min((y for y, x0, x1 in page.horizontal_rules if y > data_top + 5 and x1-x0 > 300), default=grid.bbox[3])
                    data_rows = []
                    row_boxes = [{key: (x0, data_top, x1, data_bottom) for key, (x0, x1) in zip(expected, cell_x)}]
                else:
                    data_rows = []
                    row_boxes = []
                    for next_bbox, next_cells, _ in grid.rows[row_index + 1:]:
                        if next_bbox[1] < row_bbox[3] - 1:
                            continue
                        if next_bbox[1] > grid.bbox[3] + 1:
                            break
                        y0, y1 = next_bbox[1], next_bbox[3]
                        mapped = {key: (x0, y0, x1, y1) for key, (x0, x1) in zip(expected, cell_x)}
                        if y1 > y0 and _row_has_data(page, mapped):
                            row_boxes.append(mapped)
                    if not row_boxes:
                        continue
                    data_top = min(box["property"][1] for box in row_boxes)
                    data_bottom = max(box["property"][3] for box in row_boxes)
                if data_bottom <= data_top:
                    continue
                anchors = _header(page, kind, max(0, row_bbox[1]-12), row_bbox[3]+8)
                boundaries = [cell_x[0][0]] + [right for _, right in cell_x]
                cell_boxes = {key: (x0, row_bbox[1], x1, row_bbox[3]) for key, (x0, x1) in zip(expected, cell_x)}
                found.append(Table(kind, page, title_y, row_bbox[1], data_top, data_bottom, anchors, boundaries, cell_boxes, row_boxes))
    return found


def detect_tables(page: PageData) -> list[Table]:
    titles = _titles(page)
    geometric = _geometry_tables(page, titles)
    if geometric:
        return sorted(geometric, key=lambda table: table.title_y)
    # Coordinate fallback is deliberately bounded by the next detected title;
    # it never scans the remainder of the page footer as a data row.
    tables = []
    for index, (kind, y) in enumerate(titles):
        next_y = titles[index + 1][1] if index + 1 < len(titles) else page.height
        anchors = _header(page, kind, y + 2, min(next_y, y + 90))
        if not anchors:
            continue
        header_y = min(w.y0 for w in anchors.values())
        data_y = max(w.y1 for w in anchors.values()) + 3
        tables.append(Table(kind, page, y, header_y, data_y, next_y, anchors, _boundaries(anchors, page.width)))
    if not any(t.kind == "lower" for t in tables):
        first_title = titles[0][1] if titles else page.height
        anchors = _header(page, "lower", 0, min(90, first_title))
        if anchors:
            header_y = min(w.y0 for w in anchors.values())
            tables.append(Table("lower", page, 0, header_y, max(w.y1 for w in anchors.values())+3, first_title, anchors, _boundaries(anchors, page.width)))
    return sorted(tables, key=lambda table: table.title_y)
