"""Read PDF text, vector rules and PyMuPDF detected table cell geometry."""
from pathlib import Path
import pymupdf as fitz
from models import GridTable, PageData, Word


def open_pdf(path: Path):
    return fitz.open(str(path))


def read_page(page, number: int) -> PageData:
    words = [Word(*item[:5]) for item in page.get_text("words", sort=False)]
    horizontal, vertical = [], []
    for drawing in page.get_drawings():
        for item in drawing["items"]:
            if item[0] == "l":
                p1, p2 = item[1:3]
                if abs(p1.y - p2.y) <= 1 and abs(p1.x - p2.x) > 25:
                    horizontal.append((float(p1.y), min(p1.x, p2.x), max(p1.x, p2.x)))
                elif abs(p1.x - p2.x) <= 1 and abs(p1.y - p2.y) > 15:
                    vertical.append((float(p1.x), min(p1.y, p2.y), max(p1.y, p2.y)))
            elif item[0] == "re":
                rect = item[1]
                if rect.width > 25 and rect.height > 5:
                    horizontal.extend([(float(rect.y0), rect.x0, rect.x1), (float(rect.y1), rect.x0, rect.x1)])
                    vertical.extend([(float(rect.x0), rect.y0, rect.y1), (float(rect.x1), rect.y0, rect.y1)])
    grids = []
    try:
        finder = page.find_tables(strategy="lines")
        for detected in finder.tables:
            grid_rows = []
            extracted = detected.extract()
            for index, row in enumerate(detected.rows):
                cells = [tuple(map(float, cell)) if cell else None for cell in row.cells]
                values = extracted[index] if index < len(extracted) else []
                grid_rows.append((tuple(map(float, row.bbox)), cells, [value or "" for value in values]))
            grids.append(GridTable(tuple(map(float, detected.bbox)), grid_rows))
    except Exception:
        # Some malformed PDFs do not support PyMuPDF's vector table finder.
        pass
    return PageData(number, page.rect.width, page.rect.height, words, horizontal, vertical, grids)
