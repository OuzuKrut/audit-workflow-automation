"""Create the single-sheet invoice workbook."""
from __future__ import annotations

from pathlib import Path
from typing import Sequence

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

from invoice_parser import InvoiceData
from pdf_reference_linker import apply_reference_links, build_pdf_index_from_paths


HEADERS = [
    "Seri Sayısı", "Müşteri Ünvanı", "Tarih", "Fatura No",
    "Fiş No", "Açıklama", "TRL Tutar", "Referans",
]
COLUMN_WIDTHS = [14, 34, 14, 24, 20, 72, 16, 36]


def write_invoices(
    invoices: Sequence[InvoiceData],
    output_path: str | Path,
    source_paths: Sequence[str | Path] | None = None,
) -> Path:
    path = Path(output_path)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Faturalar"

    header_font = Font(name="Times New Roman", size=11, bold=True)
    border = Border(bottom=Side(style="dotted", color="808080"))

    for column, title in enumerate(HEADERS, start=1):
        cell = sheet.cell(row=1, column=column, value=title)
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for row_index, invoice in enumerate(invoices, start=2):
        values = [
            invoice.serial_number or None,
            invoice.customer_name or None,
            invoice.invoice_date,
            invoice.invoice_number or None,
            invoice.receipt_number or None,
            invoice.description or None,
            invoice.amount,
            invoice.reference or None,
        ]
        for column, value in enumerate(values, start=1):
            cell = sheet.cell(row=row_index, column=column, value=value)
            if isinstance(value, str):
                cell.data_type = "s"  # Preserve document text; never interpret it as a formula.
            cell.font = Font(name="Times New Roman", size=11, color="FF0000" if column == 8 else "000000")
            cell.border = border
            cell.alignment = Alignment(
                horizontal="right" if column in (3, 7) else "left",
                vertical="top",
                wrap_text=column in (2, 6, 8),
            )
        sheet.cell(row=row_index, column=3).number_format = "dd.mm.yyyy"
        sheet.cell(row=row_index, column=7).number_format = "#,##0.00"
        description = invoice.description or ""
        line_count = max(1, (len(description) + 86) // 87)
        sheet.row_dimensions[row_index].height = min(120, max(20, line_count * 16))

    sheet.row_dimensions[1].height = 24
    for column, width in enumerate(COLUMN_WIDTHS, start=1):
        sheet.column_dimensions[get_column_letter(column)].width = width

    if source_paths is not None:
        pdf_index = build_pdf_index_from_paths(source_paths)
        row_paths = {("Faturalar", row): Path(pdf) for row, pdf in enumerate(source_paths, start=2)}
        apply_reference_links(workbook, pdf_index, row_pdf_paths=row_paths)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path