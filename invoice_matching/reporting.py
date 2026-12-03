"""Kontrollü eşleştirme planını XLSX raporuna çevirir."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from config import OUTPUT_DIR, REPORT_FILENAME, ensure_project_directories
from models import MatchingPlan


HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True)


def report_path_for() -> Path:
    ensure_project_directories()
    return OUTPUT_DIR / REPORT_FILENAME


def _style_sheet(sheet) -> None:
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for column_cells in sheet.columns:
        max_length = max(len(str(cell.value or "")) for cell in column_cells)
        sheet.column_dimensions[get_column_letter(column_cells[0].column)].width = min(max(max_length + 2, 12), 45)


def export_report(plan: MatchingPlan, output_path: Path, summary: dict[str, object] | None = None) -> Path:
    workbook = Workbook()
    matching_sheet = workbook.active
    matching_sheet.title = "PDF Eşleştirme"
    matching_sheet.append(
        [
            "PDF", "PDF Dosya Adından No", "PDF Fatura No", "Excel Fatura No",
            "Fatura No Eşleşmesi", "Fatura No Kontrolü", "Eşleşme Kaynağı",
            "Eşleşme Yöntemi", "Kesin Eşleşme Aday Sayısı", "Sheet", "Excel Satırları",
            "Excel Tarih", "PDF Tarih", "Excel Tutar", "PDF Tutar Kontrolü",
            "PDF'de Eşleşen Tutar", "Tutar Detayı", "Excel Hesap Adı", "PDF Hesap Adı",
            "Hesap Adı Kontrolü", "Beklenen PDF No", "PDF No Kontrolü", "Tarih Kontrolü",
            "Kontrol Sonucu", "Şüphe Sebebi", "ESKİ REF", "YENİ REF", "DURUM",
            "Hedef Dosya", "Detay",
        ]
    )
    for item in plan.items:
        matching_sheet.append(
            [
                item.pdf.path.name,
                item.pdf_filename_number,
                item.pdf_invoice_number,
                item.excel_invoice_number,
                item.h_column_match,
                item.invoice_number_check,
                item.match_source,
                item.match_method,
                item.exact_match_candidate_count,
                item.sheet,
                item.excel_rows,
                item.excel_date,
                item.pdf_date,
                item.excel_amount,
                item.amount_check,
                item.found_pdf_amount,
                item.amount_detail,
                item.excel_account_name,
                item.pdf_account_name,
                item.account_check,
                item.expected_pdf_number,
                item.pdf_number_check,
                item.date_check,
                item.verification_status,
                " | ".join(item.suspicion_reasons),
                item.old_reference,
                item.new_reference,
                item.status,
                item.target_filename,
                item.detail,
            ]
        )
    _style_sheet(matching_sheet)

    summary_sheet = workbook.create_sheet("Özet")
    summary_sheet.append(["Alan", "Değer"])
    summary_data = {
        "PDF sayısı": len(plan.items),
        "Excel'de PDF'si olmayanlar": "DEVRE DIŞI",
        **(summary or {}),
    }
    for key, value in summary_data.items():
        summary_sheet.append([key, value])
    _style_sheet(summary_sheet)

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    workbook.close()
    return output_path
