"""Denetlenebilir ve filtrelenebilir Excel çalışma kitabı üretimi."""

from __future__ import annotations

from collections import defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo

from models import ReportData


THIN = Side(style="thin", color="D9E2F3")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")
INFO_FILL = PatternFill("solid", fgColor="F2F2F2")
ENTRY_FILL = PatternFill("solid", fgColor="E2F0D9")
EXIT_FILL = PatternFill("solid", fgColor="FCE4D6")
WARNING_FILL = PatternFill("solid", fgColor="FFF2CC")
ERROR_FILL = PatternFill("solid", fgColor="F4CCCC")


def _safe_sheet_title(title: str) -> str:
    return title[:31]


def _style_header(ws, row: int, columns: int) -> None:
    for cell in ws[row][:columns]:
        cell.font = Font(bold=True, color="1F1F1F")
        cell.fill = HEADER_FILL
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30


def _style_body(ws, start_row: int, end_row: int, columns: int) -> None:
    for row in ws.iter_rows(min_row=start_row, max_row=end_row, max_col=columns):
        for cell in row:
            cell.border = BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=False)


def _autofit(ws, max_width: int = 42) -> None:
    for column_cells in ws.columns:
        letter = column_cells[0].column_letter
        longest = max((len(str(cell.value or "")) for cell in column_cells), default=0)
        ws.column_dimensions[letter].width = min(max(longest + 2, 10), max_width)


def _add_table(ws, ref: str, name: str) -> None:
    table = Table(displayName=name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    ws.add_table(table)


def _format_dates(ws, header_row: int, headers: list[str]) -> None:
    date_columns = {index + 1 for index, header in enumerate(headers) if "Tarihi" in header or header == "İşlem Tarihi"}
    for column in date_columns:
        for row in range(header_row + 1, ws.max_row + 1):
            ws.cell(row, column).number_format = "dd.mm.yyyy"


def export_report(report: ReportData, output_dir: str | Path, *, file_stem: str = "SGK_Personel_Raporu") -> Path:
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    target = output_dir / f"{file_stem}_{timestamp}.xlsx"
    while target.exists():
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        target = output_dir / f"{file_stem}_{timestamp}.xlsx"

    workbook = Workbook()
    summary_ws = workbook.active
    summary_ws.title = _safe_sheet_title("AYLIK ÖZET")
    detail_ws = workbook.create_sheet(_safe_sheet_title("GİRİŞ ÇIKIŞ DETAY"))
    people_ws = workbook.create_sheet(_safe_sheet_title("PERSONEL DETAY"))
    control_ws = workbook.create_sheet(_safe_sheet_title("DOSYA KONTROL"))
    warning_ws = workbook.create_sheet(_safe_sheet_title("UYARILAR"))

    # Aylık özet
    summary_ws["A1"] = "SGK SİGORTALI HİZMET LİSTESİ RAPORU"
    summary_ws["A1"].font = Font(bold=True, size=14)
    summary_ws["A2"] = "İşlenen dosya"
    summary_ws["B2"] = len(report.file_controls)
    summary_ws["C2"] = "Dönem sayısı"
    summary_ws["D2"] = len({(r.year, r.month) for r in report.records})
    summary_ws["E2"] = "Şube sayısı"
    summary_ws["F2"] = len({r.branch for r in report.records})
    summary_ws["A3"] = "Not"
    summary_ws["B3"] = "Personel Sayısı ham hizmet listesi satır adedidir; Benzersiz Personel Sayısı SGK no tekilleştirmesidir. EK/İPTAL kayıtlar ayrıca korunur ve uyarılarla işaretlenir."
    summary_ws.merge_cells("B3:F3")
    for cell in summary_ws[2][:6] + summary_ws[3][:6]:
        cell.fill = INFO_FILL
        cell.border = BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    summary_headers = ["Yıl", "Ay", "Şube", "Personel Sayısı", "İşe Giriş", "İşten Çıkış", "Benzersiz Personel Sayısı"]
    header_row = 5
    for col, value in enumerate(summary_headers, start=1):
        summary_ws.cell(header_row, col, value)
    _style_header(summary_ws, header_row, len(summary_headers))
    for row_index, row in enumerate(report.to_summary_rows(), start=header_row + 1):
        for col, header in enumerate(summary_headers, start=1):
            summary_ws.cell(row_index, col, row.get(header, ""))
    if summary_ws.max_row >= header_row + 1:
        _style_body(summary_ws, header_row + 1, summary_ws.max_row, len(summary_headers))
        _add_table(summary_ws, f"A{header_row}:G{summary_ws.max_row}", "AylikOzet")
    summary_ws.freeze_panes = "A6"
    summary_ws.auto_filter.ref = f"A{header_row}:G{max(summary_ws.max_row, header_row)}"

    # Dinamik şube matrisi
    branches = sorted({r.branch for r in report.records})
    matrix_start = max(summary_ws.max_row + 3, 10)
    summary_ws.cell(matrix_start, 1, "ŞUBE MATRİSİ")
    summary_ws.cell(matrix_start, 1).font = Font(bold=True, size=12)
    summary_ws.cell(matrix_start + 1, 1, "GİRİŞ")
    summary_ws.cell(matrix_start + 1, 1).font = Font(bold=True)
    for idx, branch in enumerate(branches, start=2):
        summary_ws.cell(matrix_start + 1, idx, branch)
    summary_ws.cell(matrix_start + 1, len(branches) + 2, "TOPLAM")
    periods = sorted({(r.year, r.month) for r in report.records}, key=lambda x: (x[0] or 0, x[1] or 0))
    for idx, (year, month) in enumerate(periods, start=matrix_start + 2):
        summary_ws.cell(idx, 1, f"{year}/{int(month):02d}")
        for branch_idx, branch in enumerate(branches, start=2):
            value = sum(1 for event in report.events if event.year == year and event.month == month and event.branch == branch and event.movement_type == "GİRİŞ")
            summary_ws.cell(idx, branch_idx, value)
        summary_ws.cell(idx, len(branches) + 2, f"=SUM(B{idx}:{chr(64 + len(branches) + 1)}{idx})" if len(branches) <= 25 else sum(1 for event in report.events if event.year == year and event.month == month and event.movement_type == "GİRİŞ"))
    for section_index, (title, movement) in enumerate((("ÇIKIŞ", "ÇIKIŞ"), ("PERSONEL SAYISI", "PERSONEL")), start=1):
        start = matrix_start + 2 + len(periods) + (section_index - 1) * (len(periods) + 3)
        summary_ws.cell(start, 1, title)
        summary_ws.cell(start, 1).font = Font(bold=True)
        for idx, branch in enumerate(branches, start=2):
            summary_ws.cell(start + 1, idx, branch)
        summary_ws.cell(start + 1, len(branches) + 2, "TOPLAM")
        for idx, (year, month) in enumerate(periods, start=start + 2):
            summary_ws.cell(idx, 1, f"{year}/{int(month):02d}")
            for branch_idx, branch in enumerate(branches, start=2):
                if movement == "PERSONEL":
                    value = sum(1 for record in report.records if record.year == year and record.month == month and record.branch == branch)
                else:
                    value = sum(1 for event in report.events if event.year == year and event.month == month and event.branch == branch and event.movement_type == movement)
                summary_ws.cell(idx, branch_idx, value)
            summary_ws.cell(idx, len(branches) + 2, f"=SUM(B{idx}:{chr(64 + len(branches) + 1)}{idx})" if len(branches) <= 25 else sum(summary_ws.cell(idx, col).value or 0 for col in range(2, len(branches) + 2)))
        total_row = start + 2 + len(periods)
        summary_ws.cell(total_row, 1, "YILLIK TOPLAM")
        for col in range(2, len(branches) + 3):
            if periods:
                summary_ws.cell(total_row, col, f"=SUM({summary_ws.cell(start + 2, col).coordinate}:{summary_ws.cell(total_row - 1, col).coordinate})")
    _autofit(summary_ws, 46)

    # Hareket detayı
    detail_headers = ["Yıl", "Ay", "Şube", "İşyeri Sicil No", "SGK No", "Adı Soyadı", "Hareket Türü", "Ham Tarih Kodu", "İşlem Tarihi", "Belge Çeşidi", "Kanun", "Kaynak PDF", "PDF Sayfa", "PDF Satır No"]
    for col, value in enumerate(detail_headers, start=1):
        detail_ws.cell(1, col, value)
    _style_header(detail_ws, 1, len(detail_headers))
    for row, event in enumerate(sorted(report.events, key=lambda e: (e.process_date or datetime.max.date(), e.year or 0, e.month or 0, e.branch, e.sgk_no)), start=2):
        values = [event.year, event.month, event.branch, event.workplace_registration_no, event.sgk_no, event.full_name, event.movement_type, event.raw_date_code, event.process_date, event.document_type, event.law, event.source_pdf, event.source_page, event.source_row]
        for col, value in enumerate(values, start=1):
            detail_ws.cell(row, col, value)
        detail_ws.cell(row, 9).number_format = "dd.mm.yyyy"
        fill = ENTRY_FILL if event.movement_type == "GİRİŞ" else EXIT_FILL
        for col in range(1, len(detail_headers) + 1):
            detail_ws.cell(row, col).fill = fill
    if detail_ws.max_row > 1:
        _style_body(detail_ws, 2, detail_ws.max_row, len(detail_headers))
        _add_table(detail_ws, f"A1:N{detail_ws.max_row}", "GirisCikisDetay")
    detail_ws.freeze_panes = "A2"
    detail_ws.auto_filter.ref = f"A1:N{max(detail_ws.max_row, 1)}"
    _autofit(detail_ws)

    # Personel ham detay
    people_headers = ["Yıl", "Ay", "Şube", "İşyeri Ünvanı", "İşyeri Sicil No", "SGK No", "Ad", "Soyad", "Gün", "Ggün", "Çgün", "Giriş Tarihi", "Çıkış Tarihi", "Belge Çeşidi", "Mahiyet", "Kanun", "Kaynak PDF", "Kaynak Sayfa", "Kaynak Satır", "Kontrol Durumu"]
    for col, value in enumerate(people_headers, start=1):
        people_ws.cell(1, col, value)
    _style_header(people_ws, 1, len(people_headers))
    for row, record in enumerate(report.records, start=2):
        values = [record.year, record.month, record.branch, record.employer_title, record.workplace_registration_no, record.sgk_no, record.first_name, record.last_name, record.days, record.entry_code, record.exit_code, record.entry_date, record.exit_date, record.document_type, record.nature, record.law, record.source_pdf, record.source_page, record.source_row, record.control_status]
        for col, value in enumerate(values, start=1):
            people_ws.cell(row, col, value)
        people_ws.cell(row, 12).number_format = "dd.mm.yyyy"
        people_ws.cell(row, 13).number_format = "dd.mm.yyyy"
    if people_ws.max_row > 1:
        _style_body(people_ws, 2, people_ws.max_row, len(people_headers))
        _add_table(people_ws, f"A1:T{people_ws.max_row}", "PersonelDetay")
    people_ws.freeze_panes = "A2"
    people_ws.auto_filter.ref = f"A1:T{max(people_ws.max_row, 1)}"
    _autofit(people_ws)

    # Dosya kontrolü
    control_headers = ["Dosya Adı", "Yıl", "Ay", "Şube", "İşyeri Sicil No", "İşyeri Ünvanı", "Sayfa Sayısı", "Okunan Personel Sayısı", "Giriş Sayısı", "Çıkış Sayısı", "İşleme Durumu", "Uyarı Sayısı", "SHA-256"]
    for col, value in enumerate(control_headers, start=1):
        control_ws.cell(1, col, value)
    _style_header(control_ws, 1, len(control_headers))
    for row, control in enumerate(report.file_controls, start=2):
        values = [control.file_name, control.year, control.month, control.branch, control.workplace_registration_no, control.employer_title, control.page_count, control.person_count, control.entry_count, control.exit_count, control.status, control.warning_count, control.file_hash]
        for col, value in enumerate(values, start=1):
            control_ws.cell(row, col, value)
        if control.status == "HATA":
            for col in range(1, len(control_headers) + 1): control_ws.cell(row, col).fill = ERROR_FILL
        elif control.status == "UYARI":
            for col in range(1, len(control_headers) + 1): control_ws.cell(row, col).fill = WARNING_FILL
    if control_ws.max_row > 1:
        _style_body(control_ws, 2, control_ws.max_row, len(control_headers))
        _add_table(control_ws, f"A1:M{control_ws.max_row}", "DosyaKontrol")
    control_ws.freeze_panes = "A2"
    control_ws.auto_filter.ref = f"A1:M{max(control_ws.max_row, 1)}"
    _autofit(control_ws)

    # Uyarılar
    warning_headers = ["Uyarı Türü", "Gerekçe", "Kaynak PDF", "Sayfa", "Ham Değer", "Seviye", "Şube"]
    for col, value in enumerate(warning_headers, start=1):
        warning_ws.cell(1, col, value)
    _style_header(warning_ws, 1, len(warning_headers))
    for row, warning in enumerate(report.warnings, start=2):
        values = [warning.warning_type, warning.reason, warning.source_pdf, warning.page, warning.raw_value, warning.severity, warning.branch]
        for col, value in enumerate(values, start=1):
            warning_ws.cell(row, col, value)
        fill = ERROR_FILL if warning.severity == "HATA" else WARNING_FILL
        for col in range(1, len(warning_headers) + 1): warning_ws.cell(row, col).fill = fill
    if warning_ws.max_row > 1:
        _style_body(warning_ws, 2, warning_ws.max_row, len(warning_headers))
        _add_table(warning_ws, f"A1:G{warning_ws.max_row}", "Uyarilar")
    warning_ws.freeze_panes = "A2"
    warning_ws.auto_filter.ref = f"A1:G{max(warning_ws.max_row, 1)}"
    _autofit(warning_ws)

    for ws in workbook.worksheets:
        ws.sheet_view.showGridLines = False
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    workbook.save(target)
    return target
