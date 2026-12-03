"""Write mortgage records into one styled Excel worksheet."""
from pathlib import Path
from decimal import Decimal
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from models import MortgageRow


HEADERS = [
    "Kaynak PDF", "Sayfa No", "Zemin Tipi", "Taşınmaz Kimlik No", "İl/İlçe",
    "Kurum Adı", "Mahalle/Köy Adı", "Mevkii", "Cilt/Sayfa No", "Kayıt Durum",
    "Ada/Parsel", "Bağımsız Bölüm Nitelik", "Blok/Kat/Giriş/BBNo",
    "Arsa Payı/Payda", "Ana Taşınmaz Nitelik",
    "Alacaklı", "Müşterek Mi", "Borç Tutarı", "Borç Para Birimi", "Faiz",
    "Derece Sıra", "Süre", "Tesis Tarihi - Yev",
    "Taşınmaz", "Hisse Payı/Payda", "Borçlu Malik", "Malik Borç Tutarı",
    "Tescil Tarihi - Yev", "Terkin Sebebi Tarih Yev",
    "Kontrol Durumu",
]
WIDTHS = [26, 10, 18, 22, 20, 20, 24, 22, 18, 16, 18, 27, 26,
          20, 42, 43, 16, 19, 18, 14, 16, 15, 32, 43, 20, 43,
          23, 32, 32, 20]


def write_excel(rows: list[MortgageRow], output: Path) -> None:
    book = Workbook()
    sheet = book.active
    sheet.title = "Ipotekler"
    sheet.append(HEADERS)
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="24527A")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[1].height = 30
    for col, width in enumerate(WIDTHS, 1):
        sheet.column_dimensions[get_column_letter(col)].width = width
    for row in rows:
        property_info = row.property_info
        values = [row.source_pdf, row.page_no,
                  property_info.zemin_type, property_info.property_id,
                  property_info.province_district, property_info.institution,
                  property_info.neighborhood, property_info.locality,
                  property_info.volume_page, property_info.record_status,
                  property_info.block_parcel, property_info.unit_quality,
                  property_info.block_floor_entrance_unit, property_info.land_share,
                  property_info.main_quality,
                  row.creditor, row.joint, row.amount, row.currency, row.interest,
                  row.rank, row.duration, row.establishment,
                  row.property, row.share, row.owner, row.owner_amount,
                  row.registration, row.cancellation, row.status]
        sheet.append(values)
        excel_row = sheet.max_row
        for column in range(1, 31):
            cell = sheet.cell(excel_row, column)
            if column in (18, 27) and isinstance(cell.value, Decimal):
                cell.number_format = '#,##0.00'
            elif isinstance(cell.value, str):
                # PDF text must remain text even if it starts with an Excel formula sign.
                cell.data_type = "s"
            cell.alignment = Alignment(vertical="top", wrap_text=column in (12, 15, 16, 23, 24, 26, 29, 30))
        if row.status != "OK":
            sheet.cell(excel_row, 30).fill = PatternFill("solid", fgColor="FFF0C2")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:AD{max(1, sheet.max_row)}"
    output.parent.mkdir(parents=True, exist_ok=True)
    book.save(output)
