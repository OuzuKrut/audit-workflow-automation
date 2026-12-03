"""Kullanıcının çalışma sırasında değiştirebileceği ayarlar."""

from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parent
INPUT_DIR = PROJECT_ROOT / "input"
EXCEL_DIR = INPUT_DIR / "excel"
PDF_DIR = INPUT_DIR / "pdf"
OUTPUT_DIR = PROJECT_ROOT / "output"
BACKUP_DIR = PROJECT_ROOT / "backup"

EXCEL_SUFFIXES = {".xlsx", ".xlsm"}


def ensure_project_directories() -> None:
    """Projenin çalışma klasörlerini yoksa oluşturur."""

    for directory in (EXCEL_DIR, PDF_DIR, OUTPUT_DIR, BACKUP_DIR):
        directory.mkdir(parents=True, exist_ok=True)


def find_workbook() -> Path:
    """input/excel içindeki tek geçerli Excel dosyasını döndürür."""

    ensure_project_directories()
    workbooks = sorted(
        (
            path
            for path in EXCEL_DIR.iterdir()
            if path.is_file()
            and path.suffix.lower() in EXCEL_SUFFIXES
            and not path.name.startswith("~$")
        ),
        key=lambda path: path.name.casefold(),
    )
    if not workbooks:
        raise FileNotFoundError(
            f"input/excel klasöründe Excel dosyası bulunamadı: {EXCEL_DIR}"
        )
    if len(workbooks) > 1:
        names = ", ".join(path.name for path in workbooks)
        raise RuntimeError(
            "input/excel klasöründe yalnızca bir Excel dosyası bulunmalıdır. "
            f"Bulunan dosyalar: {names}"
        )
    return workbooks[0]

# Excel'de fatura numarasının aranacağı sütunlar.
SEARCH_COLUMNS = ["H"]

DATE_COLUMN = "E"
AMOUNT_COLUMN = "L"

REFERENCE_MARKER = "MDT"
REPORT_FILENAME = "eslestirme_raporu.xlsx"
LOG_FILENAME = "automation.log"
