from pathlib import Path
import os
PROJECT_ROOT = Path(__file__).resolve().parent
SOURCE_ROOT = Path(os.environ.get("AUDIT_SOURCE_ROOT", str(PROJECT_ROOT / "input")))
DATA_GLOB = "DATA_journal.xlsx"
GOLD_RELATIVE = Path("1 - Çalışma Kağıtları") / "1-A Nakit ve Nakit Benzerleri.xlsx"
YEAR = 2024
ACCOUNTS = ("100", "102")
