# Audit Workpapers

Journal processing and validation.

## Run

From this directory, install dependencies and launch:

```sh
python -m pip install -r requirements.txt
python main.py
```

Experimental stage-one pipeline. Configure `AUDIT_SOURCE_ROOT` or use the local `input/` folder. Supply `DATA_journal.xlsx` (or a `DATA_*.xlsx` workbook) and the reference workpaper at the path in `config.py`. Requires the expected Turkish journal schema. Running balances are calculated from debit minus credit and reset when the adjacent account code changes. The reference workbook is used for independent comparison. The full pipeline requires Windows PowerShell, desktop Microsoft Excel (COM), Turkish Excel number-format conventions, and PyArrow. Accounts 100 and 102 and the demo year are configurable in `config.py`.

Use synthetic or authorized local input only. Source document field labels and interface text remain Turkish.
