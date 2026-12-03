# Invoice Matching

Invoice number/date matching, amount checks and reviewed application.

## Run

From this directory, install dependencies and launch:

```sh
python -m pip install -r requirements.txt
python main.py
```

Place one workbook in `input/excel/` and PDFs in `input/pdf/`. Run Dry Run before Apply. Apply can rename PDFs and change the workbook; use disposable copies. Number and date drive automatic matching; amount differences are informational.

Use synthetic or authorized local input only. Source document field labels and interface text remain Turkish.
