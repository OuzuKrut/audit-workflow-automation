# Verification report

## Local checks

Executed using Python 3.13 on Linux. The local environment included PyMuPDF 1.26.7, openpyxl 3.1.5, pandas 2.2.3, Pillow 12.3.0 and pytesseract 0.3.13. PyArrow was not installed locally.

| Module | Verified locally | Result |
|---|---|---|
| Audit workpapers | 9 unit tests: closing entries, counter accounts, running balance | Passed |
| Personnel analysis | 9 unit tests: date parsing, synthetic PDF extraction, duplicate detection and scenarios | Passed |
| Invoice extraction | Synthetic text PDF, invoice number/date/amount, Excel output and hyperlink | Passed |
| Invoice matching | Synthetic workbook and PDF, non-mutating matching plan, reference numbering, amount normalization | Passed |
| Insurance referencing | Synthetic policy and unknown PDF, dry run, copy/export and repeat reference preservation | Passed |
| Mortgage extraction | Invalid PDF handling, amount normalization and Excel export from synthetic record | Passed |
| Payroll analysis | Invalid PDF handling, period parsing and Excel export from synthetic record | Passed |
| File referencing | Chromium direct mode, actual XLSX download, hyperlink verification with openpyxl and no HTTP(S) requests observed | Passed |

Python files also passed compilation and module import checks. The tests use generated fixtures and temporary directories rather than client documents. The browser check loads the standalone HTML into Chromium from memory because local file navigation was restricted in the test environment.

## Not verified

- Complete Windows desktop GUI and batch-launcher behavior; Windows PowerShell/Excel COM formatting, and the full journal pipeline including Parquet output.
- Full successful parsing of representative payroll and mortgage layouts; matching Apply/rename workflow and all edge cases.
- OCR engine execution, real-world document variations, large-volume performance, or results on confidential client documents.
- GitHub Actions execution on the remote repository. The workflow is included but has not been run on GitHub by this verification.
- Clean-environment installation of all dependencies. The checks used preinstalled packages.

## Release notes

Fixed mortgage launcher working directory, removed a machine-specific Python path, aligned the Excel COM formatting result keys with the Python consumer and added AutoFit/date formatting, improved journal source diagnostics and empty-count handling, preserved extracted invoice and journal strings as text, and added reproducible checks. Windows-specific fixes have been reviewed but not executed in Windows. The package is a portfolio demonstration, not production-certified financial software. Review publication rights and sensitive information before making the repository public.
