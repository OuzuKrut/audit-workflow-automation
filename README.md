# Audit Workflow Automation

A portfolio collection of modular automation tools developed to reduce repetitive financial audit work, improve traceability, and streamline document-to-Excel workflows.

## Modules

| Module | Purpose |
|---|---|
| [audit_workpapers](./audit_workpapers/) | Journal processing and validation |
| [payroll_analysis](./payroll_analysis/) | Payroll PDF aggregation and Excel reporting |
| [mortgage_extraction](./mortgage_extraction/) | Coordinate-based mortgage and property extraction without OCR |
| [invoice_extraction](./invoice_extraction/) | Invoice extraction and local document hyperlinks; optional OCR |
| [personnel_analysis](./personnel_analysis/) | Social security personnel reports and entry/exit analysis; optional OCR |
| [insurance_referencing](./insurance_referencing/) | Policy extraction and sequential reference assignment without OCR |
| [invoice_matching](./invoice_matching/) | Invoice number/date matching, amount checks and reviewed application |
| [file_referencing](./file_referencing/) | Local browser-based Excel hyperlink generation |

## Architecture

```mermaid
flowchart LR
 A[Local PDFs and workbooks] --> B[Extraction and normalization]
 B --> C[Validation and matching]
 C --> D[Review and exception handling]
 D --> E[Excel reports and document references]
```

The diagram describes the overall workflow pattern; modules run independently, not as one integrated application.

## Technology

Python, PyMuPDF, openpyxl, pandas, PyArrow, Tkinter, HTML/JavaScript and Windows PowerShell.

## Getting started

Use Python 3.11 or later and install the requirements for the desired module from its own directory. Windows is recommended for the desktop workflows. See each module README for its entry point. The browser utility opens directly in a browser.

## Data privacy and limitations

Client documents, production outputs, backups and client-specific regression fixtures are not distributed. Use synthetic or authorized data. Turkish document labels are retained for compatibility. This is a portfolio snapshot, not a certified audit product. Review all outputs before relying on them. Optional OCR is available only in selected modules. No production performance benchmark is claimed.

## Installation

From the repository root, create an isolated environment:

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

On macOS/Linux, use `python3 -m venv .venv` and `source .venv/bin/activate` instead. Tkinter is required for desktop GUIs; optional OCR requires a separate local Tesseract installation and Turkish language data. Dependency installation may require internet access. The file-referencing HTML utility does not require Python or a server.

## Automated checks

```sh
python scripts/check_project.py
```

This runs existing journal/personnel unit tests and synthetic smoke checks for invoice extraction and matching, insurance referencing, mortgage export, and payroll export. GitHub Actions is configured to run these checks on pushes and pull requests. To run the optional browser export check:

```sh
python -m pip install playwright
python -m playwright install chromium
python scripts/check_browser.py
```

See [TEST_REPORT.md](TEST_REPORT.md) for the scope and limits of local verification. The full Windows/Excel COM pipeline and representative production document layouts require separate acceptance testing. Always review financial results and use disposable copies for workflows that modify files.
