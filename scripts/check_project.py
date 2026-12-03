"""Run local regression tests and synthetic smoke checks in isolated processes."""
from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]
CHECKS = {
    'audit_workpapers': None,
    'personnel_analysis': None,
    'invoice_extraction': '''
from tempfile import TemporaryDirectory
from pathlib import Path
from decimal import Decimal
from datetime import date
import pymupdf
from openpyxl import load_workbook
from invoice_parser import parse_invoice
from excel_writer import write_invoices
with TemporaryDirectory() as tmp:
    p = Path(tmp) / 'DEMO202500000001.pdf'
    with pymupdf.open() as doc:
        page = doc.new_page()
        page.insert_text((50, 50), 'Fatura No: DEMO202500000001\\nFatura Tarihi: 01.02.2025\\nOdenecek Tutar: 1.234,50 TL')
        doc.save(p)
    data = parse_invoice(p)
    assert data.invoice_number == 'DEMO202500000001', data
    assert data.invoice_date == date(2025, 2, 1), data
    assert data.amount == Decimal('1234.50'), data
    out = write_invoices([data], Path(tmp) / 'demo.xlsx', [p])
    with open(out, 'rb') as f:
        book = load_workbook(f)
        assert book.active['G2'].value == 1234.5
        assert book.active['H2'].hyperlink is not None
        book.close()
''',
    'invoice_matching': '''
from tempfile import TemporaryDirectory
from pathlib import Path
from datetime import datetime
from decimal import Decimal
import pymupdf
from openpyxl import Workbook
from matcher import scan_excel, scan_pdfs, create_plan, generate_next_reference
from pdf_validation import normalize_amount
with TemporaryDirectory() as tmp:
    root = Path(tmp)
    p = root / 'DEMO202500000001.pdf'
    with pymupdf.open() as doc:
        page = doc.new_page()
        page.insert_text((50,50), 'Fatura No: DEMO202500000001\\nFatura Tarihi: 01.02.2025\\nOdenecek Tutar: 1.234,50 TL')
        doc.save(p)
    wb = Workbook(); ws = wb.active; ws.title = '600'
    ws.append(['Fatura No', 'Tarih', 'Tutar', 'Referans'])
    ws.append(['DEMO202500000001', datetime(2025,2,1), 1234.50, None])
    path = root / 'input.xlsx'; wb.save(path)
    before = path.read_bytes()
    scan = scan_excel(path)
    assert 'DEMO202500000001' in scan.invoice_index
    plan = create_plan(scan_pdfs(root), scan, root)
    assert len(plan.items) == 1
    assert plan.items[0].occurrences, plan.items[0]
    assert path.read_bytes() == before and p.exists()
    assert generate_next_reference('600', {'600.MDT.002'}) == '600.MDT.003'
    assert normalize_amount('1.234,50 TL') == Decimal('1234.50')
''',
    'mortgage_extraction': '''
from tempfile import TemporaryDirectory
from pathlib import Path
from decimal import Decimal
from openpyxl import load_workbook
from models import MortgageRow
from excel_writer import write_excel
from utils import parse_money
from mortgage_extractor import extract_pdf
with TemporaryDirectory() as tmp:
    p = Path(tmp) / 'invalid.pdf'; p.write_bytes(b'not a PDF')
    rows, found, errors = extract_pdf(p, lambda *a: None, lambda *a: None)
    assert not rows and found == 0 and errors == 1
    assert parse_money('1.234,50 TL') == (Decimal('1234.50'), 'TL')
    out = Path(tmp) / 'demo.xlsx'
    write_excel([MortgageRow('demo.pdf', 1, creditor='Demo', amount=Decimal('1234.50'), currency='TL')], out)
    wb = load_workbook(out); assert wb.active['R2'].value == 1234.5; wb.close()
''',
    'payroll_analysis': '''
from tempfile import TemporaryDirectory
from pathlib import Path
from openpyxl import load_workbook
from BordroAnaliz import Parsed, parse_period, parse_pdf, write_workbook
with TemporaryDirectory() as tmp:
    root = Path(tmp); bad = root / 'invalid.pdf'; bad.write_bytes(b'bad PDF')
    assert parse_pdf(bad).errors
    assert parse_period('2025 Ocak') == (2025, 1)
    row = Parsed(root / 'demo.pdf', company='Demo Company', year=2025, month=1, included=True)
    out = write_workbook([row], root / 'demo.xlsx')
    wb = load_workbook(out); assert 'Aylık Özet' in wb.sheetnames; wb.close()
''',
    'insurance_referencing': '''
from tempfile import TemporaryDirectory
from pathlib import Path
import pymupdf
from openpyxl import load_workbook
from sigorta_referans_v4 import run
with TemporaryDirectory() as tmp:
    root = Path(tmp); source = root / 'input'; source.mkdir()
    p = source / 'demo.pdf'
    with pymupdf.open() as doc:
        page = doc.new_page()
        page.insert_text((50,50), 'KASKO POLICESI\\nPolice No: DEMO123456\\nBaslangic Tarihi: 01.01.2025\\nBitis Tarihi: 01.01.2026\\nToplam Prim: 1.234,50 TL\\nSynthetic demonstration only.')
        doc.save(p)
    blank = source / 'unknown.pdf'
    with pymupdf.open() as doc:
        doc.new_page(); doc.save(blank)
    out = root / 'output'
    records, _, _ = run(source, None, out, start=3, dry_run=True)
    assert not out.exists()
    assert records[0]['Yeni Ref'] == 'POL.MT.003', records
    assert records[1]['Yeni Ref'] is None
    run(source, None, out, start=3)
    assert p.exists() and blank.exists()
    assert len(list((out/'REFERANSLI_PDFLER').glob('*.pdf'))) == 1
    wb = load_workbook(out/'Sigorta_POL_MT_Referansli_Excel.xlsx'); wb.close()
    repeat, _, _ = run(source, None, out, dry_run=True)
    assert repeat[0]['Yeni Ref'] == 'POL.MT.003'
''',
}

def main():
    for module, code in CHECKS.items():
        print(f'=== {module} ===', flush=True)
        command = [sys.executable, '-m', 'unittest', 'discover', '-s', 'tests', '-v'] if code is None else [sys.executable, '-c', code]
        subprocess.run(command, cwd=ROOT / module, check=True)
    print('All Python checks passed.')

if __name__ == '__main__':
    main()
