"""Optional browser smoke test: pip install playwright; playwright install chromium."""
from pathlib import Path
from tempfile import TemporaryDirectory
import os
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parents[1]
with TemporaryDirectory() as tmp, sync_playwright() as p:
    options = {'headless': True}
    if os.environ.get('CHROMIUM_PATH'):
        options['executable_path'] = os.environ['CHROMIUM_PATH']
    browser = p.chromium.launch(**options)
    page = browser.new_page(accept_downloads=True)
    errors, requests = [], []
    page.on('pageerror', lambda e: errors.append(str(e)))
    page.on('request', lambda r: requests.append(r.url))
    page.set_content((ROOT / 'file_referencing/index.html').read_text(encoding='utf-8'))
    page.locator('#modeDirect').check()
    page.locator('#root').fill(r'C:\Demo\Documents')
    page.locator('#refs').fill('600.MDT.001\n600.MDT.002')
    with page.expect_download(timeout=10000) as info:
        page.locator('#download').click(timeout=10000)
    target = Path(tmp) / 'demo.xlsx'
    info.value.save_as(target)
    wb = load_workbook(target)
    assert wb.active['A1'].value == '600.MDT.001'
    assert wb.active['A1'].hyperlink.target.endswith('600.MDT.001.pdf')
    assert wb.active['A2'].hyperlink is not None
    wb.close()
    assert not errors, errors
    assert not [r for r in requests if r.startswith(('http:', 'https:'))], requests
    browser.close()
    print('Browser hyperlink export check passed.')
