import tempfile
import unittest
from pathlib import Path

import fitz

from aggregator import analyze_pdfs
from pdf_parser import parse_sgk_pdf


XS = [20, 70, 150, 250, 340, 430, 500, 560, 610, 660, 710, 770, 830, 880, 930]
HEADERS = ["Sno", "S.Güvenlik No", "Adı", "Soyadı", "İlkSoyadı", "Ücret", "İkramiye", "Gün", "UÇG", "Eksik gün", "Ggün", "Çgün", "İÇN", "EGN", "Meslek Kod"]


def create_sgk_pdf(path: Path, year: int, month: int, registration: str, rows: list[list[str]], pages: int = 1) -> None:
    document = fitz.open()
    chunks = [rows[index::pages] for index in range(pages)]
    for page_rows in chunks:
        page = document.new_page(width=1200, height=600)
        page.insert_text((20, 35), "SİGORTALI HİZMET LİSTESİ", fontsize=10)
        page.insert_text((20, 55), f"Yıl - Ay: {year:04d}/{month:02d}", fontsize=10)
        page.insert_text((20, 75), f"Isyeri Sicil No: {registration}", fontsize=10)
        for x, value in zip(XS, HEADERS): page.insert_text((x, 115), value, fontsize=8)
        for row_index, values in enumerate(page_rows, start=1):
            for x, value in zip(XS, values):
                if value: page.insert_text((x, 135 + row_index * 22), value, fontsize=8)
    document.save(path)
    document.close()


def employee(sno: str, sgk: str, first: str, last: str, entry: str = "0", exit_code: str = "0") -> list[str]:
    return [sno, sgk, first, last, "", "0", "0", "0", "0", "0", entry, exit_code, "0", "0", "11111"]


class ScenarioTests(unittest.TestCase):
    def test_multi_page_multi_pdf_branches_duplicate_person_and_sicil_change(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            first = root / "ÇORLU - OCAK 2025 - A.pdf"
            second = root / "ÇORLU - OCAK 2025 - B.pdf"
            other = root / "ÇORLU 2 - OCAK 2025.pdf"
            create_sgk_pdf(first, 2025, 1, "111111111111111111111111", [employee("1", "12345678901", "İpek", "ŞEN", "201", "3101"), employee("2", "12345678902", "Ömer", "KAYA")], pages=2)
            create_sgk_pdf(second, 2025, 1, "222222222222222222222222", [employee("1", "12345678901", "İpek", "ŞEN")])
            create_sgk_pdf(other, 2025, 1, "333333333333333333333333", [employee("1", "12345678903", "Ayşe", "ÖZTÜRK", "0", "3101")])
            report = analyze_pdfs([first, second, other])
            self.assertEqual(len(report.records), 4)
            self.assertEqual(len(report.events), 3)
            self.assertTrue(any(w.warning_type == "MÜKERRER / ÇOKLU BELGE KAYDI" for w in report.warnings))
            self.assertTrue(any(w.warning_type == "İŞYERİ SİCİL DEĞİŞİKLİĞİ" for w in report.warnings))
            self.assertEqual({r.branch for r in report.records}, {"ÇORLU", "ÇORLU 2"})

    def test_invalid_date_is_kept_and_flagged(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "ÇORLU - OCAK 2025.pdf"
            create_sgk_pdf(path, 2025, 1, "111111111111111111111111", [employee("1", "12345678901", "Ali", "KAYA", "3102")])
            parsed = parse_sgk_pdf(path)
            self.assertEqual(len(parsed.records), 1)
            self.assertIsNone(parsed.records[0].entry_date)
            self.assertTrue(any(w.warning_type == "GEÇERSİZ TARİH" for w in parsed.warnings))

    def test_broken_pdf_is_explicit_error(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "bozuk.pdf"
            path.write_bytes(b"bu bir PDF degil")
            parsed = parse_sgk_pdf(path)
            self.assertEqual(parsed.records, [])
            self.assertTrue(any(w.warning_type == "BOZUK PDF" for w in parsed.warnings))


if __name__ == "__main__":
    unittest.main()
