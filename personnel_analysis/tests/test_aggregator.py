import tempfile
import unittest
from pathlib import Path

import fitz

from aggregator import analyze_pdfs


class AggregatorTests(unittest.TestCase):
    def test_duplicate_hash_is_not_processed_twice(self):
        with tempfile.TemporaryDirectory() as temp:
            source = Path(temp) / "TEST - OCAK 2025.pdf"
            document = fitz.open()
            page = document.new_page(width=1200, height=500)
            page.insert_text((20, 40), "SİGORTALI HİZMET LİSTESİ", fontsize=10)
            page.insert_text((20, 60), "Yıl - Ay: 2025/01", fontsize=10)
            page.insert_text((20, 80), "İşyeri Sicil No: 123456789012345678901234", fontsize=10)
            xs = [20, 70, 150, 250, 340, 430, 500, 560, 610, 660, 710, 770, 830, 880, 930]
            headers = ["Sno", "S.Güvenlik No", "Adı", "Soyadı", "İlkSoyadı", "Ücret", "İkramiye", "Gün", "UÇG", "Eksik gün", "Ggün", "Çgün", "İÇN", "EGN", "Meslek Kod"]
            for x, value in zip(xs, headers): page.insert_text((x, 120), value, fontsize=8)
            values = ["1", "12345678901", "Ali", "KAYA", "", "0", "0", "30", "0", "0", "0", "0", "0", "0", "11111"]
            for x, value in zip(xs, values):
                if value: page.insert_text((x, 145), value, fontsize=8)
            document.save(source)
            document.close()
            copy = Path(temp) / "kopya.pdf"
            copy.write_bytes(source.read_bytes())
            report = analyze_pdfs([source, copy])
            self.assertEqual(len(report.file_controls), 1)
            self.assertTrue(any(w.warning_type == "MÜKERRER PDF" for w in report.warnings))
            self.assertEqual(len(report.records), 1)


if __name__ == "__main__":
    unittest.main()
