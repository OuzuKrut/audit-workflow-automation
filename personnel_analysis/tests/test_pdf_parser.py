import tempfile
import unittest
from pathlib import Path

import fitz

from pdf_parser import parse_sgk_pdf


class PdfParserTests(unittest.TestCase):
    def test_coordinate_table_parser_with_real_pdf(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "ÇORLU - OCAK 2025 - SGK.pdf"
            document = fitz.open()
            page = document.new_page(width=1200, height=800)
            for y, text in ((30, "SİGORTALI HİZMET LİSTESİ"), (50, "Yıl - Ay: 2025/01"), (68, "İşyeri Sicil No: 123456789012345678901234"), (86, "İşyeri Ünvanı: TEST ŞİRKETİ"), (104, "Belge Çeşidi: A Mahiyet: ASIL Kanun: 5510")):
                page.insert_text((20, y), text, fontsize=10)
            xs = [20, 70, 150, 250, 340, 430, 500, 560, 610, 660, 710, 770, 830, 880, 930]
            headers = ["Sno", "S.Güvenlik No", "Adı", "Soyadı", "İlkSoyadı", "Ücret", "İkramiye", "Gün", "UÇG", "Eksik gün", "Ggün", "Çgün", "İÇN", "EGN", "Meslek Kod"]
            for x, value in zip(xs, headers):
                page.insert_text((x, 140), value, fontsize=8)
            rows = [
                ["1", "12345678901", "Mehmet", "YILMAZ", "", "0", "0", "30", "0", "0", "201", "3101", "0", "0", "11111"],
                ["2", "12345678902", "Ayşe", "ÖZTÜRK", "", "0", "0", "30", "0", "0", "0", "0", "0", "0", "22222"],
            ]
            for row_index, values in enumerate(rows, start=1):
                for x, value in zip(xs, values):
                    if value:
                        page.insert_text((x, 160 + row_index * 24), value, fontsize=8)
            document.save(path)
            document.close()
            parsed = parse_sgk_pdf(path)
            self.assertEqual((parsed.year, parsed.month), (2025, 1))
            self.assertEqual(len(parsed.records), 2)
            self.assertEqual(parsed.records[0].entry_date.strftime("%d.%m.%Y"), "02.01.2025")
            self.assertEqual(parsed.records[0].exit_date.strftime("%d.%m.%Y"), "31.01.2025")
            self.assertEqual(parsed.records[1].entry_code, "0")


if __name__ == "__main__":
    unittest.main()
