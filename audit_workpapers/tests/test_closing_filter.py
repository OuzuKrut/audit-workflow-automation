import unittest
from src.muavin_engine import build_muavins

class ClosingFilterTests(unittest.TestCase):
    def test_closing_rows_removed_using_description_only(self):
        mapping={"account_code":0,"account_name":1,"description":2,"voucher_no":3,"date":4,"debit":5,"credit":6}
        rows=[
            ("100.00.0001","Cash","KAPANIŞ FİŞİ - 2024","1","01.01.2024",50,0),
            ("100.00.0001","Cash","normal transaction","2","02.01.2024",10,0),
            ("102.01.1001","Kapanış Fişi is only a name","kapanış fişi - period end","3","03.01.2024",0,12),
            ("100.00.0001","KAPANIŞ FİŞİ","description is clear","4","04.01.2024",7,0),
            ("102.01.1001","Bank","routine transaction","5","05.01.2024",0,5),
        ]
        generated,source_counts,removed,reviews=build_muavins([],rows,mapping,("100","102"))
        self.assertEqual(source_counts,{"100":3,"102":2})
        self.assertEqual(removed,{"100":1,"102":1})
        self.assertEqual(len(generated["100"]),2)
        self.assertEqual(len(generated["102"]),1)
        self.assertTrue(all("KAPANIŞ FİŞİ" not in row["description"].upper() for group in generated.values() for row in group))
        self.assertEqual([row["source_row"] for row in generated["100"]],[4,6])
        self.assertFalse(reviews["100"])
        self.assertFalse(reviews["102"])

if __name__=="__main__": unittest.main()
