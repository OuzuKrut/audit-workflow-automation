import unittest
from datetime import date

from date_parser import parse_day_month_code, parse_period


class DateParserTests(unittest.TestCase):
    def test_requested_january_codes(self):
        self.assertEqual(parse_day_month_code("201", 2025, 1).value, date(2025, 1, 2))
        self.assertEqual(parse_day_month_code("2701", 2025, 1).value, date(2025, 1, 27))
        self.assertEqual(parse_day_month_code("2801", 2025, 1).value, date(2025, 1, 28))
        self.assertEqual(parse_day_month_code("3101", 2025, 1).value, date(2025, 1, 31))

    def test_requested_february_codes(self):
        self.assertEqual(parse_day_month_code("1002", 2025, 2).value, date(2025, 2, 10))
        self.assertEqual(parse_day_month_code("2102", 2025, 2).value, date(2025, 2, 21))

    def test_zero_and_invalid_values(self):
        self.assertTrue(parse_day_month_code("0", 2025, 1).valid)
        self.assertIsNone(parse_day_month_code("3102", 2025, 2).value)
        self.assertFalse(parse_day_month_code("3101", 2025, 2).valid)
        self.assertFalse(parse_day_month_code("abcd", 2025, 1).valid)

    def test_period(self):
        self.assertEqual(parse_period("Yıl - Ay: 2025/01"), (2025, 1))
        self.assertEqual(parse_period("2025-02"), (2025, 2))


if __name__ == "__main__":
    unittest.main()
