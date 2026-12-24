import unittest
import app

class DateTimeFormulaTests(unittest.TestCase):
    def calc(self, formula, cells=None):
        return app.safe_eval_formula(formula, cells or {})

    def test_date_normalizes_month_and_day(self):
        from openpyxl.utils.datetime import to_excel
        from datetime import date
        self.assertEqual(float(self.calc("=DATE(2024,2,29)")), float(to_excel(date(2024,2,29))))
        self.assertEqual(float(self.calc("=DATE(2024,13,1)")), float(to_excel(date(2025,1,1))))
        self.assertEqual(float(self.calc("=DATE(2024,1,32)")), float(to_excel(date(2024,2,1))))

    def test_time_wraps_after_24_hours(self):
        self.assertEqual(self.calc("=TIME(25,0,0)"), "0.041666666666666664")
        self.assertEqual(self.calc("=TIME(1,30,0)"), "0.0625")

    def test_extracts_date_and_time_parts(self):
        from openpyxl.utils.datetime import to_excel
        from datetime import datetime
        serial=to_excel(datetime(2024,7,9,14,35,42))
        cells={"A1":serial}
        for formula,expected in [
            ("=YEAR(A1)","2024"),("=MONTH(A1)","7"),("=DAY(A1)","9"),
            ("=HOUR(A1)","14"),("=MINUTE(A1)","35"),("=SECOND(A1)","42"),
            ("=WEEKDAY(A1)","3"),("=WEEKDAY(A1,2)","2"),("=WEEKDAY(A1,3)","1")
        ]:
            with self.subTest(formula=formula):
                self.assertEqual(self.calc(formula,cells),expected)

    def test_volatile_functions_return_valid_excel_serials(self):
        from openpyxl.utils.datetime import from_excel
        for formula in ("=TODAY()","=NOW()"):
            result=float(self.calc(formula))
            self.assertGreater(result,40000)
            self.assertLess(result,100000)
            self.assertIsNotNone(from_excel(result))

    def test_invalid_argument_counts_and_weekday_modes(self):
        self.assertEqual(self.calc("=DATE(2024,1)"), "#VALUE!")
        self.assertEqual(self.calc("=WEEKDAY(45000,9)"), "#VALUE!")

if __name__ == "__main__":
    unittest.main()
