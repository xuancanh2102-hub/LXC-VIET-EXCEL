import unittest
import app
from datetime import date
from openpyxl.utils.datetime import to_excel

class FormulaDateWorkday078Tests(unittest.TestCase):
    def calc(self, formula, cells=None):
        return app.safe_eval_formula(formula, cells or {})

    def test_days_and_month_arithmetic(self):
        self.assertEqual(self.calc("=DAYS(45292,45283)"), "9")
        jan31 = to_excel(date(2024,1,31))
        self.assertEqual(float(self.calc(f"=EDATE({jan31},1)")), float(to_excel(date(2024,2,29))))
        self.assertEqual(float(self.calc(f"=EDATE({jan31},-1)")), float(to_excel(date(2023,12,31))))
        self.assertEqual(float(self.calc(f"=EOMONTH({jan31},1)")), float(to_excel(date(2024,2,29))))
        self.assertEqual(float(self.calc(f"=EOMONTH({jan31},-1)")), float(to_excel(date(2023,12,31))))

    def test_iso_and_week_number(self):
        serial = to_excel(date(2024,1,1))
        self.assertEqual(self.calc(f"=ISOWEEKNUM({serial})"), "1")
        self.assertEqual(self.calc(f"=WEEKNUM({serial},2)"), "1")
        self.assertEqual(self.calc(f"=WEEKNUM({serial},21)"), "1")
        self.assertEqual(self.calc(f"=WEEKNUM({serial},9)"), "#VALUE!")

    def test_networkdays_excludes_weekends_and_holidays(self):
        start = to_excel(date(2024,1,1))
        end = to_excel(date(2024,1,7))
        holiday = to_excel(date(2024,1,3))
        self.assertEqual(self.calc(f"=NETWORKDAYS({start},{end})"), "5")
        self.assertEqual(self.calc(f"=NETWORKDAYS({start},{end},{holiday})"), "4")
        self.assertEqual(self.calc(f"=NETWORKDAYS({end},{start})"), "-5")

    def test_workday_skips_weekends_and_holidays(self):
        start = to_excel(date(2024,1,1))
        holiday = to_excel(date(2024,1,3))
        self.assertEqual(float(self.calc(f"=WORKDAY({start},2)")), float(to_excel(date(2024,1,3))))
        self.assertEqual(float(self.calc(f"=WORKDAY({start},2,{holiday})")), float(to_excel(date(2024,1,4))))
        self.assertEqual(float(self.calc(f"=WORKDAY({start},-1)")), float(to_excel(date(2023,12,29))))

    def test_argument_validation(self):
        self.assertEqual(self.calc("=DAYS(1)"), "#VALUE!")
        self.assertEqual(self.calc("=WORKDAY(45292,1,2,3)"), "#VALUE!")

if __name__ == "__main__":
    unittest.main()
