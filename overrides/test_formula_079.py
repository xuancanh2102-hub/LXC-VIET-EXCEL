import unittest
import app

class FormulaMultiCriteria079Tests(unittest.TestCase):
    def calc(self, formula, cells=None):
        return app.safe_eval_formula(formula, cells or {})

    def setUp(self):
        self.cells = {
            "A1":"East","A2":"West","A3":"East","A4":"East","A5":"West",
            "B1":"A","B2":"A","B3":"B","B4":"A","B5":"B",
            "C1":100,"C2":200,"C3":300,"C4":400,"C5":500,
        }

    def test_averageifs_single_and_multiple_criteria(self):
        self.assertEqual(self.calc('=AVERAGEIFS(C1:C5,A1:A5,"East")',self.cells), "266.6666666666667")
        self.assertEqual(self.calc('=AVERAGEIFS(C1:C5,A1:A5,"East",B1:B5,"A")',self.cells), "250")

    def test_maxifs_and_minifs(self):
        self.assertEqual(self.calc('=MAXIFS(C1:C5,A1:A5,"East")',self.cells), "400")
        self.assertEqual(self.calc('=MINIFS(C1:C5,A1:A5,"East",B1:B5,"A")',self.cells), "100")
        self.assertEqual(self.calc('=MAXIFS(C1:C5,A1:A5,"North")',self.cells), "0")
        self.assertEqual(self.calc('=MINIFS(C1:C5,A1:A5,"North")',self.cells), "0")

    def test_criteria_comparators_and_numeric_criteria(self):
        self.assertEqual(self.calc('=MAXIFS(C1:C5,C1:C5,">250")',self.cells), "500")
        self.assertEqual(self.calc('=MINIFS(C1:C5,C1:C5,">250")',self.cells), "300")

    def test_rejects_mismatched_range_dimensions(self):
        self.assertEqual(self.calc('=AVERAGEIFS(C1:C5,A1:A4,"East")',self.cells), "#VALUE!")
        self.assertEqual(self.calc('=MAXIFS(C1:C5,A1:B3,"East")',self.cells), "#VALUE!")

    def test_invalid_argument_count_and_no_average_matches(self):
        self.assertEqual(self.calc('=AVERAGEIFS(C1:C5,A1:A5)',self.cells), "#VALUE!")
        self.assertEqual(self.calc('=AVERAGEIFS(C1:C5,A1:A5,"North")',self.cells), "#DIV/0!")

if __name__ == "__main__":
    unittest.main()
