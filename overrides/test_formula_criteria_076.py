import unittest
import app

class FormulaCriteriaDimensionTests(unittest.TestCase):
    def calc(self, formula, cells):
        return app.safe_eval_formula(formula, cells)

    def test_sumif_rejects_mismatched_sum_range(self):
        result = self.calc('=SUMIF(A1:A3,">0",B1:B2)', {
            "A1": 1, "A2": 2, "A3": 3, "B1": 10, "B2": 20
        })
        self.assertEqual(result, "#VALUE!")

    def test_averageif_rejects_mismatched_average_range(self):
        result = self.calc('=AVERAGEIF(A1:A3,">0",B1:B2)', {
            "A1": 1, "A2": 2, "A3": 3, "B1": 10, "B2": 20
        })
        self.assertEqual(result, "#VALUE!")

    def test_countifs_rejects_mismatched_criteria_ranges(self):
        result = self.calc('=COUNTIFS(A1:A3,">0",B1:B2,">0")', {
            "A1": 1, "A2": 2, "A3": 3, "B1": 10, "B2": 20
        })
        self.assertEqual(result, "#VALUE!")

    def test_sumifs_rejects_mismatched_sum_range(self):
        result = self.calc('=SUMIFS(B1:B2,A1:A3,">0")', {
            "A1": 1, "A2": 2, "A3": 3, "B1": 10, "B2": 20
        })
        self.assertEqual(result, "#VALUE!")

    def test_valid_conditional_aggregations_still_work(self):
        cells = {
            "A1": "North", "A2": "South", "A3": "North",
            "B1": 10, "B2": 20, "B3": 30,
            "C1": 1, "C2": 1, "C3": 0
        }
        self.assertEqual(self.calc('=COUNTIF(A1:A3,"North")', cells), "2")
        self.assertEqual(self.calc('=SUMIF(A1:A3,"North",B1:B3)', cells), "40")
        self.assertEqual(self.calc('=AVERAGEIF(A1:A3,"North",B1:B3)', cells), "20")
        self.assertEqual(self.calc('=COUNTIFS(A1:A3,"North",C1:C3,1)', cells), "1")
        self.assertEqual(self.calc('=SUMIFS(B1:B3,A1:A3,"North",C1:C3,1)', cells), "10")

if __name__ == "__main__":
    unittest.main()
