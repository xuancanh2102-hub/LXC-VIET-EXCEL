import unittest
import app

class FormulaCriteriaDimensionTests(unittest.TestCase):
    def calc(self, formula, cells):
        return app.safe_eval_formula(formula, cells)

    def test_countifs_rejects_different_shapes_with_equal_cell_count(self):
        cells = {
            "A1": 1, "B1": 2, "A2": 3, "B2": 4,
            "C1": 1, "C2": 2, "C3": 3, "C4": 4
        }
        self.assertEqual(self.calc('=COUNTIFS(A1:B2,">0",C1:C4,">0")', cells), "#VALUE!")

    def test_countifs_rejects_mismatched_criteria_ranges(self):
        cells = {"A1": 1, "A2": 2, "A3": 3, "B1": 10, "B2": 20}
        self.assertEqual(self.calc('=COUNTIFS(A1:A3,">0",B1:B2,">0")', cells), "#VALUE!")

    def test_sumifs_rejects_mismatched_sum_range(self):
        cells = {"A1": 1, "A2": 2, "A3": 3, "B1": 10, "B2": 20}
        self.assertEqual(self.calc('=SUMIFS(B1:B2,A1:A3,">0")', cells), "#VALUE!")

    def test_sumifs_rejects_different_shapes_with_equal_cell_count(self):
        cells = {
            "A1": 1, "B1": 2, "A2": 3, "B2": 4,
            "C1": 1, "C2": 2, "C3": 3, "C4": 4,
            "E1": 10, "E2": 20, "E3": 30, "E4": 40
        }
        self.assertEqual(self.calc('=SUMIFS(E1:E4,A1:B2,">0")', cells), "#VALUE!")

    def test_sumifs_rejects_mismatched_criteria_ranges(self):
        cells = {
            "A1": 1, "A2": 2, "A3": 3, "B1": 10, "B2": 20,
            "C1": 100, "C2": 200, "C3": 300
        }
        self.assertEqual(self.calc('=SUMIFS(C1:C3,A1:A3,">0",B1:B2,">0")', cells), "#VALUE!")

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

    def test_sumif_resizes_smaller_sum_range_from_top_left(self):
        cells = {
            "A1": "North", "A2": "South", "A3": "North",
            "B1": 10, "B2": 20, "B3": 30
        }
        self.assertEqual(self.calc('=SUMIF(A1:A3,"North",B1:B2)', cells), "40")

    def test_sumif_expands_single_cell_sum_range_from_top_left(self):
        cells = {
            "A1": "North", "A2": "South", "A3": "North",
            "B1": 10, "B2": 20, "B3": 30
        }
        self.assertEqual(self.calc('=SUMIF(A1:A3,"North",B1:B1)', cells), "40")
        self.assertEqual(self.calc('=AVERAGEIF(A1:A3,"North",B1:B1)', cells), "20")

    def test_sumif_and_averageif_resize_two_dimensional_ranges(self):
        cells = {
            "A1": 1, "B1": 2, "A2": 3, "B2": 4,
            "C1": 10, "C2": 30, "D1": 20, "D2": 40
        }
        self.assertEqual(self.calc('=SUMIF(A1:B2,">0",C1:C2)', cells), "100")
        self.assertEqual(self.calc('=AVERAGEIF(A1:B2,">0",C1:C2)', cells), "25")

    def test_sumif_trims_larger_sum_range_to_criteria_shape(self):
        cells = {
            "A1": "North", "A2": "South", "A3": "North",
            "B1": 10, "B2": 20, "B3": 30, "B4": 400, "B5": 500
        }
        self.assertEqual(self.calc('=SUMIF(A1:A3,"North",B1:B5)', cells), "40")

    def test_averageif_resizes_average_range(self):
        cells = {
            "A1": "North", "A2": "South", "A3": "North",
            "B1": 10, "B2": 20, "B3": 30
        }
        self.assertEqual(self.calc('=AVERAGEIF(A1:A3,"North",B1:B2)', cells), "20")

    def test_sumifs_counts_boolean_sum_values_as_one_or_zero(self):
        cells = {
            "A1": "North", "A2": "North", "A3": "North",
            "B1": True, "B2": False, "B3": 4
        }
        self.assertEqual(self.calc('=SUMIFS(B1:B3,A1:A3,"North")', cells), "5")

if __name__ == "__main__":
    unittest.main()
