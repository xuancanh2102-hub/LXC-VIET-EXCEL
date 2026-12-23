import unittest
from types import SimpleNamespace

from openpyxl import Workbook
import app


class FormulaSemanticsAndPerformanceTests(unittest.TestCase):
    def test_ampersand_concatenates_numeric_values_as_text(self):
        self.assertEqual(app.safe_eval_formula("=1&2", {}), "12")
        self.assertEqual(app.safe_eval_formula('="A"&1', {}), "A1")

    def test_plus_remains_numeric_and_does_not_concatenate_text(self):
        self.assertEqual(app.safe_eval_formula("=1+2", {}), "3")
        self.assertEqual(app.safe_eval_formula('="A"+1', {}), "#VALUE!")

    def test_iferror_catches_error_value_from_referenced_formula(self):
        self.assertEqual(
            app.safe_eval_formula("=IFERROR(A1,0)", {"A1": "=1/0"}),
            "0",
        )

    def test_formula_display_uses_sparse_cells_for_far_corner_workbook(self):
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "=1+1"
        ws["XFD1048576"] = 99
        fake_app = SimpleNamespace(_sheet=lambda: ws)
        self.assertEqual(app.SpreadsheetApp._display_value(fake_app, "=1+1"), "2")


if __name__ == "__main__":
    unittest.main()
