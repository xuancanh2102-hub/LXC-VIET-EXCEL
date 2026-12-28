"""Regression tests for whole-row sort and duplicate removal."""
import unittest
from io import BytesIO
from types import SimpleNamespace
from unittest.mock import patch

import openpyxl
from openpyxl.styles import PatternFill

from app import (
    SpreadsheetApp,
    _lxc_assert_rows_unmerged_v054,
)


class DataIntegrityTests(unittest.TestCase):
    def setUp(self):
        self.wb = openpyxl.Workbook()
        self.ws = self.wb.active
        self.ws.title = "Data"
        self.app = SimpleNamespace(
            wb=self.wb,
            current_sheet="Data",
            _lxc_selection_range_v048=(2, 1, 3, 1),
            _lxc_history_push=lambda: None,
            _dirty=False,
            render_sheet=lambda: None,
            root=None,
            status=SimpleNamespace(config=lambda **kwargs: None),
        )
        self.app._sheet = lambda: self.ws

    def test_sort_moves_full_rows_styles_and_translates_formulas(self):
        self.ws["A2"] = 2
        self.ws["B2"] = "=A2*10"
        self.ws["C2"] = "row two"
        self.ws["A3"] = 1
        self.ws["B3"] = "=A3*10"
        self.ws["C3"] = "row one"
        self.ws["C2"].fill = PatternFill("solid", fgColor="FFFF0000")
        self.ws["C3"].fill = PatternFill("solid", fgColor="FF00FF00")
        self.ws.row_dimensions[2].height = 31
        self.ws.row_dimensions[3].height = 19

        SpreadsheetApp._lxc_sort_selection_v049(self.app, False)

        self.assertEqual(self.ws["A2"].value, 1)
        self.assertEqual(self.ws["B2"].value, "=A2*10")
        self.assertEqual(self.ws["C2"].value, "row one")
        self.assertEqual(self.ws["C2"].fill.fgColor.rgb, "FF00FF00")
        self.assertEqual(self.ws.row_dimensions[2].height, 19)
        self.assertEqual(self.ws["A3"].value, 2)
        self.assertEqual(self.ws["B3"].value, "=A3*10")
        self.assertEqual(self.ws["C3"].value, "row two")
        self.assertEqual(self.ws["C3"].fill.fgColor.rgb, "FFFF0000")
        self.assertEqual(self.ws.row_dimensions[3].height, 31)

    def test_duplicate_removal_compacts_entire_rows_and_keeps_formula(self):
        self.app._lxc_selection_range_v048 = (2, 1, 4, 1)
        self.ws["A2"] = 1
        self.ws["B2"] = "keep"
        self.ws["C2"] = "=A2*2"
        self.ws["A3"] = 1
        self.ws["B3"] = "duplicate"
        self.ws["C3"] = "=A3*3"
        self.ws["A4"] = 2
        self.ws["B4"] = "next"
        self.ws["C4"] = "=A4*4"
        self.ws["B4"].fill = PatternFill("solid", fgColor="FF0000FF")

        with patch("app.messagebox.showinfo"):
            SpreadsheetApp._lxc_remove_duplicates_v049(self.app)

        self.assertEqual(self.ws["A2"].value, 1)
        self.assertEqual(self.ws["B2"].value, "keep")
        self.assertEqual(self.ws["C2"].value, "=A2*2")
        self.assertEqual(self.ws["A3"].value, 2)
        self.assertEqual(self.ws["B3"].value, "next")
        self.assertEqual(self.ws["C3"].value, "=A3*4")
        self.assertEqual(self.ws["B3"].fill.fgColor.rgb, "FF0000FF")
        self.assertIsNone(self.ws["A4"].value)
        self.assertIsNone(self.ws["B4"].value)
        self.assertIsNone(self.ws["C4"].value)

    def test_sort_preserves_comments_hyperlinks_and_xlsx_roundtrip(self):
        self.ws["A2"] = 20
        self.ws["B2"] = "second"
        self.ws["B2"].hyperlink = "https://example.com/second"
        self.ws["B2"].comment = openpyxl.comments.Comment("Second row note", "LXC")
        self.ws["A3"] = 10
        self.ws["B3"] = "first"
        self.ws["B3"].hyperlink = "https://example.com/first"
        self.ws["B3"].comment = openpyxl.comments.Comment("First row note", "LXC")

        SpreadsheetApp._lxc_sort_selection_v049(self.app, False)

        self.assertEqual(self.ws["A2"].value, 10)
        self.assertEqual(self.ws["B2"].hyperlink.target, "https://example.com/first")
        self.assertEqual(self.ws["B2"].comment.text, "First row note")
        self.assertEqual(self.ws["A3"].value, 20)
        self.assertEqual(self.ws["B3"].hyperlink.target, "https://example.com/second")
        self.assertEqual(self.ws["B3"].comment.text, "Second row note")

        stream = BytesIO()
        self.wb.save(stream)
        stream.seek(0)
        reopened = openpyxl.load_workbook(stream)
        ws = reopened["Data"]
        self.assertEqual(ws["B2"].hyperlink.target, "https://example.com/first")
        self.assertEqual(ws["B2"].comment.text, "First row note")
        self.assertEqual(ws["B3"].hyperlink.target, "https://example.com/second")
        self.assertEqual(ws["B3"].comment.text, "Second row note")

    def test_merged_cells_are_rejected_before_row_mutation(self):
        self.ws.merge_cells("A2:B2")
        with self.assertRaises(ValueError):
            _lxc_assert_rows_unmerged_v054(self.ws, 2, 3)


if __name__ == "__main__":
    unittest.main()
