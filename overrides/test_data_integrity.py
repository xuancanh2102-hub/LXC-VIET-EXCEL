"""Regression tests for whole-row sort and duplicate removal."""
import unittest
import tempfile
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import openpyxl
from openpyxl.styles import Font, PatternFill

from app import (
    SpreadsheetApp,
    _lxc_assert_rows_unmerged_v054,
    _lxc_header_candidate_v054,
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

    def test_multi_column_sort_uses_left_to_right_priority(self):
        self.app._lxc_selection_range_v048 = (2, 1, 4, 2)
        self.ws["A2"], self.ws["B2"], self.ws["C2"] = 1, "z", "first tie"
        self.ws["A3"], self.ws["B3"], self.ws["C3"] = 1, "a", "second tie"
        self.ws["A4"], self.ws["B4"], self.ws["C4"] = 2, "m", "next primary"

        SpreadsheetApp._lxc_sort_selection_v049(self.app, False)

        self.assertEqual([self.ws.cell(row, 3).value for row in range(2, 5)],
                         ["second tie", "first tie", "next primary"])
        self.assertEqual([self.ws.cell(row, 1).value for row in range(2, 5)], [1, 1, 2])

    def test_descending_multi_column_sort_keeps_blank_keys_last(self):
        self.app._lxc_selection_range_v048 = (2, 1, 4, 2)
        self.ws["A2"], self.ws["B2"], self.ws["C2"] = None, "z", "blank primary"
        self.ws["A3"], self.ws["B3"], self.ws["C3"] = 1, "a", "low secondary"
        self.ws["A4"], self.ws["B4"], self.ws["C4"] = 1, "b", "high secondary"

        SpreadsheetApp._lxc_sort_selection_v049(self.app, True)

        self.assertEqual([self.ws.cell(row, 3).value for row in range(2, 5)],
                         ["high secondary", "low secondary", "blank primary"])

    def test_header_candidate_detects_unique_text_labels_above_numeric_data(self):
        self.ws["A1"], self.ws["B1"] = "Product", "Quantity"
        self.ws["A2"], self.ws["B2"] = "Glass", 12
        self.ws["A3"], self.ws["B3"] = "Mirror", 5
        self.assertTrue(_lxc_header_candidate_v054(self.ws, 1, 1, 2, 3))

    def test_sort_can_keep_detected_header_row_unchanged(self):
        self.app._lxc_selection_range_v048 = (1, 1, 3, 2)
        self.ws["A1"], self.ws["B1"] = "Product", "Quantity"
        self.ws["A2"], self.ws["B2"] = "Mirror", 5
        self.ws["A3"], self.ws["B3"] = "Glass", 12

        with patch("app.messagebox.askyesno", return_value=True):
            SpreadsheetApp._lxc_sort_selection_v049(self.app, False)

        self.assertEqual((self.ws["A1"].value, self.ws["B1"].value), ("Product", "Quantity"))
        self.assertEqual([self.ws.cell(row, 2).value for row in (2, 3)], [12, 5])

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

    def test_duplicate_removal_keeps_confirmed_header(self):
        self.app._lxc_selection_range_v048 = (1, 1, 4, 2)
        self.ws["A1"], self.ws["B1"] = "Product", "Qty"
        self.ws["A2"], self.ws["B2"] = "Glass", 10
        self.ws["A3"], self.ws["B3"] = "Glass", 10
        self.ws["A4"], self.ws["B4"] = "Mirror", 5

        with patch("app.messagebox.askyesno", return_value=True), \
             patch("app.messagebox.showinfo"):
            SpreadsheetApp._lxc_remove_duplicates_v049(self.app)

        self.assertEqual((self.ws["A1"].value, self.ws["B1"].value), ("Product", "Qty"))
        self.assertEqual((self.ws["A2"].value, self.ws["B2"].value), ("Glass", 10))
        self.assertEqual((self.ws["A3"].value, self.ws["B3"].value), ("Mirror", 5))
        self.assertIsNone(self.ws["A4"].value)


    def test_sorted_rows_survive_real_xlsx_save_and_reload(self):
        self.ws["A2"] = 2
        self.ws["B2"] = "=A2*10"
        self.ws["C2"] = "Mirror"
        self.ws["C2"].fill = PatternFill("solid", fgColor="FFFF0000")
        self.ws["C2"].comment = openpyxl.comments.Comment("Row two note", "LXC")
        self.ws["C2"].hyperlink = "https://example.com/mirror"
        self.ws.row_dimensions[2].height = 32
        self.ws.row_dimensions[2].font = Font(bold=True)

        self.ws["A3"] = 1
        self.ws["B3"] = "=A3*10"
        self.ws["C3"] = "Glass"
        self.ws["C3"].fill = PatternFill("solid", fgColor="FF00FF00")
        self.ws.row_dimensions[3].height = 18
        self.ws.row_dimensions[3].font = Font(italic=True)

        SpreadsheetApp._lxc_sort_selection_v049(self.app, False)

        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "sorted-roundtrip.xlsx"
            self.wb.save(path)
            reopened = openpyxl.load_workbook(path, data_only=False)
            ws = reopened["Data"]

            self.assertEqual((ws["A2"].value, ws["B2"].value, ws["C2"].value), (1, "=A2*10", "Glass"))
            self.assertEqual(ws["C2"].fill.fgColor.rgb, "FF00FF00")
            self.assertEqual(ws.row_dimensions[2].height, 18)
            self.assertTrue(ws.row_dimensions[2].font.italic)
            self.assertFalse(ws.row_dimensions[2].font.bold)
            self.assertEqual((ws["A3"].value, ws["B3"].value, ws["C3"].value), (2, "=A3*10", "Mirror"))
            self.assertEqual(ws["C3"].fill.fgColor.rgb, "FFFF0000")
            self.assertEqual(ws["C3"].comment.text, "Row two note")
            self.assertEqual(ws["C3"].hyperlink.target, "https://example.com/mirror")
            self.assertEqual(ws.row_dimensions[3].height, 32)
            self.assertTrue(ws.row_dimensions[3].font.bold)
            self.assertFalse(ws.row_dimensions[3].font.italic)
            reopened.close()

    def test_duplicate_removal_survives_real_xlsx_save_and_reload(self):
        self.app._lxc_selection_range_v048 = (2, 1, 4, 1)
        self.ws["A2"], self.ws["B2"] = "Glass", 10
        self.ws["A3"], self.ws["B3"] = "Glass", 10
        self.ws["A4"], self.ws["B4"] = "Mirror", 5
        self.ws["B4"].fill = PatternFill("solid", fgColor="FF0000FF")

        with patch("app.messagebox.showinfo"):
            SpreadsheetApp._lxc_remove_duplicates_v049(self.app)

        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "deduplicated-roundtrip.xlsx"
            self.wb.save(path)
            reopened = openpyxl.load_workbook(path, data_only=False)
            ws = reopened["Data"]

            self.assertEqual((ws["A2"].value, ws["B2"].value), ("Glass", 10))
            self.assertEqual((ws["A3"].value, ws["B3"].value), ("Mirror", 5))
            self.assertEqual(ws["B3"].fill.fgColor.rgb, "FF0000FF")
            self.assertIsNone(ws["A4"].value)
            reopened.close()

    def test_duplicate_removal_clears_row_dimension_style(self):
        self.app._lxc_selection_range_v048 = (2, 1, 3, 1)
        self.ws["A2"], self.ws["A3"] = "same", "same"
        self.ws.row_dimensions[3].font = Font(underline="single")

        with patch("app.messagebox.showinfo"):
            SpreadsheetApp._lxc_remove_duplicates_v049(self.app)

        self.assertIsNone(self.ws["A3"].value)
        self.assertFalse(self.ws.row_dimensions[3].has_style)

    def test_merged_cells_are_rejected_before_row_mutation(self):
        self.ws.merge_cells("A2:B2")
        with self.assertRaises(ValueError):
            _lxc_assert_rows_unmerged_v054(self.ws, 2, 3)

    def test_sort_preserves_all_row_dimension_flags_through_xlsx_roundtrip(self):
        self.ws["A2"] = 2
        self.ws["B2"] = "second"
        self.ws["A3"] = 1
        self.ws["B3"] = "first"

        self.ws.row_dimensions[2].height = 34
        self.ws.row_dimensions[2].hidden = True
        self.ws.row_dimensions[2].outlineLevel = 2
        self.ws.row_dimensions[2].collapsed = True
        self.ws.row_dimensions[2].thickTop = True

        self.ws.row_dimensions[3].height = 21
        self.ws.row_dimensions[3].hidden = False
        self.ws.row_dimensions[3].outlineLevel = 1
        self.ws.row_dimensions[3].collapsed = False
        self.ws.row_dimensions[3].thickBot = True

        SpreadsheetApp._lxc_sort_selection_v049(self.app, False)

        # Row 3 (the first item) moves to row 2, and row 2 moves to row 3.
        self.assertEqual(self.ws.row_dimensions[2].height, 21)
        self.assertFalse(self.ws.row_dimensions[2].hidden)
        self.assertEqual(self.ws.row_dimensions[2].outlineLevel, 1)
        self.assertFalse(self.ws.row_dimensions[2].collapsed)
        self.assertFalse(self.ws.row_dimensions[2].thickTop)
        self.assertTrue(self.ws.row_dimensions[2].thickBot)

        self.assertEqual(self.ws.row_dimensions[3].height, 34)
        self.assertTrue(self.ws.row_dimensions[3].hidden)
        self.assertEqual(self.ws.row_dimensions[3].outlineLevel, 2)
        self.assertTrue(self.ws.row_dimensions[3].collapsed)
        self.assertTrue(self.ws.row_dimensions[3].thickTop)

        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "row-dimensions-roundtrip.xlsx"
            self.wb.save(path)
            reopened = openpyxl.load_workbook(path)
            ws = reopened["Data"]
            self.assertEqual(ws.row_dimensions[2].height, 21)
            self.assertFalse(ws.row_dimensions[2].hidden)
            self.assertEqual(ws.row_dimensions[2].outlineLevel, 1)
            self.assertFalse(ws.row_dimensions[2].collapsed)
            self.assertTrue(ws.row_dimensions[2].thickBot)
            self.assertEqual(ws.row_dimensions[3].height, 34)
            self.assertTrue(ws.row_dimensions[3].hidden)
            self.assertEqual(ws.row_dimensions[3].outlineLevel, 2)
            self.assertTrue(ws.row_dimensions[3].collapsed)
            self.assertTrue(ws.row_dimensions[3].thickTop)
            reopened.close()

    def test_duplicate_removal_clears_row_dimension_flags(self):
        self.app._lxc_selection_range_v048 = (2, 1, 3, 1)
        self.ws["A2"], self.ws["B2"] = "Glass", "kept"
        self.ws["A3"], self.ws["B3"] = "Glass", "removed"
        dim = self.ws.row_dimensions[3]
        dim.height = 28
        dim.hidden = True
        dim.outlineLevel = 3
        dim.collapsed = True
        dim.thickTop = True
        dim.thickBot = True

        with patch("app.messagebox.showinfo"):
            SpreadsheetApp._lxc_remove_duplicates_v049(self.app)

        cleared = self.ws.row_dimensions[3]
        self.assertIsNone(cleared.height)
        self.assertFalse(cleared.hidden)
        self.assertEqual(cleared.outlineLevel, 0)
        self.assertFalse(cleared.collapsed)
        self.assertFalse(cleared.thickTop)
        self.assertFalse(cleared.thickBot)

    def test_sort_preserves_all_row_dimension_flags_through_xlsx_roundtrip(self):
        self.ws["A2"] = 2
        self.ws["B2"] = "second"
        self.ws["A3"] = 1
        self.ws["B3"] = "first"

        self.ws.row_dimensions[2].height = 34
        self.ws.row_dimensions[2].hidden = True
        self.ws.row_dimensions[2].outlineLevel = 2
        self.ws.row_dimensions[2].collapsed = True
        self.ws.row_dimensions[2].thickTop = True

        self.ws.row_dimensions[3].height = 21
        self.ws.row_dimensions[3].hidden = False
        self.ws.row_dimensions[3].outlineLevel = 1
        self.ws.row_dimensions[3].collapsed = False
        self.ws.row_dimensions[3].thickBot = True

        SpreadsheetApp._lxc_sort_selection_v049(self.app, False)

        # Row 3 (the first item) moves to row 2, and row 2 moves to row 3.
        self.assertEqual(self.ws.row_dimensions[2].height, 21)
        self.assertFalse(self.ws.row_dimensions[2].hidden)
        self.assertEqual(self.ws.row_dimensions[2].outlineLevel, 1)
        self.assertFalse(self.ws.row_dimensions[2].collapsed)
        self.assertFalse(self.ws.row_dimensions[2].thickTop)
        self.assertTrue(self.ws.row_dimensions[2].thickBot)

        self.assertEqual(self.ws.row_dimensions[3].height, 34)
        self.assertTrue(self.ws.row_dimensions[3].hidden)
        self.assertEqual(self.ws.row_dimensions[3].outlineLevel, 2)
        self.assertTrue(self.ws.row_dimensions[3].collapsed)
        self.assertTrue(self.ws.row_dimensions[3].thickTop)

        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "row-dimensions-roundtrip.xlsx"
            self.wb.save(path)
            reopened = openpyxl.load_workbook(path)
            ws = reopened["Data"]
            self.assertEqual(ws.row_dimensions[2].height, 21)
            self.assertFalse(ws.row_dimensions[2].hidden)
            self.assertEqual(ws.row_dimensions[2].outlineLevel, 1)
            self.assertFalse(ws.row_dimensions[2].collapsed)
            self.assertTrue(ws.row_dimensions[2].thickBot)
            self.assertEqual(ws.row_dimensions[3].height, 34)
            self.assertTrue(ws.row_dimensions[3].hidden)
            self.assertEqual(ws.row_dimensions[3].outlineLevel, 2)
            self.assertTrue(ws.row_dimensions[3].collapsed)
            self.assertTrue(ws.row_dimensions[3].thickTop)
            reopened.close()

    def test_duplicate_removal_clears_row_dimension_flags(self):
        self.app._lxc_selection_range_v048 = (2, 1, 3, 1)
        self.ws["A2"], self.ws["B2"] = "Glass", "kept"
        self.ws["A3"], self.ws["B3"] = "Glass", "removed"
        dim = self.ws.row_dimensions[3]
        dim.height = 28
        dim.hidden = True
        dim.outlineLevel = 3
        dim.collapsed = True
        dim.thickTop = True
        dim.thickBot = True

        with patch("app.messagebox.showinfo"):
            SpreadsheetApp._lxc_remove_duplicates_v049(self.app)

        cleared = self.ws.row_dimensions[3]
        self.assertIsNone(cleared.height)
        self.assertFalse(cleared.hidden)
        self.assertEqual(cleared.outlineLevel, 0)
        self.assertFalse(cleared.collapsed)
        self.assertFalse(cleared.thickTop)
        self.assertFalse(cleared.thickBot)

if __name__ == "__main__":
    unittest.main()


    def test_sort_preserves_all_row_dimension_flags_through_xlsx_roundtrip(self):
        self.ws["A2"] = 2
        self.ws["B2"] = "second"
        self.ws["A3"] = 1
        self.ws["B3"] = "first"

        self.ws.row_dimensions[2].height = 34
        self.ws.row_dimensions[2].hidden = True
        self.ws.row_dimensions[2].outlineLevel = 2
        self.ws.row_dimensions[2].collapsed = True
        self.ws.row_dimensions[2].thickTop = True

        self.ws.row_dimensions[3].height = 21
        self.ws.row_dimensions[3].hidden = False
        self.ws.row_dimensions[3].outlineLevel = 1
        self.ws.row_dimensions[3].collapsed = False
        self.ws.row_dimensions[3].thickBot = True

        SpreadsheetApp._lxc_sort_selection_v049(self.app, False)

        # Row 3 (the first item) moves to row 2, and row 2 moves to row 3.
        self.assertEqual(self.ws.row_dimensions[2].height, 21)
        self.assertFalse(self.ws.row_dimensions[2].hidden)
        self.assertEqual(self.ws.row_dimensions[2].outlineLevel, 1)
        self.assertFalse(self.ws.row_dimensions[2].collapsed)
        self.assertFalse(self.ws.row_dimensions[2].thickTop)
        self.assertTrue(self.ws.row_dimensions[2].thickBot)

        self.assertEqual(self.ws.row_dimensions[3].height, 34)
        self.assertTrue(self.ws.row_dimensions[3].hidden)
        self.assertEqual(self.ws.row_dimensions[3].outlineLevel, 2)
        self.assertTrue(self.ws.row_dimensions[3].collapsed)
        self.assertTrue(self.ws.row_dimensions[3].thickTop)

        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "row-dimensions-roundtrip.xlsx"
            self.wb.save(path)
            reopened = openpyxl.load_workbook(path)
            ws = reopened["Data"]
            self.assertEqual(ws.row_dimensions[2].height, 21)
            self.assertFalse(ws.row_dimensions[2].hidden)
            self.assertEqual(ws.row_dimensions[2].outlineLevel, 1)
            self.assertFalse(ws.row_dimensions[2].collapsed)
            self.assertTrue(ws.row_dimensions[2].thickBot)
            self.assertEqual(ws.row_dimensions[3].height, 34)
            self.assertTrue(ws.row_dimensions[3].hidden)
            self.assertEqual(ws.row_dimensions[3].outlineLevel, 2)
            self.assertTrue(ws.row_dimensions[3].collapsed)
            self.assertTrue(ws.row_dimensions[3].thickTop)
            reopened.close()

    def test_duplicate_removal_clears_row_dimension_flags(self):
        self.app._lxc_selection_range_v048 = (2, 1, 3, 1)
        self.ws["A2"], self.ws["B2"] = "Glass", "kept"
        self.ws["A3"], self.ws["B3"] = "Glass", "removed"
        dim = self.ws.row_dimensions[3]
        dim.height = 28
        dim.hidden = True
        dim.outlineLevel = 3
        dim.collapsed = True
        dim.thickTop = True
        dim.thickBot = True

        with patch("app.messagebox.showinfo"):
            SpreadsheetApp._lxc_remove_duplicates_v049(self.app)

        cleared = self.ws.row_dimensions[3]
        self.assertIsNone(cleared.height)
        self.assertFalse(cleared.hidden)
        self.assertEqual(cleared.outlineLevel, 0)
        self.assertFalse(cleared.collapsed)
        self.assertFalse(cleared.thickTop)
        self.assertFalse(cleared.thickBot)

if __name__ == "__main__":
    unittest.main()
