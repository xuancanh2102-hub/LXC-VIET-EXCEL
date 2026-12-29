import unittest
from copy import copy
from unittest.mock import Mock

from openpyxl import Workbook
import app


class UndoRedoHistoryTests(unittest.TestCase):
    def setUp(self):
        self.app = object.__new__(app.SpreadsheetApp)
        self.app.wb = Workbook()
        self.app.current_sheet = self.app.wb.active.title
        self.app.path = None
        self.app._dirty = False
        self.app._undo_stack = []
        self.app._redo_stack = []
        self.app.render_sheet = Mock()

    def test_undo_restores_previous_cell_value_and_marks_workbook_dirty(self):
        ws = self.app.wb.active
        ws["A1"] = "before"
        self.app._lxc_history_push()
        ws["A1"] = "after"
        self.app._dirty = False

        result = self.app.undo()

        self.assertEqual(result, "break")
        self.assertEqual(self.app.wb.active["A1"].value, "before")
        self.assertTrue(self.app._dirty)
        self.app.render_sheet.assert_called_once()

    def test_redo_restores_the_undone_workbook_state(self):
        ws = self.app.wb.active
        ws["A1"] = 10
        self.app._lxc_history_push()
        ws["A1"] = 25

        self.app.undo()
        self.app.redo()

        self.assertEqual(self.app.wb.active["A1"].value, 25)
        self.assertTrue(self.app._dirty)

    def test_new_history_entry_clears_redo_stack(self):
        ws = self.app.wb.active
        ws["A1"] = "first"
        self.app._lxc_history_push()
        ws["A1"] = "second"
        self.app.undo()
        self.assertEqual(len(self.app._redo_stack), 1)

        self.app._lxc_history_push()
        ws = self.app.wb.active
        ws["A1"] = "third"

        self.assertEqual(self.app._redo_stack, [])
        self.app.undo()
        self.assertEqual(self.app.wb.active["A1"].value, "first")

    def test_undo_history_is_bounded_to_thirty_snapshots(self):
        ws = self.app.wb.active
        for value in range(35):
            self.app._lxc_history_push()
            ws["A1"] = value

        self.assertEqual(len(self.app._undo_stack), 30)

    def test_empty_undo_and_redo_are_safe_no_ops(self):
        self.assertEqual(self.app.undo(), "break")
        self.assertEqual(self.app.redo(), "break")
        self.assertEqual(self.app._undo_stack, [])
        self.assertEqual(self.app._redo_stack, [])

    def test_undo_preserves_other_sheets_formulas_and_cell_styles(self):
        ws = self.app.wb.active
        ws.title = "Summary"
        ws["A1"] = 7
        font = copy(ws["A1"].font)
        font.bold = True
        ws["A1"].font = font
        detail = self.app.wb.create_sheet("Details")
        detail["B2"] = "=Summary!A1*2"
        self.app._lxc_history_push()

        ws["A1"] = 99
        detail["B2"] = "=Summary!A1*3"
        self.app.undo()

        self.assertEqual(self.app.wb["Summary"]["A1"].value, 7)
        self.assertTrue(self.app.wb["Summary"]["A1"].font.bold)
        self.assertEqual(self.app.wb["Details"]["B2"].value, "=Summary!A1*2")
        self.assertEqual(self.app.current_sheet, "Summary")


    def test_undo_restores_workbook_and_sheet_scoped_defined_names(self):
        import app as app_module
        app_module._lxc_nm_add_056(self.app, "GlobalRate", "Summary!$A$1")
        app_module._lxc_nm_add_056(self.app, "LocalRate", "Summary!$B$1", "Summary")
        self.app._lxc_history_push()

        app_module._lxc_nm_delete_056(self.app, "GlobalRate", "Workbook")
        app_module._lxc_nm_delete_056(self.app, "LocalRate", "Summary")
        self.assertNotIn("GlobalRate", self.app.wb.defined_names)
        self.assertNotIn("LocalRate", self.app.wb["Summary"].defined_names)

        self.app.undo()

        self.assertEqual(self.app.wb.defined_names["GlobalRate"].attr_text, "Summary!$A$1")
        self.assertEqual(self.app.wb["Summary"].defined_names["LocalRate"].attr_text, "Summary!$B$1")
        self.assertTrue(self.app._dirty)


if __name__ == "__main__":
    unittest.main()
