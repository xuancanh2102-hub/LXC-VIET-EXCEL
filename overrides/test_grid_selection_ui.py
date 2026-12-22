"""Real SpreadsheetApp Tk integration tests for worksheet mouse selection."""
import tkinter as tk
import unittest
from unittest import mock
import app


class GridSelectionFullAppIntegrationTests(unittest.TestCase):
    def setUp(self):
        self._modal_errors = mock.patch.object(app.messagebox, "showerror")
        self._modal_errors.start()
        self.root = tk.Tk()
        self.root.geometry("1320x820+10+10")
        self.application = app.SpreadsheetApp(self.root)
        self.root.update()
        self.canvas = self.application.grid_canvas

    def tearDown(self):
        try:
            self.root.destroy()
        except tk.TclError:
            pass
        error_count = self._modal_errors.call_count
        self._modal_errors.stop()
        self.assertEqual(error_count, 0, "A UI action raised a modal error during integration testing")

    def _cell_center(self, row, col):
        cw, rh, row_head, col_head = self.application._lxc_grid_metrics_v048()
        return row_head + (col - 1) * cw + cw // 2, col_head + (row - 1) * rh + rh // 2

    def _click(self, row, col):
        x, y = self._cell_center(row, col)
        self.canvas.event_generate("<Button-1>", x=x, y=y, when="now")
        self.root.update()

    def _drag(self, start_row, start_col, end_row, end_col):
        self._click(start_row, start_col)
        x, y = self._cell_center(end_row, end_col)
        self.canvas.event_generate("<Motion>", x=x, y=y, state=0x0100, when="now")
        self.root.update()

    def _fill(self, coordinate):
        items = self.canvas.find_withtag("lxc-cell-" + coordinate)
        self.assertTrue(items, "missing drawn cell " + coordinate)
        return self.canvas.itemcget(items[0], "fill")

    def test_application_really_uses_v048_renderer_and_mouse_bindings(self):
        renderer = self.application.render_sheet.__func__
        self.assertIs(renderer, app._lxc_grid_render_sheet_v048,
                      "SpreadsheetApp still points at the old v045 renderer")
        self.assertTrue(self.canvas.bind("<Button-1>"), "left-click binding missing")
        self.assertTrue(self.canvas.bind("<B1-Motion>"),
                        "real application Canvas has no drag-selection binding")

    def test_single_click_updates_active_cell_and_name_box(self):
        self._click(4, 3)
        self.assertEqual(self.application.selected_cell, "C4")
        self.assertEqual(self.application.cell_var.get(), "C4")
        self.assertEqual(self.application._lxc_selection_range_v048, (4, 3, 4, 3))

    def test_drag_selection_highlights_every_cell_in_the_range(self):
        self._drag(1, 1, 3, 3)
        self.assertEqual(self.application._lxc_selection_range_v048, (1, 1, 3, 3))
        self.assertEqual(self.application.selected_cell, "C3")
        for coordinate in ("A1", "B1", "C1", "A2", "B2", "C2", "A3", "B3", "C3"):
            self.assertEqual(self._fill(coordinate), "#cfe5ff", coordinate)

    def test_reverse_drag_selection_normalizes_visual_range(self):
        self._drag(3, 3, 1, 1)
        self.assertEqual(self.application._lxc_selection_range_v048, (3, 3, 1, 1))
        self.assertEqual(self.application.selected_cell, "A1")
        for coordinate in ("A1", "B2", "C3"):
            self.assertEqual(self._fill(coordinate), "#cfe5ff", coordinate)

    def test_clicking_another_cell_clears_previous_range(self):
        self._drag(1, 1, 3, 3)
        self._click(5, 4)
        self.assertEqual(self.application._lxc_selection_range_v048, (5, 4, 5, 4))
        self.assertEqual(self.application.selected_cell, "D5")
        self.assertEqual(self._fill("D5"), "#cfe5ff")
        self.assertNotEqual(self._fill("A1"), "#cfe5ff")


if __name__ == "__main__":
    unittest.main(verbosity=2)
