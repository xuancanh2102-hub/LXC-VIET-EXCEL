"""Real Tk Canvas integration tests for the first worksheet-selection item.

These tests deliberately use a mapped Tk window and event_generate, so they
exercise widget bindings and event routing instead of calling only callbacks.
"""
import tkinter as tk
from tkinter import ttk
import unittest
from types import SimpleNamespace

from openpyxl import Workbook
import app


class GridCanvasSelectionIntegrationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.root = tk.Tk()
        cls.root.title("LXC grid selection integration test")
        cls.root.geometry("760x420+20+20")
        cls.root.update()

    @classmethod
    def tearDownClass(cls):
        try:
            cls.root.destroy()
        except tk.TclError:
            pass

    def setUp(self):
        self.frame = ttk.Frame(self.root)
        self.frame.pack(fill="both", expand=True)
        self.frame.rowconfigure(0, weight=1)
        self.frame.columnconfigure(0, weight=1)

        tree = ttk.Treeview(self.frame)
        vscroll = ttk.Scrollbar(self.frame, orient="vertical")
        hscroll = ttk.Scrollbar(self.frame, orient="horizontal")

        self.grid = SimpleNamespace()
        g = self.grid
        g.grid_frame = self.frame
        g.tree = tree
        g.vscroll = vscroll
        g.hscroll = hscroll
        g.wb = Workbook()
        g.current_sheet = g.wb.active.title
        g.selected_cell = "A1"
        g._zoom_percent = 100
        g._lxc_selection_range_v048 = (1, 1, 1, 1)
        g.cell_var = SimpleNamespace(set=lambda value: setattr(g, "_cell_name", value))
        g.formula_var = SimpleNamespace(set=lambda value: setattr(g, "_formula_value", value))
        g._sheet = lambda: g.wb[g.current_sheet]
        g._lxc_grid_metrics_v048 = lambda: (80, 24, 44, 28)
        g._lxc_cell_display_v048 = lambda cell: "" if cell.value is None else str(cell.value)
        g._lxc_grid_cell_text_v045 = lambda value: "" if value is None else str(value)
        g._display_value = lambda value: str(value)
        g._lxc_grid_draw_v048 = lambda: app._lxc_grid_draw_v048(g)
        g._lxc_grid_click_v048 = lambda event: app._lxc_grid_click_v048(g, event)
        g._lxc_grid_drag_v048 = lambda event: app._lxc_grid_drag_v048(g, event)
        g.begin_edit = lambda event=None: "break"
        g.move_selection = lambda row, col: "break"
        g.clear_cell = lambda event=None: "break"
        g.copy_cell = lambda event=None: "break"
        g.cut_cell_v048 = lambda event=None: "break"
        g.paste_cell = lambda event=None: "break"

        g._lxc_grid_refresh_v048 = lambda: app._lxc_grid_refresh_v048(g)
        app._lxc_grid_refresh_v048(g)
        self.root.update()
        self.canvas = g.grid_canvas

    def tearDown(self):
        try:
            self.frame.destroy()
            self.root.update()
        except tk.TclError:
            pass

    def _cell_center(self, row, col):
        cw, rh, row_head, col_head = self.grid._lxc_grid_metrics_v048()
        return row_head + (col - 1) * cw + cw // 2, col_head + (row - 1) * rh + rh // 2

    def _click(self, row, col):
        x, y = self._cell_center(row, col)
        self.canvas.event_generate("<Button-1>", x=x, y=y, when="now")
        self.root.update()

    def _drag(self, start_row, start_col, end_row, end_col):
        self._click(start_row, start_col)
        x, y = self._cell_center(end_row, end_col)
        # Tk identifies Button-1 motion by the button-1 state bit.
        self.canvas.event_generate("<Motion>", x=x, y=y, state=0x0100, when="now")
        self.root.update()

    def _fill(self, coordinate):
        items = self.canvas.find_withtag("lxc-cell-" + coordinate)
        self.assertTrue(items, "missing drawn canvas cell " + coordinate)
        return self.canvas.itemcget(items[0], "fill")

    def test_canvas_has_real_mouse_bindings(self):
        self.assertTrue(self.canvas.bind("<Button-1>"), "left-click binding missing")
        self.assertTrue(self.canvas.bind("<B1-Motion>"), "drag-selection binding missing")

    def test_single_click_updates_selected_cell_and_name_box(self):
        self._click(4, 3)
        self.assertEqual(self.grid.selected_cell, "C4")
        self.assertEqual(self.grid._cell_name, "C4")
        self.assertEqual(self.grid._lxc_selection_range_v048, (4, 3, 4, 3))

    def test_drag_selection_highlights_every_cell_in_the_range(self):
        self._drag(1, 1, 3, 3)
        self.assertEqual(self.grid._lxc_selection_range_v048, (1, 1, 3, 3))
        self.assertEqual(self.grid.selected_cell, "C3")
        for coordinate in ("A1", "B1", "C1", "A2", "B2", "C2", "A3", "B3", "C3"):
            self.assertEqual(self._fill(coordinate), "#cfe5ff", coordinate)

    def test_reverse_drag_selection_normalizes_visual_range(self):
        self._drag(3, 3, 1, 1)
        self.assertEqual(self.grid._lxc_selection_range_v048, (3, 3, 1, 1))
        self.assertEqual(self.grid.selected_cell, "A1")
        for coordinate in ("A1", "B2", "C3"):
            self.assertEqual(self._fill(coordinate), "#cfe5ff", coordinate)

    def test_clicking_another_cell_clears_previous_range(self):
        self._drag(1, 1, 3, 3)
        self._click(5, 4)
        self.assertEqual(self.grid._lxc_selection_range_v048, (5, 4, 5, 4))
        self.assertEqual(self.grid.selected_cell, "D5")
        self.assertEqual(self._fill("D5"), "#cfe5ff")
        self.assertNotEqual(self._fill("A1"), "#cfe5ff")


if __name__ == "__main__":
    unittest.main(verbosity=2)
