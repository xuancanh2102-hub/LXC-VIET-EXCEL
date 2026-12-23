"""Startup/layout smoke tests for the original LXC spreadsheet workspace."""
import tkinter as tk
import unittest

import app


class WorkspaceStartupUiTests(unittest.TestCase):
    def setUp(self):
        self.root = tk.Tk()
        self.root.geometry("1360x860+10+10")
        self.application = app.SpreadsheetApp(self.root)
        self.root.update_idletasks()
        self.root.update()

    def tearDown(self):
        try:
            self.root.destroy()
        except tk.TclError:
            pass

    def test_original_workspace_regions_are_present_and_visible(self):
        required = (
            "banner", "ribbon", "command_bar", "name_entry",
            "formula_entry", "grid_canvas", "tabs", "status",
        )
        for name in required:
            with self.subTest(widget=name):
                widget = getattr(self.application, name, None)
                self.assertIsNotNone(widget, f"Missing workspace widget: {name}")
                self.assertTrue(widget.winfo_exists(), f"Destroyed workspace widget: {name}")
                self.assertTrue(widget.winfo_ismapped(), f"Workspace widget is not visible: {name}")

    def test_ribbon_keeps_the_core_spreadsheet_tabs(self):
        pages = getattr(self.application, "ribbon_pages", {})
        expected = {"Tệp", "Trang đầu", "Chèn", "Bố trí trang", "Công thức", "Dữ liệu", "CAD & AI", "Xem", "Trợ giúp"}
        self.assertEqual(expected, set(pages), f"Ribbon tab set differs from the original workspace: missing={expected - set(pages)}, unexpected={set(pages) - expected}")
        visible_tabs = {self.application.ribbon.tab(tab_id, "text")
                        for tab_id in self.application.ribbon.tabs()}
        self.assertTrue(expected.issubset(visible_tabs),
                        f"Core ribbon tabs are not displayed: {expected - visible_tabs}")

    def test_worksheet_grid_and_sheet_tabs_render_on_startup(self):
        canvas = self.application.grid_canvas
        for coordinate in ("A1", "B1", "A2", "B2"):
            with self.subTest(cell=coordinate):
                self.assertTrue(
                    canvas.find_withtag("lxc-cell-" + coordinate),
                    f"Worksheet cell {coordinate} was not drawn",
                )
        self.assertGreaterEqual(len(self.application.wb.sheetnames), 1)
        sheet_buttons = [
            child for child in self.application.tabs.winfo_children()
            if isinstance(child, tk.Button)
        ]
        self.assertTrue(sheet_buttons, "No worksheet tab button is visible")

    def test_name_box_tracks_real_canvas_cell_selection(self):
        cw, rh, row_head, col_head = self.application._lxc_grid_metrics_v048()
        x = row_head + 2 * cw + cw // 2
        y = col_head + 3 * rh + rh // 2
        self.application.grid_canvas.event_generate(
            "<Button-1>", x=x, y=y, when="now"
        )
        self.root.update()
        self.assertEqual(self.application.selected_cell, "C4")
        self.assertEqual(self.application.cell_var.get(), "C4")
        self.assertEqual(self.application.name_entry.get(), "C4")


if __name__ == "__main__":
    unittest.main(verbosity=2)
