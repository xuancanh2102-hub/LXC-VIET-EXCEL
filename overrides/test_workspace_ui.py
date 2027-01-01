"""Startup/layout smoke tests for the original LXC spreadsheet workspace."""
import tkinter as tk
import faulthandler
from tkinter import font as tkfont
import unittest

import app


class WorkspaceStartupUiTests(unittest.TestCase):
    def setUp(self):
        print("[workspace-ui] creating Tk root", flush=True)
        self.root = tk.Tk()
        print("[workspace-ui] Tk root created", flush=True)
        self.root.geometry("1360x860+10+10")
        print("[workspace-ui] constructing SpreadsheetApp", flush=True)
        # Emit Python stack snapshots while startup is blocked so CI pinpoints
        # the exact constructor call instead of waiting for a generic timeout.
        faulthandler.dump_traceback_later(60, repeat=True)
        # Convert startup error dialogs into immediate test failures. A modal
        # messagebox blocks unattended Windows CI and hides the real exception.
        original_showerror = app.messagebox.showerror
        def fail_fast(title, message, **kwargs):
            raise RuntimeError(f"Startup error dialog: {title}: {message}")
        app.messagebox.showerror = fail_fast
        try:
            self.application = app.SpreadsheetApp(self.root)
        finally:
            app.messagebox.showerror = original_showerror
            faulthandler.cancel_dump_traceback_later()
        print("[workspace-ui] SpreadsheetApp constructed", flush=True)
        self.root.update_idletasks()
        print("[workspace-ui] idle tasks processed", flush=True)
        self.root.update()
        print("[workspace-ui] initial Tk update completed", flush=True)

    def tearDown(self):
        faulthandler.cancel_dump_traceback_later()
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


    def test_quick_access_is_visible_by_default_and_can_be_hidden_and_restored(self):
        quick = getattr(self.application, "quick_access", None)
        self.assertIsNotNone(quick, "Quick Access toolbar is missing")
        self.assertTrue(quick.winfo_exists())
        self.assertTrue(quick.winfo_ismapped(),
                        "Quick Access must be visible by default, matching the Excel layout")
        self.application._lxc_workspace_toggle_quick_access_053()
        self.root.update_idletasks()
        self.assertFalse(quick.winfo_ismapped())
        self.application._lxc_workspace_toggle_quick_access_053()
        self.root.update_idletasks()
        self.assertTrue(quick.winfo_ismapped())

    def test_brand_banner_keeps_original_height_and_logo(self):
        banner = self.application.banner
        self.assertGreaterEqual(int(banner.cget("height")), 110,
                                "LXC brand banner was unexpectedly compressed")
        self.assertIsNotNone(getattr(self.application, "_brand_logo", None),
                             "LXC logo image is not loaded")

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

    def test_status_bar_and_zoom_controls_are_visible(self):
        self.root.update_idletasks()
        self.root.update()
        status = self.application.status
        frame = self.application.status_frame
        grid = self.application.grid_frame
        self.assertTrue(status.winfo_exists())
        self.assertTrue(frame.winfo_exists())
        self.assertTrue(frame.winfo_ismapped(), "Status Bar frame is not mapped")
        self.assertGreaterEqual(frame.winfo_height(), 38,
                                "Status Bar is mapped but has no usable height")
        self.assertGreater(frame.winfo_width(), 500,
                           "Status Bar does not span the worksheet workspace")
        self.assertLessEqual(frame.winfo_rooty() + frame.winfo_height(),
                             self.root.winfo_rooty() + self.root.winfo_height(),
                             "Status Bar falls outside the application window")
        self.assertLessEqual(grid.winfo_rooty() + grid.winfo_height(),
                             frame.winfo_rooty(),
                             "Worksheet grid overlaps the fixed Status Bar")
        self.assertTrue(hasattr(self.application, "zoom_var"),
                        "Status Bar zoom state is missing")
        self.assertTrue(hasattr(self.application, "zoom_slider"),
                        "Status Bar zoom slider is missing")
        self.assertTrue(self.application.zoom_slider.winfo_ismapped(),
                        "Status Bar zoom slider is not visible")
        self.assertEqual(int(self.application.zoom_var.get()), 100)

    def test_status_bar_and_zoom_remain_visible_on_compact_screen(self):
        # Reproduce the 1024x768 Windows desktop screenshot where the overlay
        # status bar was clipped/covered despite passing the larger-window test.
        self.root.geometry("1024x768+10+10")
        self.root.update_idletasks()
        self.root.update()
        frame = self.application.status_frame
        slider = self.application.zoom_slider
        self.assertTrue(frame.winfo_ismapped(),
                        "Status Bar is hidden at 1024x768")
        self.assertTrue(slider.winfo_ismapped(),
                        "Zoom slider is hidden at 1024x768")
        self.assertGreaterEqual(frame.winfo_height(), 38)
        root_bottom = self.root.winfo_rooty() + self.root.winfo_height()
        frame_bottom = frame.winfo_rooty() + frame.winfo_height()
        self.assertLessEqual(frame_bottom, root_bottom,
                             "Status Bar is outside the compact application window")
        self.assertLessEqual(self.application.grid_frame.winfo_rooty()
                             + self.application.grid_frame.winfo_height(),
                             frame.winfo_rooty(),
                             "Grid overlaps the Status Bar at 1024x768")

    def test_cad_ai_is_a_real_ribbon_page(self):
        pages = self.application.ribbon_pages
        self.assertIn("CAD & AI", pages)
        tab_id = pages["CAD & AI"]
        self.assertEqual(self.application.ribbon.tab(tab_id, "text"), "CAD & AI")
        self.assertTrue(self.application.ribbon.nametowidget(tab_id).winfo_exists())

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


    def test_zoom_scales_cell_geometry_and_cell_text_together(self):
        canvas = self.application.grid_canvas
        self.application._sheet()["A1"] = "Zoom test"
        self.application._lxc_zoom_changed_v048("100")
        self.root.update_idletasks()
        cell_100 = canvas.coords(canvas.find_withtag("lxc-cell-A1")[0])
        text_100 = next(
            item for item in canvas.find_all()
            if canvas.type(item) == "text" and canvas.itemcget(item, "text") == "Zoom test"
        )
        font_100 = tkfont.Font(root=self.root, font=canvas.itemcget(text_100, "font")).cget("size")

        self.application._lxc_zoom_changed_v048("150")
        self.root.update_idletasks()
        cell_150 = canvas.coords(canvas.find_withtag("lxc-cell-A1")[0])
        text_150 = next(
            item for item in canvas.find_all()
            if canvas.type(item) == "text" and canvas.itemcget(item, "text") == "Zoom test"
        )
        font_150 = tkfont.Font(root=self.root, font=canvas.itemcget(text_150, "font")).cget("size")

        self.assertGreater(cell_150[2] - cell_150[0], cell_100[2] - cell_100[0],
                           "Column width did not grow with Zoom")
        self.assertGreater(cell_150[3] - cell_150[1], cell_100[3] - cell_100[1],
                           "Row height did not grow with Zoom")
        self.assertGreater(font_150, font_100,
                           "Cell text font size did not grow with Zoom")

if __name__ == "__main__":
    unittest.main(verbosity=2)
