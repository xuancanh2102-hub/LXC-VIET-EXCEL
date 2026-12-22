"""End-to-end Tk tests for the visible formatting toolbar."""
import tkinter as tk
from unittest import mock
import unittest

import app


class FormattingToolbarRealUiTests(unittest.TestCase):
    def setUp(self):
        self._modal_errors = mock.patch.object(app.messagebox, "showerror")
        self._modal_errors.start()
        self.root = tk.Tk()
        self.root.geometry("1320x820+10+10")
        self.application = app.SpreadsheetApp(self.root)
        self.root.update()

    def tearDown(self):
        try:
            self.root.destroy()
        except tk.TclError:
            pass
        error_count = self._modal_errors.call_count
        self._modal_errors.stop()
        self.assertEqual(error_count, 0, "A formatting action raised a modal error during integration testing")

    def _select_two_by_two(self):
        self.application.selected_cell = "A1"
        self.application._lxc_selection_range_v048 = (1, 1, 2, 2)

    def _button(self, label):
        matches = [
            child for child in self.application.command_bar.winfo_children()
            if isinstance(child, tk.Button) and label in str(child.cget("text"))
        ]
        self.assertTrue(matches, "Toolbar button not found: " + label)
        return matches[0]

    def _cells(self):
        ws = self.application._sheet()
        return [ws.cell(row, col) for row in (1, 2) for col in (1, 2)]

    def test_formatting_ribbon_is_visible_immediately_on_startup(self):
        self.assertTrue(self.application.command_bar.winfo_ismapped(),
                        "Formatting command bar is hidden at startup")
        self.assertTrue(self.application._lxc_font_name_054.winfo_ismapped(),
                        "Font-family selector is not visible")
        self.assertTrue(self.application._lxc_font_size_054.winfo_ismapped(),
                        "Font-size selector is not visible")
        self._button("Đậm")
        self._button("Màu nền")
        self._button("Màu chữ")

    def test_real_mouse_drag_then_toolbar_formats_only_selected_cells(self):
        canvas = self.application.grid_canvas
        cw, rh, row_head, col_head = self.application._lxc_grid_metrics_v048()
        start_x, start_y = row_head + cw // 2, col_head + rh // 2
        end_x, end_y = row_head + cw + cw // 2, col_head + rh + rh // 2
        canvas.event_generate("<Button-1>", x=start_x, y=start_y, when="now")
        self.root.update()
        canvas.event_generate("<Motion>", x=end_x, y=end_y,
                              state=0x0100, when="now")
        self.root.update()
        self.assertEqual(self.application._lxc_selection_range_v048, (1, 1, 2, 2))
        self._button("Đậm").invoke()
        self.root.update()
        self.assertTrue(all(cell.font.bold for cell in self._cells()))
        self.assertFalse(self.application._sheet()["C3"].font.bold,
                         "Toolbar must not format cells outside the selected range")

    def test_bold_toolbar_button_formats_the_selected_range(self):
        self._select_two_by_two()
        self._button("Đậm").invoke()
        self.root.update()
        self.assertTrue(all(cell.font.bold for cell in self._cells()))

    def test_fill_color_toolbar_button_formats_the_selected_range(self):
        self._select_two_by_two()
        with mock.patch("tkinter.colorchooser.askcolor",
                        return_value=((0, 128, 255), "#0080FF")):
            self._button("Màu nền").invoke()
        self.root.update()
        self.assertTrue(all(cell.fill.fgColor.rgb[-6:] == "0080FF"
                            for cell in self._cells()))

    def test_font_color_toolbar_button_formats_the_selected_range(self):
        self._select_two_by_two()
        with mock.patch("tkinter.colorchooser.askcolor",
                        return_value=((255, 0, 0), "#FF0000")):
            self._button("Màu chữ").invoke()
        self.root.update()
        self.assertTrue(all(cell.font.color.rgb[-6:] == "FF0000"
                            for cell in self._cells()))

    def test_font_size_selector_formats_the_selected_range(self):
        self._select_two_by_two()
        self.application._lxc_font_size_054.set("16")
        self.application._lxc_font_size_054.event_generate("<<ComboboxSelected>>")
        self.root.update()
        self.assertTrue(all(cell.font.sz == 16 for cell in self._cells()))

    def test_font_family_selector_formats_the_selected_range(self):
        self._select_two_by_two()
        self.application._lxc_font_name_054.set("Arial")
        self.application._lxc_font_name_054.event_generate("<<ComboboxSelected>>")
        self.root.update()
        self.assertTrue(all(cell.font.name == "Arial" for cell in self._cells()))


if __name__ == "__main__":
    unittest.main(verbosity=2)
