"""UI regression tests for Excel-style Ribbon command groups."""
import tkinter as tk
import unittest
from unittest import mock

import app


class ExcelRibbonUiTests(unittest.TestCase):
    def setUp(self):
        self.root = tk.Tk()
        self.root.geometry("1360x860+5+5")
        self.application = app.SpreadsheetApp(self.root)
        self.root.update()

    def tearDown(self):
        try:
            self.root.destroy()
        except tk.TclError:
            pass

    def _select_tab(self, key):
        self.application.ribbon.select(self.application.ribbon_pages[key])
        self.root.update()

    def _button(self, label):
        matches = [
            child for child in self.application.command_bar.winfo_children()
            if isinstance(child, tk.Button) and label.casefold() in str(child.cget("text")).casefold()
        ]
        self.assertTrue(matches, "Ribbon command not found: " + label)
        return matches[0]

    def test_excel_tabs_are_present_and_command_bar_visible(self):
        for key in ("Trang đầu", "Chèn", "Bố trí trang", "Dữ liệu", "Công thức", "Xem"):
            self.assertIn(key, self.application.ribbon_pages)
        self.assertTrue(self.application.command_bar.winfo_ismapped())

    def test_home_tab_exposes_clipboard_and_formatting_actions(self):
        self._select_tab("Trang đầu")
        for label in ("Cắt", "Sao chép", "Dán", "Đậm", "Nghiêng", "Gạch chân", "Màu nền"):
            self._button(label)

    def test_data_tab_exposes_sort_duplicates_and_validation(self):
        self._select_tab("Dữ liệu")
        self._button("Sắp xếp tăng")
        self._button("Sắp xếp giảm")
        self._button("Xóa trùng")
        button = self._button("Kiểm soát dữ liệu")
        with mock.patch.object(self.application, "data_validation_manager") as action:
            button.invoke()
            action.assert_called_once()

    def test_formula_tab_opens_function_picker(self):
        self._select_tab("Công thức")
        button = self._button("Chèn hàm")
        with mock.patch.object(self.application, "_lxc_function_picker_053") as action:
            button.invoke()
            action.assert_called_once()

    def test_name_manager_command_is_connected(self):
        self._select_tab("Công thức")
        button = self._button("Quản lý tên")
        with mock.patch.object(self.application, "name_manager") as action:
            button.invoke()
            action.assert_called_once()

    def test_view_tab_zoom_commands_are_available(self):
        self._select_tab("Xem")
        self._button("Phóng to")
        self._button("Thu nhỏ")
        self._button("Đặt lại Zoom")


if __name__ == "__main__":
    unittest.main(verbosity=2)
