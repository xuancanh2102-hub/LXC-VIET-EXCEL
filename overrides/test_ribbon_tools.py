import pathlib
import subprocess
import sys
import tempfile
import unittest

_HERE = pathlib.Path(__file__).resolve().parent
PATCH = _HERE / "patch_ribbon_tools.py"
if not PATCH.exists():
    PATCH = _HERE.parent / "patch_ribbon_tools.py"


class RibbonToolsPatchTests(unittest.TestCase):
    def _load_app(self, temp, methods):
        root = pathlib.Path(temp)
        app_file = root / "app.py"
        declarations = [
            "class SpreadsheetApp:",
            "    def __init__(self):",
            "        self._lxc_ribbon_commands_v049={'Trang đầu':[], 'Chỉnh sửa':[], 'Chèn':[], 'Bố trí trang':[], 'Công thức':[], 'Dữ liệu':[], 'Xem':[]}",
            "        self.refreshed=False",
            "    def _lxc_refresh_ribbon_bar_v049(self): self.refreshed=True",
        ]
        for name in methods:
            declarations.append(f"    def {name}(self, *args): self.last_action=('{name}', args)")
        declarations.extend(["if __name__ == '__main__':", "    pass"])
        app_file.write_text("\n".join(declarations) + "\n", encoding="utf-8")
        subprocess.run([sys.executable, str(PATCH)], cwd=root, check=True)
        namespace = {"__name__": "ribbon_test"}
        exec(compile(app_file.read_text(encoding="utf-8"), str(app_file), "exec"), namespace)
        return namespace["SpreadsheetApp"]()

    def test_installs_functional_commands_in_excel_tabs(self):
        methods = [
            "copy_cell", "paste_cell", "cut_cell_v048", "undo", "redo", "format_cell",
            "find_replace", "add_sheet", "_lxc_autosum_v048", "_lxc_function_picker_053",
            "_lxc_insert_chart_v049", "_lxc_insert_image_v050", "_lxc_remove_image_v050",
            "_lxc_sort_selection_v049", "_lxc_remove_duplicates_v049",
            "data_validation_manager", "name_manager", "_zoom"
        ]
        with tempfile.TemporaryDirectory() as temp:
            instance = self._load_app(temp, methods)
        groups = instance._lxc_ribbon_commands_v049
        for group, label in [
            ("Trang đầu", "Sao chép"), ("Trang đầu", "Dán"),
            ("Trang đầu", "Tìm"), ("Trang đầu", "Thay thế"),
            ("Chèn", "Biểu đồ"), ("Bố trí trang", "Tiền tệ"),
            ("Dữ liệu", "Tăng dần"), ("Dữ liệu", "Giảm dần"),
            ("Dữ liệu", "Bỏ trùng"), ("Dữ liệu", "Kiểm soát dữ liệu"),
            ("Công thức", "Chèn hàm"), ("Công thức", "Quản lý vùng tên"),
            ("Xem", "Phóng to"), ("Xem", "Thu nhỏ")
        ]:
            self.assertIn(label, [item[1] for item in groups[group]], (group, label))
        self.assertTrue(instance.refreshed)

    def test_descending_sort_calls_reverse_true(self):
        methods = ["_lxc_sort_selection_v049"]
        with tempfile.TemporaryDirectory() as temp:
            instance = self._load_app(temp, methods)
        item = next(item for item in instance._lxc_ribbon_commands_v049["Dữ liệu"]
                    if item[1] == "Giảm dần")
        item[2]()
        self.assertEqual(instance.last_action, ("_lxc_sort_selection_v049", (True,)))

    def test_missing_operations_are_not_advertised(self):
        with tempfile.TemporaryDirectory() as temp:
            instance = self._load_app(temp, [])
        groups = instance._lxc_ribbon_commands_v049
        self.assertNotIn("Biểu đồ", [item[1] for item in groups["Chèn"]])
        self.assertNotIn("Kiểm soát dữ liệu", [item[1] for item in groups["Dữ liệu"]])
        self.assertNotIn("Quản lý vùng tên", [item[1] for item in groups["Công thức"]])

    def test_patch_is_idempotence_guarded(self):
        with tempfile.TemporaryDirectory() as temp:
            root = pathlib.Path(temp)
            app_file = root / "app.py"
            app_file.write_text(
                "class SpreadsheetApp:\n"
                "    def __init__(self): pass\n"
                "if __name__ == '__main__':\n"
                "    pass\n", encoding="utf-8")
            subprocess.run([sys.executable, str(PATCH)], cwd=root, check=True)
            result = subprocess.run([sys.executable, str(PATCH)], cwd=root,
                                    capture_output=True, text=True)
            self.assertNotEqual(result.returncode, 0)
            self.assertIn("already applied", result.stdout + result.stderr)


if __name__ == "__main__":
    unittest.main()
