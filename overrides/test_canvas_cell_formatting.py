import importlib.util
import pathlib
import subprocess
import sys
import tempfile
import unittest

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

HERE = pathlib.Path(__file__).resolve().parent
PATCH = HERE / "patch_canvas_grid.py"


class FakeCanvas:
    def __init__(self):
        self.rectangles = []
        self.texts = []

    def winfo_exists(self): return True
    def winfo_width(self): return 240
    def winfo_height(self): return 120
    def canvasx(self, value): return value
    def canvasy(self, value): return value
    def delete(self, *args): self.rectangles.clear(); self.texts.clear()
    def configure(self, **kwargs): self.config = kwargs
    def create_rectangle(self, *args, **kwargs): self.rectangles.append((args, kwargs))
    def create_text(self, *args, **kwargs): self.texts.append((args, kwargs))


class CanvasCellFormattingTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        root = pathlib.Path(self.temp.name)
        (root / "app.py").write_text(
            'APP_VERSION = "0.5.4"\\n'
            'MAX_COLS = 20\\nMAX_ROWS = 100\\n'
            'def col_name(n):\\n'
            '    out = ""\\n'
            '    while n:\\n'
            '        n, rem = divmod(n - 1, 26)\\n'
            '        out = chr(65 + rem) + out\\n'
            '    return out\\n'
            'class SpreadsheetApp: pass\\n'
            'if __name__ == "__main__": pass\\n',
            encoding="utf-8",
        )
        patch_copy = root / "patch_canvas_grid.py"
        patch_copy.write_text(PATCH.read_text(encoding="utf-8"), encoding="utf-8")
        subprocess.run([sys.executable, str(patch_copy)], cwd=root, check=True,
                       capture_output=True, text=True)
        spec = importlib.util.spec_from_file_location("lxc_canvas_test_app", root / "app.py")
        self.app_module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(self.app_module)
        self.instance = self.app_module.SpreadsheetApp()
        self.instance.wb = Workbook()
        self.instance.current_sheet = self.instance.wb.active.title
        self.instance.selected_cell = "A1"
        self.instance._sheet = lambda: self.instance.wb.active
        self.instance._display_value = lambda value: str(value)
        self.instance._lxc_grid_cell_text = lambda value: str(value)
        self.instance.grid_canvas = FakeCanvas()

    def tearDown(self):
        self.temp.cleanup()

    def test_font_size_family_color_fill_and_alignment_are_visible(self):
        cell = self.instance.wb.active["A1"]
        cell.value = "Styled"
        cell.font = Font(name="Arial", size=16, bold=True, color="FFFF0000")
        cell.fill = PatternFill(fill_type="solid", fgColor="FFFFFF00")
        cell.alignment = Alignment(horizontal="center")

        self.instance._lxc_grid_draw()

        text_item = next(item for item in self.instance.grid_canvas.texts
                         if item[1].get("text") == "Styled")
        options = text_item[1]
        self.assertEqual(options["font"], ("Arial", 16, "bold"))
        self.assertEqual(options["fill"], "#FF0000")
        self.assertEqual(options["anchor"], "center")
        cell_rect = next(item for item in self.instance.grid_canvas.rectangles
                         if item[0][:4] == (44, 28, 124, 52))
        self.assertEqual(cell_rect[1]["fill"], "#FFFF00")

    def test_redraw_does_not_create_blank_openpyxl_cells(self):
        self.instance.wb.active["A1"] = "Only one populated cell"
        before = len(self.instance.wb.active._cells)
        self.instance._lxc_grid_draw()
        self.assertEqual(len(self.instance.wb.active._cells), before)


if __name__ == "__main__":
    unittest.main(verbosity=2)
