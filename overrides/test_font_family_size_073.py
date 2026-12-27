import importlib.util
import pathlib
import subprocess
import sys
import tempfile
import types
import unittest
from openpyxl import Workbook

HERE=pathlib.Path(__file__).resolve().parent
PATCH=HERE/"patch_font_family_size_073.py" if (HERE/"patch_font_family_size_073.py").exists() else HERE.parent/"patch_font_family_size_073.py"

class FontFamilySizeTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory()
        root=pathlib.Path(self.tmp.name)
        (root/"app.py").write_text("""APP_VERSION="0.5.4"
class SpreadsheetApp:
    def __init__(self): pass
if __name__ == "__main__": pass
""",encoding="utf-8")
        p=root/"patch_font_family_size_073.py"
        p.write_text(PATCH.read_text(encoding="utf-8"),encoding="utf-8")
        subprocess.run([sys.executable,str(p)],cwd=root,check=True,capture_output=True,text=True)
        spec=importlib.util.spec_from_file_location("font_patch_app",root/"app.py")
        self.mod=importlib.util.module_from_spec(spec); spec.loader.exec_module(self.mod)
        self.app=self.mod.SpreadsheetApp()
        self.app.wb=Workbook(); self.app.current_sheet=self.app.wb.active.title
        self.app.selected_cell="A1"; self.app._sheet=lambda:self.app.wb.active
        self.app._dirty=False
        self.app.status=types.SimpleNamespace(config=lambda **kw:None)
        self.app._lxc_grid_draw=lambda:None

    def tearDown(self): self.tmp.cleanup()

    def test_font_family_applies_to_selected_range(self):
        self.app._lxc_selection_range_v048=(1,1,2,2)
        self.app._lxc_apply_font_family_073("Arial")
        for row in self.app.wb.active.iter_rows(min_row=1,max_row=2,min_col=1,max_col=2):
            for cell in row: self.assertEqual(cell.font.name,"Arial")
        self.assertTrue(self.app._dirty)

    def test_font_size_applies_and_rejects_out_of_range(self):
        self.app._lxc_selection_range_v048=(1,1,1,2)
        self.app._lxc_apply_font_size_073(18)
        self.assertEqual(self.app.wb.active["A1"].font.sz,18)
        self.assertEqual(self.app.wb.active["B1"].font.sz,18)
        with self.assertRaises(ValueError): self.app._lxc_apply_font_size_073(100)

    def test_single_cell_default_selection(self):
        untouched_font = self.app.wb.active["B1"].font
        untouched_size = untouched_font.sz
        self.app._lxc_apply_font_family_073("Calibri")
        self.app._lxc_apply_font_size_073(12)
        self.assertEqual(self.app.wb.active["A1"].font.name,"Calibri")
        self.assertEqual(self.app.wb.active["A1"].font.sz,12)
        self.assertEqual(self.app.wb.active["B1"].font.sz,untouched_size)
        self.assertEqual(self.app.wb.active["B1"].font.name,untouched_font.name)

if __name__=="__main__": unittest.main(verbosity=2)
