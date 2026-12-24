import pathlib,subprocess,sys,tempfile,unittest
from openpyxl import Workbook,load_workbook
from openpyxl.worksheet.pagebreak import Break
from types import SimpleNamespace
from unittest.mock import Mock
HERE=pathlib.Path(__file__).resolve().parent
PATCH=HERE/"patch_print_preview_064.py" if (HERE/"patch_print_preview_064.py").exists() else HERE.parent/"patch_print_preview_064.py"
class PrintPreviewTests(unittest.TestCase):
 def setUp(self):
  self.tmp=tempfile.TemporaryDirectory(); root=pathlib.Path(self.tmp.name); app=root/"app.py"
  app.write_text("class SpreadsheetApp:\n    def __init__(self): pass\nif __name__ == '__main__': pass\n",encoding="utf-8")
  subprocess.run([sys.executable,str(PATCH)],cwd=root,check=True)
  ns={"__name__":"test_app"}; exec(compile(app.read_text(encoding="utf-8"),str(app),"exec"),ns)
  self.cls=ns["SpreadsheetApp"]; self.o=self.cls(); self.o.wb=Workbook(); self.o._sheet=lambda:self.o.wb.active
  self.o.current_sheet="Sheet"; self.o._dirty=False; self.o.status=SimpleNamespace(config=Mock())
 def tearDown(self):self.tmp.cleanup()
 def test_default_print_area_covers_used_range(self):
  ws=self.o._sheet(); ws["A1"]="Title"; ws["D20"]=1
  result=self.o._lxc_print_pages_064()
  self.assertEqual(result["print_area"],"A1:D20"); self.assertGreaterEqual(len(result["pages"]),1)
 def test_explicit_print_area_limits_pages(self):
  ws=self.o._sheet(); ws["A1"]="Title"; ws["Z99"]=1; ws.print_area="B2:D8"
  result=self.o._lxc_print_pages_064()
  self.assertEqual(result["print_area"],"B2:D8")
  self.assertEqual(result["pages"][0]["range"],"B2:D8")
 def test_fit_to_page_uses_one_page_for_width_and_height(self):
  ws=self.o._sheet(); ws["A1"]="H"; ws["Z100"]=1
  ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=1; ws.sheet_properties.pageSetUpPr.fitToPage=True
  result=self.o._lxc_print_pages_064()
  self.assertEqual(len(result["pages"]),1)
 def test_manual_page_breaks_roundtrip(self):
  ws=self.o._sheet(); ws["A1"]="H"; ws["A100"]=1
  self.o._lxc_add_row_break_064(30); self.o._lxc_add_col_break_064(4)
  path=pathlib.Path(self.tmp.name)/"breaks.xlsx"; self.o.wb.save(path)
  loaded=load_workbook(path)
  self.assertEqual(loaded.active.row_breaks.brk[0].id,30)
  self.assertEqual(loaded.active.col_breaks.brk[0].id,4)
  self.o._lxc_clear_page_breaks_064()
  self.assertEqual(len(ws.row_breaks.brk),0); self.assertEqual(len(ws.col_breaks.brk),0)
if __name__=="__main__":unittest.main()
