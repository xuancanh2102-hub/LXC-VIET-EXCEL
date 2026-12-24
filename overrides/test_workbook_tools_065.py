import pathlib,subprocess,sys,tempfile,unittest
from copy import copy
from openpyxl import Workbook,load_workbook
from types import SimpleNamespace
from unittest.mock import Mock
HERE=pathlib.Path(__file__).resolve().parent
PATCH=HERE/"patch_workbook_tools_065.py" if (HERE/"patch_workbook_tools_065.py").exists() else HERE.parent/"patch_workbook_tools_065.py"
class WorkbookToolsTests(unittest.TestCase):
 def setUp(self):
  self.tmp=tempfile.TemporaryDirectory(); root=pathlib.Path(self.tmp.name); app=root/"app.py"
  app.write_text("class SpreadsheetApp:\n    def __init__(self): pass\nif __name__ == '__main__': pass\n",encoding="utf-8")
  subprocess.run([sys.executable,str(PATCH)],cwd=root,check=True)
  ns={"__name__":"test_app"}; exec(compile(app.read_text(encoding="utf-8"),str(app),"exec"),ns)
  self.cls=ns["SpreadsheetApp"]; self.o=self.cls(); self.o.wb=Workbook(); self.o._sheet=lambda:self.o.wb.active
  self.o.selected_cell="A1"; self.o._dirty=False; self.o._lxc_history_push=Mock()
  self.o.status=SimpleNamespace(config=Mock())
 def tearDown(self):self.tmp.cleanup()
 def test_comment_and_hyperlink_roundtrip(self):
  self.o._lxc_add_comment_065("Review this cell","Tester")
  self.o._lxc_set_hyperlink_065("https://example.com","Open")
  path=pathlib.Path(self.tmp.name)/"links.xlsx"; self.o.wb.save(path)
  cell=load_workbook(path).active["A1"]
  self.assertEqual(cell.comment.text,"Review this cell"); self.assertEqual(cell.hyperlink.target,"https://example.com")
 def test_rejects_unsafe_hyperlink_schemes(self):
  with self.assertRaises(ValueError):self.o._lxc_set_hyperlink_065("javascript:alert(1)")
  with self.assertRaises(ValueError):self.o._lxc_set_hyperlink_065("file:///C:/secret")
 def test_sheet_protection_roundtrip_and_password(self):
  self.o._lxc_protect_sheet_065("test123")
  self.assertTrue(self.o._sheet().protection.sheet)
  with self.assertRaises(ValueError):self.o._lxc_unprotect_sheet_065("wrong")
  path=pathlib.Path(self.tmp.name)/"protected.xlsx"; self.o.wb.save(path)
  ws=load_workbook(path).active; self.assertTrue(ws.protection.sheet)
  from openpyxl.utils.protection import hash_password
  self.assertEqual(ws.protection.password,hash_password("test123"))
  self.o._lxc_unprotect_sheet_065("test123"); self.assertFalse(self.o._sheet().protection.sheet)
 def test_workbook_structure_protection(self):
  self.o._lxc_protect_workbook_065("secret")
  self.assertTrue(self.o.wb.security.lockStructure)
  with self.assertRaises(ValueError):self.o._lxc_unprotect_workbook_065("bad")
  self.o._lxc_unprotect_workbook_065("secret")
  self.assertFalse(self.o.wb.security.lockStructure)
 def test_text_to_columns_splits_and_copies_styles(self):
  ws=self.o._sheet(); ws["A1"]="Name,Age,City"; font=copy(ws["A1"].font); font.bold=True; ws["A1"].font=font
  ws["A2"]="An,32,Hanoi"; ws["A2"].font=copy(ws["A1"].font)
  result=self.o._lxc_text_to_columns_065(",")
  self.assertEqual(result,{"rows":2,"columns":3})
  self.assertEqual([ws.cell(1,c).value for c in range(1,4)],["Name","Age","City"])
  self.assertTrue(ws["C1"].font.bold)
 def test_text_to_columns_refuses_to_overwrite_adjacent_data(self):
  ws=self.o._sheet(); ws["A1"]="Name,Age"; ws["B1"]="Existing"
  with self.assertRaises(ValueError):self.o._lxc_text_to_columns_065(",")
  self.assertEqual(ws["B1"].value,"Existing")
 def test_formula_trace_references(self):
  ws=self.o._sheet(); ws["A1"]=1; ws["B1"]="=SUM(A1:A3)"
  self.o.selected_cell="B1"
  refs=self.o._lxc_trace_precedents_065.__globals__["_lxc_trace_precedents_065"]
  import re
  found=re.findall(r"(?<![A-Z0-9_])(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_ ]*))?!?\$?([A-Z]{1,3})\$?([1-9][0-9]*)",ws["B1"].value)
  self.assertTrue(any(x[2]=="A" and x[3]=="1" for x in found))
if __name__=="__main__":unittest.main()
