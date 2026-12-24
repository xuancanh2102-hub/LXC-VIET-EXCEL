import pathlib, subprocess, sys, tempfile, unittest
from openpyxl import Workbook,load_workbook
from types import SimpleNamespace
from unittest.mock import Mock
HERE=pathlib.Path(__file__).resolve().parent
PATCH=HERE/"patch_conditional_formatting_062.py" if (HERE/"patch_conditional_formatting_062.py").exists() else HERE.parent/"patch_conditional_formatting_062.py"
class ConditionalFormattingTests(unittest.TestCase):
 def setUp(self):
  self.tmp=tempfile.TemporaryDirectory(); root=pathlib.Path(self.tmp.name); app=root/"app.py"
  app.write_text("class SpreadsheetApp:\n    def __init__(self): pass\nif __name__ == '__main__': pass\n",encoding="utf-8")
  subprocess.run([sys.executable,str(PATCH)],cwd=root,check=True)
  ns={"__name__":"test_app"}; exec(compile(app.read_text(encoding="utf-8"),str(app),"exec"),ns)
  self.cls=ns["SpreadsheetApp"]; self.o=self.cls(); self.o.wb=Workbook(); self.o._sheet=lambda:self.o.wb.active
  self.o.current_sheet="Sheet"; self.o.selected_cell="A1"; self.o._dirty=False
  self.o.status=SimpleNamespace(config=Mock()); self.o._lxc_history_push=Mock()
 def tearDown(self): self.tmp.cleanup()
 def test_rule_adds_native_xlsx_conditional_formatting(self):
  ws=self.o._sheet(); ws["A1"]=15
  self.o._lxc_cf_add_rule_062("A1:A10","greaterThan","10","C6EFCE","006100")
  self.assertEqual(len(ws.conditional_formatting),1)
  cf=next(iter(ws.conditional_formatting)); rule=ws.conditional_formatting[cf][0]
  self.assertEqual(rule.type,"cellIs"); self.assertEqual(rule.operator,"greaterThan")
  self.assertEqual(rule.formula,["10"])
 def test_rule_roundtrips_through_xlsx(self):
  ws=self.o._sheet(); ws["A1"]=15
  self.o._lxc_cf_add_rule_062("A1:A10","between",["10","20"],"FFEB9C","9C6500")
  path=pathlib.Path(self.tmp.name)/"cf.xlsx"; self.o.wb.save(path)
  loaded=load_workbook(path); cf=next(iter(loaded.active.conditional_formatting))
  rule=loaded.active.conditional_formatting[cf][0]
  self.assertEqual(rule.operator,"between"); self.assertEqual(rule.formula,["10","20"])
 def test_rule_evaluation_operators(self):
  fn=self.cls._lxc_cf_add_rule_062.__globals__["_lxc_cf_matches_062"]
  self.assertTrue(fn(15,"greaterThan",["10"]))
  self.assertTrue(fn(10,"between",["10","20"]))
  self.assertTrue(fn(25,"notBetween",["10","20"]))
  self.assertFalse(fn(5,"greaterThan",["10"]))
 def test_preview_styles_are_temporary_not_saved_into_base_cell_style(self):
  ws=self.o._sheet(); ws["A1"]=15
  self.o._lxc_cf_add_rule_062("A1:A1","greaterThan","10","C6EFCE")
  original=ws["A1"].fill.fgColor.rgb
  observed=[]
  self.o._lxc_original_cf_grid_draw_062=lambda:observed.append(ws["A1"].fill.fgColor.rgb)
  self.o._lxc_cf_grid_draw_062()
  self.assertTrue(observed); self.assertNotEqual(observed[0],original)
  self.assertEqual(ws["A1"].fill.fgColor.rgb,original)
 def test_clear_rules(self):
  ws=self.o._sheet(); self.o._lxc_cf_add_rule_062("A1:A5","greaterThan","10","C6EFCE")
  self.o._lxc_cf_clear_062()
  self.assertEqual(len(ws.conditional_formatting),0)
if __name__=="__main__": unittest.main()
