import pathlib,subprocess,sys,tempfile,unittest
from openpyxl import Workbook
from types import SimpleNamespace
from unittest.mock import Mock
HERE=pathlib.Path(__file__).resolve().parent
PATCH=HERE/"patch_goal_seek_066.py" if (HERE/"patch_goal_seek_066.py").exists() else HERE.parent/"patch_goal_seek_066.py"
class GoalSeekTests(unittest.TestCase):
 def setUp(self):
  self.tmp=tempfile.TemporaryDirectory(); root=pathlib.Path(self.tmp.name); app=root/"app.py"
  app.write_text("class SpreadsheetApp:\n    def __init__(self): pass\nif __name__ == '__main__': pass\n",encoding="utf-8")
  subprocess.run([sys.executable,str(PATCH)],cwd=root,check=True)
  ns={"__name__":"test_app"}
  exec("def safe_eval_formula(expr, values):\n    import re\n    body=expr[1:]\n    for ref,value in sorted(values.items(),key=lambda x:-len(x[0])):\n        body=re.sub(r'(?<![A-Z0-9_])'+ref+r'(?![A-Z0-9_])',str(value),body)\n    return eval(body,{'__builtins__':{}},{})\n"+app.read_text(encoding="utf-8"),ns)
  self.cls=ns["SpreadsheetApp"];self.o=self.cls();self.o.wb=Workbook();self.o._sheet=lambda:self.o.wb.active
  self.o._dirty=False;self.o._lxc_history_push=Mock();self.o.status=SimpleNamespace(config=Mock())
 def tearDown(self):self.tmp.cleanup()
 def test_linear_goal_seek(self):
  ws=self.o._sheet();ws["A1"]=1;ws["B1"]="=A1*2"
  result=self.o._lxc_goal_seek_066("B1",10,"A1")
  self.assertAlmostEqual(ws["A1"].value,5,places=5);self.assertAlmostEqual(result["value"],5,places=5)
 def test_nonlinear_goal_seek(self):
  ws=self.o._sheet();ws["A1"]=1;ws["B1"]="=A1*A1"
  result=self.o._lxc_goal_seek_066("B1",25,"A1")
  self.assertAlmostEqual(result["value"],5,places=5)
 def test_requires_formula_target(self):
  ws=self.o._sheet();ws["A1"]=2;ws["B1"]=4
  with self.assertRaises(ValueError):self.o._lxc_goal_seek_066("B1",10,"A1")
 def test_nonconvergence_does_not_change_input(self):
  ws=self.o._sheet();ws["A1"]=1;ws["B1"]="=A1*A1"
  with self.assertRaises(ValueError):self.o._lxc_goal_seek_066("B1",-1,"A1",max_iterations=4)
  self.assertEqual(ws["A1"].value,1)
if __name__=="__main__":unittest.main()
