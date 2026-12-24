import pathlib,subprocess,sys,tempfile,unittest
from types import SimpleNamespace
from unittest.mock import Mock
from openpyxl import Workbook,load_workbook
HERE=pathlib.Path(__file__).resolve().parent
PATCH=HERE/"patch_chart_editor_063.py" if (HERE/"patch_chart_editor_063.py").exists() else HERE.parent/"patch_chart_editor_063.py"
class ChartEditorTests(unittest.TestCase):
 def setUp(self):
  self.tmp=tempfile.TemporaryDirectory(); root=pathlib.Path(self.tmp.name); app=root/"app.py"
  app.write_text("class SpreadsheetApp:\n    def __init__(self): pass\nif __name__ == '__main__': pass\n",encoding="utf-8")
  subprocess.run([sys.executable,str(PATCH)],cwd=root,check=True)
  ns={"__name__":"test_app"}; exec(compile(app.read_text(encoding="utf-8"),str(app),"exec"),ns)
  self.cls=ns["SpreadsheetApp"]; self.o=self.cls(); self.o.wb=Workbook(); self.o._sheet=lambda:self.o.wb.active
  self.o._dirty=False; self.o.status=SimpleNamespace(config=Mock()); self.o._lxc_history_push=Mock()
  for row in [["Month","Revenue","Cost"],["Jan",120,60],["Feb",180,90],["Mar",240,110]]: self.o._sheet().append(row)
 def tearDown(self): self.tmp.cleanup()
 def test_create_column_chart(self):
  ch=self.o._lxc_chart_create_063("A1:C4","column","Sales","Month","VND","E1")
  self.assertEqual(len(self.o._sheet()._charts),1); self.assertEqual(ch.type,"col")
  self.assertIsNotNone(ch.title)
 def test_create_pie_chart_requires_one_series(self):
  with self.assertRaises(ValueError): self.o._lxc_chart_create_063("A1:C4","pie")
  ch=self.o._lxc_chart_create_063("A1:B4","pie","Revenue")
  self.assertEqual(type(ch).__name__,"PieChart")
 def test_update_and_delete_chart(self):
  self.o._lxc_chart_create_063("A1:B4","line","Old")
  self.o._lxc_chart_update_063(0,title="Updated",style=12,width=20,height=10,anchor="G2")
  ch=self.o._sheet()._charts[0]
  self.assertIsNotNone(ch.title); self.assertEqual(ch.style,12); self.assertEqual(ch.anchor._from.col,6); self.assertEqual(ch.anchor._from.row,1)
  self.assertEqual(self.o._lxc_chart_delete_063(0),1); self.assertEqual(len(self.o._sheet()._charts),0)
 def test_chart_roundtrip_xlsx(self):
  self.o._lxc_chart_create_063("A1:B4","line","Revenue")
  path=pathlib.Path(self.tmp.name)/"charts.xlsx"; self.o.wb.save(path)
  loaded=load_workbook(path); self.assertEqual(len(loaded.active._charts),1)
  self.assertEqual(type(loaded.active._charts[0]).__name__,"LineChart")
if __name__=="__main__":unittest.main()
