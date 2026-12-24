import pathlib,subprocess,sys,tempfile,unittest
from openpyxl import Workbook,load_workbook
from openpyxl.worksheet.table import Table
from types import SimpleNamespace
from unittest.mock import Mock
HERE=pathlib.Path(__file__).resolve().parent
PATCH=HERE/"patch_table_manager_068.py" if (HERE/"patch_table_manager_068.py").exists() else HERE.parent/"patch_table_manager_068.py"
class TableManagerTests(unittest.TestCase):
 def setUp(self):
  self.tmp=tempfile.TemporaryDirectory();root=pathlib.Path(self.tmp.name);app=root/"app.py"
  app.write_text("class SpreadsheetApp:\n    def __init__(self): pass\nif __name__ == '__main__': pass\n",encoding="utf-8")
  subprocess.run([sys.executable,str(PATCH)],cwd=root,check=True)
  ns={"__name__":"test_app"};exec(compile(app.read_text(encoding="utf-8"),str(app),"exec"),ns)
  self.o=ns["SpreadsheetApp"]();self.o.wb=Workbook();self.o._sheet=lambda:self.o.wb.active
  self.o._dirty=False;self.o._lxc_history_push=Mock();self.o.status=SimpleNamespace(config=Mock())
  ws=self.o._sheet()
  for row in [["Name","Amount"],["A",10],["B",20]]:ws.append(row)
  ws.add_table(Table(displayName="SalesTable",ref="A1:B3"))
 def tearDown(self):self.tmp.cleanup()
 def test_style_persists_in_xlsx(self):
  self.o._lxc_table_set_style_068("SalesTable","TableStyleDark3",row_stripes=False,first_column=True)
  path=pathlib.Path(self.tmp.name)/"tables.xlsx";self.o.wb.save(path)
  table=load_workbook(path).active.tables["SalesTable"]
  self.assertEqual(table.tableStyleInfo.name,"TableStyleDark3")
  self.assertFalse(table.tableStyleInfo.showRowStripes);self.assertTrue(table.tableStyleInfo.showFirstColumn)
 def test_rename_and_delete_preserve_cell_values(self):
  self.o._lxc_table_rename_068("SalesTable","RevenueTable")
  self.assertIn("RevenueTable",self.o._sheet().tables)
  self.assertEqual(self.o._sheet()["B2"].value,10)
  self.assertTrue(self.o._lxc_table_delete_068("RevenueTable"))
  self.assertEqual(self.o._sheet()["B2"].value,10)
 def test_rejects_duplicate_and_invalid_names(self):
  with self.assertRaises(ValueError):self.o._lxc_table_rename_068("SalesTable","Bad Name")
  self.o._sheet().add_table(Table(displayName="OtherTable",ref="D1:E2"))
  with self.assertRaises(ValueError):self.o._lxc_table_rename_068("SalesTable","OtherTable")
if __name__=="__main__":unittest.main()
