import pathlib,subprocess,sys,tempfile,unittest
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
HERE=pathlib.Path(__file__).resolve().parent
PATCH=HERE/"patch_data_validation_input_067.py" if (HERE/"patch_data_validation_input_067.py").exists() else HERE.parent/"patch_data_validation_input_067.py"
class DataValidationInputTests(unittest.TestCase):
 def setUp(self):
  self.tmp=tempfile.TemporaryDirectory(); root=pathlib.Path(self.tmp.name); app=root/"app.py"
  app.write_text("class SpreadsheetApp:\n    def __init__(self): pass\nif __name__ == '__main__': pass\n",encoding="utf-8")
  subprocess.run([sys.executable,str(PATCH)],cwd=root,check=True)
  ns={"__name__":"test_app"}; exec(compile(app.read_text(encoding="utf-8"),str(app),"exec"),ns)
  self.o=ns["SpreadsheetApp"]();self.o.wb=Workbook();self.o._sheet=lambda:self.o.wb.active
  self.o.selected_cell="B2"
 def tearDown(self):self.tmp.cleanup()
 def test_list_validation_values_and_invalid_entry(self):
  ws=self.o._sheet();dv=DataValidation(type="list",formula1='"Red,Green,Blue"',allow_blank=True,showErrorMessage=True)
  ws.add_data_validation(dv);dv.add("B2")
  self.assertEqual(self.o._lxc_validation_list_values_067(dv),["Red","Green","Blue"])
  self.assertEqual(self.o._lxc_validate_cell_input_067("B2","Green"),(True,""))
  valid,msg=self.o._lxc_validate_cell_input_067("B2","Yellow")
  self.assertFalse(valid);self.assertTrue(msg)
 def test_numeric_between_validation(self):
  ws=self.o._sheet();dv=DataValidation(type="whole",operator="between",formula1="1",formula2="10",showErrorMessage=True)
  ws.add_data_validation(dv);dv.add("A1")
  self.assertTrue(self.o._lxc_validate_cell_input_067("A1","5")[0])
  self.assertFalse(self.o._lxc_validate_cell_input_067("A1","11")[0])
  self.assertFalse(self.o._lxc_validate_cell_input_067("A1","5.5")[0])
 def test_text_length_and_allow_blank(self):
  ws=self.o._sheet();dv=DataValidation(type="textLength",operator="lessThanOrEqual",formula1="4",showErrorMessage=True,allow_blank=True)
  ws.add_data_validation(dv);dv.add("A1")
  self.assertTrue(self.o._lxc_validate_cell_input_067("A1","1234")[0])
  self.assertFalse(self.o._lxc_validate_cell_input_067("A1","12345")[0])
  self.assertTrue(self.o._lxc_validate_cell_input_067("A1","")[0])
 def test_named_range_list_validation(self):
  ws=self.o._sheet();ws["F1"]="North";ws["F2"]="South"
  from openpyxl.workbook.defined_name import DefinedName
  self.o.wb.defined_names.add(DefinedName("Regions",attr_text="'Sheet'!$F$1:$F$2"))
  dv=DataValidation(type="list",formula1="=Regions",showErrorMessage=True)
  ws.add_data_validation(dv);dv.add("C3")
  self.assertEqual(self.o._lxc_validation_list_values_067(dv),["North","South"])
  self.assertTrue(self.o._lxc_validate_cell_input_067("C3","South")[0])
 def test_decimal_greater_than_and_error_alert_disabled(self):
  ws=self.o._sheet()
  dv=DataValidation(type="decimal",operator="greaterThan",formula1="1.5",showErrorMessage=True)
  ws.add_data_validation(dv);dv.add("A2")
  self.assertTrue(self.o._lxc_validate_cell_input_067("A2","1.6")[0])
  self.assertFalse(self.o._lxc_validate_cell_input_067("A2","1.5")[0])
  dv.showErrorMessage=False
  self.assertTrue(self.o._lxc_validate_cell_input_067("A2","1.5")[0])
 def test_date_validation_accepts_iso_date_and_rejects_outside_range(self):
  ws=self.o._sheet()
  dv=DataValidation(type="date",operator="between",formula1="2026-01-01",formula2="2026-12-31",showErrorMessage=True)
  ws.add_data_validation(dv);dv.add("D4")
  self.assertTrue(self.o._lxc_validate_cell_input_067("D4","2026-06-15")[0])
  self.assertFalse(self.o._lxc_validate_cell_input_067("D4","2027-01-01")[0])
 def test_range_based_list_validation(self):
  ws=self.o._sheet();ws["D1"]="One";ws["D2"]="Two"
  dv=DataValidation(type="list",formula1="=$D$1:$D$2",showErrorMessage=True);ws.add_data_validation(dv);dv.add("B1")
  self.assertEqual(self.o._lxc_validation_list_values_067(dv),["One","Two"])
  self.assertTrue(self.o._lxc_validate_cell_input_067("B1","Two")[0])
if __name__=="__main__":unittest.main()
