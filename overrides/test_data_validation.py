import os,tempfile,unittest
from types import SimpleNamespace
from openpyxl import Workbook,load_workbook
import app

class DataValidationManagerTests(unittest.TestCase):
 def setUp(self):
  self.obj=SimpleNamespace(wb=Workbook(),current_sheet="Sheet",_dirty=False)
  self.obj._sheet=lambda:self.obj.wb[self.obj.current_sheet]
 def test_list_rule_persists_after_xlsx_roundtrip(self):
  app._lxc_dv_add_057(self.obj,"B2:B20","list",'"Red,Blue"')
  with tempfile.TemporaryDirectory() as d:
   p=os.path.join(d,"validation.xlsx");self.obj.wb.save(p)
   ws=load_workbook(p).active
   self.assertEqual(len(ws.data_validations.dataValidation),1)
   dv=ws.data_validations.dataValidation[0]
   self.assertEqual(dv.type,"list");self.assertEqual(str(dv.sqref),"B2:B20")
   self.assertEqual(dv.formula1,'"Red,Blue"')
 def test_range_source_and_numeric_between(self):
  app._lxc_dv_add_057(self.obj,"C2:C10","list","=Lists!$A$1:$A$5")
  app._lxc_dv_add_057(self.obj,"D2:D10","whole","1","100","between")
  rules=self.obj.wb.active.data_validations.dataValidation
  self.assertEqual(rules[0].formula1,"=Lists!$A$1:$A$5")
  self.assertEqual(rules[1].operator,"between")
  self.assertEqual(rules[1].formula2,"100")
 def test_custom_formula_requires_equals(self):
  with self.assertRaises(ValueError):
   app._lxc_dv_add_057(self.obj,"A1:A3","custom","A1>0")
 def test_between_requires_second_bound(self):
  with self.assertRaises(ValueError):
   app._lxc_dv_add_057(self.obj,"A1:A3","decimal","1",None,"between")
 def test_inline_list_limit_and_type(self):
  with self.assertRaises(ValueError):
   app._lxc_dv_add_057(self.obj,"A1","list",'"'+("x"*256)+'"')
  with self.assertRaises(ValueError):
   app._lxc_dv_add_057(self.obj,"A1","unknown","1")
 def test_remove_exact_range_rule(self):
  app._lxc_dv_add_057(self.obj,"A1:A4","list",'"A,B"')
  self.assertEqual(app._lxc_dv_remove_057(self.obj,"A1:A4"),1)
  self.assertEqual(len(self.obj.wb.active.data_validations.dataValidation),0)
 def test_dirty_flag_is_set(self):
  app._lxc_dv_add_057(self.obj,"A1","whole","1")
  self.assertTrue(self.obj._dirty)

if __name__=="__main__":unittest.main()
