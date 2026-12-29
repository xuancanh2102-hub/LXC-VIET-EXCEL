import os,tempfile,unittest
from types import SimpleNamespace
from openpyxl import Workbook,load_workbook
import app
class NameManagerTests(unittest.TestCase):
 def setUp(self): self.obj=SimpleNamespace(wb=Workbook(),_dirty=False)
 def test_workbook_name_create_and_persist(self):
  app._lxc_nm_add_056(self.obj,"Sales_Total","Sheet!$A$1:$A$4")
  with tempfile.TemporaryDirectory() as folder:
   path=os.path.join(folder,"names.xlsx"); self.obj.wb.save(path)
   loaded=load_workbook(path)
   self.assertEqual(loaded.defined_names["Sales_Total"].attr_text,"Sheet!$A$1:$A$4")
 def test_sheet_scope_can_reuse_name(self):
  app._lxc_nm_add_056(self.obj,"Rate","Sheet!$B$2","Workbook")
  app._lxc_nm_add_056(self.obj,"Rate","Sheet!$C$2","Sheet")
  self.assertIn("Rate",self.obj.wb.defined_names); self.assertIn("Rate",self.obj.wb["Sheet"].defined_names)
 def test_duplicate_rejected_and_replace_works(self):
  app._lxc_nm_add_056(self.obj,"TaxRate","Sheet!$A$1")
  with self.assertRaises(ValueError): app._lxc_nm_add_056(self.obj,"taxrate","Sheet!$A$2")
  app._lxc_nm_add_056(self.obj,"TaxRate","Sheet!$A$2",replace=True)
  self.assertEqual(self.obj.wb.defined_names["TaxRate"].attr_text,"Sheet!$A$2")
 def test_invalid_names_rejected(self):
  for name in ("","A 1","A1","_xlnm.Print_Area","R"):
   with self.subTest(name=name),self.assertRaises(ValueError): app._lxc_nm_validate_056(name)
 def test_delete_is_scoped(self):
  app._lxc_nm_add_056(self.obj,"Budget","Sheet!$A$1")
  app._lxc_nm_add_056(self.obj,"Budget","Sheet!$B$1","Sheet")
  app._lxc_nm_delete_056(self.obj,"Budget","Workbook")
  self.assertNotIn("Budget",self.obj.wb.defined_names); self.assertIn("Budget",self.obj.wb["Sheet"].defined_names)
 def test_sheet_scoped_name_survives_xlsx_roundtrip(self):
  app._lxc_nm_add_056(self.obj,"LocalRate","Sheet!$C$3","Sheet")
  with tempfile.TemporaryDirectory() as folder:
   path=os.path.join(folder,"sheet-name.xlsx"); self.obj.wb.save(path)
   loaded=load_workbook(path)
   self.assertEqual(loaded["Sheet"].defined_names["LocalRate"].attr_text,"Sheet!$C$3")
 def test_name_manager_menu_is_added_only_once(self):
  class Menu:
   def __init__(self): self.items=[]
   def index(self,where): return len(self.items)-1 if self.items else None
   def entrycget(self,index,key): return self.items[index].get(key,"")
   def add_separator(self): self.items.append({"label":""})
   def add_command(self,**kwargs): self.items.append(kwargs)
  menu=Menu()
  command=lambda:None
  self.assertTrue(app._lxc_nm_ensure_menu_056(menu,command))
  self.assertFalse(app._lxc_nm_ensure_menu_056(menu,command))
  self.assertFalse(app._lxc_nm_ensure_menu_056(menu,command))
  labels=[item.get("label","") for item in menu.items]
  self.assertEqual(labels.count("Name Manager / Quản lý vùng tên"),1)
  self.assertEqual(len(menu.items),2)
if __name__=="__main__": unittest.main()
