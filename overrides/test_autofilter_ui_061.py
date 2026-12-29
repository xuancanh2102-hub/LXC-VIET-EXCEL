import pathlib, subprocess, sys, tempfile, unittest
from types import SimpleNamespace
from unittest.mock import Mock
from openpyxl import Workbook
HERE=pathlib.Path(__file__).resolve().parent
PATCH=HERE/"patch_autofilter_ui_061.py" if (HERE/"patch_autofilter_ui_061.py").exists() else HERE.parent/"patch_autofilter_ui_061.py"
class AutoFilterTests(unittest.TestCase):
 def setUp(self):
  self.tmp=tempfile.TemporaryDirectory(); root=pathlib.Path(self.tmp.name); app=root/"app.py"
  app.write_text("class SpreadsheetApp:\n    def __init__(self): pass\nif __name__ == '__main__': pass\n",encoding="utf-8")
  subprocess.run([sys.executable,str(PATCH)],cwd=root,check=True)
  ns={"__name__":"test_app"}; exec(compile(app.read_text(encoding="utf-8"),str(app),"exec"),ns)
  self.o=ns["SpreadsheetApp"](); self.o.wb=Workbook(); self.o._sheet=lambda:self.o.wb.active
  self.o.current_sheet=self.o.wb.active.title; self.o.selected_cell="A1"; self.o._dirty=False
  self.o.status=SimpleNamespace(config=Mock())
 def tearDown(self): self.tmp.cleanup()
 def test_filter_hides_nonmatching_and_persists_criteria(self):
  ws=self.o._sheet()
  for row in [["City","Sales"],["Hanoi",10],["HCMC",20],["Hanoi",30]]: ws.append(row)
  hidden=self.o._lxc_filter_apply_061(1,4,1,2,1,["Hanoi"])
  self.assertEqual(hidden,1); self.assertTrue(ws.row_dimensions[3].hidden)
  self.assertFalse(ws.row_dimensions[2].hidden); self.assertFalse(ws.row_dimensions[4].hidden)
  self.assertEqual(ws.auto_filter.ref,"A1:B4")
  self.assertEqual(ws.auto_filter.filterColumn[0].colId,0)
 def test_clear_filter_unhides_filtered_rows_and_clears_metadata(self):
  ws=self.o._sheet()
  for row in [["City","Sales"],["Hanoi",10],["HCMC",20]]: ws.append(row)
  self.o._lxc_filter_apply_061(1,3,1,2,1,["Hanoi"])
  self.o._lxc_filter_clear_061()
  self.assertFalse(ws.row_dimensions[3].hidden); self.assertIsNone(ws.auto_filter.ref)
  self.assertEqual(len(ws.auto_filter.filterColumn),0)
 def test_combines_filters_across_columns(self):
  ws=self.o._sheet()
  for row in [["City","Sales"],["Hanoi",10],["HCMC",20],["Hanoi",30]]: ws.append(row)
  self.o._lxc_filter_apply_061(1,4,1,2,1,["Hanoi"])
  self.o._lxc_filter_apply_061(1,4,1,2,2,["10"])
  self.assertFalse(ws.row_dimensions[2].hidden)
  self.assertTrue(ws.row_dimensions[3].hidden)
  self.assertTrue(ws.row_dimensions[4].hidden)
  self.assertEqual({x.colId for x in ws.auto_filter.filterColumn},{0,1})
 def test_clear_filter_restores_rows_hidden_before_filter(self):
  ws=self.o._sheet()
  for row in [["City","Sales"],["Hanoi",10],["HCMC",20],["Hue",30]]: ws.append(row)
  ws.row_dimensions[4].hidden=True
  self.o._lxc_filter_apply_061(1,4,1,2,1,["Hanoi"])
  self.assertTrue(ws.row_dimensions[3].hidden)
  self.o._lxc_filter_clear_061()
  self.assertFalse(ws.row_dimensions[3].hidden)
  self.assertTrue(ws.row_dimensions[4].hidden)
 def test_filter_search_is_case_insensitive_and_matches_substrings(self):
  search=self.o._lxc_filter_search_values_061
  values=["Hanoi","Ho Chi Minh","Hue",""]
  self.assertEqual(search(values,"h"),["Hanoi","Ho Chi Minh"])
  self.assertEqual(search(values,"o"),["Ho Chi Minh"])
  self.assertEqual(search(values,""),values)
  self.assertEqual(search(values,"no-match"),[])
 def test_switching_filter_region_restores_previous_rows_and_metadata(self):
  ws=self.o._sheet()
  for row in [["City","Sales","Zone"],["Hanoi",10,"North"],["HCMC",20,"South"],["Hue",30,"Central"]]: ws.append(row)
  self.o._lxc_filter_apply_061(1,4,1,2,1,["Hanoi"])
  self.assertTrue(ws.row_dimensions[3].hidden)
  self.o._lxc_filter_apply_061(1,4,1,3,3,["North"])
  # The old Hanoi filter must be cleared; the new North filter keeps Hanoi visible.
  self.assertFalse(ws.row_dimensions[2].hidden)
  self.assertTrue(ws.row_dimensions[3].hidden)
  self.assertTrue(ws.row_dimensions[4].hidden)
  self.assertEqual(ws.auto_filter.ref,"A1:C4")
  self.assertEqual([item.colId for item in ws.auto_filter.filterColumn],[2])
 def test_switching_filter_sheet_clears_owned_metadata_on_previous_sheet(self):
  first=self.o._sheet()
  for row in [["City"],["Hanoi"],["HCMC"]]: first.append(row)
  self.o._lxc_filter_apply_061(1,3,1,1,1,["Hanoi"])
  second=self.o.wb.create_sheet("Other")
  for row in [["Type"],["Glass"],["Mirror"]]: second.append(row)
  self.o._sheet=lambda:second
  self.o._lxc_filter_apply_061(1,3,1,1,1,["Glass"])
  self.assertFalse(first.row_dimensions[3].hidden)
  self.assertIsNone(first.auto_filter.ref)
  self.assertEqual(len(first.auto_filter.filterColumn),0)
  self.assertEqual(second.auto_filter.ref,"A1:A3")
 def test_filter_restores_preexisting_native_autofilter_on_clear(self):
  ws=self.o._sheet()
  for row in [["City","Sales"],["Hanoi",10],["HCMC",20]]: ws.append(row)
  ws.auto_filter.ref="A1:B3"
  from openpyxl.worksheet.filters import FilterColumn, Filters
  ws.auto_filter.filterColumn=[FilterColumn(colId=1,filters=Filters(filter=["10"]))]
  self.o._lxc_filter_apply_061(1,3,1,2,1,["Hanoi"])
  self.o._lxc_filter_clear_061()
  self.assertEqual(ws.auto_filter.ref,"A1:B3")
  self.assertEqual(ws.auto_filter.filterColumn[0].colId,1)
 def test_filter_restores_preexisting_metadata_when_switching_region(self):
  ws=self.o._sheet()
  for row in [["City","Sales","Zone"],["Hanoi",10,"North"],["HCMC",20,"South"]]: ws.append(row)
  ws.auto_filter.ref="A1:C3"
  from openpyxl.worksheet.filters import FilterColumn, Filters
  ws.auto_filter.filterColumn=[FilterColumn(colId=2,filters=Filters(filter=["North"]))]
  self.o._lxc_filter_apply_061(1,3,1,2,1,["Hanoi"])
  self.o._lxc_filter_apply_061(1,3,1,3,3,["South"])
  self.assertEqual(ws.auto_filter.ref,"A1:C3")
  self.assertEqual([x.colId for x in ws.auto_filter.filterColumn],[2])
 def test_search_selection_update_preserves_values_hidden_by_query(self):
  update=self.o._lxc_filter_update_selection_061
  selected={"Hanoi","Hue"}
  result=update(selected,["Hanoi","Ho Chi Minh"],[1])
  self.assertEqual(result,{"Hue","Ho Chi Minh"})
  result=update(result,["Hue"],[])
  self.assertEqual(result,{"Ho Chi Minh"})
 def test_filter_rejects_empty_selection(self):
  ws=self.o._sheet()
  with self.assertRaises(ValueError): self.o._lxc_filter_apply_061(1,2,1,1,1,[])
 def test_restore_targets_original_sheet_after_switch(self):
  first=self.o._sheet()
  for row in [["City"],["Hanoi"],["HCMC"]]: first.append(row)
  self.o._lxc_filter_apply_061(1,3,1,1,1,["Hanoi"])
  self.assertTrue(first.row_dimensions[3].hidden)
  second=self.o.wb.create_sheet("Other")
  second.append(["Item"]); second.append(["Keep"])
  self.o._sheet=lambda:second
  self.o._lxc_filter_restore_061()
  self.assertFalse(first.row_dimensions[3].hidden)
  self.assertFalse(second.row_dimensions[2].hidden)
  self.assertIsNone(self.o._lxc_filter_ws_061)
 def test_clear_filter_targets_original_sheet_after_switch(self):
  first=self.o._sheet()
  for row in [["City"],["Hanoi"],["HCMC"]]: first.append(row)
  self.o._lxc_filter_apply_061(1,3,1,1,1,["Hanoi"])
  second=self.o.wb.create_sheet("Other")
  second.append(["Item"]); second.append(["Keep"])
  second.auto_filter.ref="A1:A2"
  self.o._sheet=lambda:second
  self.o._lxc_filter_clear_061()
  self.assertIsNone(first.auto_filter.ref)
  self.assertFalse(first.row_dimensions[3].hidden)
  self.assertEqual(second.auto_filter.ref,"A1:A2")
if __name__=="__main__": unittest.main()
