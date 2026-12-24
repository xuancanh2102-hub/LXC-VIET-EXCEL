import pathlib, subprocess, sys, tempfile, unittest
from types import SimpleNamespace
from unittest.mock import Mock
import openpyxl

HERE=pathlib.Path(__file__).resolve().parent
PATCH=HERE/"patch_ribbon_actions_060.py" if (HERE/"patch_ribbon_actions_060.py").exists() else HERE.parent/"patch_ribbon_actions_060.py"

class RibbonActionsTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory()
        root=pathlib.Path(self.tmp.name)
        app=root/"app.py"
        app.write_text("class SpreadsheetApp:\\n    def __init__(self):\\n        self._lxc_ribbon_commands_v049={'Trang đầu':[],'Chèn':[],'Bố trí trang':[],'Xem':[]}\\n    def _lxc_refresh_ribbon_bar_v049(self): pass\\nif __name__ == '__main__': pass\\n",encoding="utf-8")
        subprocess.run([sys.executable,str(PATCH)],cwd=root,check=True)
        ns={"__name__":"test_app"}
        exec(compile(app.read_text(encoding="utf-8"),str(app),"exec"),ns)
        self.o=ns["SpreadsheetApp"]()
        self.o.wb=openpyxl.Workbook()
        self.o.current_sheet=self.o.wb.active.title
        self.o.selected_cell="A1"
        self.o._lxc_selection_range_v048=(1,1,2,2)
        self.o._sheet=lambda:self.o.wb.active
        self.o._dirty=False
        self.o._lxc_history_push=Mock()
        self.o.status=SimpleNamespace(config=Mock())
        self.o._lxc_grid_render_sheet_v048=Mock()
    def tearDown(self): self.tmp.cleanup()
    def test_merge_and_unmerge_selection(self):
        self.assertTrue(self.o._lxc_merge_cells_060())
        self.assertIn("A1:B2", [str(x) for x in self.o._sheet().merged_cells.ranges])
        self.assertTrue(self.o._lxc_unmerge_cells_060())
        self.assertEqual(len(self.o._sheet().merged_cells.ranges),0)
    def test_clear_contents_preserves_style(self):
        c=self.o._sheet()["A1"]; c.value="data"; c.font=openpyxl.styles.Font(bold=True)
        self.o._lxc_clear_contents_060()
        self.assertIsNone(c.value); self.assertTrue(c.font.bold)
    def test_clear_formats_preserves_value(self):
        c=self.o._sheet()["A1"]; c.value=42; c.font=openpyxl.styles.Font(bold=True)
        self.o._lxc_clear_formats_060()
        self.assertEqual(c.value,42); self.assertFalse(c.font.bold)
    def test_hide_and_show_selected_rows_and_columns(self):
        self.o._lxc_set_row_hidden_060(True); self.assertTrue(self.o._sheet().row_dimensions[1].hidden)
        self.o._lxc_set_row_hidden_060(False); self.assertFalse(self.o._sheet().row_dimensions[1].hidden)
        self.o._lxc_set_column_hidden_060(True); self.assertTrue(self.o._sheet().column_dimensions["A"].hidden)
        self.o._lxc_set_column_hidden_060(False); self.assertFalse(self.o._sheet().column_dimensions["A"].hidden)
    def test_create_table_with_unique_headers_and_roundtrip(self):
        ws=self.o._sheet()
        ws.append(["Product name","Product name","Price"])
        ws.append(["A","B",12])
        self.o._lxc_selection_range_v048=(1,1,2,3)
        table=self.o._lxc_create_table_060()
        self.assertEqual(table.displayName,"LXC_Table")
        self.assertEqual([ws.cell(1,c).value for c in range(1,4)],["Product_name","Product_name_2","Price"])
        path=pathlib.Path(self.tmp.name)/"table.xlsx"
        self.o.wb.save(path)
        reopened=openpyxl.load_workbook(path)
        self.assertIn("LXC_Table",reopened.active.tables)
    def test_number_formats_cover_selection(self):
        self.o._lxc_apply_number_format_060("currency")
        self.assertIn("₫",self.o._sheet()["A1"].number_format)
        self.assertIn("₫",self.o._sheet()["B2"].number_format)
    def test_buttons_are_added_only_for_real_actions(self):
        labels={tab:[x[1] for x in items] for tab,items in self.o._lxc_ribbon_commands_v049.items()}
        self.assertIn("Gộp & căn giữa",labels["Trang đầu"])
        self.assertIn("Tạo bảng",labels["Chèn"])
        self.assertIn("Số thập phân",labels["Bố trí trang"])
        self.assertIn("Ẩn hàng",labels["Xem"])

if __name__=="__main__": unittest.main()
