import pathlib, subprocess, sys, tempfile, unittest
from types import SimpleNamespace
from unittest.mock import Mock
from openpyxl import Workbook, load_workbook

HERE = pathlib.Path(__file__).resolve().parent
PATCH = HERE / "patch_data_model_081.py" if (HERE / "patch_data_model_081.py").exists() else HERE.parent / "patch_data_model_081.py"

class DataModelTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        root = pathlib.Path(self.tmp.name)
        app = root / "app.py"
        app.write_text(
            "class SpreadsheetApp:\n"
            "    def __init__(self):\n"
            "        self._lxc_ribbon_commands_v049 = {'Dữ liệu': []}\n"
            "        self._lxc_refresh_ribbon_bar_v049 = lambda: None\n"
            "if __name__ == '__main__': pass\n", encoding="utf-8")
        app.write_text(app.read_text(encoding="utf-8").replace(
            "if __name__ == '__main__': pass",
            "# LXC_QUERY_COMBINE_UI_080\nif __name__ == '__main__': pass"), encoding="utf-8")
        subprocess.run([sys.executable, str(PATCH)], cwd=root, check=True, capture_output=True, text=True)
        ns = {"__name__": "test_app"}
        exec(compile(app.read_text(encoding="utf-8"), str(app), "exec"), ns)
        self.ns, self.cls = ns, ns["SpreadsheetApp"]
        self.o = self.cls()
        self.o.wb = Workbook()
        self.o.current_sheet = "Products"
        self.o._dirty = False
        self.o.status = SimpleNamespace(config=Mock())
        dim = self.o.wb.active
        dim.title = "Products"
        for row in [["ProductID","ProductName"],[1,"Glass A"],[2,"Glass B"],[3,"Glass C"]]:
            dim.append(row)
        fact = self.o.wb.create_sheet("Orders")
        for row in [["OrderID","ProductID","Amount"],[10,1,100],[11,1,50],[12,2,75],[13,3,25]]:
            fact.append(row)

    def tearDown(self):
        self.tmp.cleanup()

    def define(self):
        return self.o._lxc_model_define_081("Products","ProductID","Orders","ProductID")

    def test_define_persists_hidden_relationship_metadata(self):
        rel = self.define()
        self.assertEqual(rel["cardinality"], "one_to_many")
        self.assertIn("_LXC_DATA_MODEL", self.o.wb.sheetnames)
        self.assertEqual(self.o.wb["_LXC_DATA_MODEL"].sheet_state, "hidden")
        self.assertEqual(len(self.ns["_lxc_model_load_081"](self.o)), 1)

    def test_validate_clean_one_to_many_relationship(self):
        report = self.o._lxc_model_validate_081(self.define())
        self.assertTrue(report["valid"])
        self.assertEqual(report["dimension_rows"], 3)
        self.assertEqual(report["fact_rows"], 4)

    def test_detect_duplicate_dimension_keys_and_orphans(self):
        self.o.wb["Products"].append([1,"Duplicate"])
        self.o.wb["Orders"].append([14,99,10])
        report = self.o._lxc_model_validate_081(self.define())
        self.assertFalse(report["valid"])
        self.assertEqual(len(report["duplicate_dimension_keys"]), 1)
        self.assertEqual(len(report["orphan_fact_rows"]), 1)

    def test_detect_blank_fact_foreign_keys(self):
        self.o.wb["Orders"].append([15,None,5])
        report = self.o._lxc_model_validate_081(self.define())
        self.assertEqual(report["blank_fact_rows"], [6])

    def test_reject_same_sheet_and_missing_key(self):
        with self.assertRaises(ValueError):
            self.o._lxc_model_define_081("Products","ProductID","Products","ProductID")
        with self.assertRaises(ValueError):
            self.o._lxc_model_define_081("Products","Missing","Orders","ProductID")

    def test_summarize_across_relationship_and_preserve_sources(self):
        rel = self.define()
        result = self.o._lxc_model_summarize_081(rel,"ProductName","Amount","sum","SalesByProduct")
        self.assertEqual(result["rows"], 3)
        self.assertEqual(self.o.wb["SalesByProduct"]["A2"].value, "Glass A")
        self.assertEqual(self.o.wb["SalesByProduct"]["B2"].value, 150)
        self.assertEqual(self.o.wb["Orders"]["C2"].value, 100)
        self.assertEqual(self.o.current_sheet, "SalesByProduct")

    def test_block_summary_when_relationship_integrity_fails(self):
        rel = self.define()
        self.o.wb["Orders"].append([99,777,10])
        with self.assertRaises(ValueError):
            self.o._lxc_model_summarize_081(rel,"ProductName","Amount")

    def test_summary_xlsx_roundtrip(self):
        rel = self.define()
        result = self.o._lxc_model_summarize_081(rel,"ProductName","Amount","sum","Sales")
        path = pathlib.Path(self.tmp.name) / "model.xlsx"
        self.o.wb.save(path)
        wb = load_workbook(path)
        self.assertEqual(wb[result["sheet"]]["B3"].value, 75)
        self.assertEqual(wb["_LXC_DATA_MODEL"].sheet_state, "hidden")

    def test_init_registers_data_model_ribbon_command(self):
        obj = self.cls()
        labels = [item[1] for item in obj._lxc_ribbon_commands_v049["Dữ liệu"]]
        self.assertIn("Data Model", labels)

if __name__ == "__main__":
    unittest.main()
