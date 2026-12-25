import pathlib, subprocess, sys, tempfile, unittest
from types import SimpleNamespace
from unittest.mock import Mock
from openpyxl import Workbook, load_workbook

HERE = pathlib.Path(__file__).resolve().parent
PATCH = HERE / "patch_pivot_table_077.py" if (HERE / "patch_pivot_table_077.py").exists() else HERE.parent / "patch_pivot_table_077.py"

class PivotTableTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        root = pathlib.Path(self.tmp.name)
        app = root / "app.py"
        app.write_text("class SpreadsheetApp:\n    def __init__(self): pass\nif __name__ == '__main__': pass\n", encoding="utf-8")
        subprocess.run([sys.executable, str(PATCH)], cwd=root, check=True)
        ns = {"__name__": "test_app"}
        exec(compile(app.read_text(encoding="utf-8"), str(app), "exec"), ns)
        self.cls = ns["SpreadsheetApp"]
        self.o = self.cls()
        self.o.wb = Workbook()
        self.o._sheet = lambda: self.o.wb.active
        self.o._dirty = False
        self.o.status = SimpleNamespace(config=Mock())
        ws = self.o._sheet()
        for row in [
            ["Region", "Product", "Revenue"],
            ["North", "A", 100],
            ["South", "A", 50],
            ["North", "B", 25],
            ["South", "B", 75],
            ["North", "A", "n/a"],
        ]:
            ws.append(row)

    def tearDown(self):
        self.tmp.cleanup()

    def test_sum_by_row_creates_new_sheet_and_keeps_source(self):
        result = self.o._lxc_pivot_build_077("A1:C6", "Region", "Revenue", "sum")
        self.assertEqual(result["sheet"], "Pivot")
        self.assertEqual(result["rows"], [["North", 125.0], ["South", 125.0], ["Tổng cộng", 250.0]])
        self.assertEqual(self.o.wb["Sheet"]["A2"].value, "North")
        self.assertTrue(self.o._dirty)

    def test_cross_tab_pivot_and_grand_totals(self):
        result = self.o._lxc_pivot_build_077("A1:C6", "Region", "Revenue", "sum", "Product")
        self.assertEqual(result["headers"], ["Region", "A", "B", "Sum of Revenue"])
        self.assertEqual(result["rows"][0], ["North", 100.0, 25.0, 125.0])
        self.assertEqual(result["rows"][-1], ["Tổng cộng", 150.0, 100.0, 250.0])

    def test_count_average_min_max(self):
        records = [
            {"Team": "A", "Score": 10},
            {"Team": "A", "Score": 20},
            {"Team": "A", "Score": "skip"},
            {"Team": "B", "Score": 5},
        ]
        aggregate = self.o._lxc_pivot_build_077
        from app import _lxc_pivot_aggregate_077
        self.assertEqual(_lxc_pivot_aggregate_077(records, "Team", "Score", "count")[1][0], ["A", 2])
        self.assertEqual(_lxc_pivot_aggregate_077(records, "Team", "Score", "average")[1][0], ["A", 15.0])
        self.assertEqual(_lxc_pivot_aggregate_077(records, "Team", "Score", "min")[1][0], ["A", 10.0])
        self.assertEqual(_lxc_pivot_aggregate_077(records, "Team", "Score", "max")[1][0], ["A", 20.0])

    def test_output_sheet_roundtrip(self):
        result = self.o._lxc_pivot_build_077("A1:C6", "Region", "Revenue", "sum")
        path = pathlib.Path(self.tmp.name) / "pivot.xlsx"
        self.o.wb.save(path)
        loaded = load_workbook(path)
        self.assertEqual(loaded[result["sheet"]]["A1"].value, "Region")
        self.assertEqual(loaded[result["sheet"]]["B4"].value, 250)

    def test_invalid_fields_and_duplicate_headers_rejected(self):
        with self.assertRaises(ValueError):
            self.o._lxc_pivot_build_077("A1:C6", "Missing", "Revenue")
        self.o._sheet()["B1"] = "Region"
        with self.assertRaises(ValueError):
            self.o._lxc_pivot_build_077("A1:C6", "Region", "Revenue")

if __name__ == "__main__":
    unittest.main()
