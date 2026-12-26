import pathlib
import subprocess
import sys
import tempfile
import unittest

from openpyxl import Workbook, load_workbook
from types import SimpleNamespace
from unittest.mock import Mock

HERE = pathlib.Path(__file__).resolve().parent
PATCH = HERE / "patch_pivot_chart_082.py" if (HERE / "patch_pivot_chart_082.py").exists() else HERE.parent / "patch_pivot_chart_082.py"

class PivotChart082Tests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        root = pathlib.Path(self.tmp.name)
        app = root / "app.py"
        app.write_text(
            "class SpreadsheetApp:\n"
            "    def __init__(self):\n"
            "        self._lxc_ribbon_commands_v049 = {'Chèn': []}\n"
            "        self.wb = None\n"
            "        self.status = type('Status', (), {'config': lambda *a, **k: None})()\n"
            "        self._dirty = False\n"
            "    def _lxc_refresh_ribbon_bar_v049(self): pass\n"
            "LXC_PIVOT_TABLE_077 = True\n"
            "LXC_CHART_EDITOR_063 = True\n"
            "if __name__ == '__main__': pass\n",
            encoding="utf-8",
        )
        subprocess.run([sys.executable, str(PATCH)], cwd=root, check=True)
        ns = {"__name__": "test_app"}
        exec(compile(app.read_text(encoding="utf-8"), str(app), "exec"), ns)
        self.cls = ns["SpreadsheetApp"]
        self.app = self.cls()
        self.app.wb = Workbook()
        self.app.status = SimpleNamespace(config=Mock())
        self.app.wb.active.title = "Pivot"
        ws = self.app.wb.active
        for row in [
            ["Region", "2025", "2026"],
            ["North", 100, 120],
            ["South", 80, 90],
            ["West", 40, 60],
            ["Tổng cộng", 220, 270],
        ]:
            ws.append(row)

    def tearDown(self):
        self.tmp.cleanup()

    def test_creates_multiseries_column_chart_and_excludes_grand_total(self):
        result = self.app._lxc_pivot_chart_create_082("Pivot", "column", "Revenue", "G2")
        self.assertEqual(result, {"sheet": "Pivot", "chart_type": "column", "anchor": "G2", "series": 2, "categories": 3})
        chart = self.app.wb["Pivot"]._charts[0]
        self.assertEqual(len(chart.ser), 2)
        self.assertEqual(self.app.wb["Pivot"].max_row, 5)
        self.assertTrue(self.app._dirty)

    def test_chart_survives_xlsx_roundtrip(self):
        self.app._lxc_pivot_chart_create_082("Pivot", "line", "Trend", "G2")
        path = pathlib.Path(self.tmp.name) / "pivot_chart.xlsx"
        self.app.wb.save(path)
        loaded = load_workbook(path)
        self.assertEqual(len(loaded["Pivot"]._charts), 1)
        self.assertEqual(len(loaded["Pivot"]._charts[0].ser), 2)

    def test_rejects_missing_sheet_and_missing_numeric_data(self):
        with self.assertRaises(ValueError):
            self.app._lxc_pivot_chart_create_082("Missing")
        ws = self.app.wb.create_sheet("TextOnly")
        ws.append(["Name", "Label"])
        ws.append(["A", "x"])
        ws.append(["B", "y"])
        with self.assertRaises(ValueError):
            self.app._lxc_pivot_chart_create_082("TextOnly")

    def test_pie_requires_single_numeric_series(self):
        with self.assertRaises(ValueError):
            self.app._lxc_pivot_chart_create_082("Pivot", "pie")

    def test_ribbon_command_is_registered(self):
        self.assertIn("Biểu đồ Pivot", [item[1] for item in self.app._lxc_ribbon_commands_v049["Chèn"]])

if __name__ == "__main__":
    unittest.main()
