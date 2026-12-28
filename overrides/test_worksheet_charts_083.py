import pathlib
import subprocess
import sys
import tempfile
import unittest
from openpyxl import Workbook
from openpyxl.chart import AreaChart, BarChart, LineChart, Reference

HERE = pathlib.Path(__file__).resolve().parent
PATCH = HERE / "patch_worksheet_charts_083.py" if (HERE / "patch_worksheet_charts_083.py").exists() else HERE.parent / "patch_worksheet_charts_083.py"

class Canvas:
    def __init__(self):
        self.calls = []
    def create_rectangle(self, *args, **kwargs): self.calls.append(("rectangle", args, kwargs))
    def create_text(self, *args, **kwargs): self.calls.append(("text", args, kwargs))
    def create_line(self, *args, **kwargs): self.calls.append(("line", args, kwargs))
    def create_oval(self, *args, **kwargs): self.calls.append(("oval", args, kwargs))
    def create_arc(self, *args, **kwargs): self.calls.append(("arc", args, kwargs))
    def create_polygon(self, *args, **kwargs): self.calls.append(("polygon", args, kwargs))
    def delete(self, *args, **kwargs): self.calls.append(("delete", args, kwargs))

class WorksheetChartRenderTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        root = pathlib.Path(self.tmp.name)
        app = root / "app.py"
        app.write_text(
            "class SpreadsheetApp:\n"
            "    def __init__(self): pass\n"
            "    def _lxc_grid_draw(self): self.grid_draw_called = True\n"
            "if __name__ == '__main__': pass\n",
            encoding="utf-8",
        )
        subprocess.run([sys.executable, str(PATCH)], cwd=root, check=True)
        ns = {"__name__": "test_app"}
        exec(compile(app.read_text(encoding="utf-8"), str(app), "exec"), ns)
        self.cls = ns["SpreadsheetApp"]
        self.obj = self.cls()
        self.wb = Workbook()
        self.ws = self.wb.active
        for row in [
            ["Month", "Revenue", "Cost"],
            ["Jan", 120, 60],
            ["Feb", 180, 90],
            ["Mar", 240, 110],
        ]:
            self.ws.append(row)

    def tearDown(self):
        self.tmp.cleanup()

    def make_chart(self, kind="bar"):
        chart = {"bar": BarChart, "line": LineChart, "area": AreaChart}[kind]()
        chart.add_data(Reference(self.ws, min_col=2, max_col=3, min_row=1, max_row=4), titles_from_data=True)
        chart.set_categories(Reference(self.ws, min_col=1, min_row=2, max_row=4))
        chart.width = 16
        chart.height = 8
        chart.title = "Doanh thu"
        self.ws.add_chart(chart, "E2")
        return chart

    def test_specs_extract_values_and_anchor(self):
        self.make_chart()
        specs = self.obj._lxc_chart_specs_083(self.ws, self.ws._charts)
        self.assertEqual(len(specs), 1)
        self.assertEqual(specs[0]["x"], 44 + 4 * 80)
        self.assertEqual(specs[0]["y"], 28 + 1 * 24)
        self.assertEqual(specs[0]["title"], "Doanh thu")
        self.assertEqual(specs[0]["series"][0]["values"], [120.0, 180.0, 240.0])
        self.assertEqual(specs[0]["series"][0]["categories"], ["Jan", "Feb", "Mar"])

    def test_canvas_draws_visible_chart_primitives(self):
        self.make_chart()
        canvas = Canvas()
        self.obj._lxc_chart_draw_083(canvas, self.ws, self.ws._charts)
        kinds = [call[0] for call in canvas.calls]
        self.assertIn("rectangle", kinds)
        self.assertIn("line", kinds)
        self.assertIn("text", kinds)

    def test_line_chart_is_identified_and_drawn(self):
        self.make_chart("line")
        specs = self.obj._lxc_chart_specs_083(self.ws, self.ws._charts)
        self.assertEqual(specs[0]["kind"], "line")
        canvas = Canvas()
        self.obj._lxc_chart_draw_083(canvas, self.ws, self.ws._charts)
        self.assertGreaterEqual(sum(1 for call in canvas.calls if call[0] == "oval"), 3)

    def test_area_chart_draws_filled_polygon(self):
        self.make_chart("area")
        canvas = Canvas()
        self.obj._lxc_chart_draw_083(canvas, self.ws, self.ws._charts)
        self.assertGreaterEqual(sum(1 for call in canvas.calls if call[0] == "polygon"), 1)

    def test_grid_draw_wrapper_keeps_existing_grid_and_adds_chart_layer(self):
        self.make_chart()
        self.obj.wb = self.wb
        self.obj.grid_canvas = Canvas()
        self.obj._sheet = lambda: self.ws
        self.obj._lxc_chart_draw_083 = None
        self.obj._lxc_grid_draw()
        self.assertTrue(self.obj.grid_draw_called)
        self.assertTrue(any(call[0] == "rectangle" for call in self.obj.grid_canvas.calls))
        self.assertTrue(any(call[0] == "delete" for call in self.obj.grid_canvas.calls))

if __name__ == "__main__":
    unittest.main()

# Focused regression: chart rendering and grid-layer integration.
