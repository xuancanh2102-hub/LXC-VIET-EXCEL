import pathlib, subprocess, sys, tempfile, unittest
from types import SimpleNamespace
from unittest.mock import Mock
from openpyxl import Workbook, load_workbook

HERE = pathlib.Path(__file__).resolve().parent
PATCH = HERE / "patch_data_query_079.py" if (HERE / "patch_data_query_079.py").exists() else HERE.parent / "patch_data_query_079.py"

class LXCQueryTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        root = pathlib.Path(self.tmp.name)
        app = root / "app.py"
        app.write_text("class SpreadsheetApp:\n    def __init__(self): pass\nif __name__ == '__main__': pass\n", encoding="utf-8")
        subprocess.run([sys.executable, str(PATCH)], cwd=root, check=True, capture_output=True, text=True)
        ns = {"__name__": "test_app"}
        exec(compile(app.read_text(encoding="utf-8"), str(app), "exec"), ns)
        self.ns = ns
        self.cls = ns["SpreadsheetApp"]
        self.o = self.cls()
        self.o.wb = Workbook()
        self.o.current_sheet = "Sheet"
        self.o._sheet = lambda: self.o.wb[self.o.current_sheet]
        self.o._dirty = False
        self.o.status = SimpleNamespace(config=Mock())
        self.o._lxc_grid_render_sheet_v048 = Mock()
        self.o._lxc_refresh_sheet_tabs_v048 = Mock()
        ws = self.o._sheet()
        for row in [
            ["Region", "Product", "Revenue", "Status"],
            ["North", "A", 100, "Open"],
            ["South", "A", 50, "Closed"],
            ["North", "B", 25, "Open"],
            ["South", "B", 75, "Open"],
            ["North", "A", 100, "Open"],
        ]:
            ws.append(row)

    def tearDown(self):
        self.tmp.cleanup()

    def transform(self, spec):
        return self.ns["_lxc_query_transform_079"](
            ["Region", "Product", "Revenue", "Status"],
            [["North", "A", 100, "Open"], ["South", "A", 50, "Closed"],
             ["North", "B", 25, "Open"], ["South", "B", 75, "Open"],
             ["North", "A", 100, "Open"]], spec)

    def test_numeric_filter_and_output_stats(self):
        headers, rows, stats = self.transform({"filter": {"field": "Revenue", "op": "greater_equal", "value": "75"}})
        self.assertEqual(len(rows), 3)
        self.assertEqual(stats["filtered_rows"], 2)

    def test_text_contains_is_case_insensitive(self):
        _, rows, _ = self.transform({"filter": {"field": "Status", "op": "contains", "value": "pen"}})
        self.assertEqual(len(rows), 4)

    def test_select_columns(self):
        headers, rows, _ = self.transform({"select_columns": "Product, Revenue"})
        self.assertEqual(headers, ["Product", "Revenue"])
        self.assertEqual(rows[0], ["A", 100])

    def test_deduplicate_keeps_first_occurrence(self):
        _, rows, stats = self.transform({"dedupe": "Region, Product"})
        self.assertEqual(len(rows), 4)
        self.assertEqual(stats["filtered_rows"], 1)

    def test_sort_numeric_descending(self):
        _, rows, _ = self.transform({"sort_field": "Revenue", "sort_order": "desc"})
        self.assertEqual([r[2] for r in rows], [100, 100, 75, 50, 25])

    def test_group_sum_and_count(self):
        headers, rows, _ = self.transform({"group_by": "Region", "value_field": "Revenue", "aggregation": "sum"})
        self.assertEqual(headers, ["Region", "Sum of Revenue"])
        self.assertEqual(rows, [["North", 225.0], ["South", 125.0]])
        _, counts, _ = self.transform({"group_by": "Region", "value_field": "Product", "aggregation": "count"})
        self.assertEqual(counts, [["North", 3], ["South", 2]])

    def test_group_average_min_max(self):
        _, avg, _ = self.transform({"group_by": "Region", "value_field": "Revenue", "aggregation": "average"})
        self.assertEqual(avg[0][1], 75.0)
        _, mins, _ = self.transform({"group_by": "Region", "value_field": "Revenue", "aggregation": "min"})
        self.assertEqual(mins[0][1], 25.0)
        _, maxs, _ = self.transform({"group_by": "Region", "value_field": "Revenue", "aggregation": "max"})
        self.assertEqual(maxs[0][1], 100.0)

    def test_rejects_duplicate_headers_and_unknown_fields(self):
        transform = self.ns["_lxc_query_transform_079"]
        with self.assertRaises(ValueError):
            transform(["A", "A"], [[1, 2]], {})
        with self.assertRaises(ValueError):
            self.transform({"sort_field": "Missing"})

    def test_run_saves_query_and_refreshes_without_touching_source(self):
        result = self.o._lxc_query_run_079("A1:D6", {"filter": {"field": "Status", "op": "equals", "value": "Open"},
                                                      "select_columns": "Region, Revenue"}, "OpenOrders")
        self.assertEqual(result["stats"]["output_rows"], 4)
        self.assertIn("_LXC_QUERY_DEFS", self.o.wb.sheetnames)
        self.assertEqual(self.o.wb["_LXC_QUERY_DEFS"].sheet_state, "hidden")
        self.o.wb["Sheet"]["C2"] = 200
        refreshed = self.o._lxc_query_refresh_079("OpenOrders")
        self.assertEqual(refreshed["rows"][0], ["North", 200])
        self.assertEqual(self.o.wb["Sheet"]["C2"].value, 200)
        self.assertTrue(self.o._dirty)
        self.assertEqual(self.o.current_sheet, "OpenOrders")
        self.o._lxc_grid_render_sheet_v048.assert_called()

    def test_existing_sheet_named_query_is_never_overwritten(self):
        existing = self.o.wb.create_sheet("Query")
        existing["A1"] = "KEEP ME"
        result = self.o._lxc_query_run_079("A1:D6", {"select_columns": "Region"}, "Query")
        self.assertEqual(existing["A1"].value, "KEEP ME")
        self.assertNotEqual(result["sheet"], "Query")
        self.assertIn(result["sheet"], self.o.wb.sheetnames)

    def test_dialog_is_bound_to_application_class(self):
        self.assertTrue(callable(getattr(self.cls, "_lxc_query_dialog_079", None)))

    def test_output_roundtrip(self):
        result = self.o._lxc_query_run_079("A1:D6", {"select_columns": "Region, Product"}, "Extract")
        path = pathlib.Path(self.tmp.name) / "query.xlsx"
        self.o.wb.save(path)
        loaded = load_workbook(path)
        self.assertEqual(loaded[result["sheet"]]["A1"].value, "Region")
        self.assertEqual(loaded["_LXC_QUERY_DEFS"].sheet_state, "hidden")

    def test_append_aligns_columns_by_name(self):
        fn = self.ns["_lxc_query_combine_data_079"]
        headers, rows, stats = fn(["ID", "Name"], [[1, "A"]], ["Name", "City"], [["B", "Hanoi"]], "append")
        self.assertEqual(headers, ["ID", "Name", "City"])
        self.assertEqual(rows, [[1, "A", None], [None, "B", "Hanoi"]])
        self.assertEqual(stats["output_rows"], 2)

    def test_inner_merge_matches_case_insensitive_keys(self):
        fn = self.ns["_lxc_query_combine_data_079"]
        headers, rows, _ = fn(["ID", "Name"], [[1, "A"], [2, "B"]], ["id", "City"], [[1, "Hanoi"], [3, "Hue"]], "merge", ["ID"], "inner")
        self.assertEqual(headers, ["ID", "Name", "City"])
        self.assertEqual(rows, [[1, "A", "Hanoi"]])

    def test_left_merge_keeps_unmatched_left_rows(self):
        fn = self.ns["_lxc_query_combine_data_079"]
        _, rows, _ = fn(["ID", "A"], [[1, "x"], [2, "y"]], ["ID", "B"], [[1, "z"]], "merge", ["ID"], "left")
        self.assertEqual(rows, [[1, "x", "z"], [2, "y", None]])

    def test_full_merge_keeps_unmatched_rows_from_both_tables(self):
        fn = self.ns["_lxc_query_combine_data_079"]
        _, rows, _ = fn(["ID", "A"], [[1, "x"]], ["ID", "B"], [[2, "z"]], "merge", ["ID"], "full")
        self.assertEqual(rows, [[1, "x", None], [2, None, "z"]])

    def test_merge_preserves_duplicate_non_key_columns(self):
        fn = self.ns["_lxc_query_combine_data_079"]
        headers, rows, _ = fn(["ID", "Name"], [[1, "Left"]], ["ID", "Name"], [[1, "Right"]], "merge", ["ID"], "inner")
        self.assertEqual(headers, ["ID", "Name", "Name (Bảng 2)"])
        self.assertEqual(rows, [[1, "Left", "Right"]])

    def test_merge_requires_valid_keys_and_join_type(self):
        fn = self.ns["_lxc_query_combine_data_079"]
        with self.assertRaises(ValueError): fn(["A"], [[1]], ["B"], [[1]], "merge", ["A"], "inner")
        with self.assertRaises(ValueError): fn(["A"], [[1]], ["A"], [[1]], "merge", ["A"], "cross")

    def test_combine_creates_new_sheet_and_preserves_sources(self):
        self.o.wb.create_sheet("Other")
        other = self.o.wb["Other"]
        for row in [["Region", "Amount"], ["North", 5]]: other.append(row)
        result = self.o._lxc_query_combine_079("append", "A1:D6", "A1:B2", "Combined", "Sheet", "Other")
        self.assertEqual(self.o.wb["Sheet"]["A1"].value, "Region")
        self.assertEqual(other["A2"].value, "North")
        self.assertEqual(result["stats"]["output_rows"], 6)
        self.assertEqual(self.o.current_sheet, "Combined")
if __name__ == "__main__":
    unittest.main()
