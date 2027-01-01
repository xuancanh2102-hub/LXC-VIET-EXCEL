"""Geometry tests for Excel-style automatic sizing and manual resize support."""
import unittest
from types import SimpleNamespace

import openpyxl

import app


class AutoFitGeometryTests(unittest.TestCase):
    def make_grid(self, zoom=100):
        return SimpleNamespace(
            _zoom_percent=zoom,
            _lxc_col_widths_v050={2: 150},
            _lxc_row_heights_v050={3: 50},
            _lxc_size_prefix_cache_v050={},
        )

    def test_variable_column_widths_have_consistent_coordinates(self):
        grid = self.make_grid()
        self.assertEqual(app._lxc_grid_col_x_v050(grid, 1), 44)
        self.assertEqual(app._lxc_grid_col_x_v050(grid, 2), 124)
        self.assertEqual(app._lxc_grid_col_x_v050(grid, 3), 274)
        self.assertEqual(app._lxc_grid_col_x_v050(grid, 4), 354)

    def test_variable_row_heights_have_consistent_coordinates(self):
        grid = self.make_grid()
        self.assertEqual(app._lxc_grid_row_y_v050(grid, 1), 28)
        self.assertEqual(app._lxc_grid_row_y_v050(grid, 2), 52)
        self.assertEqual(app._lxc_grid_row_y_v050(grid, 3), 76)
        self.assertEqual(app._lxc_grid_row_y_v050(grid, 4), 126)
        self.assertEqual(app._lxc_grid_row_y_v050(grid, 5), 150)

    def test_hit_testing_uses_resized_dimensions(self):
        grid = self.make_grid()
        self.assertEqual(app._lxc_grid_find_col_v050(grid, 123), 1)
        self.assertEqual(app._lxc_grid_find_col_v050(grid, 124), 2)
        self.assertEqual(app._lxc_grid_find_col_v050(grid, 273), 2)
        self.assertEqual(app._lxc_grid_find_col_v050(grid, 274), 3)
        self.assertEqual(app._lxc_grid_find_row_v050(grid, 125), 3)
        self.assertEqual(app._lxc_grid_find_row_v050(grid, 126), 4)

    def test_dimensions_scale_with_zoom_without_losing_logical_sizes(self):
        grid = self.make_grid(zoom=150)
        self.assertEqual(app._lxc_grid_col_x_v050(grid, 1), 66)
        self.assertEqual(app._lxc_grid_col_x_v050(grid, 2), 186)
        self.assertEqual(app._lxc_grid_col_x_v050(grid, 3), 411)
        self.assertEqual(app._lxc_grid_row_y_v050(grid, 1), 42)
        self.assertEqual(app._lxc_grid_row_y_v050(grid, 4), 189)

    def test_spreadsheet_app_exposes_autofit_and_resize_handlers(self):
        for name in (
            "_lxc_autofit_column_v050", "_lxc_autofit_row_v050",
            "_lxc_autofit_all_v050", "_lxc_grid_resize_hover_v050",
            "_lxc_grid_release_resize_v050", "_lxc_grid_find_col_v050",
            "_lxc_grid_find_row_v050",
        ):
            with self.subTest(method=name):
                self.assertTrue(callable(getattr(app.SpreadsheetApp, name, None)))

    def test_click_and_drag_handlers_use_resized_grid_geometry(self):
        import inspect
        click = inspect.getsource(app.SpreadsheetApp._lxc_grid_click_v048)
        drag = inspect.getsource(app.SpreadsheetApp._lxc_grid_drag_v048)
        self.assertIn("_lxc_grid_find_col_v050", click)
        self.assertIn("_lxc_grid_find_row_v050", click)
        self.assertIn("_lxc_grid_find_col_v050", drag)
        self.assertIn("_lxc_grid_find_row_v050", drag)
        self.assertNotIn("return _lxc_grid_click_v048(self, event)", click)
        self.assertNotIn("return _lxc_grid_drag_v048(self, event)", drag)


    def test_manual_dimensions_roundtrip_through_openpyxl_worksheet(self):
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        grid = SimpleNamespace(
            wb=workbook, current_sheet=sheet.title,
            _sheet=lambda: workbook[workbook.active.title],
            _lxc_col_widths_v050={}, _lxc_row_heights_v050={},
            _lxc_size_prefix_cache_v050={},
        )
        app._lxc_store_col_dimension_v050(grid, 3, 175)
        app._lxc_store_row_dimension_v050(grid, 8, 48)
        self.assertAlmostEqual(sheet.column_dimensions["C"].width, 25.0)
        self.assertAlmostEqual(sheet.row_dimensions[8].height, 36.0)
        restored = SimpleNamespace(
            wb=workbook, current_sheet=sheet.title,
            _sheet=lambda: workbook[workbook.active.title],
            _lxc_size_prefix_cache_v050={},
        )
        self.assertTrue(app._lxc_load_sheet_sizes_v050(restored, sheet))
        self.assertEqual(restored._lxc_col_widths_v050[3], 175)
        self.assertEqual(restored._lxc_row_heights_v050[8], 48)

    def test_dimensions_survive_xlsx_save_and_reload(self):
        from io import BytesIO
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        grid = SimpleNamespace(_sheet=lambda: sheet)
        app._lxc_store_col_dimension_v050(grid, 4, 196)
        app._lxc_store_row_dimension_v050(grid, 12, 64)
        stream = BytesIO()
        workbook.save(stream)
        stream.seek(0)
        reopened = openpyxl.load_workbook(stream)
        reopened_sheet = reopened.active
        restored = SimpleNamespace(_lxc_size_prefix_cache_v050={})
        self.assertTrue(app._lxc_load_sheet_sizes_v050(restored, reopened_sheet))
        self.assertEqual(restored._lxc_col_widths_v050[4], 196)
        self.assertEqual(restored._lxc_row_heights_v050[12], 64)

    def test_autofit_size_storage_is_wired_to_renderer(self):
        import inspect
        render = inspect.getsource(app.SpreadsheetApp._lxc_grid_render_sheet_v048)
        drag = inspect.getsource(app.SpreadsheetApp._lxc_grid_drag_v048)
        self.assertIn("_lxc_load_sheet_sizes_v050", render)
        self.assertIn("_lxc_store_col_dimension_v050", drag)
        self.assertIn("_lxc_store_row_dimension_v050", drag)


    def test_autofit_renderer_uses_captured_base_renderer_without_recursion(self):
        import inspect
        render = inspect.getsource(app.SpreadsheetApp._lxc_grid_render_sheet_v048)
        self.assertIn('_lxc_autofit_base_renderer_v050', render)
        self.assertNotIn('getattr(self, "render_sheet"', render)
        self.assertNotIn('_lxc_grid_render_sheet_v048(self)', render)

    def test_base_renderer_is_captured_before_autofit_replaces_render_sheet(self):
        base = getattr(app.SpreadsheetApp, "_lxc_autofit_base_renderer_v050", None)
        legacy = getattr(app.SpreadsheetApp, "_lxc_grid_render_sheet_v045", None)
        wrapper = getattr(app.SpreadsheetApp, "_lxc_grid_render_sheet_v048", None)
        self.assertTrue(callable(base))
        self.assertTrue(callable(legacy))
        self.assertIs(base, legacy)
        self.assertIsNot(base, wrapper)


if __name__ == "__main__":
    unittest.main(verbosity=2)
