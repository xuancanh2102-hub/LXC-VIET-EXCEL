import tempfile
import unittest
from pathlib import Path
from openpyxl import Workbook, load_workbook
import app
preview_csv_import = app.preview_csv_import
import_csv_to_workbook = app.import_csv_to_workbook
_lxc_csv_convert = app._lxc_csv_convert


class CsvImportWizard081Tests(unittest.TestCase):
    def test_auto_detects_utf8_bom_semicolon_and_vietnamese(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "sales.csv"
            path.write_text("Mã;Tên;Số lượng\n00123;Kính cường lực;2\n", encoding="utf-8-sig")
            result = preview_csv_import(path)
            self.assertEqual(result["encoding"], "utf-8-sig")
            self.assertEqual(result["delimiter"], ";")
            self.assertEqual(result["headers"], ["Mã", "Tên", "Số lượng"])
            self.assertEqual(result["preview_rows"][0][1], "Kính cường lực")

    def test_explicit_utf16_and_tab_delimiter(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "utf16.csv"
            path.write_text("Name\tAmount\nCửa kính\t250\n", encoding="utf-16")
            result = preview_csv_import(path, encoding="utf-16", delimiter="tab")
            self.assertEqual(result["encoding"], "utf-16")
            self.assertEqual(result["delimiter"], "\t")
            self.assertEqual(result["preview_rows"][0][0], "Cửa kính")

    def test_no_header_keeps_first_record_as_data(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "raw.csv"
            path.write_text("00123,Glass\n00456,Machine\n", encoding="utf-8")
            result = preview_csv_import(path, has_header=False)
            self.assertEqual(result["headers"], ["Column 1", "Column 2"])
            self.assertEqual(result["row_count"], 2)
            self.assertEqual(result["data_rows"][0][0], "00123")

    def test_duplicate_and_blank_headers_are_made_unique(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "headers.csv"
            path.write_text("Name,Name,\nA,B,C\n", encoding="utf-8")
            result = preview_csv_import(path)
            self.assertEqual(result["headers"], ["Name", "Name (2)", "Column 3"])

    def test_quoted_multiline_csv_field_is_preserved(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "multiline.csv"
            path.write_text('ID,Note\nG1,"Edge OK\npolish OK"\n', encoding="utf-8")
            result = preview_csv_import(path)
            self.assertEqual(result["row_count"], 1)
            self.assertEqual(result["data_rows"][0][1], "Edge OK\npolish OK")

    def test_type_conversion_preserves_leading_zero_identifiers(self):
        self.assertEqual(_lxc_csv_convert("00123", "general"), "00123")
        self.assertEqual(_lxc_csv_convert("00123", "text"), "00123")
        self.assertEqual(_lxc_csv_convert("1.250,50", "decimal", ",", "."), 1250.5)
        self.assertEqual(_lxc_csv_convert("42", "integer"), 42)
        self.assertIs(_lxc_csv_convert("TRUE", "boolean"), True)

    def test_invalid_typed_value_fails_before_workbook_is_modified(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "bad.csv"
            path.write_text("ID,Qty\nA1,2.5\n", encoding="utf-8")
            result = preview_csv_import(path)
            wb = Workbook()
            original = list(wb.sheetnames)
            with self.assertRaisesRegex(ValueError, "Expected an integer"):
                import_csv_to_workbook(wb, result, column_types={"Qty": "integer"})
            self.assertEqual(wb.sheetnames, original)

    def test_import_creates_new_sheet_with_filter_and_freeze(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "import.csv"
            path.write_text("ID;Qty;Amount\n00123;2;1250.50\n00456;3;250.00\n", encoding="utf-8")
            preview = preview_csv_import(path)
            wb = Workbook()
            ws = import_csv_to_workbook(wb, preview, column_types={"Qty": "integer", "Amount": "decimal"})
            self.assertEqual(ws.title, "CSV Import")
            self.assertEqual(ws["A2"].value, "00123")
            self.assertEqual(ws["B2"].value, 2)
            self.assertEqual(ws["C2"].value, 1250.5)
            self.assertEqual(ws.freeze_panes, "A2")
            self.assertEqual(ws.auto_filter.ref, "A1:C3")
            self.assertTrue(ws["A1"].font.bold)

    def test_sheet_name_collision_gets_safe_suffix(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "x.csv"
            path.write_text("A\n1\n", encoding="utf-8")
            preview = preview_csv_import(path)
            wb = Workbook()
            import_csv_to_workbook(wb, preview, sheet_name="Sheet")
            ws = import_csv_to_workbook(wb, preview, sheet_name="Sheet")
            self.assertEqual(ws.title, "Sheet 3")

    def test_formula_like_csv_text_is_imported_as_literal_text(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "formula.csv"
            path.write_text('Code,Value\n00123,"=HYPERLINK(""https://example.com"",""open"")"\n', encoding="utf-8")
            preview = preview_csv_import(path)
            ws = import_csv_to_workbook(Workbook(), preview)
            self.assertEqual(ws["B2"].value, '=HYPERLINK("https://example.com","open")')
            self.assertEqual(ws["B2"].data_type, "s")

    def test_blank_lines_are_skipped_without_losing_quoted_rows(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "blank.csv"
            path.write_text("ID,Name\nA1,Glass\n\nA2,Machine\n", encoding="utf-8")
            preview = preview_csv_import(path)
            self.assertEqual(preview["row_count"], 2)
            self.assertEqual([row[0] for row in preview["data_rows"]], ["A1", "A2"])

    def test_crlf_inside_quoted_field_is_normalized(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "crlf.csv"
            path.write_bytes(b'ID,Note\r\nG1,"line1\r\nline2"\r\n')
            result = preview_csv_import(path)
            self.assertEqual(result["data_rows"][0][1], "line1\nline2")

    def test_wizard_is_attached_to_application(self):
        self.assertTrue(callable(app.SpreadsheetApp.import_csv_wizard))
        self.assertTrue(callable(app.SpreadsheetApp.preview_csv_import))
        self.assertTrue(callable(app.SpreadsheetApp.import_csv_to_workbook))

    def test_wizard_is_added_to_data_ribbon_after_initialization(self):
        instance = app.SpreadsheetApp.__new__(app.SpreadsheetApp)
        instance._lxc_ribbon_commands_v049 = {"Dữ liệu": []}
        instance._lxc_refresh_ribbon_bar_v049 = lambda: None
        original = app._lxc_csv_original_init_081
        try:
            app._lxc_csv_original_init_081 = lambda self, *args, **kwargs: None
            app._lxc_csv_init_081(instance)
        finally:
            app._lxc_csv_original_init_081 = original
        entries = instance._lxc_ribbon_commands_v049["Dữ liệu"]
        item = next(item for item in entries if item[1] == "Nhập CSV")
        self.assertIs(item[2].__self__, instance)

    def test_empty_file_is_rejected(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "empty.csv"
            path.write_bytes(b"")
            with self.assertRaisesRegex(ValueError, "empty"):
                preview_csv_import(path)


if __name__ == "__main__":
    unittest.main()
