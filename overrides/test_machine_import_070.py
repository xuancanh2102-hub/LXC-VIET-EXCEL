import tempfile
import unittest
from pathlib import Path
from openpyxl import Workbook, load_workbook
import app
from patch_machine_import_070 import preview_machine_import, append_machine_import


class MachineImportTests(unittest.TestCase):
    def test_csv_machine_headers_are_normalized_and_previewed(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "edge.csv"
            path.write_text("订单号;玻璃编号;宽度;高度;厚度;结果\nPO-1;G-001;1200;800;6;OK\n",
                            encoding="utf-8-sig")
            result = preview_machine_import(path)
            self.assertEqual(result["record_count"], 1)
            self.assertEqual(result["records"][0]["piece_id"], "G-001")
            self.assertEqual(result["records"][0]["width_mm"], 1200.0)
            self.assertFalse(result["errors"])

    def test_invalid_numeric_measurement_blocks_append(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "cut.csv"
            path.write_text("piece_id,width_mm\nG-1,wide\n", encoding="utf-8")
            result = preview_machine_import(path)
            self.assertTrue(result["errors"])
            with self.assertRaises(ValueError):
                append_machine_import(Workbook(), result)

    def test_missing_piece_id_requires_explicit_mapping(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "unknown.csv"
            path.write_text("ColA,ColB\nX,1\n", encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "Missing required"):
                preview_machine_import(path)
            result = preview_machine_import(path, column_mapping={"piece_id": 0})
            self.assertEqual(result["records"][0]["piece_id"], "X")

    def test_append_and_deduplicate_by_job_and_piece(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "edge.csv"
            path.write_text("job_id,piece_id,width_mm\nPO1,G1,1000\nPO1,G2,1200\n",
                            encoding="utf-8")
            preview = preview_machine_import(path)
            wb = Workbook()
            self.assertEqual(append_machine_import(wb, preview), 2)
            self.assertEqual(append_machine_import(wb, preview), 0)
            self.assertEqual(wb["MachineData"].max_row, 3)

    def test_import_keeps_source_row_and_file_traceability(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "double_edger.csv"
            path.write_text("piece_id,status\nG-7,OK\n", encoding="utf-8")
            preview = preview_machine_import(path)
            wb = Workbook()
            append_machine_import(wb, preview)
            ws = wb["MachineData"]
            headers = [c.value for c in ws[1]]
            self.assertEqual(ws.cell(2, headers.index("source_file") + 1).value, path.name)
            self.assertEqual(ws.cell(2, headers.index("source_row") + 1).value, 2)


    def test_csv_quoted_multiline_fields_are_not_split_into_extra_records(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "notes.csv"
            path.write_text('piece_id,status\nG-1,"Edge OK\npolish OK"\n', encoding="utf-8")
            result = preview_machine_import(path)
            self.assertEqual(result["record_count"], 1)
            self.assertEqual(result["records"][0]["status"], "Edge OK\npolish OK")
            self.assertFalse(result["errors"])

    def test_invalid_column_mapping_fails_before_reading_records(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "machine.csv"
            path.write_text("piece_id,width_mm\nG-1,1200\n", encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "Invalid column mapping"):
                preview_machine_import(path, column_mapping={"piece_id": 4})
            with self.assertRaisesRegex(ValueError, "Unknown target field"):
                preview_machine_import(path, column_mapping={"unknown": 0, "piece_id": 0})

    def test_short_malformed_row_is_reported_and_blocks_append(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "short.csv"
            path.write_text("piece_id,width_mm,height_mm\nG-1,1200,800\nG-2\n", encoding="utf-8")
            result = preview_machine_import(path)
            self.assertTrue(any(error["row"] == 3 for error in result["errors"]))
            with self.assertRaises(ValueError):
                append_machine_import(Workbook(), result)

    def test_unknown_xlsx_sheet_is_not_silently_replaced_by_active_sheet(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "machine.xlsx"
            wb = Workbook()
            wb.active.title = "Output"
            wb.save(path)
            with self.assertRaisesRegex(ValueError, "Worksheet not found"):
                preview_machine_import(path, sheet_name="Missing")


    def test_existing_machine_sheet_with_incompatible_headers_is_rejected(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "MachineData"
        ws.append(["Date", "Operator", "Comment"])
        preview = {"errors": [], "records": [{"piece_id": "G-1", "job_id": "PO-1"}]}
        with self.assertRaisesRegex(ValueError, "missing required machine-import columns"):
            append_machine_import(wb, preview)

    def test_non_finite_measurements_are_rejected(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "bad.csv"
            path.write_text("piece_id,width_mm\\nG-1,nan\\n", encoding="utf-8")
            result = preview_machine_import(path)
            self.assertTrue(result["errors"])

    def test_application_exposes_machine_import_command(self):
        self.assertTrue(callable(app.SpreadsheetApp._lxc_machine_import_dialog_070))
        self.assertTrue(callable(app.SpreadsheetApp._lxc_machine_mapping_dialog_070))

if __name__ == "__main__":
    unittest.main()
