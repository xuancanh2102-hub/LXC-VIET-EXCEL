import csv
import unicodedata
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule

import app


class _Root:
    def title(self, *args): self.window_title = args[0] if args else ""
    def clipboard_clear(self): self.clip = ""
    def clipboard_append(self, text): self.clip = text
    def clipboard_get(self): return self.clip


class _Status:
    def config(self, **kwargs): self.text = kwargs.get("text", "")


def make_app():
    instance = app.SpreadsheetApp.__new__(app.SpreadsheetApp)
    instance.root = _Root()
    instance.status = _Status()
    instance.lang = "vi"
    instance.path = None
    instance.current_sheet = "Sheet1"
    instance.selected_cell = "A1"
    instance.wb = openpyxl.Workbook()
    instance.wb.active.title = "Sheet1"
    instance.render_sheet = lambda: None
    instance._undo_stack = []
    instance._redo_stack = []
    return instance


class ExcelFileCompatibilityTests(unittest.TestCase):
    def test_xlsx_roundtrip_preserves_common_excel_features(self):
        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / "source.xlsx"
            output = Path(td) / "saved.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Doanh thu"
            ws.append(["Mã", "Mặt hàng", "Số lượng", "Đơn giá", "Thành tiền"])
            ws.append(["00123", "Kính cường lực", 2, 125000, "=C2*D2"])
            ws.append(["00456", "Máy mài", 1, 250000, "=C3*D3"])
            ws["A1"].font = Font(bold=True, color="FFFFFF")
            ws["A1"].fill = PatternFill("solid", fgColor="1F4E78")
            ws["D2"].number_format = "#,##0.00"
            ws.merge_cells("G1:H1")
            ws["G1"] = "Báo cáo"
            ws.freeze_panes = "C2"
            ws.auto_filter.ref = "A1:E3"
            ws.column_dimensions["B"].width = 24
            ws["B2"].hyperlink = "https://example.com"
            ws["B2"].comment = openpyxl.comments.Comment("Ghi chú", "LXC")
            validation = DataValidation(type="whole", operator="greaterThan", formula1="0")
            ws.add_data_validation(validation)
            validation.add("C2:C100")
            ws.conditional_formatting.add(
                "E2:E3",
                CellIsRule(operator="greaterThan", formula=["100000"],
                           fill=PatternFill("solid", fgColor="C6EFCE")))
            table = Table(displayName="SalesTable", ref="A1:E3")
            table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
            ws.add_table(table)
            chart = BarChart()
            chart.add_data(Reference(ws, min_col=5, min_row=1, max_row=3), titles_from_data=True)
            chart.set_categories(Reference(ws, min_col=2, min_row=2, max_row=3))
            ws.add_chart(chart, "G3")
            wb.create_sheet("Second")["A1"] = "Tiếng Việt – 中文"
            wb.save(source)

            instance = make_app()
            with mock.patch.object(app.messagebox, "showerror") as showerror, \
                 mock.patch.object(app.messagebox, "showinfo"):
                instance.open_file(source)
                self.assertEqual(showerror.call_count, 0)
                self.assertEqual(instance.wb.sheetnames, ["Doanh thu", "Second"])
                self.assertTrue(instance.save_to(output))
            saved = openpyxl.load_workbook(output, data_only=False)
            result = saved["Doanh thu"]
            self.assertEqual(result["A2"].value, "00123")
            self.assertEqual(result["E2"].value, "=C2*D2")
            self.assertTrue(result["A1"].font.bold)
            self.assertTrue(result["A1"].fill.fgColor.rgb.endswith("1F4E78"))
            self.assertEqual(result.freeze_panes, "C2")
            self.assertIn("G1:H1", {str(r) for r in result.merged_cells.ranges})
            self.assertEqual(len(result._charts), 1)
            self.assertIn("SalesTable", result.tables)
            self.assertEqual(result["B2"].hyperlink.target, "https://example.com")
            self.assertEqual(result["B2"].comment.text, "Ghi chú")
            self.assertEqual(len(result.data_validations.dataValidation), 1)
            self.assertGreater(len(result.conditional_formatting), 0)
            self.assertEqual(saved.sheetnames, ["Doanh thu", "Second"])

    def test_xlsm_extension_is_opened_and_saved(self):
        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / "macro_book.xlsm"
            output = Path(td) / "macro_saved.xlsm"
            wb = openpyxl.Workbook()
            wb.active["A1"] = "Macro-enabled container"
            wb.save(source)
            instance = make_app()
            with mock.patch.object(app.messagebox, "showerror") as showerror, \
                 mock.patch.object(app.messagebox, "showinfo"):
                instance.open_file(source)
                self.assertEqual(showerror.call_count, 0)
                self.assertTrue(instance.save_to(output))
            check = openpyxl.load_workbook(output, keep_vba=True)
            self.assertEqual(check.active["A1"].value, "Macro-enabled container")

    def test_xls_legacy_data_roundtrip(self):
        import xlwt
        import xlrd
        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / "legacy.xls"
            output = Path(td) / "legacy_saved.xls"
            book = xlwt.Workbook()
            sheet = book.add_sheet("Sales")
            sheet.write(0, 0, "Item")
            sheet.write(0, 1, "Amount")
            sheet.write(1, 0, "Glass")
            sheet.write(1, 1, 125.0)
            book.save(str(source))
            instance = make_app()
            with mock.patch.object(app.messagebox, "showerror") as showerror, \
                 mock.patch.object(app.messagebox, "showinfo"):
                instance.open_file(source)
                self.assertEqual(showerror.call_count, 0)
                self.assertEqual(instance.wb["Sales"]["A2"].value, "Glass")
                self.assertTrue(instance.save_to(output))
            saved = xlrd.open_workbook(str(output))
            self.assertEqual(saved.sheet_by_name("Sales").cell_value(1, 0), "Glass")
            self.assertEqual(saved.sheet_by_name("Sales").cell_value(1, 1), 125.0)

    def test_csv_sniffs_semicolon_delimiter_and_vietnamese(self):
        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / "input.csv"
            source.write_text("Mã;Tên;Số lượng\n00123;Kính cường lực;2\n00456;Máy mài;3\n",
                              encoding="utf-8-sig")
            instance = make_app()
            with mock.patch.object(app.messagebox, "showerror") as showerror:
                instance.open_file(source)
            self.assertEqual(showerror.call_count, 0)
            self.assertEqual(instance.wb.active["A2"].value, "00123")
            self.assertEqual(instance.wb.active["B2"].value, "Kính cường lực")
            self.assertEqual(instance.wb.active["B3"].value, "Máy mài")
            self.assertEqual(instance.wb.active["C3"].value, "3")

    def test_csv_utf16_sniff_and_save(self):
        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / "utf16.csv"
            output = Path(td) / "out.csv"
            source.write_text("Name\tAmount\nCửa kính\t250\n", encoding="utf-16")
            instance = make_app()
            with mock.patch.object(app.messagebox, "showerror") as showerror, \
                 mock.patch.object(app.messagebox, "showinfo"):
                instance.open_file(source)
                self.assertEqual(showerror.call_count, 0)
                self.assertTrue(instance.save_to(output))
            self.assertIn("Cửa kính", output.read_text(encoding="utf-8-sig"))


    def test_csv_cp1258_encoding_is_detected_and_preserves_vietnamese(self):
        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / "windows_vietnamese.csv"
            payload = "Code;Name;Qty\n00123;Máy mài;2\n00456;Cà phê;3\n"
            source.write_bytes(payload.encode("cp1258"))
            instance = make_app()
            with mock.patch.object(app.messagebox, "showerror") as showerror:
                instance.open_file(source)
            self.assertEqual(showerror.call_count, 0)
            self.assertEqual(instance.wb.active["A2"].value, "00123")
            self.assertEqual(instance.wb.active["B2"].value, "Máy mài")
            self.assertEqual(instance.wb.active["B3"].value, "Cà phê")
            self.assertEqual(instance.wb.active["C3"].value, "3")

    def test_csv_pipe_delimiter_is_detected(self):
        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / "pipe.csv"
            source.write_text("Code|Description|Qty\n001|Tempered glass|4\n002|Mirror|5\n",
                              encoding="utf-8")
            instance = make_app()
            with mock.patch.object(app.messagebox, "showerror") as showerror:
                instance.open_file(source)
            self.assertEqual(showerror.call_count, 0)
            self.assertEqual(instance.wb.active["A2"].value, "001")
            self.assertEqual(instance.wb.active["B2"].value, "Tempered glass")
            self.assertEqual(instance.wb.active["C3"].value, "5")


    def test_lxcve_roundtrip_with_multiple_sheets(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "workbook.lxcve"
            instance = make_app()
            instance.wb["Sheet1"]["A1"] = "Xin chào"
            instance.wb.create_sheet("Hai")["B2"] = 42
            with mock.patch.object(app.messagebox, "showinfo"):
                self.assertTrue(instance.save_to(path))
            restored = make_app()
            with mock.patch.object(app.messagebox, "showerror") as showerror:
                restored.open_file(path)
            self.assertEqual(showerror.call_count, 0)
            self.assertEqual(restored.wb.sheetnames, ["Sheet1", "Hai"])
            self.assertEqual(restored.wb["Hai"]["B2"].value, 42)

    def test_formula_functions_and_empty_cell_semantics(self):
        values = {"A1": 5, "B1": 7, "A2": None, "A3": "text", "B2": 3}
        self.assertEqual(float(app.safe_eval_formula("=SUM(A1:A3)", values)), 5.0)
        self.assertEqual(float(app.safe_eval_formula("=AVERAGE(A1:B2)", values)), 5.0)
        self.assertEqual(int(float(app.safe_eval_formula("=COUNT(A1:B2)", values))), 3)
        self.assertEqual(app.safe_eval_formula('=IF(A1>2,"Yes","No")', values), "Yes")
        self.assertEqual(float(app.safe_eval_formula("=2^3", values)), 8.0)
        self.assertEqual(app.safe_eval_formula('="A"&"B"', values), "AB")
        self.assertEqual(app.safe_eval_formula("=1/0", values), "#DIV/0!")

    def test_formula_dependencies_are_evaluated(self):
        values = {"A1": 5, "B1": "=A1*2", "C1": "=B1+1"}
        self.assertEqual(float(app.safe_eval_formula("=C1", values)), 11.0)

    def test_full_excel_grid_dimensions(self):
        self.assertEqual(app.MAX_ROWS, 1048576)
        self.assertEqual(app.MAX_COLS, 16384)
        self.assertEqual(app.col_name(app.MAX_COLS), "XFD")

    def test_input_parser_keeps_zero_and_boolean(self):
        self.assertEqual(app.parse_cell_value("0"), 0)
        self.assertIs(app.parse_cell_value("false"), False)
        self.assertEqual(app.parse_cell_value("00123"), "00123")
        self.assertEqual(app.parse_cell_value("=A1+1"), "=A1+1")

    def test_sheet_operations(self):
        instance = make_app()
        instance.add_sheet()
        self.assertIn("Sheet1", instance.wb.sheetnames)
        self.assertIn("Sheet2", instance.wb.sheetnames)
        with mock.patch.object(app.simpledialog, "askstring", return_value="Inventaire"):
            instance.rename_sheet()
        self.assertIn("Inventaire", instance.wb.sheetnames)
        with mock.patch.object(app.messagebox, "askyesno", return_value=True):
            instance.delete_sheet()
        self.assertNotIn("Inventaire", instance.wb.sheetnames)

    def test_format_toggle_preserves_other_font_attributes(self):
        instance = make_app()
        cell = instance.wb.active["A1"]
        cell.font = Font(name="Arial", size=14, bold=False, italic=False,
                         strike=True, underline="single")
        with mock.patch.object(app.messagebox, "showerror") as showerror:
            instance.format_cell("bold")
        self.assertEqual(showerror.call_count, 0)
        self.assertTrue(cell.font.bold)
        self.assertEqual(cell.font.name, "Arial")
        self.assertEqual(cell.font.sz, 14)
        self.assertTrue(cell.font.strike)
        self.assertEqual(cell.font.underline, "single")

    def test_undo_redo_restores_cell_values(self):
        instance = make_app()
        instance.wb.active["A1"] = "before"
        instance._lxc_history_push()
        instance.wb.active["A1"] = "after"
        instance.undo()
        self.assertEqual(instance.wb.active["A1"].value, "before")
        instance.redo()
        self.assertEqual(instance.wb.active["A1"].value, "after")

    def test_formula_bar_commit_parses_typed_numbers(self):
        instance = make_app()
        instance.formula_var = type("Var", (), {"get": lambda self: "123"})()
        instance.commit_formula()
        self.assertEqual(instance.wb.active["A1"].value, 123)


    def test_formula_common_aggregate_and_text_functions(self):
        values={"A1":2,"A2":3,"A3":"text","A4":None,"B1":"hello","B2":"world"}
        self.assertEqual(float(app.safe_eval_formula("=SUM(A1:A4)",values)),5.0)
        self.assertEqual(float(app.safe_eval_formula("=COUNT(A1:A4)",values)),2.0)
        self.assertEqual(float(app.safe_eval_formula("=COUNTA(A1:A4)",values)),3.0)
        self.assertEqual(app.safe_eval_formula('=CONCAT(B1," ",B2)',values),"hello world")
        self.assertEqual(app.safe_eval_formula("=IF(A1>1,TRUE,FALSE)",values),"TRUE")

    def test_cell_range_copy_paste_history_and_selection(self):
        instance=make_app()
        instance.wb.active["A1"]="a"
        instance.wb.active["B1"]=2
        instance._lxc_selection_range_v048=(1,1,1,2)
        app._lxc_grid_copy_v048(instance)
        self.assertEqual(instance.root.clip,"a\t2")
        instance.selected_cell="C1"
        instance.root.clip="x\t4\ny\t5"
        app._lxc_grid_paste_v048(instance)
        self.assertEqual(instance.wb.active["C1"].value,"x")
        self.assertEqual(instance.wb.active["D1"].value,4)
        self.assertEqual(instance.wb.active["C2"].value,"y")
        self.assertEqual(instance.wb.active["D2"].value,5)

    def test_save_marks_clean_and_enables_excel_recalculation(self):
        with tempfile.TemporaryDirectory() as td:
            instance=make_app()
            instance.wb.active["A1"]="=1+2"
            instance._dirty=True
            target=Path(td)/"calculation.xlsx"
            with mock.patch.object(app.messagebox,"showinfo"), mock.patch.object(app.messagebox,"showerror"):
                result=instance.save_to(target)
            self.assertTrue(result)
            self.assertFalse(getattr(instance,"_dirty",True))
            saved=openpyxl.load_workbook(target,data_only=False)
            self.assertEqual(saved.calculation.calcMode,"auto")
            self.assertTrue(saved.calculation.fullCalcOnLoad)

    def test_number_formats_render_common_currency_percent_dates(self):
        instance=make_app()
        ws=instance.wb.active
        ws["A1"]=250000
        ws["A1"].number_format='#,##0" ₫"'
        self.assertEqual(app._lxc_cell_display_v048(instance,ws["A1"]),"250,000 ₫")
        ws["A2"]=0.25
        ws["A2"].number_format="0.00%"
        self.assertEqual(app._lxc_cell_display_v048(instance,ws["A2"]),"25.00%")


    def test_blank_cells_are_not_counted_as_numbers_in_display(self):
        instance=make_app()
        ws=instance.wb.active
        ws["A1"]=2
        ws["A2"]="text"
        ws["A3"]=None
        self.assertEqual(float(instance._display_value("=COUNT(A1:A3)")),1.0)
        self.assertEqual(float(instance._display_value("=COUNTA(A1:A3)")),2.0)

    def test_chart_insertion_and_data_tools(self):
        instance=make_app()
        ws=instance.wb.active
        ws.append(["Item","Amount"])
        ws.append(["Glass",10])
        ws.append(["Machine",20])
        instance._lxc_selection_range_v048=(1,1,3,2)
        app._lxc_insert_chart_v049(instance)
        self.assertEqual(len(ws._charts),1)
        app._lxc_apply_autofilter_v049(instance)
        self.assertEqual(ws.auto_filter.ref,"A1:B3")
        app._lxc_clear_autofilter_v049(instance)
        self.assertIsNone(ws.auto_filter.ref)

    def test_sort_and_remove_duplicates_on_selected_range(self):
        instance=make_app()
        ws=instance.wb.active
        ws.append(["Name","Value"])
        ws.append(["Beta",2])
        ws.append(["Alpha",1])
        ws.append(["Beta",2])
        instance._lxc_selection_range_v048=(2,1,4,2)
        app._lxc_sort_selection_v049(instance,False)
        self.assertEqual(ws["A2"].value,"Alpha")
        self.assertEqual(ws["A3"].value,"Beta")
        with mock.patch.object(app.messagebox, "showinfo"):
            app._lxc_remove_duplicates_v049(instance)
        self.assertEqual(ws["A2"].value,"Alpha")
        self.assertEqual(ws["A3"].value,"Beta")
        self.assertIsNone(ws["A4"].value)

    def test_inserted_image_is_a_real_xlsx_object_and_survives_roundtrip(self):
        from PIL import Image as PILImage
        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / "picture.png"
            output = Path(td) / "with_picture.xlsx"
            PILImage.new("RGB", (48, 32), (20, 120, 210)).save(source)
            instance = make_app()
            instance.selected_cell = "C4"
            with mock.patch.object(app.messagebox, "showerror") as showerror:
                self.assertTrue(instance._lxc_add_image_v050(source))
                self.assertEqual(showerror.call_count, 0)
            self.assertEqual(len(instance.wb.active._images), 1)
            self.assertEqual(instance.wb.active._images[0].anchor, "C4")
            instance.wb.save(output)
            reopened = openpyxl.load_workbook(output)
            self.assertEqual(len(reopened.active._images), 1)
            self.assertEqual(reopened.active._images[0].anchor._from.row, 3)
            self.assertEqual(reopened.active._images[0].anchor._from.col, 2)

    def test_invalid_or_unsupported_file_does_not_crash_app(self):
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "bad.bin"
            path.write_bytes(b"bad data")
            instance = make_app()
            with mock.patch.object(app.messagebox, "showwarning") as warning:
                instance.open_file(path)
            warning.assert_called_once()


    def test_csv_quoted_delimiters_quotes_and_embedded_newlines(self):
        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / "quoted.csv"
            rows = [
                ["Mã", "Tên", "Ghi chú"],
                ["00123", "Kính; cường lực", 'Ghi "chú"'],
                ["00456", "Máy mài", "Dòng 1\nDòng 2"],
            ]
            with source.open("w", encoding="utf-8-sig", newline="") as stream:
                csv.writer(stream, delimiter=";", lineterminator="\n").writerows(rows)
            instance = make_app()
            with mock.patch.object(app.messagebox, "showerror") as showerror:
                instance.open_file(source)
            self.assertEqual(showerror.call_count, 0)
            ws = instance.wb.active
            self.assertEqual(ws["A2"].value, "00123")
            self.assertEqual(ws["B2"].value, "Kính; cường lực")
            self.assertEqual(ws["C2"].value, 'Ghi "chú"')
            self.assertEqual(ws["C3"].value, "Dòng 1\nDòng 2")

    def test_csv_utf16_big_endian_bom_preserves_chinese_and_vietnamese(self):
        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / "utf16be.csv"
            source.write_bytes("Mã;Tên\n00123;Cửa kính 中文\n".encode("utf-16-be"))
            source.write_bytes(b"\xfe\xff" + source.read_bytes())
            instance = make_app()
            with mock.patch.object(app.messagebox, "showerror") as showerror:
                instance.open_file(source)
            self.assertEqual(showerror.call_count, 0)
            self.assertEqual(instance.wb.active["A2"].value, "00123")
            self.assertEqual(instance.wb.active["B2"].value, "Cửa kính 中文")

if __name__ == "__main__":
    unittest.main()
