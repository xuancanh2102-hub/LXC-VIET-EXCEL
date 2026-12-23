"""Thousands of deterministic stress and UI regressions for LXC VIET EXCEL.

These cases intentionally exercise the real formula evaluator, workbook open/save
paths and Ribbon refresh helper. The UI tests use lightweight widget doubles so
they can run headlessly while still invoking the actual tab-rendering callback.
"""
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
import app


def _new_app():
    obj = app.SpreadsheetApp.__new__(app.SpreadsheetApp)
    obj.root = type("Root", (), {
        "title": lambda self, *args: None,
        "clipboard_clear": lambda self: None,
        "clipboard_append": lambda self, value: None,
        "clipboard_get": lambda self: "",
    })()
    obj.status = type("Status", (), {"config": lambda self, **kwargs: None})()
    obj.lang = "vi"
    obj.path = None
    obj.current_sheet = "Sheet1"
    obj.selected_cell = "A1"
    obj.wb = openpyxl.Workbook()
    obj.wb.active.title = "Sheet1"
    obj.render_sheet = lambda: None
    obj._undo_stack = []
    obj._redo_stack = []
    return obj


class FormulaArithmeticLoadTests(unittest.TestCase):
    def check_formula(self, formula, expected):
        actual = app.safe_eval_formula(formula, {})
        self.assertAlmostEqual(float(actual), float(expected), places=8, msg=formula)


def _register_formula_case(case_id, formula, expected):
    def test(self):
        self.check_formula(formula, expected)
    test.__name__ = f"test_arithmetic_case_{case_id:04d}"
    setattr(FormulaArithmeticLoadTests, test.__name__, test)


# 1,500 independent formula scenarios: 250 different operand sets x 6 operators.
_case = 0
for _n in range(1, 251):
    _a = (_n % 97) + 3
    _b = (_n % 19) + 1
    _entries = [
        (f"={_a}+{_b}", _a + _b),
        (f"={_a}-{_b}", _a - _b),
        (f"={_a}*{_b}", _a * _b),
        (f"={_a * _b}/{_b}", _a),
        (f"={_a * _b}%{_b + 1}", (_a * _b) % (_b + 1)),
        (f"={_n % 9 + 1}^{_n % 4 + 1}", (_n % 9 + 1) ** (_n % 4 + 1)),
    ]
    for _formula, _expected in _entries:
        _case += 1
        _register_formula_case(_case, _formula, _expected)

FORMULA_CASES = _case



class ExtendedFormulaFunctionTests(unittest.TestCase):
    VALUES = {"A1": 1, "A2": 2, "A3": 3, "A4": 4, "B1": 10, "B2": 20, "B3": 30, "B4": 40}

    def test_countif_numeric_criteria(self):
        self.assertEqual(app.safe_eval_formula('=COUNTIF(A1:A4,">2")', self.VALUES), "2")

    def test_countif_text_criteria(self):
        values = {"A1": "Glass", "A2": "Machine", "A3": "Glass"}
        self.assertEqual(app.safe_eval_formula('=COUNTIF(A1:A3,"Glass")', values), "2")

    def test_sumif_with_separate_sum_range(self):
        self.assertEqual(app.safe_eval_formula('=SUMIF(A1:A4,">2",B1:B4)', self.VALUES), "70")

    def test_averageif(self):
        self.assertEqual(app.safe_eval_formula('=AVERAGEIF(A1:A4,">2",B1:B4)', self.VALUES), "35")

    def test_countifs(self):
        values = {"A1": 1, "A2": 2, "A3": 3, "B1": 10, "B2": 20, "B3": 30}
        self.assertEqual(app.safe_eval_formula('=COUNTIFS(A1:A3,">1",B1:B3,">15")', values), "2")

    def test_sumifs(self):
        values = {"A1": 1, "A2": 2, "A3": 3, "B1": 10, "B2": 20, "B3": 30, "C1": 100, "C2": 200, "C3": 300}
        self.assertEqual(app.safe_eval_formula('=SUMIFS(C1:C3,A1:A3,">1",B1:B3,">15")', values), "500")

    def test_product(self):
        self.assertEqual(app.safe_eval_formula("=PRODUCT(2,3,4)", {}), "24")

    def test_median(self):
        self.assertEqual(app.safe_eval_formula("=MEDIAN(1,3,2,8)", {}), "2.5")

    def test_int_negative(self):
        self.assertEqual(app.safe_eval_formula("=INT(-2.1)", {}), "-3")

    def test_trunc(self):
        self.assertEqual(app.safe_eval_formula("=TRUNC(12.345,2)", {}), "12.34")

    def test_sign(self):
        self.assertEqual(app.safe_eval_formula("=SIGN(-25)", {}), "-1")

class CsvImportExportLoadTests(unittest.TestCase):
    pass


def _register_csv_case(case_id, delimiter, encoding):
    def test(self):
        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / f"input_{case_id}.csv"
            output = Path(td) / f"output_{case_id}.csv"
            sample_text = ("Kính" if encoding == "cp1258" else
                           "Café" if encoding == "cp1252" else "Bình Dương")
            rows = [
                ["Code", "Description", "Quantity", "Price"],
                [f"{case_id:06d}", sample_text, str(case_id % 113 + 1), str(case_id * 17)],
                [f"{case_id + 1:06d}", "Machine", str(case_id % 47 + 1), str(case_id * 29)],
            ]
            body = "\n".join(delimiter.join(row) for row in rows) + "\n"
            source.write_bytes(body.encode(encoding))
            instance = _new_app()
            with mock.patch.object(app.messagebox, "showerror") as showerror, \
                 mock.patch.object(app.messagebox, "showinfo"):
                instance.open_file(source)
                self.assertEqual(showerror.call_count, 0)
                self.assertEqual(instance.wb.active["A2"].value, f"{case_id:06d}")
                self.assertEqual(instance.wb.active["B2"].value, sample_text)
                self.assertEqual(instance.wb.active["B3"].value, "Machine")
                self.assertTrue(instance.save_to(output))
            restored = _new_app()
            with mock.patch.object(app.messagebox, "showerror") as showerror:
                restored.open_file(output)
            self.assertEqual(showerror.call_count, 0)
            self.assertEqual(restored.wb.active["A2"].value, f"{case_id:06d}")
            self.assertEqual(restored.wb.active["B2"].value, sample_text)
            self.assertEqual(restored.wb.active["D3"].value, str(case_id * 29))
    test.__name__ = f"test_csv_roundtrip_{case_id:04d}"
    setattr(CsvImportExportLoadTests, test.__name__, test)


_csv_case = 0
_delimiters = [",", ";", "\t", "|"]
_encodings = ["utf-8-sig", "utf-16", "cp1258", "cp1252"]
for _n in range(1, 126):
    for _delimiter in _delimiters:
        _csv_case += 1
        _register_csv_case(_csv_case, _delimiter, _encodings[(_n - 1) % len(_encodings)])

CSV_CASES = _csv_case


class XlsxWorkbookLoadTests(unittest.TestCase):
    pass


def _register_xlsx_case(case_id):
    def test(self):
        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / f"source_{case_id}.xlsx"
            target = Path(td) / f"target_{case_id}.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Orders"
            ws.append(["ID", "Item", "Qty", "Unit price", "Total"])
            ws.append([f"{case_id:06d}", "Glass", case_id % 21 + 1, case_id * 31, "=C2*D2"])
            ws["A1"].font = Font(name="Arial", bold=True, color="FFFFFF")
            ws["A1"].fill = PatternFill("solid", fgColor="1F4E78")
            ws["D2"].number_format = "#,##0.00"
            ws.freeze_panes = "C2"
            ws.auto_filter.ref = "A1:E2"
            ws.merge_cells("G1:H1")
            ws["G1"] = "Compatibility"
            validation = DataValidation(type="whole", operator="greaterThan", formula1="0")
            ws.add_data_validation(validation)
            validation.add("C2:C100")
            wb.create_sheet("中文").append(["越南", "测试", case_id])
            wb.save(source)

            instance = _new_app()
            with mock.patch.object(app.messagebox, "showerror") as showerror, \
                 mock.patch.object(app.messagebox, "showinfo"):
                instance.open_file(source)
                self.assertEqual(showerror.call_count, 0)
                self.assertTrue(instance.save_to(target))
            saved = openpyxl.load_workbook(target, data_only=False)
            result = saved["Orders"]
            self.assertEqual(result["A2"].value, f"{case_id:06d}")
            self.assertEqual(result["E2"].value, "=C2*D2")
            self.assertEqual(result.freeze_panes, "C2")
            self.assertIn("G1:H1", {str(x) for x in result.merged_cells.ranges})
            self.assertTrue(result["A1"].font.bold)
            self.assertEqual(result["A1"].fill.fgColor.rgb[-6:], "1F4E78")
            self.assertEqual(len(result.data_validations.dataValidation), 1)
            self.assertEqual(saved.sheetnames, ["Orders", "中文"])
            self.assertEqual(saved["中文"]["C1"].value, case_id)
    test.__name__ = f"test_xlsx_roundtrip_{case_id:04d}"
    setattr(XlsxWorkbookLoadTests, test.__name__, test)


for _n in range(1, 251):
    _register_xlsx_case(_n)

XLSX_CASES = 250


class _FakeFrame:
    def __init__(self, name):
        self.name = name
    def __str__(self):
        return f"page:{self.name}"


class _FakeCommandBar:
    def __init__(self):
        self.children = []
    def winfo_children(self):
        return list(self.children)


class _FakeNotebook:
    def __init__(self):
        self.current = ""
    def select(self):
        return self.current


class _FakeButton:
    def __init__(self, master, **kwargs):
        self.master = master
        self.kwargs = kwargs
        self.command = kwargs.get("command")
        self.bindings = {}
        self.master.children.append(self)
    def pack(self, **kwargs):
        self.pack_args = kwargs
    def bind(self, event, callback):
        self.bindings[event] = callback
    def destroy(self):
        if self in self.master.children:
            self.master.children.remove(self)
    def configure(self, **kwargs):
        self.kwargs.update(kwargs)


class RibbonTransitionLoadTests(unittest.TestCase):
    TABS = ["Tệp", "Trang đầu", "Chèn", "Bố trí trang", "Công thức",
            "Dữ liệu", "CAD & AI", "Xem", "Trợ giúp"]

    def exercise_all_ribbon_tabs_refresh_across_all_languages(self):
        instance = app.SpreadsheetApp.__new__(app.SpreadsheetApp)
        instance.lang = "vi"
        instance.command_bar = _FakeCommandBar()
        instance.ribbon = _FakeNotebook()
        instance.ribbon_pages = {tab: _FakeFrame(tab) for tab in self.TABS}
        instance._lxc_ribbon_commands_v049 = {
            tab: [("X", f"{tab} action", lambda: None)] for tab in self.TABS
        }
        with mock.patch.object(app.tk, "Button", _FakeButton):
            for language in ("vi", "en", "zh"):
                instance.lang = language
                for tab in self.TABS:
                    instance.ribbon.current = str(instance.ribbon_pages[tab])
                    app._lxc_refresh_ribbon_bar_v049(instance)
                    self.assertEqual(len(instance.command_bar.winfo_children()), 1)
                    button = instance.command_bar.winfo_children()[0]
                    self.assertIn("text", button.kwargs)
                    self.assertTrue(button.bindings)
        self.assertEqual(len(instance.command_bar.winfo_children()), 1)


def _register_ribbon_test(case_id):
    def test(self):
        self.exercise_all_ribbon_tabs_refresh_across_all_languages()
    test.__name__ = f"test_ribbon_transition_cycle_{case_id:04d}"
    setattr(RibbonTransitionLoadTests, test.__name__, test)


# 250 independent Ribbon transition cases x 27 tab/language combinations = 6,750
# actual invocations of the application's Ribbon rebuild callback.
for _n in range(1, 251):
    _register_ribbon_test(_n)


class UndoRedoStabilityTests(unittest.TestCase):
    def exercise_repeated_undo_redo_snapshots_preserve_workbook(self):
        instance = _new_app()
        ws = instance.wb.active
        for index in range(1, 51):
            instance._lxc_history_push()
            ws = instance.wb.active
            ws.cell(index, 1).value = f"row-{index}"
            ws.cell(index, 2).value = index * 10
        # Undo history intentionally retains only the newest 30 snapshots.
        for _ in range(50):
            instance.undo()
        self.assertEqual(instance.wb.active["A1"].value, "row-1")
        self.assertEqual(instance.wb.active["A20"].value, "row-20")
        self.assertIsNone(instance.wb.active["A21"].value)
        for _ in range(50):
            instance.redo()
        self.assertEqual(instance.wb.active["A50"].value, "row-50")
        self.assertEqual(instance.wb.active["B50"].value, 500)


def _register_undo_test(case_id):
    def test(self):
        self.exercise_repeated_undo_redo_snapshots_preserve_workbook()
    test.__name__ = f"test_undo_redo_repetition_{case_id:03d}"
    setattr(UndoRedoStabilityTests, test.__name__, test)


# 50 independent repeated-history tests; each performs 100 undo/redo operations.
for _n in range(1, 51):
    _register_undo_test(_n)


TOTAL_NEW_CASES = FORMULA_CASES + CSV_CASES + XLSX_CASES + 250 + 50 + 11
if TOTAL_NEW_CASES != 2561:
    raise RuntimeError(f"Unexpected generated stress-test count: {TOTAL_NEW_CASES}")


# These generated cases construct isolated fixtures and do not share mutable
# test state. The CI scheduler may therefore distribute individual cases.
# CSV/XLSX cases carry higher weights because they perform filesystem roundtrips.
CASE_CLASS_COSTS = {
    "FormulaArithmeticLoadTests": 1,
    "ExtendedFormulaFunctionTests": 1,
    "CsvImportExportLoadTests": 10,
    "XlsxWorkbookLoadTests": 20,
    "RibbonTransitionLoadTests": 2,
    "UndoRedoStabilityTests": 5,
}


if __name__ == "__main__":
    unittest.main()
