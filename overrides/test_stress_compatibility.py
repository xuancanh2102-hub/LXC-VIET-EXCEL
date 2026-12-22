"""High-volume compatibility and regression tests for LXC VIET EXCEL.

The generated test methods are intentionally individual unittest cases so CI
reports a real count of independent formula, CSV, and XLSX scenarios.
"""
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
import app


class _Root:
    def title(self, *args):
        self.window_title = args[0] if args else ""
    def clipboard_clear(self):
        self.clip = ""
    def clipboard_append(self, value):
        self.clip = value
    def clipboard_get(self):
        return getattr(self, "clip", "")


class _Status:
    def config(self, **kwargs):
        self.text = kwargs.get("text", "")


def _make_app():
    obj = app.SpreadsheetApp.__new__(app.SpreadsheetApp)
    obj.root = _Root()
    obj.status = _Status()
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


class FormulaStressTests(unittest.TestCase):
    def assert_formula(self, formula, expected, cells=None):
        actual = app.safe_eval_formula(formula, cells or {})
        if isinstance(expected, float):
            self.assertAlmostEqual(float(actual), expected, places=8, msg=formula)
        else:
            self.assertEqual(actual, expected, formula)


def _add_formula_test(name, formula, expected, cells=None):
    def test(self):
        self.assert_formula(formula, expected, cells)
    test.__name__ = name
    setattr(FormulaStressTests, name, test)


_case = 0
# 120 arithmetic and operator-precedence cases: six operators x twenty values.
for _i in range(1, 21):
    _a = _i + 3
    _b = (_i % 7) + 1
    _entries = [
        (f"={_a}+{_b}", float(_a + _b)),
        (f"={_a}-{_b}", float(_a - _b)),
        (f"={_a}*{_b}", float(_a * _b)),
        (f"={_a * _b}/{_b}", float(_a)),
        (f"={_a * _b}%{_b + 1}", float((_a * _b) % (_b + 1))),
        (f"={_i % 5 + 1}^{_i % 3 + 1}", float((_i % 5 + 1) ** (_i % 3 + 1))),
    ]
    for _formula, _expected in _entries:
        _case += 1
        _add_formula_test(f"test_formula_{_case:03d}", _formula, _expected)

# 60 comparison cases cover all relational operators and both true/false paths.
for _i in range(1, 11):
    _a, _b = _i, 11 - _i
    for _op, _fn in [
        (">", lambda a, b: a > b),
        ("<", lambda a, b: a < b),
        (">=", lambda a, b: a >= b),
        ("<=", lambda a, b: a <= b),
        ("=", lambda a, b: a == b),
        ("<>", lambda a, b: a != b),
    ]:
        _case += 1
        _expected = "TRUE" if _fn(_a, _b) else "FALSE"
        _add_formula_test(f"test_formula_{_case:03d}", f"={_a}{_op}{_b}", _expected)

# 30 cell-reference and dependent-formula cases.
for _i in range(1, 31):
    _cells = {"A1": _i, "B1": _i * 3, "C1": "=A1*2"}
    _case += 1
    _add_formula_test(f"test_formula_{_case:03d}", "=A1+B1", float(_i * 4), _cells)
    _case += 1
    _add_formula_test(f"test_formula_{_case:03d}", "=C1+1", float(_i * 2 + 1), _cells)

# 90 aggregate-function tests over real worksheet ranges, including text/blanks.
for _n in range(1, 16):
    _cells = {f"A{_j}": _j for _j in range(1, _n + 1)}
    _cells[f"A{_n + 1}"] = "note"
    _cells[f"A{_n + 2}"] = None
    _range = f"A1:A{_n}"
    _range_all = f"A1:A{_n + 2}"
    _numeric = list(range(1, _n + 1))
    _entries = [
        (f"=SUM({_range})", float(sum(_numeric))),
        (f"=AVERAGE({_range})", float(sum(_numeric) / _n)),
        (f"=MIN({_range})", float(min(_numeric))),
        (f"=MAX({_range})", float(max(_numeric))),
        (f"=COUNT({_range_all})", float(_n)),
        (f"=COUNTA({_range_all})", float(_n + 1)),
    ]
    for _formula, _expected in _entries:
        _case += 1
        _add_formula_test(f"test_formula_{_case:03d}", _formula, _expected, _cells)

# 90 text/rounding tests.
for _n in range(1, 11):
    _text = "ABCDEFGHIJ"
    _entries = [
        (f'=LEFT("{_text}",{_n})', _text[:_n]),
        (f'=RIGHT("{_text}",{_n})', _text[-_n:]),
        (f'=LEN("{"X" * _n}")', str(_n)),
        (f'=UPPER("Lxc-Viet-{_n}")', f"LXC-VIET-{_n}"),
        (f'=LOWER("LXC-VIET-{_n}")', f"lxc-viet-{_n}"),
        (f'=TRIM("  LXC   Viet {_n}  ")', f"LXC Viet {_n}"),
        (f'=CONCAT("LXC","VIET",{_n})', f"LXCVIET{_n}"),
        (f'=CONCATENATE("Sheet",{_n})', f"Sheet{_n}"),
        (f"=ROUND({_n * 13}/10,1)", str(int(round(_n * 1.3, 1))) if round(_n * 1.3, 1).is_integer() else str(round(_n * 1.3, 1))),
    ]
    for _formula, _expected in _entries:
        _case += 1
        _add_formula_test(f"test_formula_{_case:03d}", _formula, _expected)

# 40 Boolean/control-flow tests.
for _n in range(1, 11):
    _entries = [
        (f'=IF({_n}>5,"PASS","CHECK")', "PASS" if _n > 5 else "CHECK"),
        (f"=AND({_n}>0,{_n}<20)", "TRUE"),
        (f"=OR({_n}<0,{_n}>=5)", "TRUE" if _n >= 5 else "FALSE"),
        (f"=NOT({_n}>{_n})", "TRUE"),
    ]
    for _formula, _expected in _entries:
        _case += 1
        _add_formula_test(f"test_formula_{_case:03d}", _formula, _expected)

# Explicit error and safe-evaluation checks.
for _formula, _expected in [
    ("=1/0", "#DIV/0!"),
    ("=UNKNOWN_FUNCTION(1)", "#NAME?"),
    ("=1+", "#VALUE!"),
    ('=__import__("os")', "#NAME?"),
    ('=open("private.txt")', "#NAME?"),
]:
    _case += 1
    _add_formula_test(f"test_formula_{_case:03d}", _formula, _expected)

FORMULA_STRESS_CASES = _case


class XlsxRoundTripStressTests(unittest.TestCase):
    pass


def _xlsx_roundtrip_case(n):
    def test(self):
        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / f"fixture_{n}.xlsx"
            output = Path(td) / f"roundtrip_{n}.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Data"
            ws.append(["Code", "Quantity", "Unit price", "Amount"])
            ws.append([f"{n:05d}", n, n * 125, f"=B2*C2"])
            ws["A1"].font = Font(bold=True, color="FFFFFF")
            ws["A1"].fill = PatternFill("solid", fgColor="1F4E78")
            ws["C2"].number_format = "#,##0.00"
            ws.freeze_panes = "B2"
            ws.auto_filter.ref = "A1:D2"
            ws.merge_cells("F1:G1")
            ws["F1"] = "LXC compatibility"
            validation = DataValidation(type="whole", operator="greaterThan", formula1="0")
            ws.add_data_validation(validation)
            validation.add("B2:B500")
            wb.create_sheet("中文").append(["越南", "glass", n])
            wb.save(source)

            instance = _make_app()
            with mock.patch.object(app.messagebox, "showerror") as showerror, \
                 mock.patch.object(app.messagebox, "showinfo"):
                instance.open_file(source)
                self.assertEqual(showerror.call_count, 0)
                self.assertTrue(instance.save_to(output))

            result = openpyxl.load_workbook(output, data_only=False)
            data = result["Data"]
            self.assertEqual(data["A2"].value, f"{n:05d}")
            self.assertEqual(data["B2"].value, n)
            self.assertEqual(data["D2"].value, "=B2*C2")
            self.assertEqual(data.freeze_panes, "B2")
            self.assertIn("F1:G1", {str(x) for x in data.merged_cells.ranges})
            self.assertTrue(data["A1"].font.bold)
            self.assertEqual(data["A1"].fill.fgColor.rgb[-6:], "1F4E78")
            self.assertEqual(len(data.data_validations.dataValidation), 1)
            self.assertEqual(result.sheetnames, ["Data", "中文"])
            self.assertEqual(result["中文"]["C1"].value, n)
    test.__name__ = f"test_xlsx_roundtrip_variant_{n:02d}"
    setattr(XlsxRoundTripStressTests, test.__name__, test)


for _n in range(1, 21):
    _xlsx_roundtrip_case(_n)


class CsvInteroperabilityStressTests(unittest.TestCase):
    pass


def _csv_case(delimiter, encoding, index):
    def test(self):
        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / f"sample_{index}.csv"
            rows = [
                ["Code", "Description", "Quantity"],
                [f"{index:05d}", "Glass", str(index + 10)],
                [f"{index + 1:05d}", "Machine", str(index + 20)],
            ]
            body = "\n".join(delimiter.join(row) for row in rows) + "\n"
            source.write_bytes(body.encode(encoding))
            instance = _make_app()
            with mock.patch.object(app.messagebox, "showerror") as showerror:
                instance.open_file(source)
            self.assertEqual(showerror.call_count, 0)
            ws = instance.wb.active
            self.assertEqual(ws["A2"].value, f"{index:05d}")
            self.assertEqual(ws["B2"].value, "Glass")
            self.assertEqual(ws["C3"].value, str(index + 20))
    test.__name__ = f"test_csv_{index:02d}_{encoding.replace('-', '_')}_{ord(delimiter):02x}"
    setattr(CsvInteroperabilityStressTests, test.__name__, test)


_csv_index = 0
for _delimiter in [",", ";", "\t", "|"]:
    for _encoding in ["utf-8-sig", "utf-16", "cp1258", "cp1252"]:
        _csv_index += 1
        _csv_case(_delimiter, _encoding, _csv_index)


if __name__ == "__main__":
    unittest.main()
