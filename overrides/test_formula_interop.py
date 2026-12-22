"""Differential formula checks against LibreOffice Calc.

The application and the independent spreadsheet engine evaluate the same
formula workbook. A skip is treated as a failure by the CI workflow, which
must install LibreOffice before discovering this test.
"""
import math
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

import openpyxl
from openpyxl import Workbook
import app


class FormulaInteroperabilityTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.soffice = shutil.which("soffice")
        if not cls.soffice:
            candidates = [
                Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
                Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
            ]
            cls.soffice = next((str(p) for p in candidates if p.is_file()), None)
        if not cls.soffice:
            raise RuntimeError("LibreOffice Calc is required; interoperability suite must not be skipped.")

    def test_formula_results_match_independent_calc_engine(self):
        values = {
            "A1": 1, "A2": 2, "A3": 3, "A4": None,
            "B1": 10, "B2": 20, "B3": 30,
        }
        formulas = [
            ("SUM", "=SUM(A1:A3)"),
            ("AVERAGE", "=AVERAGE(A1:A3)"),
            ("COUNT", "=COUNT(A1:A4)"),
            ("COUNTBLANK", "=COUNTBLANK(A1:A4)"),
            ("ROUND_POSITIVE_TIE", "=ROUND(2.5,0)"),
            ("ROUND_NEGATIVE_TIE", "=ROUND(-2.5,0)"),
            ("ROUNDUP", "=ROUNDUP(12.341,2)"),
            ("ROUNDDOWN_NEGATIVE", "=ROUNDDOWN(-12.349,2)"),
            ("CEILING", "=CEILING(11,3)"),
            ("FLOOR", "=FLOOR(11,3)"),
            ("QUOTIENT", "=QUOTIENT(-7,3)"),
            ("MROUND", "=MROUND(10,3)"),
            ("LARGE", "=LARGE(A1:A3,1)"),
            ("SMALL", "=SMALL(A1:A3,2)"),
            ("VAR", "=VAR(A1:A3)"),
            ("STDEV", "=STDEV(A1:A3)"),
            ("VARP", "=VARP(A1:A3)"),
            ("STDEVP", "=STDEVP(A1:A3)"),
            ("SUMPRODUCT", "=SUMPRODUCT(A1:A3,B1:B3)"),
            ("COUNTIF", "=COUNTIF(A1:A3,\">1\")"),
            ("SUMIF", "=SUMIF(A1:A3,\">1\")"),
            ("MID", '=MID("EXCEL",2,3)'),
            ("FIND", '=FIND("c","Excel")'),
            ("SEARCH", '=SEARCH("C","Excel")'),
            ("SUBSTITUTE", '=SUBSTITUTE("a-a-a","a","x",2)'),
            ("REPLACE", '=REPLACE("ABCDE",2,2,"xy")'),
            ("PROPER", '=PROPER("lxc viet excel")'),
            ("VALUE", '=VALUE("1234")'),
            ("YEAR", "=YEAR(DATE(2024,2,29))"),
            ("MONTH", "=MONTH(DATE(2024,2,29))"),
            ("DAY", "=DAY(DATE(2024,2,29))"),
            ("WEEKDAY", "=WEEKDAY(DATE(2024,2,29),2)"),
            ("HOUR", "=HOUR(TIME(15,22,30))"),
            ("MINUTE", "=MINUTE(TIME(15,22,30))"),
            ("SECOND", "=SECOND(TIME(15,22,30))"),
        ]

        with tempfile.TemporaryDirectory(prefix="lxc_formula_interop_") as td:
            root = Path(td)
            source = root / "formula_fixtures.xlsx"
            output_dir = root / "recalculated"
            profile_dir = root / "lo_profile"
            output_dir.mkdir()
            profile_dir.mkdir()

            wb = Workbook()
            ws = wb.active
            ws.title = "Fixtures"
            for coordinate, value in values.items():
                ws[coordinate] = value
            for index, (name, formula) in enumerate(formulas, start=1):
                ws.cell(index, 4, name)
                ws.cell(index, 5, formula)
            wb.calculation.fullCalcOnLoad = True
            wb.calculation.forceFullCalc = True
            wb.calculation.calcMode = "auto"
            wb.save(source)

            command = [
                self.soffice,
                "--headless",
                "-env:UserInstallation=" + profile_dir.as_uri(),
                "--convert-to", "xlsx",
                "--outdir", str(output_dir),
                str(source),
            ]
            completed = subprocess.run(
                command, capture_output=True, text=True, timeout=120, check=False
            )
            recalculated = output_dir / source.name
            self.assertEqual(
                completed.returncode, 0,
                "LibreOffice conversion failed: " + completed.stdout + completed.stderr
            )
            self.assertTrue(recalculated.is_file(), "LibreOffice did not create recalculated XLSX")

            result = openpyxl.load_workbook(recalculated, data_only=True, read_only=True)
            result_ws = result["Fixtures"]
            differences = []
            for index, (name, formula) in enumerate(formulas, start=1):
                lxc_value = app.safe_eval_formula(formula, values)
                calc_value = result_ws.cell(index, 5).value
                if isinstance(calc_value, (int, float)) and not isinstance(calc_value, bool):
                    try:
                        lxc_numeric = float(lxc_value)
                    except (TypeError, ValueError):
                        differences.append((name, formula, lxc_value, calc_value))
                        continue
                    if not math.isclose(lxc_numeric, float(calc_value), rel_tol=1e-9, abs_tol=1e-9):
                        differences.append((name, formula, lxc_value, calc_value))
                elif isinstance(calc_value, bool):
                    lxc_bool = str(lxc_value).upper() == "TRUE"
                    if lxc_bool != calc_value:
                        differences.append((name, formula, lxc_value, calc_value))
                elif str(lxc_value) != str(calc_value):
                    differences.append((name, formula, lxc_value, calc_value))
            result.close()
            self.assertEqual(
                differences, [],
                "LXC formula results differ from independent Calc results:\n" +
                "\n".join(map(str, differences))
            )


if __name__ == "__main__":
    unittest.main(verbosity=2)
