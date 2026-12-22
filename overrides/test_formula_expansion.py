"""Regression tests for the expanded LXC formula-function subset."""
import unittest
import app


class ExpandedFormulaFunctionTests(unittest.TestCase):
    def assertFormula(self, formula, expected):
        actual = app.safe_eval_formula(formula, {
            "A1": 1, "A2": 2, "A3": 3, "A4": None,
            "B1": 10, "B2": 20, "B3": 30, "B4": "",
        })
        self.assertEqual(actual, expected, formula)

    def test_text_and_information_functions(self):
        cases = [
            ('=COUNTBLANK(A1:A4)', "1"),
            ('=ISBLANK(A4)', "TRUE"),
            ('=ISNUMBER(A1)', "TRUE"),
            ('=ISTEXT("LXC")', "TRUE"),
            ('=ISLOGICAL(TRUE)', "TRUE"),
            ('=EXACT("Excel","excel")', "FALSE"),
            ('=PROPER("lxc viet excel")', "Lxc Viet Excel"),
            ('=VALUE("1,234")', "1234"),
            ('=MID("EXCEL",2,3)', "XCE"),
            ('=FIND("c","Excel")', "3"),
            ('=SEARCH("C","Excel")', "3"),
            ('=SUBSTITUTE("a-a-a","a","x",2)', "a-x-a"),
            ('=REPLACE("ABCDE",2,2,"xy")', "AxyDE"),
            ('=REPT("ab",3)', "ababab"),
        ]
        for formula, expected in cases:
            with self.subTest(formula=formula):
                self.assertFormula(formula, expected)

    def test_rounding_and_numeric_functions(self):
        cases = [
            ("=ROUND(2.5,0)", "3"),
            ("=ROUND(-2.5,0)", "-3"),
            ("=ROUND(1.245,2)", "1.25"),
            ("=ROUND(149,-1)", "150"),
            ("=ROUNDUP(12.341,2)", "12.35"),
            ("=ROUNDUP(-12.341,2)", "-12.35"),
            ("=ROUNDDOWN(12.349,2)", "12.34"),
            ("=ROUNDDOWN(-12.349,2)", "-12.34"),
            ("=CEILING(11,3)", "12"),
            ("=FLOOR(11,3)", "9"),
            ("=CEILING(-11,3)", "-9"),
            ("=FLOOR(-11,3)", "-12"),
            ("=QUOTIENT(-7,3)", "-2"),
            ("=MROUND(10,3)", "9"),
            ("=LARGE(A1:A3,1)", "3"),
            ("=SMALL(A1:A3,2)", "2"),
            ("=VAR(A1:A3)", "1"),
            ("=STDEV(A1:A3)", "1"),
            ("=VARP(A1:A3)", "0.6666666666666666"),
            ("=SUMPRODUCT(A1:A3,B1:B3)", "140"),
        ]
        for formula, expected in cases:
            with self.subTest(formula=formula):
                self.assertFormula(formula, expected)

    def test_date_and_time_functions(self):
        cases = [
            ("=YEAR(DATE(2024,2,29))", "2024"),
            ("=MONTH(DATE(2024,2,29))", "2"),
            ("=DAY(DATE(2024,2,29))", "29"),
            ("=YEAR(DATE(2024,13,1))", "2025"),
            ("=MONTH(DATE(2024,13,1))", "1"),
            ("=HOUR(TIME(15,22,30))", "15"),
            ("=MINUTE(TIME(15,22,30))", "22"),
            ("=SECOND(TIME(15,22,30))", "30"),
            ("=WEEKDAY(DATE(2024,2,29),2)", "4"),
            ("=WEEKDAY(DATE(2024,2,29),3)", "3"),
        ]
        for formula, expected in cases:
            with self.subTest(formula=formula):
                self.assertFormula(formula, expected)

    def test_dynamic_date_functions_return_excel_serials(self):
        for formula in ("=TODAY()", "=NOW()"):
            with self.subTest(formula=formula):
                result = app.safe_eval_formula(formula, {})
                self.assertTrue(float(result) > 40000, (formula, result))

    def test_invalid_arguments_return_excel_style_errors(self):
        self.assertFormula('=FIND("z","Excel")', "#VALUE!")
        self.assertFormula("=LARGE(A1:A3,0)", "#VALUE!")
        self.assertFormula("=QUOTIENT(1,0)", "#DIV/0!")

if __name__ == "__main__":
    unittest.main(verbosity=2)
