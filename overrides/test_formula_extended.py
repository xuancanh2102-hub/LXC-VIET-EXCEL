import unittest
import app

class ExtendedFormulaTests(unittest.TestCase):
    def calc(self, formula, cells=None):
        return app.safe_eval_formula(formula, cells or {})

    def test_information_and_blank_functions(self):
        cells = {"A1": None, "A2": "", "A3": 12, "A4": "text", "A5": True}
        self.assertEqual(self.calc("=COUNTBLANK(A1:A5)", cells), "2")
        self.assertEqual(self.calc("=ISBLANK(A1)", cells), "TRUE")
        self.assertEqual(self.calc("=ISBLANK(A2)", cells), "FALSE")
        self.assertEqual(self.calc("=ISNUMBER(A3)", cells), "TRUE")
        self.assertEqual(self.calc("=ISTEXT(A4)", cells), "TRUE")
        self.assertEqual(self.calc("=ISLOGICAL(A5)", cells), "TRUE")

    def test_logical_and_selection_functions(self):
        self.assertEqual(self.calc("=XOR(TRUE,FALSE,TRUE)"), "FALSE")
        self.assertEqual(self.calc("=XOR(TRUE,FALSE,FALSE)"), "TRUE")
        self.assertEqual(self.calc('=CHOOSE(2,"red","green","blue")'), "green")
        self.assertEqual(self.calc("=CHOOSE(1,10,1/0)"), "10")
        self.assertEqual(self.calc("=CHOOSE(2,1,20,1/0)"), "20")
        self.assertEqual(self.calc("=CHOOSE(0,10,20)"), "#VALUE!")

    def test_integer_and_combinatoric_functions(self):
        self.assertEqual(self.calc("=EVEN(3)"), "4")
        self.assertEqual(self.calc("=EVEN(-3)"), "-4")
        self.assertEqual(self.calc("=ODD(4)"), "5")
        self.assertEqual(self.calc("=ODD(-4)"), "-5")
        self.assertEqual(self.calc("=FACT(5)"), "120")
        self.assertEqual(self.calc("=COMBIN(5,2)"), "10")
        self.assertEqual(self.calc("=GCD(24,36,60)"), "12")
        self.assertEqual(self.calc("=LCM(4,6,10)"), "60")
        self.assertEqual(self.calc("=FACT(0)"), "1")
        self.assertEqual(self.calc("=GCD(A1:A3)", {"A1": 18, "A2": 24, "A3": 30}), "6")
        self.assertEqual(self.calc("=LCM(0,6)"), "0")
        self.assertEqual(self.calc("=FACT(-1)"), "#VALUE!")

    def test_textjoin_handles_ranges_and_empty_values(self):
        cells = {"A1": "North", "A2": "", "A3": "South", "A4": None}
        self.assertEqual(self.calc('=TEXTJOIN("-",TRUE,A1:A4)', cells), "North-South")
        self.assertEqual(self.calc('=TEXTJOIN("-",FALSE,A1:A3)', cells), "North--South")
        self.assertEqual(self.calc('=TEXTJOIN(",",TRUE,"A","B","C")'), "A,B,C")

    def test_text_functions(self):
        self.assertEqual(self.calc('=PROPER("hello WORLD")'), "Hello World")
        self.assertEqual(self.calc('=MID("abcdef",2,3)'), "bcd")
        self.assertEqual(self.calc('=FIND("cd","abcdef")'), "3")
        self.assertEqual(self.calc('=SEARCH("C?","abcdef")'), "3")
        self.assertEqual(self.calc('=SEARCH("~*","a*b")'), "2")
        self.assertEqual(self.calc('=SEARCH("a~?","a?x")'), "1")
        self.assertEqual(self.calc('=SEARCH("~~","a~b")'), "2")
        self.assertEqual(self.calc('=SUBSTITUTE("a-b-a","a","x",2)'), "a-b-x")
        self.assertEqual(self.calc('=REPLACE("abcdef",2,3,"XY")'), "aXYef")
        self.assertEqual(self.calc('=REPT("ab",3)'), "ababab")
        self.assertEqual(self.calc('=EXACT("Abc","Abc")'), "TRUE")
        self.assertEqual(self.calc('=EXACT("Abc","abc")'), "FALSE")

    def test_numeric_rounding_and_rank_functions(self):
        self.assertEqual(self.calc("=ROUNDUP(1.231,2)"), "1.24")
        self.assertEqual(self.calc("=ROUNDDOWN(-1.239,2)"), "-1.23")
        self.assertEqual(self.calc("=CEILING(12,5)"), "15")
        self.assertEqual(self.calc("=FLOOR(12,5)"), "10")
        self.assertEqual(self.calc("=QUOTIENT(-7,3)"), "-2")
        self.assertEqual(self.calc("=MROUND(10,3)"), "9")
        self.assertEqual(self.calc("=LARGE(A1:A4,2)", {"A1": 2, "A2": 9, "A3": 5, "A4": 1}), "5")
        self.assertEqual(self.calc("=SMALL(A1:A4,2)", {"A1": 2, "A2": 9, "A3": 5, "A4": 1}), "2")

    def test_lookup_functions(self):
        cells = {
            "A1": "A001", "A2": "A002", "A3": "A003",
            "B1": "Lan", "B2": "Mai", "B3": "Nam",
            "C1": 10, "C2": 20, "C3": 30,
            "F1": 1, "G1": 2,
            "F2": "One", "G2": "Two",
            "F3": "I", "G3": "II",
        }
        self.assertEqual(self.calc("=VLOOKUP(\"A002\",A1:C3,2,FALSE)", cells), "Mai")
        self.assertEqual(self.calc("=VLOOKUP(\"A003\",A1:C3,3,FALSE)", cells), "30")
        self.assertEqual(self.calc("=HLOOKUP(2,F1:G3,2,FALSE)", cells), "Two")
        self.assertEqual(self.calc("=INDEX(A1:C3,2,3)", cells), "20")
        self.assertEqual(self.calc("=INDEX(B1:B3,3)", cells), "Nam")
        self.assertEqual(self.calc("=MATCH(\"A003\",A1:A3,0)", cells), "3")
        self.assertEqual(self.calc("=MATCH(20,C1:C3,0)", cells), "2")
        self.assertEqual(self.calc("=MATCH(25,C1:C3,1)", cells), "2")
        self.assertEqual(self.calc("=VLOOKUP(\"missing\",A1:C3,2,FALSE)", cells), "#VALUE!")

    def test_xlookup_and_xmatch(self):
        cells = {
            "A1": "A001", "A2": "A002", "A3": "A003",
            "B1": "Lan", "B2": "Mai", "B3": "Nam",
            "C1": 10, "C2": 20, "C3": 30,
        }
        self.assertEqual(self.calc('=XLOOKUP("A002",A1:A3,B1:B3)', cells), "Mai")
        self.assertEqual(self.calc('=XLOOKUP("missing",A1:A3,B1:B3,"Không có")', cells), "Không có")
        self.assertEqual(self.calc('=XLOOKUP(25,C1:C3,B1:B3,"",-1)', cells), "Mai")
        self.assertEqual(self.calc('=XLOOKUP(25,C1:C3,B1:B3,"",1)', cells), "Nam")
        self.assertEqual(self.calc('=XMATCH("A003",A1:A3)', cells), "3")
        self.assertEqual(self.calc('=XMATCH("A001",A1:A3,0,-1)', cells), "1")
        self.assertEqual(self.calc('=XMATCH("missing",A1:A3)', cells), "#N/A")

    def test_xlookup_requires_matching_lookup_and_return_orientation(self):
        cells = {
            "A1": 1, "A2": 2, "A3": 3,
            "B1": "One", "B2": "Two", "B3": "Three",
            "D1": 1, "E1": 2, "F1": 3,
            "D2": "One", "E2": "Two", "F2": "Three",
        }
        # A vertical lookup and vertical return vector are valid.
        self.assertEqual(self.calc("=XLOOKUP(2,A1:A3,B1:B3)", cells), "Two")
        # A horizontal lookup and horizontal return vector are valid.
        self.assertEqual(self.calc("=XLOOKUP(2,D1:F1,D2:F2)", cells), "Two")
        # Equal cell counts do not make perpendicular vectors compatible.
        self.assertEqual(self.calc("=XLOOKUP(2,A1:A3,D2:F2)", cells), "#VALUE!")
        self.assertEqual(self.calc("=XLOOKUP(2,D1:F1,B1:B3)", cells), "#VALUE!")

    def test_statistics_and_sumproduct(self):
        self.assertEqual(self.calc("=VARP(A1:A3)", {"A1": 1, "A2": 2, "A3": 3}), "0.6666666666666666")
        self.assertEqual(self.calc("=SUMPRODUCT(A1:A3,B1:B3)", {"A1": 1, "A2": 2, "A3": 3, "B1": 4, "B2": 5, "B3": 6}), "32")

    def test_sumproduct_rejects_mismatched_array_lengths(self):
        result = self.calc("=SUMPRODUCT(A1:A3,B1:B2)", {
            "A1": 1, "A2": 2, "A3": 3, "B1": 4, "B2": 5
        })
        self.assertEqual(result, "#VALUE!")

    def test_sumproduct_rejects_different_shapes_with_equal_cell_count(self):
        result = self.calc("=SUMPRODUCT(A1:B2,C1:C4)", {
            "A1": 1, "B1": 2, "A2": 3, "B2": 4,
            "C1": 5, "C2": 6, "C3": 7, "C4": 8
        })
        self.assertEqual(result, "#VALUE!")

    def test_sumproduct_ignores_text_and_blanks_in_ranges(self):
        self.assertEqual(self.calc("=SUMPRODUCT(A1:A3,B1:B3)", {
            "A1": 2, "A2": "note", "A3": None,
            "B1": 3, "B2": 100, "B3": 7
        }), "6")

    def test_value_conversion(self):
        self.assertEqual(self.calc('=VALUE("123.5")'), "123.5")
        self.assertEqual(self.calc('=VALUE("123")'), "123")

if __name__ == "__main__":
    unittest.main()
