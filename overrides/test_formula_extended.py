import unittest
import app

class ExtendedFormulaTests(unittest.TestCase):
    def calc(self, formula, cells=None):
        return app.safe_eval_formula(formula, cells or {})

    def test_information_and_blank_functions(self):
        cells = {"A1": None, "A2": "", "A3": 12, "A4": "text", "A5": True}
        self.assertEqual(self.calc("=COUNTBLANK(A1:A5)", cells), "2")
        self.assertEqual(self.calc("=ISBLANK(A1)", cells), "TRUE")
        self.assertEqual(self.calc("=ISNUMBER(A3)", cells), "TRUE")
        self.assertEqual(self.calc("=ISTEXT(A4)", cells), "TRUE")
        self.assertEqual(self.calc("=ISLOGICAL(A5)", cells), "TRUE")

    def test_text_functions(self):
        self.assertEqual(self.calc('=PROPER("hello WORLD")'), "Hello World")
        self.assertEqual(self.calc('=MID("abcdef",2,3)'), "bcd")
        self.assertEqual(self.calc('=FIND("cd","abcdef")'), "3")
        self.assertEqual(self.calc('=SEARCH("C?","abcdef")'), "3")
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

    def test_statistics_and_sumproduct(self):
        self.assertEqual(self.calc("=VARP(A1:A3)", {"A1": 1, "A2": 2, "A3": 3}), "0.6666666666666666")
        self.assertEqual(self.calc("=SUMPRODUCT(A1:A3,B1:B3)", {"A1": 1, "A2": 2, "A3": 3, "B1": 4, "B2": 5, "B3": 6}), "32")

    def test_sumproduct_rejects_mismatched_array_lengths(self):
        result = self.calc("=SUMPRODUCT(A1:A3,B1:B2)", {
            "A1": 1, "A2": 2, "A3": 3, "B1": 4, "B2": 5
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

    def test_conditional_aggregate_functions(self):
        cells = {"A1": 2, "A2": 6, "A3": 9, "A4": 4,
                 "B1": 5, "B2": 20, "B3": 30, "B4": 10}
        self.assertEqual(self.calc('=COUNTIF(A1:A4,">5")', cells), "2")
        self.assertEqual(self.calc('=SUMIF(A1:A4,">5",B1:B4)', cells), "50")
        self.assertEqual(self.calc('=AVERAGEIF(A1:A4,">5",B1:B4)', cells), "25")
        self.assertEqual(self.calc('=COUNTIF(A1:A4,"<=4")', cells), "2")

    def test_conditional_aggregate_text_wildcards_and_range_mismatch(self):
        cells = {"A1": "Apple", "A2": "Apricot", "A3": "Banana",
                 "B1": 2, "B2": 3, "B3": 5}
        self.assertEqual(self.calc('=COUNTIF(A1:A3,"Ap*")', cells), "2")
        self.assertEqual(self.calc('=SUMIF(A1:A3,"Ap*",B1:B3)', cells), "5")
        self.assertEqual(self.calc('=SUMIF(A1:A3,"Ap*",B1:B2)', cells), "#VALUE!")


    def test_sumifs_and_countifs_multiple_criteria_ignore_text_and_blanks(self):
        cells = {
            "A1": "North", "A2": "North", "A3": "South", "A4": "North",
            "B1": 12, "B2": 8, "B3": 20, "B4": 15,
            "C1": 10, "C2": "not a number", "C3": 99, "C4": None,
        }
        self.assertEqual(
            self.calc('=SUMIFS(C1:C4,A1:A4,"North",B1:B4,">10")', cells),
            "10",
        )
        self.assertEqual(
            self.calc('=COUNTIFS(A1:A4,"North",B1:B4,">10")', cells),
            "2",
        )
        self.assertEqual(self.calc('=SUMIF(A1:A4,"North",C1:C4)', cells), "10")

    def test_countifs_and_sumifs_reject_mismatched_ranges(self):
        cells = {"A1": "North", "A2": "South", "B1": 5, "B2": 10, "C1": 3}
        self.assertEqual(self.calc('=COUNTIFS(A1:A2,"North",B1:B1,">0")', cells), "#VALUE!")
        self.assertEqual(self.calc('=SUMIFS(C1:C1,A1:A2,"North")', cells), "#VALUE!")


    def test_let_scoped_variables_and_sequential_bindings(self):
        self.assertEqual(self.calc("=LET(price,12,qty,3,price*qty)"), "36")
        self.assertEqual(self.calc("=LET(base,5,step,base+2,step*2)"), "14")
        self.assertEqual(self.calc("=LET(rate,0.1,amount,200,amount*rate+5)"), "25")

    def test_ifs_is_lazy_and_returns_na_without_match(self):
        self.assertEqual(self.calc('=IFS(2>1,"first",1/0>0,"second")'), "first")
        self.assertEqual(self.calc('=IFS(1>2,"no",2>3,"no")'), "#N/A")
        self.assertEqual(self.calc('=IFS(FALSE,1/0,TRUE,42)'), "42")

    def test_textbefore_textafter_instances_and_fallback(self):
        self.assertEqual(self.calc('=TEXTBEFORE("one/two/three","/",2)'), "one/two")
        self.assertEqual(self.calc('=TEXTAFTER("one/two/three","/",-1)'), "three")
        self.assertEqual(self.calc('=TEXTBEFORE("Alpha-Beta","-")'), "Alpha")
        self.assertEqual(self.calc('=TEXTAFTER("Alpha-Beta","-")'), "Beta")
        self.assertEqual(self.calc('=TEXTBEFORE("abc","x",1,0,FALSE,"missing")'), "missing")

    def test_textbefore_textafter_case_insensitive_and_invalid_arguments(self):
        self.assertEqual(self.calc('=TEXTAFTER("North-SOUTH","-south",1,1)'), "")
        self.assertEqual(self.calc('=TEXTBEFORE("abc","",1)'), "#VALUE!")
        self.assertEqual(self.calc('=TEXTAFTER("abc","x",0)'), "#VALUE!")


if __name__ == "__main__":
    unittest.main()
