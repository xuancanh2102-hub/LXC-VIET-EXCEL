import unittest
import app

class ModernLookupFormulaTests(unittest.TestCase):
    def calc(self, formula, cells=None):
        return app.safe_eval_formula(formula, cells or {})

    def test_xlookup_exact_and_reverse_search(self):
        cells = {"A1":"A", "A2":"B", "A3":"A", "B1":10, "B2":20, "B3":30}
        self.assertEqual(self.calc('=XLOOKUP("A",A1:A3,B1:B3)', cells), "10")
        self.assertEqual(self.calc('=XLOOKUP("A",A1:A3,B1:B3,"missing",0,-1)', cells), "30")

    def test_xlookup_not_found_and_ifna(self):
        cells = {"A1":"North", "B1":5}
        self.assertEqual(self.calc('=XLOOKUP("South",A1:A1,B1:B1,"N/A")', cells), "N/A")
        self.assertEqual(self.calc('=IFNA(XLOOKUP("South",A1:A1,B1:B1),"fallback")', cells), "fallback")

    def test_xlookup_next_smaller_and_next_larger(self):
        cells = {"A1":10, "A2":20, "A3":30, "B1":"low", "B2":"mid", "B3":"high"}
        self.assertEqual(self.calc("=XLOOKUP(25,A1:A3,B1:B3,"#N/A",-1)", cells), "mid")
        self.assertEqual(self.calc("=XLOOKUP(25,A1:A3,B1:B3,"#N/A",1)", cells), "high")

    def test_xlookup_wildcard(self):
        cells = {"A1":"Alpha", "A2":"Beta", "B1":1, "B2":2}
        self.assertEqual(self.calc('=XLOOKUP("Al*",A1:A2,B1:B2,"",2)', cells), "1")

    def test_xlookup_rejects_mismatched_arrays_and_bad_modes(self):
        cells = {"A1":1, "A2":2, "B1":10}
        self.assertEqual(self.calc("=XLOOKUP(1,A1:A2,B1:B1)", cells), "#VALUE!")
        self.assertEqual(self.calc("=XLOOKUP(1,A1:A2,A1:A2,,9)", cells), "#VALUE!")

    def test_xmatch_returns_one_based_position(self):
        cells = {"A1":"Jan", "A2":"Feb", "A3":"Mar"}
        self.assertEqual(self.calc('=XMATCH("Feb",A1:A3)', cells), "2")
        self.assertEqual(self.calc('=XMATCH("Apr",A1:A3)', cells), "#N/A")

    def test_xmatch_nearest_match_modes(self):
        cells = {"A1":10, "A2":20, "A3":30}
        self.assertEqual(self.calc("=XMATCH(25,A1:A3,-1)", cells), "2")
        self.assertEqual(self.calc("=XMATCH(25,A1:A3,1)", cells), "3")

    def test_textjoin_ignores_empty_and_keeps_empty_when_requested(self):
        cells = {"A1":"red", "A2":"", "A3":"blue"}
        self.assertEqual(self.calc('=TEXTJOIN(", ",TRUE,A1:A3)', cells), "red, blue")
        self.assertEqual(self.calc('=TEXTJOIN(",",FALSE,A1:A3)', cells), "red,,blue")

    def test_xor_choose_switch(self):
        self.assertEqual(self.calc("=XOR(TRUE,FALSE,TRUE)"), "FALSE")
        self.assertEqual(self.calc('=CHOOSE(2,"one","two","three")'), "two")
        self.assertEqual(self.calc('=SWITCH("B","A",1,"B",2,0)'), "2")
        self.assertEqual(self.calc('=SWITCH("C","A",1,"B",2,0)'), "0")

if __name__ == "__main__":
    unittest.main()
