import unittest
import app

class FormulaTextAdvanced080Tests(unittest.TestCase):
    def calc(self, formula, cells=None):
        return app.safe_eval_formula(formula, cells or {})

    def test_exact_is_case_sensitive(self):
        self.assertEqual(self.calc('=EXACT("LXC","LXC")'), "TRUE")
        self.assertEqual(self.calc('=EXACT("LXC","lxc")'), "FALSE")

    def test_textjoin_flattens_ranges_and_handles_blanks(self):
        cells = {"A1":"North","A2":"","A3":"South","B1":"East"}
        self.assertEqual(self.calc('=TEXTJOIN(" | ",TRUE,A1:A3,B1)', cells), "North | South | East")
        self.assertEqual(self.calc('=TEXTJOIN(",",FALSE,A1:A3)', cells), "North,,South")

    def test_substitute_all_and_selected_occurrence(self):
        self.assertEqual(self.calc('=SUBSTITUTE("a-b-a","a","x")'), "x-b-x")
        self.assertEqual(self.calc('=SUBSTITUTE("a-b-a","a","x",2)'), "a-b-x")
        self.assertEqual(self.calc('=SUBSTITUTE("abc","z","x")'), "abc")

    def test_replace_positions_and_zero_length(self):
        self.assertEqual(self.calc('=REPLACE("abcdefgh",2,3,"X")'), "aXefgh")
        self.assertEqual(self.calc('=REPLACE("abcd",3,0,"XY")'), "abXYcd")
        self.assertEqual(self.calc('=REPLACE("abcd",0,1,"X")'), "#VALUE!")

    def test_proper_and_rept(self):
        self.assertEqual(self.calc('=PROPER("lxc viet excel")'), "Lxc Viet Excel")
        self.assertEqual(self.calc('=REPT("ab",3)'), "ababab")
        self.assertEqual(self.calc('=REPT("x",-1)'), "#VALUE!")

    def test_find_search_and_start_position(self):
        self.assertEqual(self.calc('=FIND("V","LXC Viet")'), "5")
        self.assertEqual(self.calc('=SEARCH("v","LXC Viet")'), "5")
        self.assertEqual(self.calc('=FIND("x","LXC Excel",4)'), "6")
        self.assertEqual(self.calc('=FIND("z","LXC")'), "#VALUE!")

if __name__ == "__main__":
    unittest.main()
