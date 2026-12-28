import unittest
import app

class FormulaTextError077Tests(unittest.TestCase):
    def calc(self, formula, cells=None):
        return app.safe_eval_formula(formula, cells or {})

    def test_len_char_and_unicode(self):
        self.assertEqual(self.calc('=LEN("LXC Excel")'), "9")
        self.assertEqual(self.calc('=CHAR(65)'), "A")
        self.assertEqual(self.calc('=UNICHAR(9731)'), "☃")
        self.assertEqual(self.calc('=UNICODE("雪")'), str(ord("雪")))
        self.assertEqual(self.calc('=CODE("ABC")'), "65")
        self.assertEqual(self.calc('=CHAR(0)'), "#VALUE!")

    def test_clean_removes_ascii_control_characters(self):
        formula = '=CLEAN("A' + chr(9) + 'B' + chr(10) + 'C")'
        self.assertEqual(self.calc(formula), "ABC")

    def test_error_inspection_functions(self):
        self.assertEqual(self.calc('=ISERROR(1/0)'), "TRUE")
        self.assertEqual(self.calc('=ISERR(1/0)'), "TRUE")
        self.assertEqual(self.calc('=ISNA(NA())'), "TRUE")
        self.assertEqual(self.calc('=ISERROR(NA())'), "TRUE")
        self.assertEqual(self.calc('=ISERROR("ordinary text")'), "FALSE")
        self.assertEqual(self.calc('=ISERR(NA())'), "FALSE")

    def test_textbefore_and_textafter(self):
        self.assertEqual(self.calc('=TEXTBEFORE("one/two/three","/",2)'), "one/two")
        self.assertEqual(self.calc('=TEXTAFTER("one/two/three","/",-1)'), "three")
        self.assertEqual(self.calc('=TEXTBEFORE("AlphaBeta","beta",1,1)'), "Alpha")
        self.assertEqual(self.calc('=TEXTAFTER("AlphaBeta","BETA",1,1)'), "")
        self.assertEqual(self.calc('=TEXTAFTER("no delimiter","/ ",1,0,FALSE,"missing")'), "missing")

    def test_textbefore_after_argument_errors(self):
        self.assertEqual(self.calc('=TEXTBEFORE("abc","",1)'), "#VALUE!")
        self.assertEqual(self.calc('=TEXTAFTER("abc","b",0)'), "#VALUE!")

if __name__ == "__main__":
    unittest.main()
