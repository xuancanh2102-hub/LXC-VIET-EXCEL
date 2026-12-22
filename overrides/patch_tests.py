from pathlib import Path

p = Path("tests/test_core.py")
s = p.read_text(encoding="utf-8")
if "parse_cell_value" not in s:
    import_anchor = "from app import col_name, safe_eval_formula"
    test_anchor = "    def test_arithmetic(self):"
    if import_anchor not in s or test_anchor not in s:
        raise SystemExit("Test patch anchors missing; refusing silent test omission")
    s = s.replace(
        import_anchor,
        "from app import col_name, safe_eval_formula, parse_cell_value",
        1,
    )
    s = s.replace(
        test_anchor,
        """    def test_cell_input_parser(self):
        self.assertEqual(parse_cell_value("123"), 123)
        self.assertEqual(parse_cell_value("-12.5"), -12.5)
        self.assertEqual(parse_cell_value("=A1+2"), "=A1+2")
        self.assertEqual(parse_cell_value("00123"), "00123")
        self.assertEqual(parse_cell_value("hello"), "hello")
        self.assertIsNone(parse_cell_value(""))

    def test_arithmetic(self):""",
        1,
    )
p.write_text(s, encoding="utf-8")
print("Cell input parser tests added")
