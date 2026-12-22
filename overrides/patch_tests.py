from pathlib import Path

# Ensure the parser is present in app.py even if the base source archive
# changes its surrounding anchors in a future release.
app_path = Path("app.py")
app = app_path.read_text(encoding="utf-8")
if "def parse_cell_value(" not in app:
    if "from decimal import Decimal, InvalidOperation" not in app:
        app = app.replace(
            "import csv, json, os, re, shutil, tempfile, zipfile, datetime, subprocess, sys, time",
            "import csv, json, os, re, shutil, tempfile, zipfile, datetime, subprocess, sys, time\nfrom decimal import Decimal, InvalidOperation",
            1,
        )
    anchor = "\ndef safe_eval_formula(expr, cell_values):"
    parser = '''
def parse_cell_value(value):
    """Parse entered spreadsheet values while preserving text identifiers."""
    if value is None or value == "":
        return None
    if not isinstance(value, str):
        return value
    text = value.strip()
    if not text:
        return None
    if text.startswith("="):
        return text
    if text.startswith("'"):
        return text[1:]
    if text.casefold() == "true":
        return True
    if text.casefold() == "false":
        return False
    if re.fullmatch(r"[+-]?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][+-]?\d+)?", text):
        try:
            number = Decimal(text)
            if number == number.to_integral_value() and "e" not in text.lower() and "." not in text:
                return int(number)
            return float(number)
        except (InvalidOperation, ValueError, OverflowError):
            pass
    return value

'''
    if anchor not in app:
        raise SystemExit("Cannot insert fallback parser: safe_eval_formula anchor missing")
    app = app.replace(anchor, "\n" + parser + "def safe_eval_formula(expr, cell_values):", 1)
    app_path.write_text(app, encoding="utf-8")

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

# Fail the build if the patched UI references methods that were not injected.
import ast
app_tree = ast.parse(app)
app_class = next((node for node in app_tree.body if isinstance(node, ast.ClassDef) and node.name == "SpreadsheetApp"), None)
if app_class is None:
    raise SystemExit("SpreadsheetApp class missing after patches")
app_methods = {node.name for node in app_class.body if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef))}
required_methods = {
    "_build_ui", "home_view", "settings_dialog", "_zoom",
    "render_sheet", "on_select", "paste_cell", "move_selection",
    "launch_libreoffice", "launch_autocad", "_handoff_path_for_calc",
    "open_ai_assistant", "new_workbook", "open_dialog", "save", "save_as",
    "export_pdf", "copy_cell", "find_replace", "format_cell", "add_sheet",
    "about", "on_exit", "clear_cell", "begin_edit", "commit_formula",
}
missing_methods = sorted(required_methods - app_methods)
if missing_methods:
    raise SystemExit("Missing SpreadsheetApp methods: " + ", ".join(missing_methods))
# set_language is injected as a module-level helper and assigned onto the class.
if not any(
    isinstance(node, ast.Assign)
    and any(isinstance(target, ast.Attribute)
            and isinstance(target.value, ast.Name)
            and target.value.id == "SpreadsheetApp"
            and target.attr == "set_language"
            for target in node.targets)
    for node in app_tree.body
):
    raise SystemExit("SpreadsheetApp.set_language assignment missing")
