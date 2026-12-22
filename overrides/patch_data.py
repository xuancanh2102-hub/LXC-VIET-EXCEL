from pathlib import Path

p = Path("app.py")
s = p.read_text(encoding="utf-8")

def once(old, new, label):
    global s
    if old not in s:
        raise SystemExit(f"Data patch anchor missing: {label}")
    s = s.replace(old, new, 1)

once(
    "import csv, json, os, re, shutil, tempfile, zipfile, datetime, subprocess, sys, time",
    "import csv, json, os, re, shutil, tempfile, zipfile, datetime, subprocess, sys, time\nfrom decimal import Decimal, InvalidOperation",
    "decimal import",
)
once(
    "\ndef safe_eval_formula(expr, cell_values):",
    '''
def parse_cell_value(value):
    """Convert spreadsheet input to a useful native value without losing text."""
    if value is None or value == "":
        return None
    if not isinstance(value, str):
        return value
    text = value.strip()
    if text == "":
        return None
    if text.startswith("="):
        return text
    if text.startswith("'"):
        return text[1:]
    lowered = text.casefold()
    if lowered == "true":
        return True
    if lowered == "false":
        return False
    # Accept plain integers and decimal/scientific notation; keep IDs and
    # strings such as 00123 as text when they have leading zeroes.
    if re.fullmatch(r"[+-]?(?:0|[1-9]\\d*)(?:\\.\\d+)?(?:[eE][+-]?\\d+)?", text):
        try:
            number = Decimal(text)
            if number == number.to_integral_value() and "e" not in text.lower() and "." not in text:
                return int(number)
            return float(number)
        except (InvalidOperation, ValueError, OverflowError):
            pass
    return value


def safe_eval_formula(expr, cell_values):''',
    "cell input parser",
)
once(
    'cell.value = value if value != "" else None',
    'cell.value = parse_cell_value(value)',
    "inline edit type conversion",
)
once(
    'self._sheet()[self.selected_cell].value = self.formula_var.get() or None',
    'self._sheet()[self.selected_cell].value = parse_cell_value(self.formula_var.get())',
    "formula bar type conversion",
)
once(
    'self._sheet().cell(r, c).value = item if item != "" else None',
    'self._sheet().cell(r, c).value = parse_cell_value(item)',
    "paste type conversion",
)
p.write_text(s, encoding="utf-8")
print("LXC cell value parsing patch applied")
