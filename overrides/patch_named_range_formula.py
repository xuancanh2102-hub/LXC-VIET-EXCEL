from pathlib import Path
import ast
import re

path = Path("app.py")
source = path.read_text(encoding="utf-8")


def replace_once(old, new, label):
    global source
    if old not in source:
        raise SystemExit(f"Named-range formula patch anchor missing: {label}")
    source = source.replace(old, new, 1)


replace_once(
    "def safe_eval_formula(expr, cell_values, _depth=0):",
    "def safe_eval_formula(expr, cell_values, _depth=0, _workbook=None, _sheet_name=None, _name_stack=()):",
    "formula evaluator context",
)
replace_once(
    "result = safe_eval_formula(raw, cell_values, _depth + 1)",
    "result = safe_eval_formula(raw, cell_values, _depth + 1, _workbook, _sheet_name, _name_stack)",
    "recursive cell formula context",
)
replace_once(
    '''            if node.id.upper() == "FALSE":
                return False
            raise NameError(node.id)
''',
    '''            if node.id.upper() == "FALSE":
                return False
            if _workbook is not None:
                found, named_value = _lxc_nm_resolve_formula_name_056(
                    _workbook, _sheet_name, node.id, _depth, _name_stack
                )
                if found:
                    return named_value
            raise NameError(node.id)
''',
    "AST defined-name resolution",
)
replace_once(
    "return safe_eval_formula(value,vals)",
    "return safe_eval_formula(value, vals, _workbook=self.wb, _sheet_name=ws.title)",
    "visible formula evaluation receives workbook context",
)

runtime = r'''
# LXC_NAMED_RANGE_FORMULA_070
def _lxc_nm_resolve_formula_name_056(workbook, sheet_name, name, depth=0, name_stack=()):
    """Resolve workbook/sheet names to constants, cells, or cell ranges."""
    key = str(name).casefold()
    scoped_sheet = None
    if sheet_name in getattr(workbook, "sheetnames", ()):
        scoped_sheet = workbook[sheet_name]

    definition = None
    scope_key = None
    if scoped_sheet is not None:
        for candidate, item in scoped_sheet.defined_names.items():
            if candidate.casefold() == key:
                definition = item
                scope_key = scoped_sheet.title.casefold() + "::" + key
                break
    if definition is None:
        for candidate, item in workbook.defined_names.items():
            if candidate.casefold() == key:
                definition = item
                scope_key = "workbook::" + key
                break
    if definition is None:
        return False, None
    if scope_key in name_stack or depth > 40:
        return True, "#REF!"

    raw = str(definition.attr_text or "").strip()
    if not raw:
        return True, "#REF!"

    # A defined name can point to a cell or rectangular range, including a
    # quoted worksheet name with escaped apostrophes.
    reference = re.fullmatch(
        r"(?:(?:'((?:[^']|'')+)'|([^!]+))!)?"
        r"(\$?[A-Z]{1,3}\$?[1-9][0-9]*)"
        r"(?::(\$?[A-Z]{1,3}\$?[1-9][0-9]*))?",
        raw, re.IGNORECASE
    )
    if reference:
        quoted_sheet, plain_sheet, first, last = reference.groups()
        target_name = (quoted_sheet.replace("''", "'") if quoted_sheet is not None
                       else plain_sheet if plain_sheet is not None
                       else sheet_name)
        if target_name not in workbook.sheetnames:
            return True, "#REF!"
        ws = workbook[target_name]
        first = first.replace("$", "").upper()
        last = (last or first).replace("$", "").upper()
        try:
            cells = ws[first:last]
            if first == last:
                cell = ws[first]
                value = cell.value
                if isinstance(value, str) and value.startswith("="):
                    values = {item.coordinate: item.value for item in ws._cells.values()}
                    value = safe_eval_formula(
                        value, values, depth + 1, workbook, ws.title,
                        name_stack + (scope_key,)
                    )
                return True, value
            result = []
            for row in cells:
                for cell in row:
                    value = cell.value
                    if isinstance(value, str) and value.startswith("="):
                        values = {item.coordinate: item.value for item in ws._cells.values()}
                        value = safe_eval_formula(
                            value, values, depth + 1, workbook, ws.title,
                            name_stack + (scope_key,)
                        )
                    result.append(value)
            return True, result
        except Exception:
            return True, "#REF!"

    # Excel constant names: numbers, booleans and quoted text.
    if raw.startswith('"') and raw.endswith('"'):
        return True, raw[1:-1].replace('""', '"')
    if raw.upper() == "TRUE":
        return True, True
    if raw.upper() == "FALSE":
        return True, False
    try:
        number = float(raw)
        return True, int(number) if number.is_integer() else number
    except ValueError:
        pass

    # Formula-based names can refer to another name or a supported expression.
    values = {}
    if sheet_name in workbook.sheetnames:
        ws = workbook[sheet_name]
        values = {item.coordinate: item.value for item in ws._cells.values()}
    try:
        result = safe_eval_formula(
            "=" + raw.lstrip("="), values, depth + 1, workbook, sheet_name,
            name_stack + (scope_key,)
        )
        return True, result
    except Exception:
        return True, "#VALUE!"
'''

anchor = re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", source)
if not anchor:
    raise SystemExit("Cannot locate app startup guard for named-range resolver")
if "LXC_NAMED_RANGE_FORMULA_070" in source:
    raise SystemExit("Named-range formula patch already applied")
source = source[:anchor.start()] + runtime + "\n\n" + source[anchor.start():]
ast.parse(source)
path.write_text(source, encoding="utf-8")
print("Named-range formula resolution patch installed")
