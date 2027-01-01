# AI-native formula correctness/performance patch; keep all changes idempotent.
from pathlib import Path

path = Path("app.py")
source = path.read_text(encoding="utf-8")


def replace_once(old: str, new: str, label: str) -> None:
    global source
    if old not in source:
        raise SystemExit(f"Formula/performance patch anchor missing: {label}")
    source = source.replace(old, new, 1)


# Excel's & operator concatenates values; + remains arithmetic addition.
replace_once(
    '''        elif ch == "&":
            normalized.append("+")
''',
    "",
    "preserve Excel concatenation operator",
)
replace_once(
    '''            if isinstance(node.op, ast.Add):
                if isinstance(left, str) or isinstance(right, str):
                    return str(left if left is not None else "") + str(right if right is not None else "")
                return numeric(left) + numeric(right)
''',
    '''            if isinstance(node.op, ast.Add):
                return numeric(left) + numeric(right)
            if isinstance(node.op, ast.BitAnd):
                return str(left if left is not None else "") + str(right if right is not None else "")
''',
    "separate addition from concatenation",
)

replace_once(
    '''            if name == "IFERROR":
                if len(node.args) != 2: raise ValueError("IFERROR arguments")
                try: return evaluate(node.args[0])
                except Exception: return evaluate(node.args[1])
''',
    '''            if name == "IFERROR":
                if len(node.args) != 2: raise ValueError("IFERROR arguments")
                try:
                    result = evaluate(node.args[0])
                except Exception:
                    return evaluate(node.args[1])
                excel_errors = {
                    "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?",
                    "#NUM!", "#N/A", "#SPILL!", "#CALC!", "#FIELD!",
                    "#BLOCKED!", "#UNKNOWN!", "#GETTING_DATA"
                }
                if isinstance(result, str) and result.upper() in excel_errors:
                    return evaluate(node.args[1])
                return result
''',
    "IFERROR handles referenced Excel error values",
)

replace_once(
    '''    def _display_value(self, value):
        if value is None: return ""
        if isinstance(value,str) and value.startswith("="):
            vals={}
            ws=self._sheet()
            for row in ws.iter_rows():
                for c in row:
                    vals[c.coordinate]=c.value
            return safe_eval_formula(value,vals)
        return str(value)
''',
    '''    def _display_value(self, value):
        if value is None: return ""
        if isinstance(value,str) and value.startswith("="):
            ws=self._sheet()
            vals=getattr(self,"_lxc_formula_values_cache_v055",None)
            cache_sheet=getattr(self,"_lxc_formula_cache_sheet_v055",None)
            if vals is None or cache_sheet is not ws:
                # openpyxl stores populated cells sparsely. Iterating every cell
                # in the rectangular used range can allocate billions of blanks
                # when a workbook contains one cell near XFD1048576.
                vals={cell.coordinate:cell.value for cell in ws._cells.values()}
            return safe_eval_formula(value,vals)
        return str(value)
''',
    "sparse formula context",
)

replace_once(
    '''    ws = self._sheet()
    selected = ws[self.selected_cell]
''',
    '''    ws=self._sheet()
    # Build the formula context once per visible-grid render, not once per formula cell.
    self._lxc_formula_values_cache_v055={cell.coordinate:cell.value for cell in ws._cells.values()}
    self._lxc_formula_cache_sheet_v055=ws
    selected=ws[self.selected_cell]
''',
    "cache formula context per grid render",
)

path.write_text(source, encoding="utf-8")
print("Excel operator semantics and sparse formula rendering optimized.")
