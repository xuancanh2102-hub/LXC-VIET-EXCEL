"""Provider-neutral, validated workbook edit plans for LXC VIET EXCEL."""
import json
import math
import re

from openpyxl.utils.cell import coordinate_to_tuple

MAX_OPERATIONS = 50
MAX_FORMULA_LENGTH = 2048
MAX_EXCEL_ROW = 1048576
MAX_EXCEL_COLUMN = 16384


def validate_plan(raw_plan, current_sheet, sheet_names):
    """Parse and normalize a plan; never mutate the workbook."""
    if isinstance(raw_plan, str):
        candidate = raw_plan.strip()
        fence = re.escape(chr(96) * 3)
        if candidate.startswith(chr(96) * 3):
            candidate = re.sub(r"^" + fence + r"(?:json)?\s*", "", candidate, flags=re.IGNORECASE)
            candidate = re.sub(r"\s*" + fence + r"$", "", candidate)
        try:
            plan = json.loads(candidate)
        except json.JSONDecodeError as exc:
            raise ValueError("AI did not return valid JSON.") from exc
    else:
        plan = raw_plan

    if not isinstance(plan, dict):
        raise ValueError("Plan must be a JSON object.")
    if current_sheet not in sheet_names:
        raise ValueError("The active worksheet no longer exists.")

    operations = plan.get("operations")
    if not isinstance(operations, list):
        raise ValueError("Plan operations must be a list.")
    if len(operations) > MAX_OPERATIONS:
        raise ValueError(f"A plan may contain at most {MAX_OPERATIONS} cell changes.")

    normalized = []
    seen_cells = set()
    for index, operation in enumerate(operations, start=1):
        if not isinstance(operation, dict):
            raise ValueError(f"Operation {index} must be an object.")
        kind = operation.get("type")
        sheet = operation.get("sheet", current_sheet)
        if sheet != current_sheet:
            raise ValueError("AI plans may only edit the currently active worksheet.")

        cell = operation.get("cell")
        if not isinstance(cell, str) or not re.fullmatch(r"[A-Za-z]{1,3}[1-9][0-9]*", cell):
            raise ValueError(f"Invalid cell address in operation {index}: {cell!r}")
        cell = cell.upper()
        row, column = coordinate_to_tuple(cell)
        if row > MAX_EXCEL_ROW or column > MAX_EXCEL_COLUMN:
            raise ValueError(f"Cell address is outside Excel limits: {cell}")
        if cell in seen_cells:
            raise ValueError(f"Plan contains duplicate target cell {cell}.")
        seen_cells.add(cell)

        if kind == "set_cell":
            if "value" not in operation:
                raise ValueError(f"Operation {index} is missing a value.")
            value = operation["value"]
            if value is not None and not isinstance(value, (str, int, float, bool)):
                raise ValueError(f"Cell {cell} value must be text, number, boolean, or null.")
            if isinstance(value, str) and value.startswith("="):
                raise ValueError(f"Use set_formula for formulas in cell {cell}.")
            if isinstance(value, float) and not math.isfinite(value):
                raise ValueError(f"Cell {cell} contains a non-finite number.")
            normalized.append({"type": "set_cell", "sheet": current_sheet, "cell": cell, "value": value})
        elif kind == "set_formula":
            formula = operation.get("formula")
            if not isinstance(formula, str) or not formula.startswith("="):
                raise ValueError(f"Cell {cell} formula must begin with '='.")
            upper_formula = formula.upper()
            external_tokens = ("[", "]", "WEBSERVICE(", "HYPERLINK(", "RTD(", "DDE(", "CALL(", "REGISTER.ID(")
            if any(token in upper_formula for token in external_tokens):
                raise ValueError(f"External workbook links or external-data functions are not allowed in {cell}.")
            if len(formula) > MAX_FORMULA_LENGTH:
                raise ValueError(f"Formula for cell {cell} is too long.")
            normalized.append({"type": "set_formula", "sheet": current_sheet, "cell": cell, "formula": formula})
        elif kind == "clear_cell":
            normalized.append({"type": "clear_cell", "sheet": current_sheet, "cell": cell})
        else:
            raise ValueError(f"Unsupported AI operation type: {kind!r}")

    summary = plan.get("summary", "AI workbook change proposal.")
    if not isinstance(summary, str):
        summary = str(summary)
    return {"summary": summary[:500], "operations": normalized}


def preview_changes(workbook, current_sheet, validated_plan):
    """Return before/after values for a UI preview."""
    if current_sheet not in workbook.sheetnames:
        raise ValueError("The active worksheet no longer exists.")
    worksheet = workbook[current_sheet]
    preview = []
    for operation in validated_plan["operations"]:
        cell = operation["cell"]
        if operation["type"] == "set_cell":
            after = operation["value"]
        elif operation["type"] == "set_formula":
            after = operation["formula"]
        else:
            after = None
        preview.append({
            "sheet": current_sheet, "cell": cell,
            "before": worksheet[cell].value, "after": after,
            "type": operation["type"],
        })
    return preview


def apply_plan(workbook, current_sheet, validated_plan, history_push=None):
    """Apply a validated plan atomically; restore original values on failure."""
    if current_sheet not in workbook.sheetnames:
        raise ValueError("The active worksheet no longer exists.")
    operations = validated_plan["operations"]
    if not operations:
        return 0
    worksheet = workbook[current_sheet]
    before = [(operation["cell"], worksheet[operation["cell"]].value) for operation in operations]
    if history_push is not None:
        history_push()
    try:
        for operation in operations:
            cell = worksheet[operation["cell"]]
            if operation["type"] == "set_cell":
                cell.value = operation["value"]
            elif operation["type"] == "set_formula":
                cell.value = operation["formula"]
            elif operation["type"] == "clear_cell":
                cell.value = None
            else:
                raise ValueError(f"Unsupported AI operation type: {operation['type']!r}")
    except Exception:
        for address, old_value in before:
            worksheet[address].value = old_value
        raise
    return len(operations)
