from pathlib import Path
import ast

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_FORMULA_CRITERIA_DIMENSIONS_076" in s:
    raise SystemExit("Formula criteria dimensions patch already applied")

# Preserve range geometry before the formula evaluator flattens range values.
# patch_formula_extended may already have installed this shared range wrapper.
if "_LXCFormulaRange_076" not in s:
    class_code = r'''
class _LXCFormulaRange_076(list):
    def __init__(self, values, rows, cols, top, left, cell_getter):
        super().__init__(values)
        self.rows = rows
        self.cols = cols
        self.top = top
        self.left = left
        self._cell_getter = cell_getter

    @staticmethod
    def _column_name(index):
        result = ""
        while index:
            index, remainder = divmod(index - 1, 26)
            result = chr(65 + remainder) + result
        return result

    def resized_values(self, rows, cols):
        return [
            self._cell_getter(f"{self._column_name(col)}{row}")
            for row in range(self.top, self.top + rows)
            for col in range(self.left, self.left + cols)
        ]
'''
    anchor = "def safe_eval_formula("
    if anchor not in s:
        raise SystemExit("Formula evaluator definition missing")
    s = s.replace(anchor, class_code + "\n\n" + anchor, 1)

    old_range = '''        for row in range(top, bottom + 1):
            for col in range(left, right + 1):
                result.append(cell_value(f"{col_name(col)}{row}"))
        return result'''
    new_range = '''        for row in range(top, bottom + 1):
            for col in range(left, right + 1):
                result.append(cell_value(f"{col_name(col)}{row}"))
        return _LXCFormulaRange_076(
            result, bottom - top + 1, right - left + 1, top, left, cell_value
        )'''
    if old_range not in s:
        raise SystemExit("Formula range-value return anchor missing")
    s = s.replace(old_range, new_range, 1)

start = s.find('            if name in ("COUNTIF", "SUMIF", "AVERAGEIF"):')
end = s.find('            # LXC_FORMULA_FUNCTIONS_055', start)
if end < 0:
    end = s.find('            # LXC_DATE_TIME_FUNCTIONS_069', start)
if end < 0:
    end = s.find('            if name == "PRODUCT":', start)
if start < 0 or end < 0:
    raise SystemExit("Conditional aggregation dispatch anchors missing")

replacement = r'''
            # LXC_FORMULA_CRITERIA_DIMENSIONS_076
            def _lxc_range_shape_076(value):
                if isinstance(value, _LXCFormulaRange_076):
                    return (value.rows, value.cols)
                return (1, len(list(flatten([value]))))

            if name in ("COUNTIF", "SUMIF", "AVERAGEIF"):
                if name == "COUNTIF":
                    if len(args) != 2: raise ValueError("COUNTIF arguments")
                elif len(args) not in (2, 3):
                    raise ValueError(name + " arguments")
                criteria_arg = args[0]
                criteria_values = list(flatten([criteria_arg]))
                selected = [i for i, value in enumerate(criteria_values)
                            if criteria_match(value, args[1])]
                if name == "COUNTIF": return len(selected)
                sum_arg = args[2] if len(args) == 3 else criteria_arg
                if (isinstance(criteria_arg, _LXCFormulaRange_076)
                        and isinstance(sum_arg, _LXCFormulaRange_076)):
                    sum_values = sum_arg.resized_values(criteria_arg.rows, criteria_arg.cols)
                else:
                    sum_values = list(flatten([sum_arg]))
                chosen_nums = numeric_items([sum_values[i] for i in selected if i < len(sum_values)])
                if name == "SUMIF": return sum(chosen_nums)
                return sum(chosen_nums) / len(chosen_nums) if chosen_nums else (_raise_zero())

            if name in ("COUNTIFS", "SUMIFS"):
                if name == "COUNTIFS":
                    if len(args) < 2 or len(args) % 2 != 0:
                        raise ValueError("COUNTIFS arguments")
                    range_indexes = list(range(0, len(args), 2))
                    sum_values = None
                else:
                    if len(args) < 3 or len(args) % 2 != 1:
                        raise ValueError("SUMIFS arguments")
                    range_indexes = list(range(1, len(args), 2))
                    sum_arg = args[0]
                    sum_values = list(flatten([sum_arg]))
                shapes = [_lxc_range_shape_076(args[i]) for i in range_indexes]
                if not shapes or any(shape != shapes[0] for shape in shapes):
                    raise ValueError(name + " criteria range dimensions")
                if sum_values is not None and _lxc_range_shape_076(sum_arg) != shapes[0]:
                    raise ValueError("SUMIFS sum range dimensions")
                pairs = [(list(flatten([args[i]])), args[i+1]) for i in range_indexes]
                size = len(pairs[0][0])
                matched = [idx for idx in range(size)
                           if all(criteria_match(values[idx], criterion)
                                  for values, criterion in pairs)]
                if name == "COUNTIFS": return len(matched)
                total = 0.0
                for idx in matched:
                    value = sum_values[idx]
                    if isinstance(value, bool):
                        total += 1.0 if value else 0.0
                    else:
                        total += sum(numeric_items([value]))
                return total
'''
candidate = s[:start] + replacement + "\n" + s[end:]
ast.parse(candidate)
p.write_text(candidate, encoding="utf-8")
print("Formula criteria dimension validation installed")
