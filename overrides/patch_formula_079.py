from pathlib import Path
import ast

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_FORMULA_MULTI_CRITERIA_079" in s:
    raise SystemExit("Multi-criteria aggregate patch already applied")

anchor = '            if name in ("COUNTIFS", "SUMIFS"):'
if anchor not in s:
    raise SystemExit("COUNTIFS/SUMIFS dispatch anchor missing")

block = r'''
            # LXC_FORMULA_MULTI_CRITERIA_079: Excel multi-criteria aggregates.
            if name in ("AVERAGEIFS", "MAXIFS", "MINIFS"):
                if len(args) < 3 or len(args) % 2 != 1:
                    raise ValueError(name + " arguments")
                target_arg = args[0]
                range_indexes = list(range(1, len(args), 2))
                shapes = [_lxc_range_shape_076(target_arg)] + [
                    _lxc_range_shape_076(args[index]) for index in range_indexes
                ]
                if any(shape != shapes[0] for shape in shapes[1:]):
                    raise ValueError(name + " range dimensions")
                target_values = list(flatten([target_arg]))
                criteria_pairs = [
                    (list(flatten([args[index]])), args[index + 1])
                    for index in range_indexes
                ]
                selected = [
                    idx for idx in range(len(target_values))
                    if all(values[idx] == values[idx] and criteria_match(values[idx], criterion)
                           for values, criterion in criteria_pairs)
                ]
                numbers = numeric_items([target_values[idx] for idx in selected])
                if name == "AVERAGEIFS":
                    return sum(numbers) / len(numbers) if numbers else (_raise_zero())
                if not numbers: return 0
                return max(numbers) if name == "MAXIFS" else min(numbers)
'''
s=s.replace(anchor,block+"\n"+anchor,1)
ast.parse(s)
p.write_text(s,encoding="utf-8")
print("Multi-criteria aggregate functions installed")
