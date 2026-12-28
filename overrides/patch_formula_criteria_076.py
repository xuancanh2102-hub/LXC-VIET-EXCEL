from pathlib import Path
import ast

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_FORMULA_CRITERIA_DIMENSIONS_076" in s:
    raise SystemExit("Formula criteria dimensions patch already applied")

start = s.find('            if name in ("COUNTIF", "SUMIF", "AVERAGEIF"):')
# Preserve the extended-function and date/time dispatch blocks inserted
# later in the build sequence. Replace only COUNTIF/SUMIF/COUNTIFS/SUMIFS.
end = s.find('            # LXC_FORMULA_FUNCTIONS_055', start)
if end < 0:
    end = s.find('            # LXC_DATE_TIME_FUNCTIONS_069', start)
if end < 0:
    end = s.find('            if name == "PRODUCT":', start)
if start < 0 or end < 0:
    raise SystemExit("Conditional aggregation dispatch anchors missing")

replacement = r'''
            # LXC_FORMULA_CRITERIA_DIMENSIONS_076
            # Excel conditional aggregation requires all participating ranges
            # to have matching dimensions. Never silently truncate a range.
            if name in ("COUNTIF", "SUMIF", "AVERAGEIF"):
                if name == "COUNTIF":
                    if len(args) != 2: raise ValueError("COUNTIF arguments")
                elif len(args) not in (2, 3):
                    raise ValueError(name + " arguments")
                criteria_values = list(flatten([args[0]]))
                selected = [i for i, value in enumerate(criteria_values)
                            if criteria_match(value, args[1])]
                if name == "COUNTIF": return len(selected)
                sum_values = list(flatten([args[2] if len(args) == 3 else args[0]]))
                if len(sum_values) != len(criteria_values):
                    raise ValueError(name + " range dimensions")
                chosen_nums = numeric_items([sum_values[i] for i in selected])
                if name == "SUMIF": return sum(chosen_nums)
                return sum(chosen_nums) / len(chosen_nums) if chosen_nums else (_raise_zero())
            if name in ("COUNTIFS", "SUMIFS"):
                if name == "COUNTIFS":
                    if len(args) < 2 or len(args) % 2 != 0:
                        raise ValueError("COUNTIFS arguments")
                    pairs = [(list(flatten([args[i]])), args[i+1])
                             for i in range(0, len(args), 2)]
                    sum_values = None
                else:
                    if len(args) < 3 or len(args) % 2 != 1:
                        raise ValueError("SUMIFS arguments")
                    sum_values = list(flatten([args[0]]))
                    pairs = [(list(flatten([args[i]])), args[i+1])
                             for i in range(1, len(args), 2)]
                lengths = [len(values) for values, _ in pairs]
                if not lengths or any(length != lengths[0] for length in lengths):
                    raise ValueError(name + " criteria range dimensions")
                size = lengths[0]
                if sum_values is not None and len(sum_values) != size:
                    raise ValueError("SUMIFS sum range dimensions")
                matched = [idx for idx in range(size)
                           if all(criteria_match(values[idx], criterion)
                                  for values, criterion in pairs)]
                if name == "COUNTIFS": return len(matched)
                return sum(numeric_items([sum_values[idx] for idx in matched]))
'''
candidate = s[:start] + replacement + "\n" + s[end:]
ast.parse(candidate)
p.write_text(candidate, encoding="utf-8")
print("Formula criteria dimension validation installed")
