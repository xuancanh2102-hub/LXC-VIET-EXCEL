from pathlib import Path

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_FORMULA_FUNCTIONS_055" in s:
    raise SystemExit("Extended formula functions already applied")

anchor = """            if name in ("COUNTIF", "SUMIF", "AVERAGEIF"):
                if len(args) < 2 or len(args) > 3: raise ValueError(name + " arguments")
                criteria_values = list(flatten([args[0]]))
                selected = [i for i, value in enumerate(criteria_values) if criteria_match(value, args[1])]
                if name == "COUNTIF": return len(selected)
                sum_values = list(flatten([args[2] if len(args) == 3 else args[0]]))
                chosen = [sum_values[i] for i in selected if i < len(sum_values)]
                chosen_nums = numeric_items(chosen)
                if name == "SUMIF": return sum(chosen_nums)
                return sum(chosen_nums) / len(chosen_nums) if chosen_nums else (_raise_zero())
            if name in ("COUNTIFS", "SUMIFS"):
                if (len(args) < 2 or len(args) % 2 != 0) if name == "COUNTIFS" else (len(args) < 3 or len(args) % 2 != 1):
                    raise ValueError(name + " arguments")
                if name == "SUMIFS":
                    sum_values = list(flatten([args[0]]))
                    pairs = [(list(flatten([args[i]])), args[i+1]) for i in range(1, len(args), 2)]
                else:
                    pairs = [(list(flatten([args[i]])), args[i+1]) for i in range(0, len(args), 2)]
                    sum_values = []
                lengths = [len(values) for values, _ in pairs]
                size = min(lengths) if lengths else 0
                matched = [idx for idx in range(size) if all(criteria_match(values[idx], criterion) for values, criterion in pairs)]
                if name == "COUNTIFS": return len(matched)
                return sum(numeric(sum_values[idx]) for idx in matched if idx < len(sum_values))
            if name == "PRODUCT":"""

if anchor not in s:
    raise SystemExit("Formula dispatch anchor missing")

block = r'''
            # LXC_FORMULA_FUNCTIONS_055: common Excel functions with explicit
            # argument checks and Excel-compatible error categories.
            if name == "COUNTBLANK":
                if len(args) != 1: raise ValueError("COUNTBLANK arguments")
                return sum(1 for value in flatten([args[0]]) if value is None or value == "")
            if name == "ISBLANK":
                if len(args) != 1: raise ValueError("ISBLANK arguments")
                return args[0] is None or args[0] == ""
            if name == "ISNUMBER":
                if len(args) != 1: raise ValueError("ISNUMBER arguments")
                return isinstance(args[0], (int, float, Decimal)) and not isinstance(args[0], bool)
            if name == "ISTEXT":
                if len(args) != 1: raise ValueError("ISTEXT arguments")
                return isinstance(args[0], str)
            if name == "ISLOGICAL":
                if len(args) != 1: raise ValueError("ISLOGICAL arguments")
                return isinstance(args[0], bool)
            if name == "EXACT":
                if len(args) != 2: raise ValueError("EXACT arguments")
                return str(args[0] if args[0] is not None else "") == str(args[1] if args[1] is not None else "")
            if name == "PROPER":
                if len(args) != 1: raise ValueError("PROPER arguments")
                return " ".join(word[:1].upper() + word[1:].lower() for word in str(args[0] if args[0] is not None else "").split(" "))
            if name == "VALUE":
                if len(args) != 1: raise ValueError("VALUE arguments")
                import locale
                raw = str(args[0]).strip().replace(",", "")
                try:
                    number = Decimal(raw)
                    return int(number) if number == number.to_integral_value() else float(number)
                except Exception:
                    raise ValueError("VALUE conversion")
            if name == "MID":
                if len(args) != 3: raise ValueError("MID arguments")
                start, count = int(numeric(args[1])), int(numeric(args[2]))
                if start < 1 or count < 0: raise ValueError("MID bounds")
                return str(args[0] if args[0] is not None else "")[start-1:start-1+count]
            if name in ("FIND", "SEARCH"):
                if len(args) not in (2, 3): raise ValueError(name + " arguments")
                needle = str(args[0] if args[0] is not None else "")
                haystack = str(args[1] if args[1] is not None else "")
                start = int(numeric(args[2])) - 1 if len(args) == 3 else 0
                if start < 0 or start > len(haystack): raise ValueError(name + " start")
                if name == "SEARCH":
                    import re
                    pattern = re.escape(needle).replace(r"\*", ".*").replace(r"\?", ".")
                    match = re.search(pattern, haystack[start:], re.I)
                    if not match: raise ValueError("SEARCH not found")
                    return start + match.start() + 1
                pos = haystack.find(needle, start)
                if pos < 0: raise ValueError("FIND not found")
                return pos + 1
            if name == "SUBSTITUTE":
                if len(args) not in (3, 4): raise ValueError("SUBSTITUTE arguments")
                source, old, new = (str(x if x is not None else "") for x in args[:3])
                if len(args) == 3: return source.replace(old, new)
                instance = int(numeric(args[3]))
                if instance < 1: raise ValueError("SUBSTITUTE instance")
                pieces = source.split(old)
                if len(pieces) <= instance: return source
                return old.join(pieces[:instance]) + new + old.join(pieces[instance:])
            if name == "REPLACE":
                if len(args) != 4: raise ValueError("REPLACE arguments")
                source = str(args[0] if args[0] is not None else "")
                start, count = int(numeric(args[1])), int(numeric(args[2]))
                if start < 1 or count < 0: raise ValueError("REPLACE bounds")
                return source[:start-1] + str(args[3] if args[3] is not None else "") + source[start-1+count:]
            if name == "REPT":
                if len(args) != 2: raise ValueError("REPT arguments")
                count = int(numeric(args[1]))
                if count < 0 or count > 32767: raise ValueError("REPT bounds")
                result = str(args[0] if args[0] is not None else "") * count
                if len(result) > 32767: raise ValueError("REPT result too long")
                return result
            if name in ("LARGE", "SMALL"):
                if len(args) != 2: raise ValueError(name + " arguments")
                values = sorted(numeric_items([args[0]]), reverse=(name == "LARGE"))
                k = int(numeric(args[1]))
                if k < 1 or k > len(values): raise ValueError(name + " rank")
                return values[k-1]
            if name == "SUMPRODUCT":
                if not args: raise ValueError("SUMPRODUCT arguments")
                arrays = [list(flatten([arg])) for arg in args]
                # Excel requires every SUMPRODUCT array to have identical
                # dimensions. Truncating to the shortest array silently
                # returns a plausible but incorrect total.
                lengths = {len(array) for array in arrays}
                if len(lengths) != 1:
                    raise ValueError("SUMPRODUCT array dimensions")
                total = 0.0
                for index in range(len(arrays[0])):
                    product = 1.0
                    for array in arrays:
                        value = array[index]
                        # Text and empty cells in referenced ranges contribute
                        # zero; numeric and logical values remain usable.
                        if value in (None, "") or isinstance(value, str):
                            product *= 0.0
                        else:
                            product *= numeric(value)
                    total += product
                return total
            if name in ("ROUNDUP", "ROUNDDOWN"):
                if len(args) not in (1, 2): raise ValueError(name + " arguments")
                from decimal import ROUND_UP, ROUND_DOWN
                digits = int(numeric(args[1])) if len(args) == 2 else 0
                quantum = Decimal("1").scaleb(-digits)
                mode = ROUND_UP if name == "ROUNDUP" else ROUND_DOWN
                return float(Decimal(str(numeric(args[0]))).quantize(quantum, rounding=mode))
            if name in ("CEILING", "FLOOR"):
                if len(args) not in (1, 2): raise ValueError(name + " arguments")
                number = numeric(args[0])
                significance = abs(numeric(args[1])) if len(args) == 2 else 1.0
                if significance == 0: return 0
                import math
                ratio = number / significance
                return (math.ceil(ratio) if name == "CEILING" else math.floor(ratio)) * significance
            if name == "QUOTIENT":
                if len(args) != 2: raise ValueError("QUOTIENT arguments")
                import math
                return math.trunc(numeric(args[0]) / numeric(args[1]))
            if name == "MROUND":
                if len(args) != 2: raise ValueError("MROUND arguments")
                number, multiple = numeric(args[0]), numeric(args[1])
                if number * multiple < 0: raise ValueError("MROUND signs")
                if multiple == 0: return 0
                from decimal import ROUND_HALF_UP
                quotient = Decimal(str(abs(number / multiple))).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
                return float(quotient * Decimal(str(abs(multiple))) * (1 if number >= 0 else -1))
            if name in ("VAR", "STDEV", "VARP", "STDEVP"):
                if len(nums) == 0: return _raise_zero()
                import statistics
                if name in ("VAR", "STDEV") and len(nums) < 2: return _raise_zero()
                if name == "VAR": return statistics.variance(nums)
                if name == "STDEV": return statistics.stdev(nums)
                if name == "VARP": return statistics.pvariance(nums)
                return statistics.pstdev(nums)
'''
conditional = r'''            if name in ("COUNTIF", "SUMIF", "AVERAGEIF"):
                if len(args) < 2 or len(args) > 3: raise ValueError(name + " arguments")
                criteria_values = list(flatten([args[0]]))
                if name == "COUNTIF":
                    return sum(1 for value in criteria_values if criteria_match(value, args[1]))
                sum_values = list(flatten([args[2] if len(args) == 3 else args[0]]))
                if len(sum_values) != len(criteria_values):
                    raise ValueError(name + " range dimensions")
                selected = [i for i, value in enumerate(criteria_values) if criteria_match(value, args[1])]
                chosen_nums = numeric_items([sum_values[i] for i in selected])
                if name == "SUMIF": return sum(chosen_nums)
                return sum(chosen_nums) / len(chosen_nums) if chosen_nums else (_raise_zero())
            if name in ("COUNTIFS", "SUMIFS"):
                if (len(args) < 2 or len(args) % 2 != 0) if name == "COUNTIFS" else (len(args) < 3 or len(args) % 2 != 1):
                    raise ValueError(name + " arguments")
                if name == "SUMIFS":
                    sum_values = list(flatten([args[0]]))
                    pairs = [(list(flatten([args[i]])), args[i+1]) for i in range(1, len(args), 2)]
                else:
                    pairs = [(list(flatten([args[i]])), args[i+1]) for i in range(0, len(args), 2)]
                    sum_values = []
                lengths = [len(values) for values, _ in pairs]
                if lengths and len(set(lengths)) != 1:
                    raise ValueError(name + " criteria range dimensions")
                size = lengths[0] if lengths else 0
                if name == "COUNTIFS":
                    return sum(1 for idx in range(size) if all(criteria_match(values[idx], criterion) for values, criterion in pairs))
                if len(sum_values) != size:
                    raise ValueError(name + " sum range dimensions")
                matched = [idx for idx in range(size) if all(criteria_match(values[idx], criterion) for values, criterion in pairs)]
                return sum(numeric_items([sum_values[idx] for idx in matched]))
            if name == "PRODUCT":'''
s = s.replace(anchor, block + "\n" + conditional, 1)

# LXC_FORMULA_LET_IFS_TEXT_083: lazy LET/IFS evaluation and scalar text slicing.
if "LXC_FORMULA_LET_IFS_TEXT_083" in s:
    raise SystemExit("LET/IFS/TEXTBEFORE/TEXTAFTER patch already applied")

name_anchor = '''        if isinstance(node, ast.Name):
            if node.id in placeholders:
                return placeholders[node.id]
'''
name_new = '''        if isinstance(node, ast.Name):
            if node.id in local_names:
                return local_names[node.id]
            if node.id in placeholders:
                return placeholders[node.id]
'''
if name_anchor not in s:
    raise SystemExit("Formula local-name anchor missing")
s = s.replace(name_anchor, name_new, 1)
if "    local_names = {}" not in s:
    s = s.replace("    placeholders = {}\\n", "    placeholders = {}\\n    local_names = {}\\n", 1)

call_anchor = '''        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name):
            name = node.func.id.upper()
            if name == "IF":
'''
call_new = '''        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name):
            name = node.func.id.upper()
            # LET bindings are evaluated in order and scoped to the final
            # calculation. Names are AST identifiers, never executable code.
            if name == "LET":
                if len(node.args) < 3 or len(node.args) % 2 == 0:
                    raise ValueError("LET arguments")
                previous = dict(local_names)
                try:
                    for index in range(0, len(node.args) - 1, 2):
                        variable = node.args[index]
                        if not isinstance(variable, ast.Name):
                            raise ValueError("LET variable name")
                        key = variable.id
                        if key.upper() in ("TRUE", "FALSE"):
                            raise ValueError("LET reserved variable")
                        local_names[key] = evaluate(node.args[index + 1])
                    return evaluate(node.args[-1])
                finally:
                    local_names.clear()
                    local_names.update(previous)
            # IFS must be lazy: a later branch may intentionally contain an
            # error and must not be evaluated when an earlier condition wins.
            if name == "IFS":
                if not node.args or len(node.args) % 2:
                    raise ValueError("IFS arguments")
                for index in range(0, len(node.args), 2):
                    if truth(evaluate(node.args[index])):
                        return evaluate(node.args[index + 1])
                return "#N/A"
            if name == "IF":
'''
if call_anchor not in s:
    raise SystemExit("Formula lazy-function anchor missing")
s = s.replace(call_anchor, call_new, 1)

text_anchor = '''            if name == "PRODUCT":
'''
text_block = r'''            if name in ("TEXTBEFORE", "TEXTAFTER"):
                if len(args) < 2 or len(args) > 6:
                    raise ValueError(name + " arguments")
                source = "" if args[0] is None else str(args[0])
                delimiter = "" if args[1] is None else str(args[1])
                if delimiter == "":
                    raise ValueError(name + " empty delimiter")
                instance = int(numeric(args[2])) if len(args) >= 3 else 1
                if instance == 0:
                    raise ValueError(name + " zero instance")
                match_mode = int(numeric(args[3])) if len(args) >= 4 else 0
                match_end = truth(args[4]) if len(args) >= 5 else False
                if match_mode not in (0, 1):
                    raise ValueError(name + " match mode")
                import re
                flags = re.I if match_mode == 1 else 0
                matches = list(re.finditer(re.escape(delimiter), source, flags))
                if not matches and match_end:
                    if name == "TEXTBEFORE" and source.endswith(delimiter):
                        return source[:-len(delimiter)]
                    if name == "TEXTAFTER" and source.startswith(delimiter):
                        return source[len(delimiter):]
                if not matches:
                    if len(args) >= 6:
                        return args[5]
                    return "#N/A"
                selected = matches[instance - 1] if instance > 0 and instance <= len(matches) else (
                    matches[instance] if instance < 0 and abs(instance) <= len(matches) else None)
                if selected is None:
                    if len(args) >= 6:
                        return args[5]
                    return "#N/A"
                if name == "TEXTBEFORE":
                    return source[:selected.start()]
                return source[selected.end():]
'''
if text_anchor not in s:
    raise SystemExit("Formula text function anchor missing")
s = s.replace(text_anchor, text_block + "\n" + text_anchor, 1)
p.write_text(s, encoding="utf-8")
print("LXC LET, IFS, TEXTBEFORE and TEXTAFTER functions installed")

p.write_text(s, encoding="utf-8")
print("LXC extended formula function set installed")
