from pathlib import Path

p = Path("app.py")
s = p.read_text(encoding="utf-8")

# Preserve worksheet range geometry before lookup/array functions are injected.
# This keeps VLOOKUP, HLOOKUP, XLOOKUP and SUMPRODUCT correct even when the
# later criteria patch is changed independently.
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
    anchor_range_class = "def safe_eval_formula("
    if anchor_range_class not in s:
        raise SystemExit("Formula evaluator definition missing for range metadata")
    s = s.replace(anchor_range_class, class_code + "\n\n" + anchor_range_class, 1)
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
        raise SystemExit("Formula range-value return anchor missing for range metadata")
    s = s.replace(old_range, new_range, 1)

if "LXC_FORMULA_FUNCTIONS_055" in s:
    raise SystemExit("Extended formula functions already applied")

anchor = '            if name == "PRODUCT":'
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
                return args[0] is None
            if name == "ISNUMBER":
                if len(args) != 1: raise ValueError("ISNUMBER arguments")
                return isinstance(args[0], (int, float, Decimal)) and not isinstance(args[0], bool)
            if name == "ISTEXT":
                if len(args) != 1: raise ValueError("ISTEXT arguments")
                return isinstance(args[0], str)
            if name == "ISLOGICAL":
                if len(args) != 1: raise ValueError("ISLOGICAL arguments")
                return isinstance(args[0], bool)
            if name == "TEXTJOIN":
                if len(args) < 3: raise ValueError("TEXTJOIN arguments")
                delimiter = str(args[0] if args[0] is not None else "")
                ignore_empty = bool(args[1])
                values = []
                for value in flatten(args[2:]):
                    if value is None or value == "":
                        if ignore_empty: continue
                        values.append("")
                    elif isinstance(value, bool):
                        values.append("TRUE" if value else "FALSE")
                    else:
                        values.append(str(value))
                result = delimiter.join(values)
                if len(result) > 32767: raise ValueError("TEXTJOIN result too long")
                return result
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
                    # Excel SEARCH supports * and ? wildcards; tilde escapes the next wildcard.
                    pieces = []
                    i = 0
                    while i < len(needle):
                        char = needle[i]
                        if char == "~" and i + 1 < len(needle) and needle[i + 1] in "*?~":
                            pieces.append(re.escape(needle[i + 1]))
                            i += 2
                            continue
                        if char == "*":
                            pieces.append(".*")
                        elif char == "?":
                            pieces.append(".")
                        else:
                            pieces.append(re.escape(char))
                        i += 1
                    pattern = "".join(pieces)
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
                # Keep the row/column geometry of worksheet ranges. Two ranges
                # can contain the same number of cells but still have different
                # shapes (for example A1:B2 and C1:C4); Excel rejects that pair.
                # Comparing only flattened lengths would silently calculate a
                # plausible but incorrect result.
                shapes = []
                for arg in args:
                    if hasattr(arg, "rows") and hasattr(arg, "cols"):
                        shapes.append((int(arg.rows), int(arg.cols)))
                    else:
                        shapes.append((1, len(list(flatten([arg])))))
                if any(shape != shapes[0] for shape in shapes[1:]):
                    raise ValueError("SUMPRODUCT array dimensions")
                arrays = [list(flatten([arg])) for arg in args]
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
            if name == "MATCH":
                if len(args) not in (2, 3): raise ValueError("MATCH arguments")
                lookup = args[0]
                values = list(flatten([args[1]]))
                match_type = int(numeric(args[2])) if len(args) == 3 else 1
                def _match_equal(a, b):
                    if isinstance(a, str) and isinstance(b, str): return a.casefold() == b.casefold()
                    return a == b
                if match_type == 0:
                    for idx, value in enumerate(values):
                        if _match_equal(value, lookup): return idx + 1
                    raise ValueError("MATCH not found")
                if match_type == 1:
                    candidates = [(idx, value) for idx, value in enumerate(values)
                                  if value is not None and value != "" and value <= lookup]
                    if not candidates: raise ValueError("MATCH not found")
                    return candidates[-1][0] + 1
                if match_type == -1:
                    candidates = [(idx, value) for idx, value in enumerate(values)
                                  if value is not None and value != "" and value >= lookup]
                    if not candidates: raise ValueError("MATCH not found")
                    return candidates[0][0] + 1
                raise ValueError("MATCH type")
            if name in ("VLOOKUP", "HLOOKUP"):
                if len(args) not in (3, 4): raise ValueError(name + " arguments")
                lookup, table = args[0], args[1]
                index_num = int(numeric(args[2]))
                approximate = truth(args[3]) if len(args) == 4 else True
                if not hasattr(table, "rows") or not hasattr(table, "cols"):
                    raise ValueError(name + " requires a worksheet range")
                rows, cols = int(table.rows), int(table.cols)
                values = list(table)
                vertical = name == "VLOOKUP"
                major_count = rows if vertical else cols
                minor_count = cols if vertical else rows
                if index_num < 1 or index_num > minor_count:
                    raise ValueError(name + " index")
                def _lookup_equal(a, b):
                    if isinstance(a, str) and isinstance(b, str): return a.casefold() == b.casefold()
                    return a == b
                candidates = []
                for major in range(major_count):
                    pos = major * cols if vertical else major
                    key = values[pos]
                    if _lookup_equal(key, lookup):
                        candidates = [major]
                        break
                    if approximate and key is not None and key != "":
                        try:
                            valid = key <= lookup if True else False
                        except TypeError:
                            valid = False
                        if valid: candidates.append(major)
                if not candidates: raise ValueError(name + " not found")
                selected = candidates[-1] if approximate else candidates[0]
                offset = (selected * cols + index_num - 1) if vertical else ((index_num - 1) * cols + selected)
                return values[offset]
            if name in ("XLOOKUP", "XMATCH"):
                minimum = 3 if name == "XLOOKUP" else 2
                maximum = 6 if name == "XLOOKUP" else 4
                if len(args) < minimum or len(args) > maximum: raise ValueError(name + " arguments")
                lookup = args[0]
                lookup_range = args[1]
                if not hasattr(lookup_range, "rows") or not hasattr(lookup_range, "cols"):
                    raise ValueError(name + " requires a worksheet range")
                lr, lc = int(lookup_range.rows), int(lookup_range.cols)
                if lr > 1 and lc > 1: raise ValueError(name + " lookup array must be one-dimensional")
                lookup_values = list(flatten([lookup_range]))
                if name == "XLOOKUP":
                    return_range = args[2]
                    if not hasattr(return_range, "rows") or not hasattr(return_range, "cols"):
                        raise ValueError("XLOOKUP return array must be a worksheet range")
                    rr, rc = int(return_range.rows), int(return_range.cols)
                    if rr > 1 and rc > 1: raise ValueError("XLOOKUP return array must be one-dimensional")
                    # Excel XLOOKUP returns values along the same axis as the
                    # lookup vector. Equal cell counts alone are insufficient:
                    # a vertical lookup cannot silently consume a horizontal
                    # return vector (or vice versa).
                    if (lr == 1) != (rr == 1) or (lc == 1) != (rc == 1):
                        raise ValueError("XLOOKUP lookup and return orientation")
                    return_values = list(flatten([return_range]))
                    if len(return_values) != len(lookup_values): raise ValueError("XLOOKUP array dimensions")
                    not_found = args[3] if len(args) >= 4 else "#N/A"
                    match_mode = int(numeric(args[4])) if len(args) >= 5 else 0
                    search_mode = int(numeric(args[5])) if len(args) >= 6 else 1
                else:
                    return_values = None
                    not_found = "#N/A"
                    match_mode = int(numeric(args[2])) if len(args) >= 3 else 0
                    search_mode = int(numeric(args[3])) if len(args) >= 4 else 1
                if match_mode not in (-1, 0, 1): raise ValueError(name + " match mode")
                if search_mode not in (-1, 1): raise ValueError(name + " search mode")
                def _xlookup_compare(left, right):
                    if isinstance(left, str) and isinstance(right, str):
                        a, b = left.casefold(), right.casefold()
                    else:
                        try: a, b = float(left), float(right)
                        except (TypeError, ValueError): a, b = str(left).casefold(), str(right).casefold()
                    return (a > b) - (a < b)
                indexes = list(range(len(lookup_values)))
                if search_mode == -1: indexes.reverse()
                selected = None
                if match_mode == 0:
                    selected = next((i for i in indexes if _xlookup_compare(lookup_values[i], lookup) == 0), None)
                else:
                    eligible = [(i, value) for i, value in enumerate(lookup_values)
                                if (_xlookup_compare(value, lookup) <= 0 if match_mode == -1 else _xlookup_compare(value, lookup) >= 0)]
                    if eligible:
                        best_index, best_value = eligible[0]
                        for candidate_index, candidate_value in eligible[1:]:
                            comparison = _xlookup_compare(candidate_value, best_value)
                            if (match_mode == -1 and comparison > 0) or (match_mode == 1 and comparison < 0):
                                best_index, best_value = candidate_index, candidate_value
                        selected = best_index
                if selected is None: return not_found if name == "XLOOKUP" else "#N/A"
                return return_values[selected] if name == "XLOOKUP" else selected + 1
            if name == "INDEX":
                if len(args) not in (2, 3): raise ValueError("INDEX arguments")
                source = args[0]
                if not hasattr(source, "rows") or not hasattr(source, "cols"):
                    raise ValueError("INDEX requires a worksheet range")
                row_num = int(numeric(args[1]))
                col_num = int(numeric(args[2])) if len(args) == 3 else 1
                if row_num < 1 or row_num > int(source.rows) or col_num < 1 or col_num > int(source.cols):
                    raise ValueError("INDEX bounds")
                return list(source)[(row_num - 1) * int(source.cols) + col_num - 1]
'''
s = s.replace(anchor, block + "\n" + anchor, 1)
p.write_text(s, encoding="utf-8")
print("LXC extended formula function set installed")
