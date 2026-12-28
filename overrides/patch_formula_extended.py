from pathlib import Path

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_FORMULA_FUNCTIONS_055" in s:
    raise SystemExit("Extended formula functions already applied")

anchor = '            if name == "EVEN":
                if len(args) != 1: raise ValueError("EVEN arguments")
                import math
                value = numeric(args[0])
                return math.ceil(abs(value) / 2) * 2 * (-1 if value < 0 else 1)
            if name == "ODD":
                if len(args) != 1: raise ValueError("ODD arguments")
                import math
                value = numeric(args[0])
                rounded = math.ceil(abs(value))
                if rounded % 2 == 0: rounded += 1
                return rounded * (-1 if value < 0 else 1)
            if name == "FACT":
                if len(args) != 1: raise ValueError("FACT arguments")
                import math
                value = numeric(args[0])
                if value < 0 or value != int(value) or value > 170: raise ValueError("FACT bounds")
                return math.factorial(int(value))
            if name == "COMBIN":
                if len(args) != 2: raise ValueError("COMBIN arguments")
                import math
                n, k = (numeric(x) for x in args)
                if n < 0 or k < 0 or n != int(n) or k != int(k) or k > n: raise ValueError("COMBIN bounds")
                return math.comb(int(n), int(k))
            if name == "GCD":
                import math
                if not args: raise ValueError("GCD arguments")
                if any(numeric(x) != int(numeric(x)) for x in flat): raise ValueError("GCD integer arguments")
                return math.gcd(*(int(numeric(x)) for x in flat))
            if name == "LCM":
                import math
                if not args: raise ValueError("LCM arguments")
                if any(numeric(x) != int(numeric(x)) for x in flat): raise ValueError("LCM integer arguments")
                result = 1
                for value in (int(numeric(x)) for x in flat):
                    result = 0 if result == 0 or value == 0 else abs(result * value) // math.gcd(result, value)
                return result
            if name == "PRODUCT":'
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
'''
s = s.replace(anchor, block + "\n" + anchor, 1)
p.write_text(s, encoding="utf-8")
print("LXC extended formula function set installed")
