from pathlib import Path
import re

p = Path("app.py")
s = p.read_text(encoding="utf-8")

def once(old, new, label):
    global s
    if old not in s:
        raise SystemExit(f"Excel engine patch anchor missing: {label}")
    s = s.replace(old, new, 1)

# Full Excel grid coordinates. The Canvas renders only visible cells; this does
# not create 17 billion Tk widgets or iterate the entire worksheet at startup.
s, n1 = re.subn(r"(?m)^MAX_ROWS\s*=\s*\d+\s*$", "MAX_ROWS = 1048576", s, count=1)
s, n2 = re.subn(r"(?m)^MAX_COLS\s*=\s*\d+\s*$", "MAX_COLS = 16384", s, count=1)
if n1 != 1 or n2 != 1:
    raise SystemExit("Cannot set Excel worksheet dimensions")

if "import ast" not in s:
    s = s.replace("from decimal import Decimal, InvalidOperation",
                  "from decimal import Decimal, InvalidOperation\nimport ast, io", 1)

formula = r'''
def safe_eval_formula(expr, cell_values, _depth=0):
    """Safe subset evaluator for common Excel formulas; never executes Python code."""
    if not isinstance(expr, str) or not expr.startswith("="):
        return expr
    if _depth > 40:
        return "#REF!"
    body = expr[1:].strip()
    placeholders = {}

    def cell_value(ref):
        key = ref.replace("$", "").upper()
        raw = cell_values.get(key)
        if isinstance(raw, str) and raw.startswith("="):
            result = safe_eval_formula(raw, cell_values, _depth + 1)
            # Recursive calculations are serialized for display at the public
            # boundary; restore numeric scalar types before using them in a
            # dependent formula, otherwise 10.0 + 1 could become "10.01".
            if isinstance(result, str) and result not in ("#DIV/0!", "#NAME?", "#REF!", "#VALUE!", "#NUM!"):
                try:
                    number = float(result)
                    return int(number) if number.is_integer() else number
                except ValueError:
                    pass
            return result
        return raw

    def range_value(ref):
        m = re.fullmatch(r"\$?([A-Z]{1,3})\$?([1-9][0-9]*):\$?([A-Z]{1,3})\$?([1-9][0-9]*)", ref, re.I)
        if not m:
            return []
        c1, r1, c2, r2 = m.groups()
        def col_index(name):
            value = 0
            for char in name.upper():
                value = value * 26 + ord(char) - 64
            return value
        left, right = sorted((col_index(c1), col_index(c2)))
        top, bottom = sorted((int(r1), int(r2)))
        result = []
        for row in range(top, bottom + 1):
            for col in range(left, right + 1):
                result.append(cell_value(f"{col_name(col)}{row}"))
        return result

    range_re = re.compile(r"\$?([A-Z]{1,3})\$?([1-9][0-9]*):\$?([A-Z]{1,3})\$?([1-9][0-9]*)", re.I)
    cell_re = re.compile(r"\$?([A-Z]{1,3})\$?([1-9][0-9]*)", re.I)
    rewritten = []
    i = 0
    while i < len(body):
        ch = body[i]
        if ch == '"':
            i += 1
            chars = []
            while i < len(body):
                if body[i] == '"' and i + 1 < len(body) and body[i + 1] == '"':
                    chars.append('"')
                    i += 2
                    continue
                if body[i] == '"':
                    i += 1
                    break
                chars.append(body[i])
                i += 1
            rewritten.append(repr("".join(chars)))
            continue
        previous = body[i - 1] if i else ""
        boundary_ok = not (previous.isalnum() or (previous and previous in "_."))
        match = range_re.match(body, i) if boundary_ok else None
        if match:
            end = match.end()
            following = body[end] if end < len(body) else ""
            if not (following.isalnum() or following == "_"):
                token = f"__R{len(placeholders)}"
                placeholders[token] = range_value(match.group(0))
                rewritten.append(token)
                i = end
                continue
        match = cell_re.match(body, i) if boundary_ok else None
        if match:
            end = match.end()
            following = body[end] if end < len(body) else ""
            # A token followed by '(' is a function name such as LOG10, not A1.
            if not (following.isalnum() or following == "_" or following == "("):
                token = f"__C{len(placeholders)}"
                placeholders[token] = cell_value(match.group(0))
                rewritten.append(token)
                i = end
                continue
        rewritten.append(ch)
        i += 1
    expression = "".join(rewritten)

    # Convert Excel operators without touching quoted text literals.
    normalized = []
    i = 0
    quote = None
    while i < len(expression):
        ch = expression[i]
        if quote:
            normalized.append(ch)
            if ch == "\\" and i + 1 < len(expression):
                i += 1
                normalized.append(expression[i])
            elif ch == quote:
                if i + 1 < len(expression) and expression[i + 1] == quote:
                    i += 1
                    normalized.append(expression[i])
                else:
                    quote = None
            i += 1
            continue
        if ch in ("'", '"'):
            quote = ch
            normalized.append(ch)
            i += 1
            continue
        if expression.startswith("<>", i):
            normalized.append("!="); i += 2; continue
        if ch == "^":
            normalized.append("**")
        elif ch == "&":
            normalized.append("+")
        elif ch == ";":
            normalized.append(",")
        elif ch == "=" and (i == 0 or expression[i - 1] not in "<>=!") and (i + 1 >= len(expression) or expression[i + 1] != "="):
            normalized.append("==")
        else:
            normalized.append(ch)
        i += 1
    expression = "".join(normalized)

    def flatten(values):
        for value in values:
            if isinstance(value, list):
                yield from flatten(value)
            else:
                yield value

    def numeric(value):
        if value is None:
            return 0.0
        if isinstance(value, bool):
            return 1.0 if value else 0.0
        if isinstance(value, (int, float, Decimal)):
            return float(value)
        if isinstance(value, str):
            try:
                return float(value)
            except ValueError:
                raise ValueError("Text cannot be used in arithmetic")
        raise ValueError("Unsupported numeric value")

    def numeric_items(values):
        result = []
        for value in flatten(values):
            if isinstance(value, bool):
                continue
            if isinstance(value, (int, float, Decimal)):
                result.append(float(value))
        return result

    def truth(value):
        if value is None:
            return False
        if isinstance(value, str):
            return value != ""
        return bool(value)

    def evaluate(node):
        if isinstance(node, ast.Expression):
            return evaluate(node.body)
        if isinstance(node, ast.Constant):
            return node.value
        if isinstance(node, ast.Name):
            if node.id in placeholders:
                return placeholders[node.id]
            if node.id.upper() == "TRUE":
                return True
            if node.id.upper() == "FALSE":
                return False
            raise NameError(node.id)
        if isinstance(node, ast.BinOp):
            left, right = evaluate(node.left), evaluate(node.right)
            if isinstance(node.op, ast.Add):
                if isinstance(left, str) or isinstance(right, str):
                    return str(left if left is not None else "") + str(right if right is not None else "")
                return numeric(left) + numeric(right)
            if isinstance(node.op, ast.Sub):
                return numeric(left) - numeric(right)
            if isinstance(node.op, ast.Mult):
                return numeric(left) * numeric(right)
            if isinstance(node.op, ast.Div):
                return numeric(left) / numeric(right)
            if isinstance(node.op, ast.Mod):
                return numeric(left) % numeric(right)
            if isinstance(node.op, ast.Pow):
                return numeric(left) ** numeric(right)
            raise NameError("operator")
        if isinstance(node, ast.UnaryOp):
            value = evaluate(node.operand)
            if isinstance(node.op, ast.UAdd): return numeric(value)
            if isinstance(node.op, ast.USub): return -numeric(value)
            if isinstance(node.op, ast.Not): return not truth(value)
            raise NameError("unary operator")
        if isinstance(node, ast.BoolOp):
            if isinstance(node.op, ast.And):
                for item in node.values:
                    if not truth(evaluate(item)): return False
                return True
            if isinstance(node.op, ast.Or):
                for item in node.values:
                    if truth(evaluate(item)): return True
                return False
            raise NameError("boolean operator")
        if isinstance(node, ast.Compare):
            left = evaluate(node.left)
            for op, comparator in zip(node.ops, node.comparators):
                right = evaluate(comparator)
                if isinstance(op, ast.Eq): ok = left == right
                elif isinstance(op, ast.NotEq): ok = left != right
                elif isinstance(op, ast.Gt): ok = left > right
                elif isinstance(op, ast.GtE): ok = left >= right
                elif isinstance(op, ast.Lt): ok = left < right
                elif isinstance(op, ast.LtE): ok = left <= right
                else: raise NameError("comparison")
                if not ok: return False
                left = right
            return True
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name):
            name = node.func.id.upper()
            if name == "IF":
                if len(node.args) not in (2, 3): raise ValueError("IF arguments")
                return evaluate(node.args[1]) if truth(evaluate(node.args[0])) else (evaluate(node.args[2]) if len(node.args) == 3 else False)
            if name == "IFERROR":
                if len(node.args) != 2: raise ValueError("IFERROR arguments")
                try: return evaluate(node.args[0])
                except Exception: return evaluate(node.args[1])
            if name == "AND":
                return all(truth(evaluate(arg)) for arg in node.args)
            if name == "OR":
                return any(truth(evaluate(arg)) for arg in node.args)
            if name == "NOT":
                if len(node.args) != 1: raise ValueError("NOT arguments")
                return not truth(evaluate(node.args[0]))
            args = [evaluate(arg) for arg in node.args]
            flat = list(flatten(args))
            nums = numeric_items(args)
            def criteria_match(value, criterion):
                import fnmatch
                if value is None: value = ""
                criterion = str(criterion)
                op = "="
                for candidate in (">=", "<=", "<>", ">", "<", "="):
                    if criterion.startswith(candidate):
                        op, criterion = candidate, criterion[len(candidate):]
                        break
                left, right = value, criterion
                try:
                    left_num, right_num = float(left), float(right)
                    left, right = left_num, right_num
                except (TypeError, ValueError):
                    left, right = str(left).casefold(), str(right).casefold()
                if op == "=":
                    if isinstance(right, str) and any(ch in right for ch in "*?~"):
                        pattern = right.replace("~*", "[*]").replace("~?", "[?]").replace("*", "*").replace("?", "?")
                        return fnmatch.fnmatchcase(str(left), pattern)
                    return left == right
                if op == "<>": return left != right
                if op == ">": return left > right
                if op == "<": return left < right
                if op == ">=": return left >= right
                if op == "<=": return left <= right
                return False
            if name in ("COUNTIF", "SUMIF", "AVERAGEIF"):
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
            if name == "PRODUCT":
                result = 1.0
                for value in nums: result *= value
                return result
            if name == "MEDIAN":
                import statistics
                return statistics.median(nums) if nums else (_raise_zero())
            if name == "INT": return int(numeric(args[0]) // 1)
            if name == "TRUNC":
                value = numeric(args[0]); digits = int(numeric(args[1])) if len(args) > 1 else 0
                factor = 10 ** digits
                return (int(value * factor) if digits >= 0 else int(value / (10 ** -digits))) / (factor if digits >= 0 else 1)
            if name == "SIGN": return (numeric(args[0]) > 0) - (numeric(args[0]) < 0)
            if name == "SUM": return sum(nums)
            if name == "AVERAGE": return sum(nums) / len(nums) if nums else (_raise_zero())
            if name == "MIN": return min(nums) if nums else 0
            if name == "MAX": return max(nums) if nums else 0
            if name == "COUNT": return len(nums)
            if name == "COUNTA": return sum(1 for value in flat if value is not None and value != "")
            if name == "ROUND":
                if len(args) not in (1, 2): raise ValueError("ROUND arguments")
                from decimal import ROUND_HALF_UP
                value = Decimal(str(numeric(args[0])))
                digits = int(numeric(args[1])) if len(args) == 2 else 0
                quantum = Decimal("1").scaleb(-digits)
                rounded = value.quantize(quantum, rounding=ROUND_HALF_UP)
                return int(rounded) if rounded == rounded.to_integral_value() else float(rounded)
            if name == "ABS": return abs(numeric(args[0]))
            if name == "SQRT": return numeric(args[0]) ** 0.5
            if name == "POWER": return numeric(args[0]) ** numeric(args[1])
            if name == "MOD": return numeric(args[0]) % numeric(args[1])
            if name == "LEN": return len(str(args[0] if args[0] is not None else ""))
            if name == "LEFT": return str(args[0])[:int(numeric(args[1])) if len(args) > 1 else 1]
            if name == "RIGHT": return str(args[0])[-(int(numeric(args[1])) if len(args) > 1 else 1):]
            if name == "UPPER": return str(args[0]).upper()
            if name == "LOWER": return str(args[0]).lower()
            if name == "TRIM": return " ".join(str(args[0]).split())
            if name in ("CONCAT", "CONCATENATE"): return "".join(str(x) for x in flat if x is not None)
            if name == "COUNTBLANK":
                if not args: raise ValueError("COUNTBLANK arguments")
                return sum(1 for value in flat if value is None or value == "")
            if name in ("ISBLANK", "ISNUMBER", "ISTEXT", "ISLOGICAL"):
                if len(args) != 1: raise ValueError(name + " arguments")
                value = args[0]
                if name == "ISBLANK": return value is None or value == ""
                if name == "ISNUMBER": return isinstance(value, (int, float, Decimal)) and not isinstance(value, bool)
                if name == "ISTEXT": return isinstance(value, str)
                return isinstance(value, bool)
            if name == "EXACT":
                if len(args) != 2: raise ValueError("EXACT arguments")
                return str(args[0] if args[0] is not None else "") == str(args[1] if args[1] is not None else "")
            if name == "PROPER":
                if len(args) != 1: raise ValueError("PROPER arguments")
                return str(args[0] if args[0] is not None else "").title()
            if name == "VALUE":
                if len(args) != 1: raise ValueError("VALUE arguments")
                value = str(args[0]).strip().replace(",", "")
                number = Decimal(value)
                return int(number) if number == number.to_integral_value() else float(number)
            if name == "MID":
                if len(args) != 3: raise ValueError("MID arguments")
                value = str(args[0] if args[0] is not None else "")
                start = int(numeric(args[1]))
                count = int(numeric(args[2]))
                if start < 1 or count < 0: raise ValueError("MID range")
                return value[start-1:start-1+count]
            if name in ("FIND", "SEARCH"):
                if len(args) not in (2, 3): raise ValueError(name + " arguments")
                needle = str(args[0] if args[0] is not None else "")
                haystack = str(args[1] if args[1] is not None else "")
                start = int(numeric(args[2]))-1 if len(args) == 3 else 0
                if start < 0: raise ValueError(name + " start")
                pos = (haystack.casefold().find(needle.casefold(), start) if name == "SEARCH"
                       else haystack.find(needle, start))
                if pos < 0: raise ValueError(name + " not found")
                return pos + 1
            if name == "SUBSTITUTE":
                if len(args) not in (3, 4): raise ValueError("SUBSTITUTE arguments")
                value = str(args[0] if args[0] is not None else "")
                old = str(args[1] if args[1] is not None else "")
                new = str(args[2] if args[2] is not None else "")
                if old == "": return value
                if len(args) == 4:
                    instance = int(numeric(args[3]))
                    if instance < 1: raise ValueError("SUBSTITUTE instance")
                    parts = value.split(old)
                    if instance >= len(parts): return value
                    return old.join(parts[:instance]) + new + old.join(parts[instance:])
                return value.replace(old, new)
            if name == "REPLACE":
                if len(args) != 4: raise ValueError("REPLACE arguments")
                value = str(args[0] if args[0] is not None else "")
                start = int(numeric(args[1]))
                count = int(numeric(args[2]))
                if start < 1 or count < 0: raise ValueError("REPLACE range")
                return value[:start-1] + str(args[3] if args[3] is not None else "") + value[start-1+count:]
            if name == "REPT":
                if len(args) != 2: raise ValueError("REPT arguments")
                count = int(numeric(args[1]))
                if count < 0 or count > 32767: raise ValueError("REPT count")
                return str(args[0] if args[0] is not None else "") * count
            if name in ("ROUNDUP", "ROUNDDOWN"):
                if len(args) not in (1, 2): raise ValueError(name + " arguments")
                from decimal import ROUND_UP, ROUND_DOWN
                value = Decimal(str(numeric(args[0])))
                digits = int(numeric(args[1])) if len(args) == 2 else 0
                factor = Decimal(10) ** digits
                scaled = value * factor
                rounded = scaled.quantize(Decimal("1"), rounding=ROUND_UP if name == "ROUNDUP" else ROUND_DOWN)
                result = rounded / factor
                return int(result) if result == result.to_integral_value() else float(result)
            if name in ("CEILING", "FLOOR"):
                if len(args) not in (1, 2): raise ValueError(name + " arguments")
                import math
                value = numeric(args[0])
                significance = abs(numeric(args[1])) if len(args) == 2 else 1.0
                if significance == 0: return 0
                ratio = value / significance
                result = (math.ceil(ratio) if name == "CEILING" else math.floor(ratio)) * significance
                return int(result) if float(result).is_integer() else result
            if name == "QUOTIENT":
                if len(args) != 2: raise ValueError("QUOTIENT arguments")
                divisor = numeric(args[1])
                if divisor == 0: raise ZeroDivisionError()
                return int(numeric(args[0]) / divisor)
            if name == "MROUND":
                if len(args) != 2: raise ValueError("MROUND arguments")
                value, multiple = numeric(args[0]), abs(numeric(args[1]))
                if multiple == 0: return 0
                import math
                result = math.floor(abs(value) / multiple + 0.5) * multiple
                return -result if value < 0 else result
            if name in ("LARGE", "SMALL"):
                if len(args) != 2: raise ValueError(name + " arguments")
                k = int(numeric(args[1]))
                if k < 1 or k > len(nums): raise ValueError(name + " k")
                ordered = sorted(nums, reverse=(name == "LARGE"))
                return ordered[k-1]
            if name in ("VAR", "STDEV", "VARP", "STDEVP"):
                import statistics
                sample = name in ("VAR", "STDEV")
                if len(nums) < (2 if sample else 1): raise ValueError(name + " sample")
                variance = statistics.variance(nums) if sample else statistics.pvariance(nums)
                return variance ** 0.5 if name.startswith("STDEV") else variance
            if name == "SUMPRODUCT":
                if not args: raise ValueError("SUMPRODUCT arguments")
                arrays = [list(flatten([arg])) for arg in args]
                size = min(len(values) for values in arrays)
                total = 0.0
                for index in range(size):
                    product = 1.0
                    for values in arrays:
                        value = values[index]
                        product *= 0.0 if value in (None, "") else numeric(value)
                    total += product
                return total
            if name in ("DATE", "TIME", "YEAR", "MONTH", "DAY", "HOUR", "MINUTE", "SECOND", "TODAY", "NOW", "WEEKDAY"):
                import datetime as _dt
                def date_serial(date_value):
                    if isinstance(date_value, _dt.datetime):
                        moment = date_value
                    elif isinstance(date_value, _dt.date):
                        moment = _dt.datetime.combine(date_value, _dt.time())
                    elif isinstance(date_value, (int, float, Decimal)) and not isinstance(date_value, bool):
                        moment = _dt.datetime(1899, 12, 30) + _dt.timedelta(days=float(date_value))
                    else:
                        text_value = str(date_value)
                        moment = None
                        for date_format in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%Y/%m/%d"):
                            try:
                                moment = _dt.datetime.strptime(text_value, date_format)
                                break
                            except ValueError:
                                pass
                        if moment is None: raise ValueError("Invalid date")
                    return moment
                if name == "DATE":
                    if len(args) != 3: raise ValueError("DATE arguments")
                    year, month, day = [int(numeric(x)) for x in args]
                    if 0 <= year <= 1899: year += 1900
                    month_index = year * 12 + month - 1
                    normalized_year, normalized_month = divmod(month_index, 12)
                    date_value = _dt.date(normalized_year, normalized_month + 1, 1) + _dt.timedelta(days=day-1)
                    return (date_value - _dt.date(1899, 12, 30)).days
                if name == "TIME":
                    if len(args) != 3: raise ValueError("TIME arguments")
                    hour, minute, second = [int(numeric(x)) for x in args]
                    return ((hour*3600 + minute*60 + second) % 86400) / 86400
                if name == "TODAY":
                    if args: raise ValueError("TODAY arguments")
                    today = _dt.date.today()
                    return (today - _dt.date(1899, 12, 30)).days
                if name == "NOW":
                    if args: raise ValueError("NOW arguments")
                    current = _dt.datetime.now()
                    return (current - _dt.datetime(1899, 12, 30)).total_seconds() / 86400
                if name in ("YEAR", "MONTH", "DAY", "HOUR", "MINUTE", "SECOND", "WEEKDAY"):
                    if len(args) not in (1, 2) or (name != "WEEKDAY" and len(args) != 1):
                        raise ValueError(name + " arguments")
                    moment = date_serial(args[0])
                    if name == "YEAR": return moment.year
                    if name == "MONTH": return moment.month
                    if name == "DAY": return moment.day
                    if name == "HOUR": return moment.hour
                    if name == "MINUTE": return moment.minute
                    if name == "SECOND": return moment.second
                    return_type = int(numeric(args[1])) if len(args) == 2 else 1
                    if return_type == 1: return (moment.weekday() + 1) % 7 + 1
                    if return_type == 2: return moment.weekday() + 1
                    if return_type == 3: return moment.weekday()
                    raise ValueError("WEEKDAY return_type")
            raise NameError(name)
        raise NameError("unsupported expression")

    def _raise_zero():
        raise ZeroDivisionError()

    try:
        result = evaluate(ast.parse(expression, mode="eval"))
        if result is None: return "0"
        if isinstance(result, bool): return "TRUE" if result else "FALSE"
        # Excel displays integral numeric results without a trailing .0.
        if isinstance(result, float) and result.is_integer(): return str(int(result))
        return str(result)
    except ZeroDivisionError:
        return "#DIV/0!"
    except NameError:
        return "#NAME?"
    except OverflowError:
        return "#NUM!"
    except Exception:
        return "#VALUE!"
'''

start = s.index("def safe_eval_formula(")
end = s.index("\nclass SpreadsheetApp:", start)
s = s[:start] + formula.strip() + "\n" + s[end:]

# XLSM: VBA project is retained as opaque data by openpyxl when keep_vba=True.
once('''            if ext==".xlsx":
                import openpyxl
                self.wb=openpyxl.load_workbook(path)
            elif ext==".xls":''',
'''            if ext==".xlsx":
                import openpyxl
                self.wb=openpyxl.load_workbook(path, data_only=False, keep_links=True)
            elif ext==".xlsm":
                import openpyxl
                self.wb=openpyxl.load_workbook(path, data_only=False, keep_links=True, keep_vba=True)
            elif ext==".xls":''', "XLSX/XLSM open branches")

once('''        if path: self.open_file(path)

    def open_file(self,path):''',
'''        if path: self.open_file(path)

    def open_file(self,path):''', "open file handler anchor")
once('''path=filedialog.askopenfilename(filetypes=[("Supported files","*.xlsx *.xls *.csv *.lxcve"),("All files","*.*")])''',
'''path=filedialog.askopenfilename(filetypes=[("Excel and data files","*.xlsx *.xlsm *.xls *.csv *.lxcve"),("Excel Workbook","*.xlsx"),("Macro-enabled Excel","*.xlsm"),("Legacy Excel 97-2003","*.xls"),("CSV","*.csv"),("All files","*.*")])''',
"open dialog filters")

once('''            elif ext==".csv":
                import openpyxl
                self.wb=openpyxl.Workbook(); ws=self.wb.active; ws.title="CSV"
                with open(path,"r",encoding="utf-8-sig",newline="") as f:
                    for row in csv.reader(f):
                        ws.append(row)''',
'''            elif ext==".csv":
                import openpyxl
                self.wb=openpyxl.Workbook(); ws=self.wb.active; ws.title="CSV"
                raw = Path(path).read_bytes()
                text = None
                for encoding in ("utf-8-sig", "utf-16", "cp1258", "cp1252"):
                    try:
                        text = raw.decode(encoding)
                        break
                    except UnicodeDecodeError:
                        continue
                if text is None:
                    raise UnicodeError("Không nhận diện được bảng mã CSV (UTF-8, UTF-16, Windows-1258/1252).")
                try:
                    delimiter = csv.Sniffer().sniff(text[:8192], delimiters=",;\\t|").delimiter
                except csv.Error:
                    delimiter = ","
                for row in csv.reader(io.StringIO(text), delimiter=delimiter):
                    ws.append(row)''',
"CSV encoding and delimiter detection")

once('''path=filedialog.asksaveasfilename(defaultextension=".xlsx",
            filetypes=[("Excel Workbook","*.xlsx"),("LXC Viet Excel","*.lxcve"),("CSV","*.csv")])''',
'''path=filedialog.asksaveasfilename(defaultextension=".xlsx",
            filetypes=[("Excel Workbook","*.xlsx"),("Macro-enabled Excel","*.xlsm"),("Excel 97-2003","*.xls"),("LXC Viet Excel","*.lxcve"),("CSV","*.csv")])''',
"Save As filters")

once('''            if ext==".xlsx":
                self.wb.save(path)
            elif ext==CUSTOM_EXT:''',
'''            if ext in (".xlsx", ".xlsm"):
                self.wb.save(path)
            elif ext==CUSTOM_EXT:''',
"XLSX/XLSM save branch")

# Keep the full original Font object when toggling formatting; do not drop border,
# underline, strike, scheme, family, charset, vertAlign, or theme metadata.
format_method = '''    def format_cell(self,kind):
        try:
            from copy import copy
            from openpyxl.styles import PatternFill, Alignment
            cell=self._sheet()[self.selected_cell]
            self._lxc_history_push()
            if kind in ("bold","italic","font_color","font_size"):
                font=copy(cell.font)
                if kind=="bold": font.bold=not bool(font.bold)
                elif kind=="italic": font.italic=not bool(font.italic)
                elif kind=="font_color":
                    color=colorchooser.askcolor()[1]
                    if color: font.color=color.replace("#","")
                elif kind=="font_size":
                    size=simpledialog.askinteger(APP_NAME,"Cỡ chữ (6–72):",minvalue=6,maxvalue=72,parent=self.root)
                    if size: font.sz=size
                cell.font=font
            elif kind=="fill_color":
                color=colorchooser.askcolor()[1]
                if color: cell.fill=PatternFill("solid",fgColor=color.replace("#",""))
            elif kind in ("align_left","align_center","align_right","wrap"):
                alignment=copy(cell.alignment)
                if kind=="wrap": alignment.wrap_text=not bool(alignment.wrap_text)
                else: alignment.horizontal={"align_left":"left","align_center":"center","align_right":"right"}[kind]
                cell.alignment=alignment
            elif kind=="number_integer": cell.number_format="#,##0"
            elif kind=="number_decimal": cell.number_format="#,##0.00"
            elif kind=="number_currency": cell.number_format='#,##0.00 [$₫-vi-VN]'
            elif kind=="number_percent": cell.number_format="0.00%"
            elif kind=="number_date": cell.number_format="dd/mm/yyyy"
            self.render_sheet()
        except Exception as e: messagebox.showerror(APP_NAME,str(e),parent=self.root)

'''
mstart=s.index("    def format_cell(")
mend=s.index("    def open_dialog(",mstart)
s=s[:mstart]+format_method+s[mend:]

# Add real undo/redo snapshots and keyboard shortcuts.
history = '''    def _lxc_history_push(self):
        if self.wb is None: return
        import io
        buffer=io.BytesIO()
        self.wb.save(buffer)
        if not hasattr(self,"_undo_stack"): self._undo_stack=[]
        if not hasattr(self,"_redo_stack"): self._redo_stack=[]
        self._undo_stack.append(buffer.getvalue())
        if len(self._undo_stack)>30: self._undo_stack.pop(0)
        self._redo_stack.clear()

    def _lxc_history_restore(self,source,target):
        if not source: return "break"
        import io, openpyxl
        buffer=io.BytesIO()
        self.wb.save(buffer)
        target.append(buffer.getvalue())
        payload=source.pop()
        keep_vba=bool(self.path and Path(self.path).suffix.lower()==".xlsm")
        self.wb=openpyxl.load_workbook(io.BytesIO(payload),keep_vba=keep_vba)
        if self.current_sheet not in self.wb.sheetnames: self.current_sheet=self.wb.sheetnames[0]
        self.render_sheet()
        return "break"

    def undo(self):
        if not hasattr(self,"_undo_stack"): self._undo_stack=[]
        if not hasattr(self,"_redo_stack"): self._redo_stack=[]
        return self._lxc_history_restore(self._undo_stack,self._redo_stack)

    def redo(self):
        if not hasattr(self,"_undo_stack"): self._undo_stack=[]
        if not hasattr(self,"_redo_stack"): self._redo_stack=[]
        return self._lxc_history_restore(self._redo_stack,self._undo_stack)

'''
class_end=s.index("    def about(self):")
s=s[:class_end]+history+s[class_end:]

# Hook the runtime Canvas mutators before they change the workbook.
once('''        try: self._sheet()[self.selected_cell].value=parse_cell_value(value)
        except Exception: self._sheet()[self.selected_cell].value=value''',
'''        self._lxc_history_push()
        try: self._sheet()[self.selected_cell].value=parse_cell_value(value)
        except Exception: self._sheet()[self.selected_cell].value=value''',
"grid editor history")
once('''    self._sheet()[self.selected_cell].value=parse_cell_value(self.formula_var.get())
    self._lxc_grid_draw_v045(); self.status.config(text=f"Đã cập nhật {self.selected_cell}"); return "break"''',
'''    self._lxc_history_push()
    self._sheet()[self.selected_cell].value=parse_cell_value(self.formula_var.get())
    self._lxc_grid_draw_v045(); self.status.config(text=f"Đã cập nhật {self.selected_cell}"); return "break"''',
"formula bar history")
once('''    self._sheet()[self.selected_cell].value=None; self.formula_var.set(""); self._lxc_grid_draw_v045(); return "break"''',
'''    self._lxc_history_push()
    self._sheet()[self.selected_cell].value=None; self.formula_var.set(""); self._lxc_grid_draw_v045(); return "break"''',
"clear cell history")
once('''    start=self._sheet()[self.selected_cell]
    for ro,line in enumerate(value.splitlines() or [value]):''',
'''    start=self._sheet()[self.selected_cell]
    self._lxc_history_push()
    for ro,line in enumerate(value.splitlines() or [value]):''',
"paste range history")

# Display and copy zero/False faithfully instead of treating them as empty.
s=s.replace('str(self._sheet()[self.selected_cell].value or "")',
            '("" if self._sheet()[self.selected_cell].value is None else str(self._sheet()[self.selected_cell].value))')

# Sheet-structure, search, and replace actions participate in history.
once('''        ws=self.wb.create_sheet(f"{base}{n}")''',
'''        self._lxc_history_push()
        ws=self.wb.create_sheet(f"{base}{n}")''',"add sheet history")
once('''        self._sheet().title=new; self.current_sheet=new; self.render_sheet()''',
'''        self._lxc_history_push()
        self._sheet().title=new; self.current_sheet=new; self.render_sheet()''',"rename sheet history")
once('''            del self.wb[self.current_sheet]; self.current_sheet=self.wb.sheetnames[0]; self.render_sheet()''',
'''            self._lxc_history_push()
            del self.wb[self.current_sheet]; self.current_sheet=self.wb.sheetnames[0]; self.render_sheet()''',"delete sheet history")
once('''        count=0
        for ws in self.wb.worksheets:''',
'''        count=0
        self._lxc_history_push()
        for ws in self.wb.worksheets:''',"find/replace history")

# Reset undo history whenever a completely different workbook is loaded or created.
once('''            self.wb=openpyxl.Workbook()
            self.wb.active.title="Sheet1"''',
'''            self.wb=openpyxl.Workbook()
            self._undo_stack=[]; self._redo_stack=[]
            self.wb.active.title="Sheet1"''',"new workbook history reset")
once('''            self.path=path; self.current_sheet=self.wb.sheetnames[0]; self.selected_cell="A1"; self.render_sheet()''',
'''            self.path=path; self._undo_stack=[]; self._redo_stack=[]
            self.current_sheet=self.wb.sheetnames[0]; self.selected_cell="A1"; self.render_sheet()''',"open workbook history reset")

# Toolbar buttons and keyboard shortcuts now call the actual history implementation.
once('''("↶", "Hoàn tác", lambda: self.root.event_generate("<Control-z>")),
            ("↷", "Làm lại", lambda: self.root.event_generate("<Control-y>")),''',
'''("↶", "Hoàn tác", self.undo),
            ("↷", "Làm lại", self.redo),''',"undo redo toolbar")
once('''        self.root.bind("<Control-s>",lambda e:self.save())''',
'''        self.root.bind("<Control-z>",lambda e:self.undo())
        self.root.bind("<Control-y>",lambda e:self.redo())
        self.root.bind("<Control-s>",lambda e:self.save())''',"undo redo hotkeys")

p.write_text(s,encoding="utf-8")
print("LXC 0.4.7 formula engine, Excel worksheet limits, XLSM, CSV and history patches applied")
