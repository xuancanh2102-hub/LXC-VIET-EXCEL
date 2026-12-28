from pathlib import Path
import ast

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_FORMULA_TEXT_ERROR_077" in s:
    raise SystemExit("Formula text/error compatibility patch already applied")

call_anchor = '            if name == "IF":'
if call_anchor not in s:
    raise SystemExit("Formula call dispatch anchor missing")
error_dispatch = r'''
            if name in ("ISERROR", "ISERR", "ISNA"):
                if len(node.args) != 1: raise ValueError(name + " arguments")
                try:
                    checked = evaluate(node.args[0])
                except Exception:
                    return name != "ISNA"
                error_codes = ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?",
                               "#NUM!", "#N/A", "#SPILL!", "#CALC!", "#FIELD!",
                               "#BLOCKED!", "#UNKNOWN!")
                is_error = isinstance(checked, str) and checked.upper() in error_codes
                if name == "ISNA": return isinstance(checked, str) and checked.upper() == "#N/A"
                if name == "ISERR": return is_error and checked.upper() != "#N/A"
                return is_error
'''
s = s.replace(call_anchor, error_dispatch + "\n" + call_anchor, 1)

anchor = '            if name == "PRODUCT":'
if anchor not in s:
    raise SystemExit("Formula dispatch anchor missing")

block = r'''
            # LXC_FORMULA_TEXT_ERROR_077: text extraction and error inspection.
            if name == "LEN":
                if len(args) != 1: raise ValueError("LEN arguments")
                value = args[0]
                if isinstance(value, (list, tuple)):
                    flat = list(flatten([value]))
                    if len(flat) != 1: raise ValueError("LEN expects one value")
                    value = flat[0]
                return len("" if value is None else str(value))
            if name in ("CHAR", "UNICHAR"):
                if len(args) != 1: raise ValueError(name + " arguments")
                code = int(numeric(args[0]))
                maximum = 255 if name == "CHAR" else 1114111
                if code < 1 or code > maximum or 55296 <= code <= 57343:
                    raise ValueError(name + " code")
                return chr(code)
            if name in ("CODE", "UNICODE"):
                if len(args) != 1: raise ValueError(name + " arguments")
                value = str(args[0] if args[0] is not None else "")
                if not value: raise ValueError(name + " empty text")
                return ord(value[0])
            if name == "CLEAN":
                if len(args) != 1: raise ValueError("CLEAN arguments")
                value = str(args[0] if args[0] is not None else "")
                return "".join(ch for ch in value if ord(ch) >= 32)
            if name in ("ISERROR", "ISERR", "ISNA"):
                if len(args) != 1: raise ValueError(name + " arguments")
                value = args[0]
                is_error = isinstance(value, str) and value.upper() in ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#UNKNOWN!")
                if name == "ISNA": return isinstance(value, str) and value.upper() == "#N/A"
                if name == "ISERR": return is_error and value.upper() != "#N/A"
                return is_error
            if name == "NA":
                if len(args) != 0: raise ValueError("NA arguments")
                return "#N/A"
            if name in ("TEXTBEFORE", "TEXTAFTER"):
                if len(args) < 2 or len(args) > 6:
                    raise ValueError(name + " arguments")
                source = str(args[0] if args[0] is not None else "")
                delimiter = str(args[1] if args[1] is not None else "")
                if delimiter == "": raise ValueError(name + " empty delimiter")
                instance = int(numeric(args[2])) if len(args) >= 3 else 1
                if instance == 0: raise ValueError(name + " instance")
                match_mode = int(numeric(args[3])) if len(args) >= 4 else 0
                match_end = bool(truth(args[4])) if len(args) >= 5 else False
                if match_mode not in (0, 1): raise ValueError(name + " match mode")
                if len(args) >= 6:
                    not_found = args[5]
                else:
                    not_found = None
                haystack = source.casefold() if match_mode == 1 else source
                needle = delimiter.casefold() if match_mode == 1 else delimiter
                positions = []
                offset = 0
                while True:
                    pos = haystack.find(needle, offset)
                    if pos < 0: break
                    positions.append(pos)
                    offset = pos + max(1, len(needle))
                if match_end and not positions:
                    positions.append(len(source))
                if instance > 0:
                    index = instance - 1
                else:
                    index = len(positions) + instance
                if index < 0 or index >= len(positions):
                    if len(args) >= 6: return not_found
                    raise ValueError(name + " delimiter not found")
                pos = positions[index]
                if name == "TEXTBEFORE":
                    return source[:pos] if instance > 0 else source[:pos]
                return source[pos + len(delimiter):]
'''
candidate = s.replace(anchor, block + "\n" + anchor, 1)
ast.parse(candidate)
p.write_text(candidate, encoding="utf-8")
print("Formula text/error functions installed")
