from pathlib import Path
import ast

p = Path("app.py")
s = p.read_text(encoding="utf-8")
marker = "LXC_FORMULA_TEXT_ADVANCED_080"
if marker in s:
    raise SystemExit("Advanced text formula patch already applied")

anchor = '            if name == "PRODUCT":'
if anchor not in s:
    raise SystemExit("Formula dispatch anchor missing")

block = r'''
            # LXC_FORMULA_TEXT_ADVANCED_080: common Excel text functions.
            if name == "EXACT":
                if len(args) != 2: raise ValueError("EXACT arguments")
                left = "" if args[0] is None else str(args[0])
                right = "" if args[1] is None else str(args[1])
                return left == right

            if name == "TEXTJOIN":
                if len(args) < 3: raise ValueError("TEXTJOIN arguments")
                delimiter = "" if args[0] is None else str(args[0])
                ignore_empty = truth(args[1])
                pieces = []
                for item in args[2:]:
                    for value in flatten([item]):
                        if value is None or value == "":
                            if ignore_empty: continue
                            pieces.append("")
                        else:
                            pieces.append(str(value))
                return delimiter.join(pieces)

            if name == "SUBSTITUTE":
                if len(args) not in (3, 4): raise ValueError("SUBSTITUTE arguments")
                source = "" if args[0] is None else str(args[0])
                old = "" if args[1] is None else str(args[1])
                new = "" if args[2] is None else str(args[2])
                if old == "": return source
                if len(args) == 3: return source.replace(old, new)
                instance = int(numeric(args[3]))
                if instance < 1: raise ValueError("SUBSTITUTE instance_num")
                start = 0
                for _ in range(instance):
                    pos = source.find(old, start)
                    if pos < 0: return source
                    found = pos
                    start = pos + len(old)
                return source[:found] + new + source[found + len(old):]

            if name == "REPLACE":
                if len(args) != 4: raise ValueError("REPLACE arguments")
                source = "" if args[0] is None else str(args[0])
                start = int(numeric(args[1]))
                count = int(numeric(args[2]))
                replacement = "" if args[3] is None else str(args[3])
                if start < 1 or count < 0: raise ValueError("REPLACE positions")
                offset = start - 1
                return source[:offset] + replacement + source[offset + count:]

            if name == "PROPER":
                if len(args) != 1: raise ValueError("PROPER arguments")
                import re
                source = "" if args[0] is None else str(args[0]).lower()
                return re.sub(r"(^|[^\\w])([\\w])", lambda m: m.group(1) + m.group(2).upper(), source, flags=re.UNICODE)

            if name == "REPT":
                if len(args) != 2: raise ValueError("REPT arguments")
                source = "" if args[0] is None else str(args[0])
                count = int(numeric(args[1]))
                if count < 0: raise ValueError("REPT count")
                if len(source) * count > 32767: raise ValueError("REPT result too long")
                return source * count

            if name in ("FIND", "SEARCH"):
                if len(args) not in (2, 3): raise ValueError(name + " arguments")
                needle = "" if args[0] is None else str(args[0])
                source = "" if args[1] is None else str(args[1])
                start = int(numeric(args[2])) if len(args) == 3 else 1
                if start < 1 or start > len(source) + 1: raise ValueError(name + " start_num")
                if name == "FIND":
                    position = source.find(needle, start - 1)
                else:
                    position = source.lower().find(needle.lower(), start - 1)
                if position < 0: raise ValueError(name + " not found")
                return position + 1
'''
candidate = s.replace(anchor, block + "\\n" + anchor, 1)
ast.parse(candidate)
p.write_text(candidate, encoding="utf-8")
print("Advanced text functions installed")
