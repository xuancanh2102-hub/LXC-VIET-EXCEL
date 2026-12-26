from pathlib import Path
import ast

p=Path("app.py")
s=p.read_text(encoding="utf-8")
if "LXC_GRIDLINE_CLARITY_076" in s:
    print("Gridline clarity patch already present; keeping the existing implementation.")
    raise SystemExit(0)
old='outline="#dce3ea"'
if old not in s:
    raise SystemExit("Expected worksheet cell gridline color not found")
s=s.replace(old,'outline="#c6d1dc"')
s += "\n# LXC_GRIDLINE_CLARITY_076\n"
ast.parse(s)
p.write_text(s,encoding="utf-8")
print("Worksheet cell borders darkened slightly for crisp, clear grid visibility.")
