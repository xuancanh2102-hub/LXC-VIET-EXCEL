from pathlib import Path
import ast
import re

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_IMAGE_DRAG_CACHE_074" in s:
    raise SystemExit("Image drag cache patch already applied")
# The image editor already keeps a bounded PhotoImage cache. Install a separate
# decoded-source cache helper without rewriting its nested renderer block; this
# keeps the patch AST-safe across the generated app variants.
anchor = re.search(r'''(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:''', s)
if not anchor:
    raise SystemExit("Application startup guard missing")
runtime = r'''
# LXC_IMAGE_DRAG_CACHE_074
def _lxc_image_source_074(image, pil_module=None, bytes_io=None):
    """Decode each embedded bitmap once; resizing during mouse drag reuses this source."""
    if pil_module is None:
        from PIL import Image as pil_module
    if bytes_io is None:
        from io import BytesIO as bytes_io
    cached = getattr(image, "_lxc_pil_source_074", None)
    if cached is not None:
        return cached
    with pil_module.open(bytes_io(image._data())) as opened:
        decoded = opened.convert("RGBA")
    try:
        image._lxc_pil_source_074 = decoded
    except Exception:
        pass
    return decoded
'''
s = s[:anchor.start()] + runtime + "\n\n" + s[anchor.start():]
try:
    ast.parse(s)
except SyntaxError as exc:
    lines = s.splitlines()
    start = max(0, (exc.lineno or 1) - 18)
    end = min(len(lines), (exc.lineno or 1) + 12)
    print(f"Generated app.py syntax error at line {exc.lineno}: {exc.msg}")
    for number in range(start, end):
        print(f"{number + 1:05d}: {lines[number]}")
    raise
p.write_text(s, encoding="utf-8")
print("Image drag bitmap decode cache installed")