from pathlib import Path
import ast
import re

p=Path("app.py")
s=p.read_text(encoding="utf-8")
if "LXC_IMAGE_DRAG_THROTTLE_075" in s:
    raise SystemExit("Image drag redraw throttle already applied")

drag=re.search(r"(?ms)^def _lxc_image_drag_059\(self,event\):.*?(?=^def _lxc_image_release_059\()",s)
release=re.search(r"(?ms)^def _lxc_image_release_059\(self,event\):.*?(?=^def _lxc_image_draw_059\()",s)
if not drag or not release:
    raise SystemExit("Image drag/release functions missing")
drag_text=drag.group(0)
if drag_text.count('self._lxc_grid_draw_v048(); return "break"') != 1:
    raise SystemExit("Expected one synchronous redraw in image drag handler")
drag_text=drag_text.replace('self._lxc_grid_draw_v048(); return "break"',
                            '_lxc_schedule_image_drag_redraw_075(self); return "break"',1)
release_text=release.group(0)
needle='''    self._lxc_image_drag_059_state=None
    return "break"
'''
if release_text.count(needle)!=1:
    raise SystemExit("Image release cleanup block missing")
release_text=release_text.replace(needle,'''    _lxc_flush_image_drag_redraw_075(self)
    self._lxc_image_drag_059_state=None
    return "break"
''',1)
s=s[:drag.start()]+drag_text+s[drag.end():]
release=re.search(r"(?ms)^def _lxc_image_release_059\(self,event\):.*?(?=^def _lxc_image_draw_059\()",s)
s=s[:release.start()]+release_text+s[release.end():]
runtime=r"""
# LXC_IMAGE_DRAG_THROTTLE_075
def _lxc_schedule_image_drag_redraw_075(self):
    # Coalesce rapid pointer-motion events into at most one canvas redraw per 40 ms.
    if getattr(self,"_lxc_image_drag_redraw_pending_075",False):
        return
    self._lxc_image_drag_redraw_pending_075=True
    def redraw():
        self._lxc_image_drag_redraw_pending_075=False
        self._lxc_image_drag_redraw_after_075=None
        self._lxc_grid_draw_v048()
    try:
        self._lxc_image_drag_redraw_after_075=self.root.after(40,redraw)
    except Exception:
        self._lxc_image_drag_redraw_pending_075=False
        self._lxc_grid_draw_v048()

def _lxc_flush_image_drag_redraw_075(self):
    pending=getattr(self,"_lxc_image_drag_redraw_after_075",None)
    if pending is not None:
        try:
            self.root.after_cancel(pending)
        except Exception:
            pass
    self._lxc_image_drag_redraw_after_075=None
    was_pending=bool(getattr(self,"_lxc_image_drag_redraw_pending_075",False))
    self._lxc_image_drag_redraw_pending_075=False
    if was_pending:
        self._lxc_grid_draw_v048()
"""
anchor=re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:",s)
if not anchor: raise SystemExit("Application startup guard missing")
s=s[:anchor.start()]+runtime+"\n\n"+s[anchor.start():]
ast.parse(s)
p.write_text(s,encoding="utf-8")
print("Image drag redraw throttling installed")
