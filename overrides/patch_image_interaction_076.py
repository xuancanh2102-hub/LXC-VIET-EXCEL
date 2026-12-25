from pathlib import Path
import ast
import re

p=Path("app.py")
s=p.read_text(encoding="utf-8")
if "LXC_IMAGE_INTERACTION_076" in s:
    raise SystemExit("Image interaction patch already applied")

# Canvas-level hit testing provides a second, deterministic selection path.
# It covers cases where another canvas binding consumes the click before the
# image-item tag binding receives it.
runtime = r'''
# LXC_IMAGE_INTERACTION_076
def _lxc_image_canvas_press_076(self, event):
    try:
        cv=self.grid_canvas
        x=cv.canvasx(event.x); y=cv.canvasy(event.y)
        cw,rh,x0,y0=self._lxc_grid_metrics_v048()
        zoom=max(.7,min(1.6,getattr(self,"_zoom_percent",100)/100))
        images=list(self._sheet()._images)
        for index in range(len(images)-1,-1,-1):
            im=images[index]
            row,col=_lxc_image_anchor_059(im)
            nw,nh=_lxc_image_size_059(im)
            scale=min(1.0,1600/max(1,nw),1200/max(1,nh))
            left=x0+col*cw; top=y0+row*rh
            right=left+max(1,round(nw*scale*zoom))
            bottom=top+max(1,round(nh*scale*zoom))
            if left <= x <= right and top <= y <= bottom:
                self._lxc_selected_image_059=index
                self._lxc_image_press_059(self,event,index,"move")
                # Repaint after setting selection; preserve the crisp grid layer.
                self._lxc_grid_draw_v048()
                return "break"
    except Exception as exc:
        self._lxc_image_interaction_error_076=str(exc)
    return None

def _lxc_image_canvas_motion_076(self,event):
    if getattr(self,"_lxc_image_drag_059_state",None):
        return self._lxc_image_drag_059(self,event)
    return None

def _lxc_image_canvas_release_076(self,event):
    if getattr(self,"_lxc_image_drag_059_state",None):
        return self._lxc_image_release_059(self,event)
    return None

def _lxc_install_image_canvas_interaction_076(self):
    cv=getattr(self,"grid_canvas",None)
    if cv is None or getattr(self,"_lxc_image_canvas_bindings_076",False):
        return
    cv.bind("<ButtonPress-1>",self._lxc_image_canvas_press_076,add="+")
    cv.bind("<B1-Motion>",self._lxc_image_canvas_motion_076,add="+")
    cv.bind("<ButtonRelease-1>",self._lxc_image_canvas_release_076,add="+")
    self._lxc_image_canvas_bindings_076=True

_original_image_draw_076=SpreadsheetApp._lxc_grid_draw_v048
def _lxc_image_draw_076(self):
    result=_original_image_draw_076(self)
    _lxc_install_image_canvas_interaction_076(self)
    return result

SpreadsheetApp._lxc_image_canvas_press_076=_lxc_image_canvas_press_076
SpreadsheetApp._lxc_image_canvas_motion_076=_lxc_image_canvas_motion_076
SpreadsheetApp._lxc_image_canvas_release_076=_lxc_image_canvas_release_076
SpreadsheetApp._lxc_install_image_canvas_interaction_076=_lxc_install_image_canvas_interaction_076
SpreadsheetApp._lxc_grid_draw_v048=_lxc_image_draw_076
'''
anchor=re.search(r"(?m)^if\\s+__name__\\s*==\\s*['\\\"]__main__['\\\"]\\s*:",s)
if not anchor:
    raise SystemExit("Application startup guard missing")
s=s[:anchor.start()]+runtime+"\\n\\n"+s[anchor.start():]
ast.parse(s)
p.write_text(s,encoding="utf-8")
print("Image hit-testing and canvas drag fallback installed.")
