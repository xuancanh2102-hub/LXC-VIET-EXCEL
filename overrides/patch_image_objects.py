from pathlib import Path
import re

p=Path("app.py")
s=p.read_text(encoding="utf-8")
if "LXC_IMAGE_OBJECTS_050" in s:
    raise SystemExit("Image-object patch already applied")
if "class SpreadsheetApp" not in s:
    raise SystemExit("SpreadsheetApp class missing")

runtime = r'''
# LXC_IMAGE_OBJECTS_050: native XLSX image objects with canvas preview.

def _lxc_refresh_image_sheet_v050(self):
    # Headless tests and non-interactive callers have no Tk canvas. Do not
    # enter the GUI renderer in that case; keep the workbook mutation valid.
    if getattr(self,"grid_canvas",None) is not None and hasattr(self,"_lxc_grid_render_sheet_v048"):
        self._lxc_grid_render_sheet_v048()
    elif hasattr(self,"render_sheet"):
        self.render_sheet()

def _lxc_add_image_v050(self,path=None):
    try:
        from tkinter import filedialog, messagebox
        from openpyxl.drawing.image import Image as XLImage
        if path is None:
            path=filedialog.askopenfilename(parent=self.root,title="Chèn ảnh vào trang tính",
                filetypes=[("Ảnh","*.png *.jpg *.jpeg *.gif *.bmp *.tif *.tiff"),("Tất cả tệp","*.*")])
        if not path: return False
        image=XLImage(str(path))
        # Keep a reasonable native size; users can still resize the image afterwards.
        max_width,max_height=1200,900
        scale=min(1.0,max_width/max(1,image.width),max_height/max(1,image.height))
        image.width=max(1,int(image.width*scale))
        image.height=max(1,int(image.height*scale))
        self._lxc_history_push()
        ws=self._sheet()
        image.anchor=self.selected_cell
        ws.add_image(image)
        self._dirty=True
        _lxc_refresh_image_sheet_v050(self)
        self.status.config(text=f"Đã chèn ảnh tại {self.current_sheet}!{self.selected_cell}")
        return True
    except Exception as exc:
        try: messagebox.showerror("LXC VIET EXCEL","Không thể chèn ảnh: "+str(exc),parent=self.root)
        except Exception: pass
        return False

def _lxc_remove_image_v050(self):
    from tkinter import messagebox
    ws=self._sheet()
    target=self.selected_cell
    matches=[]
    for image in list(ws._images):
        anchor=getattr(image,"anchor",None)
        cell=getattr(anchor,"_from",None)
        if isinstance(anchor,str):
            from openpyxl.utils.cell import coordinate_to_tuple
            row,col=coordinate_to_tuple(anchor)
            if row==ws[target].row and col==ws[target].column: matches.append(image)
        elif cell is not None and cell.row+1==ws[target].row and cell.col+1==ws[target].column:
            matches.append(image)
    if not matches:
        messagebox.showinfo("LXC VIET EXCEL",f"Không có ảnh neo tại ô {target}.",parent=self.root)
        return False
    self._lxc_history_push()
    for image in matches:
        ws._images.remove(image)
    self._dirty=True
    _lxc_refresh_image_sheet_v050(self)
    self.status.config(text=f"Đã xóa ảnh tại {self.current_sheet}!{target}")
    return True

# Image rendering is owned by patch_image_editor.py; avoid a duplicate draw layer.

SpreadsheetApp._lxc_add_image_v050=_lxc_add_image_v050
SpreadsheetApp._lxc_remove_image_v050=_lxc_remove_image_v050
SpreadsheetApp._lxc_insert_image_v050=_lxc_add_image_v050
# Image preview is rendered once by the image editor, with caching and viewport clipping.
'''

entry=re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:",s)
if not entry:
    raise SystemExit("Cannot locate startup guard")
s=s[:entry.start()]+runtime+"\n\n"+s[entry.start():]
p.write_text(s,encoding="utf-8")
print("LXC native XLSX image insertion, removal and canvas preview installed")
