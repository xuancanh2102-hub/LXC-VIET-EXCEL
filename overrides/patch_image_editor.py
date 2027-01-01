from pathlib import Path
import re, ast

p=Path("app.py")
s=p.read_text(encoding="utf-8")
if "LXC_IMAGE_EDITOR_059" in s: raise SystemExit("Image editor already applied")
if "LXC_IMAGE_OBJECTS_050" not in s: raise SystemExit("Base image patch missing")
runtime=r'''
# LXC_IMAGE_EDITOR_059 — native XLSX image selection, move and resize.
def _lxc_image_size_059(image):
    # XLSX drawings store displayed size in anchor.ext (EMU); image.width/height
    # describe the embedded bitmap and can be different after resize + reopen.
    anchor=getattr(image,"anchor",None)
    ext=getattr(anchor,"ext",None)
    if ext is not None and getattr(ext,"cx",0)>0 and getattr(ext,"cy",0)>0:
        return max(1,round(ext.cx/9525)),max(1,round(ext.cy/9525))
    return max(1,int(getattr(image,"width",1))),max(1,int(getattr(image,"height",1)))

def _lxc_image_set_size_059(image,width,height):
    width=max(1,int(width)); height=max(1,int(height))
    image.width=width; image.height=height
    anchor=getattr(image,"anchor",None)
    ext=getattr(anchor,"ext",None)
    if ext is not None:
        ext.cx=width*9525; ext.cy=height*9525
    return width,height

def _lxc_image_anchor_059(image):
    from openpyxl.utils.cell import coordinate_to_tuple
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker
    a=getattr(image,"anchor",None)
    if isinstance(a,str):
        r,c=coordinate_to_tuple(a); return r-1,c-1
    if isinstance(a,AnchorMarker):
        return int(a.row),int(a.col)
    m=getattr(a,"_from",None)
    if isinstance(m,AnchorMarker):
        return int(m.row),int(m.col)
    return (0,0)

def _lxc_image_set_anchor_059(image,row,col):
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
    from openpyxl.drawing.xdr import XDRPositiveSize2D
    row=max(0,int(row)); col=max(0,int(col))
    anchor=getattr(image,"anchor",None)
    marker=anchor if isinstance(anchor,AnchorMarker) else getattr(anchor,"_from",None)
    if marker is not None:
        marker.row=row; marker.col=col
        if isinstance(anchor,AnchorMarker):
            width,height=_lxc_image_size_059(image)
            ext=XDRPositiveSize2D(cx=width*9525,cy=height*9525)
            image.anchor=OneCellAnchor(_from=marker,ext=ext)
        return
    ext=getattr(anchor,"ext",None)
    if ext is None:
        ext=XDRPositiveSize2D(cx=max(1,int(image.width))*9525,
                              cy=max(1,int(image.height))*9525)
    image.anchor=OneCellAnchor(_from=AnchorMarker(col=col,row=row,colOff=0,rowOff=0),
                               ext=ext)

def _lxc_image_resize_059(self,width=None,height=None,keep_ratio=None):
    from tkinter import simpledialog,messagebox
    imgs=self._sheet()._images; idx=getattr(self,"_lxc_selected_image_059",None)
    if idx is None or idx>=len(imgs):
        messagebox.showinfo("LXC VIET EXCEL","Hãy chọn ảnh trước.",parent=self.root); return False
    im=imgs[idx]; ow,oh=_lxc_image_size_059(im)
    if width is None:
        width=simpledialog.askinteger("Kích thước ảnh","Chiều rộng (pixel):",initialvalue=ow,minvalue=1,maxvalue=4000,parent=self.root)
        if width is None:return False
    if height is None:
        default=round(int(width)*oh/ow) if (keep_ratio if keep_ratio is not None else getattr(self,"_lxc_image_keep_ratio_059",True)) else oh
        height=simpledialog.askinteger("Kích thước ảnh","Chiều cao (pixel):",initialvalue=default,minvalue=1,maxvalue=3000,parent=self.root)
        if height is None:return False
    ratio=bool(getattr(self,"_lxc_image_keep_ratio_059",True)) if keep_ratio is None else bool(keep_ratio)
    width=max(1,min(10000,int(width))); height=max(1,min(10000,int(height)))
    if ratio: height=max(1,round(width*oh/ow))
    self._lxc_history_push(); _lxc_image_set_size_059(im,width,height)
    row,col=_lxc_image_anchor_059(im); _lxc_image_set_anchor_059(im,row,col); self._dirty=True
    self._lxc_grid_draw_v048(); self.status.config(text=f"Kích thước ảnh: {width} × {height} px")
    return True

def _lxc_image_move_059(self):
    from tkinter import simpledialog,messagebox
    from openpyxl.utils.cell import coordinate_to_tuple
    from openpyxl.utils import get_column_letter
    imgs=self._sheet()._images; idx=getattr(self,"_lxc_selected_image_059",None)
    if idx is None or idx>=len(imgs):
        messagebox.showinfo("LXC VIET EXCEL","Hãy chọn ảnh trước.",parent=self.root); return False
    r,c=_lxc_image_anchor_059(imgs[idx])
    target=simpledialog.askstring("Di chuyển ảnh","Ô đích (ví dụ D5):",initialvalue=f"{get_column_letter(c+1)}{r+1}",parent=self.root)
    if not target:return False
    try: rr,cc=coordinate_to_tuple(target)
    except Exception:
        messagebox.showerror("LXC VIET EXCEL","Địa chỉ ô không hợp lệ.",parent=self.root);return False
    self._lxc_history_push(); _lxc_image_set_anchor_059(imgs[idx],rr-1,cc-1)
    self._dirty=True; self._lxc_grid_draw_v048(); self.status.config(text=f"Đã di chuyển ảnh tới {target.upper()}")
    return True

def _lxc_image_delete_059(self):
    from tkinter import messagebox
    imgs=self._sheet()._images; idx=getattr(self,"_lxc_selected_image_059",None)
    if idx is None or idx>=len(imgs): return self._lxc_remove_image_v050()
    self._lxc_history_push(); imgs.pop(idx); self._lxc_selected_image_059=None; self._dirty=True
    self._lxc_grid_draw_v048(); self.status.config(text="Đã xóa ảnh được chọn."); return True

def _lxc_image_ratio_059(self):
    self._lxc_image_keep_ratio_059=not bool(getattr(self,"_lxc_image_keep_ratio_059",True))
    self.status.config(text="Giữ tỷ lệ ảnh: "+("Bật" if self._lxc_image_keep_ratio_059 else "Tắt"))
    return self._lxc_image_keep_ratio_059

def _lxc_image_press_059(self,event,index,mode,handle=None):
    imgs=self._sheet()._images
    if index is None or index>=len(imgs):return "break"
    if getattr(self,"_lxc_selected_image_059",None)!=index:
        self._lxc_selected_image_059=index; self._lxc_grid_draw_v048()
    im=imgs[index]; row,col=_lxc_image_anchor_059(im)
    native_w,native_h=_lxc_image_size_059(im)
    render_scale=min(1.0,1600/max(1,native_w),1200/max(1,native_h))
    self._lxc_image_drag_059_state={"index":index,"mode":mode,"handle":handle,
      "x":self.grid_canvas.canvasx(event.x),"y":self.grid_canvas.canvasy(event.y),
      "w":native_w,"h":native_h,"render_scale":render_scale,
      "row":row,"col":col,"changed":False,"history":False}
    return "break"

def _lxc_image_drag_059(self,event):
    st=getattr(self,"_lxc_image_drag_059_state",None)
    if not st:return "break"
    imgs=self._sheet()._images
    if st["index"]>=len(imgs):return "break"
    im=imgs[st["index"]]; x=self.grid_canvas.canvasx(event.x); y=self.grid_canvas.canvasy(event.y)
    dx=x-st["x"]; dy=y-st["y"]; zoom=max(.1,getattr(self,"_zoom_percent",100)/100)
    if not st["history"] and abs(dx)+abs(dy)>2:
        self._lxc_history_push(); st["history"]=True
    cw,rh,_,_=self._lxc_grid_metrics_v048()
    if st["mode"]=="resize":
        h=st["handle"] or "se"; sx=-1 if "w" in h else (1 if "e" in h else 0); sy=-1 if "n" in h else (1 if "s" in h else 0)
        w=max(12,int(st["w"]+dx*sx/(zoom*st.get("render_scale",1.0)))); ht=max(12,int(st["h"]+dy*sy/(zoom*st.get("render_scale",1.0))))
        if getattr(self,"_lxc_image_keep_ratio_059",True):
            ratio=st["h"]/max(1,st["w"])
            if abs(dx)>=abs(dy):ht=max(12,int(w*ratio))
            else:w=max(12,int(ht/ratio))
        _lxc_image_set_size_059(im,min(4000,w),min(3000,ht))
        # West/north handles move the top-left anchor as well as changing size.
        # Keep the opposite (east/south) edge approximately fixed to the grid.
        row,col=st["row"],st["col"]
        # Grid metrics already include the current zoom factor. Do not apply
        # zoom a second time when translating pointer movement into cells.
        if "w" in h:
            if callable(getattr(self,"_lxc_grid_find_col_v050",None)):
                anchor_x=self._lxc_grid_col_x_v050(self,st["col"]+1)+dx
                col=max(0,self._lxc_grid_find_col_v050(self,anchor_x)-1)
            else:
                col=max(0,col+round(dx/max(1,cw)))
        if "n" in h:
            if callable(getattr(self,"_lxc_grid_find_row_v050",None)):
                anchor_y=self._lxc_grid_row_y_v050(self,st["row"]+1)+dy
                row=max(0,self._lxc_grid_find_row_v050(self,anchor_y)-1)
            else:
                row=max(0,row+round(dy/max(1,rh)))
        _lxc_image_set_anchor_059(im,row,col)
    else:
        # Resolve the pointer against actual variable row/column boundaries.
        # Uniform-cell fallback keeps compatibility with older grid builds.
        if callable(getattr(self,"_lxc_grid_find_col_v050",None)) and callable(getattr(self,"_lxc_grid_find_row_v050",None)):
            start_x=self._lxc_grid_col_x_v050(self,st["col"]+1)
            start_y=self._lxc_grid_row_y_v050(self,st["row"]+1)
            target_col=max(0,self._lxc_grid_find_col_v050(self,start_x+dx)-1)
            target_row=max(0,self._lxc_grid_find_row_v050(self,start_y+dy)-1)
        else:
            target_col=st["col"]+round(dx/max(1,cw))
            target_row=st["row"]+round(dy/max(1,rh))
        _lxc_image_set_anchor_059(im,target_row,target_col)
    st["changed"]=st["changed"] or abs(dx)+abs(dy)>2
    self._lxc_grid_draw_v048(); return "break"

def _lxc_image_release_059(self,event):
    st=getattr(self,"_lxc_image_drag_059_state",None)
    if st and st["changed"]:
        self._dirty=True; im=self._sheet()._images[st["index"]]
        self.status.config(text=f"Ảnh: {im.width} × {im.height} px")
    self._lxc_image_drag_059_state=None
    return "break"

def _lxc_image_draw_059(self):
    result=self._lxc_original_image_draw_059()
    try:
        from PIL import Image as PI,ImageTk
        from io import BytesIO
        cv=self.grid_canvas; cv.delete("lxc_excel_image"); cv.delete("lxc_excel_image_selection")
        cw,rh,rh0,ch0=self._lxc_grid_metrics_v048()
        zoom=max(.7,min(1.6,getattr(self,"_zoom_percent",100)/100))
        left=cv.canvasx(0); top=cv.canvasy(0); refs=[]
        imgs=list(self._sheet()._images); selected=getattr(self,"_lxc_selected_image_059",None)
        for i,im in enumerate(imgs):
            row,col=_lxc_image_anchor_059(im)
            if callable(getattr(self,"_lxc_grid_col_x_v050",None)) and callable(getattr(self,"_lxc_grid_row_y_v050",None)):
                x=self._lxc_grid_col_x_v050(col+1)-left
                y=self._lxc_grid_row_y_v050(row+1)-top
            else:
                x=rh0+col*cw-left; y=ch0+row*rh-top
            native_w,native_h=_lxc_image_size_059(im)
            render_scale=min(1.0,1600/max(1,native_w),1200/max(1,native_h))
            w=max(1,round(native_w*render_scale*zoom)); h=max(1,round(native_h*render_scale*zoom))
            if x+w<0 or y+h<0 or x>cv.winfo_width() or y>cv.winfo_height():continue
            cache=getattr(self,"_lxc_image_photo_cache_072",None)
            if cache is None:
                cache={}; self._lxc_image_photo_cache_072=cache
            cache_key=(id(im),native_w,native_h,w,h)
            photo=cache.get(cache_key)
            if photo is None:
                resampling=getattr(PI,"Resampling",PI)
                source_image = _lxc_image_source_074(im, PI, BytesIO)
                pil=source_image.resize((w,h),resampling.LANCZOS)
                photo=ImageTk.PhotoImage(pil)
                cache[cache_key]=photo
                while len(cache)>64:
                    cache.pop(next(iter(cache)))
            tag=f"lxc_img_{i}"
            cv.create_image(x,y,image=photo,anchor="nw",tags=("lxc_excel_image",tag)); refs.append(photo)
            if i==selected:
                cv.create_rectangle(x,y,x+w,y+h,outline="#1677d2",width=2,tags=("lxc_excel_image_selection",))
                for name,hx,hy in (("nw",x,y),("n",x+w/2,y),("ne",x+w,y),("e",x+w,y+h/2),("se",x+w,y+h),("s",x+w/2,y+h),("sw",x,y+h),("w",x,y+h/2)):
                    cv.create_rectangle(hx-6,hy-6,hx+6,hy+6,fill="white",outline="#1677d2",tags=("lxc_excel_image_selection",f"lxc_img_handle_{name}"))
            cv.tag_bind(tag,"<ButtonPress-1>",lambda e,n=i:_lxc_image_press_059(self,e,n,"move"))
            cv.tag_bind(tag,"<B1-Motion>",lambda e:_lxc_image_drag_059(self,e))
            cv.tag_bind(tag,"<ButtonRelease-1>",lambda e:_lxc_image_release_059(self,e))
        for name in ("nw","n","ne","e","se","s","sw","w"):
            cv.tag_bind(f"lxc_img_handle_{name}","<ButtonPress-1>",lambda e,n=name:_lxc_image_press_059(self,e,selected,"resize",n))
            cv.tag_bind(f"lxc_img_handle_{name}","<B1-Motion>",lambda e:_lxc_image_drag_059(self,e))
            cv.tag_bind(f"lxc_img_handle_{name}","<ButtonRelease-1>",lambda e:_lxc_image_release_059(self,e))
        self._lxc_image_preview_refs_059=refs
    except Exception as exc:self._lxc_image_editor_error_059=str(exc)
    return result

SpreadsheetApp._lxc_image_resize_059=_lxc_image_resize_059
SpreadsheetApp._lxc_image_move_059=_lxc_image_move_059
SpreadsheetApp._lxc_image_delete_059=_lxc_image_delete_059
SpreadsheetApp._lxc_image_ratio_059=_lxc_image_ratio_059
SpreadsheetApp._lxc_image_press_059=_lxc_image_press_059
SpreadsheetApp._lxc_image_drag_059=_lxc_image_drag_059
SpreadsheetApp._lxc_image_release_059=_lxc_image_release_059
SpreadsheetApp._lxc_original_image_draw_059=SpreadsheetApp._lxc_grid_draw_v048
SpreadsheetApp._lxc_grid_draw_v048=_lxc_image_draw_059

_original_install_ribbon_059=SpreadsheetApp._lxc_install_ribbon_tools_058
def _lxc_install_ribbon_tools_059(self):
    _original_install_ribbon_059(self)
    items=getattr(self,"_lxc_ribbon_commands_v049",{}).setdefault("Chèn",[])
    for icon,label,fn in [
      ("▧","Đổi kích thước ảnh",self._lxc_image_resize_059),
      ("↔","Di chuyển ảnh",self._lxc_image_move_059),
      ("▣","Giữ tỷ lệ ảnh",self._lxc_image_ratio_059),
      ("×","Xóa ảnh đã chọn",self._lxc_image_delete_059)]:
        if not any(x[1]==label for x in items):items.append((icon,label,fn))
    refresh=getattr(self,"_lxc_refresh_ribbon_bar_v049",None)
    if callable(refresh):refresh()
SpreadsheetApp._lxc_install_ribbon_tools_058=_lxc_install_ribbon_tools_059
'''
anchor=re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:",s)
if not anchor:raise SystemExit("Startup guard missing")
candidate=s[:anchor.start()]+runtime+"\n\n"+s[anchor.start():]
ast.parse(candidate)
p.write_text(candidate,encoding="utf-8")
print("Image editor patch installed")
