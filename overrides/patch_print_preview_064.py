from pathlib import Path
import ast
p=Path("app.py"); s=p.read_text(encoding="utf-8")
if "LXC_PRINT_PREVIEW_064" in s: raise SystemExit("Print preview patch already applied")
anchor=s.find("if __name__")
if anchor<0: raise SystemExit("Cannot locate application startup guard")
runtime=r'''
# LXC_PRINT_PREVIEW_064
def _lxc_print_pages_064(self):
    from openpyxl.utils.cell import range_boundaries
    from openpyxl.utils import get_column_letter
    ws=self._sheet()
    area=ws.print_area
    if area:
        ref=str(area[0] if isinstance(area,(list,tuple)) else area)
        ref=ref.split("!")[-1].replace("'","").replace("$","")
        min_col,min_row,max_col,max_row=range_boundaries(ref)
    else:
        min_col=min_row=1; max_col=max(1,ws.max_column); max_row=max(1,ws.max_row)
    paper_codes={"1":(8.5,11),"5":(8.5,14),"8":(11.7,16.5),"9":(8.27,11.69),"11":(5.83,8.27)}
    paper=paper_codes.get(str(ws.page_setup.paperSize),(8.27,11.69))
    pw,ph=paper
    if ws.page_setup.orientation=="landscape": pw,ph=ph,pw
    margins=ws.page_margins
    usable_w=max(1,pw-float(margins.left or 0)-float(margins.right or 0))*72
    usable_h=max(1,ph-float(margins.top or 0)-float(margins.bottom or 0))*72
    def col_points(col):
        dim=ws.column_dimensions[get_column_letter(col)]
        return max(8,((float(dim.width) if dim.width else 8.43)*7+5)*.75)
    def row_points(row):
        dim=ws.row_dimensions[row]
        return max(6,float(dim.height) if dim.height else 15)
    fit_w=int(ws.page_setup.fitToWidth or 0); fit_h=int(ws.page_setup.fitToHeight or 0)
    all_cols=list(range(min_col,max_col+1)); all_rows=list(range(min_row,max_row+1))
    if ws.sheet_properties.pageSetUpPr and ws.sheet_properties.pageSetUpPr.fitToPage and fit_w:
        col_chunks=[all_cols]
    else:
        col_chunks=[]; chunk=[]; used=0
        manual={int(x.id) for x in ws.col_breaks.brk}
        for col in all_cols:
            width=col_points(col)
            if chunk and (used+width>usable_w or (col-1) in manual):
                col_chunks.append(chunk); chunk=[]; used=0
            chunk.append(col); used+=width
        if chunk: col_chunks.append(chunk)
    if ws.sheet_properties.pageSetUpPr and ws.sheet_properties.pageSetUpPr.fitToPage and fit_h:
        row_chunks=[all_rows]
    else:
        row_chunks=[]; chunk=[]; used=0
        manual={int(x.id) for x in ws.row_breaks.brk}
        for row in all_rows:
            height=row_points(row)
            if chunk and (used+height>usable_h or (row-1) in manual):
                row_chunks.append(chunk); chunk=[]; used=0
            chunk.append(row); used+=height
        if chunk: row_chunks.append(chunk)
    pages=[]
    for rows in row_chunks:
        for cols in col_chunks:
            pages.append({"rows":(rows[0],rows[-1]),"cols":(cols[0],cols[-1]),
                          "range":f"{get_column_letter(cols[0])}{rows[0]}:{get_column_letter(cols[-1])}{rows[-1]}"})
    return {"pages":pages,"paper":paper,"orientation":ws.page_setup.orientation,
            "print_area":f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}",
            "usable_points":(usable_w,usable_h)}

def _lxc_print_preview_064(self):
    import tkinter as tk
    from tkinter import ttk,messagebox
    from openpyxl.utils import get_column_letter
    ws=self._sheet()
    try: info=self._lxc_print_pages_064()
    except Exception as exc:
        messagebox.showerror("Xem trước khi in",str(exc),parent=self.root); return
    pages=info["pages"]
    if not pages:
        messagebox.showinfo("Xem trước khi in","Không có dữ liệu trong vùng in.",parent=self.root); return
    win=tk.Toplevel(self.root); win.title("Xem trước khi in — "+self.current_sheet)
    win.transient(self.root); win.geometry("900x720"); win.minsize(650,500)
    top=ttk.Frame(win,padding=8); top.pack(fill="x")
    status=tk.StringVar(value="")
    ttk.Label(top,text=f"Khổ {info['paper'][0]} × {info['paper'][1]} in — {info['orientation']}").pack(side="left")
    ttk.Label(top,textvariable=status).pack(side="right")
    canvas=tk.Canvas(win,bg="#687887",highlightthickness=0); canvas.pack(fill="both",expand=True,padx=8,pady=8)
    bottom=ttk.Frame(win,padding=8); bottom.pack(fill="x")
    state={"index":0}
    def draw():
        idx=state["index"]; page=pages[idx]; canvas.delete("all")
        width=max(400,canvas.winfo_width()); height=max(350,canvas.winfo_height())
        paper_w,paper_h=info["paper"]
        ratio=min((width-50)/(paper_w*72),(height-50)/(paper_h*72))
        pw,ph=paper_w*72*ratio,paper_h*72*ratio
        x0=(width-pw)/2; y0=(height-ph)/2
        canvas.create_rectangle(x0+4,y0+5,x0+pw+4,y0+ph+5,fill="#34424e",outline="")
        canvas.create_rectangle(x0,y0,x0+pw,y0+ph,fill="white",outline="#d0d7de")
        r1,r2=page["rows"]; c1,c2=page["cols"]
        margin=34*ratio; avail_w=max(10,pw-2*margin); avail_h=max(10,ph-2*margin)
        col_widths=[max(8,((float(ws.column_dimensions[get_column_letter(c)].width or 8.43)*7+5)*.75)) for c in range(c1,c2+1)]
        row_heights=[max(6,float(ws.row_dimensions[r].height or 15)) for r in range(r1,r2+1)]
        total_w=sum(col_widths); total_h=sum(row_heights)
        scale=min(avail_w/max(1,total_w),avail_h/max(1,total_h))
        xx=x0+margin; yy=y0+margin
        canvas.create_text(x0+pw/2,y0+12*ratio,text=f"{self.current_sheet}  •  {page['range']}",fill="#64748b",font=("Segoe UI",max(7,int(8*ratio))))
        y=yy
        for ri,row in enumerate(range(r1,r2+1)):
            h=row_heights[ri]*scale; x=xx
            for ci,col in enumerate(range(c1,c2+1)):
                w=col_widths[ci]*scale
                cell=ws.cell(row,col)
                fill="#ffffff"
                try:
                    if cell.fill.fill_type=="solid":
                        color=cell.fill.fgColor.rgb or cell.fill.fgColor.indexed
                        if isinstance(color,str) and len(color)>=6: fill="#"+color[-6:]
                except Exception: pass
                canvas.create_rectangle(x,y,x+w,y+h,fill=fill,outline="#cbd5df",width=1)
                value=self._display_value(cell.value) if hasattr(self,"_display_value") else ("" if cell.value is None else str(cell.value))
                if value:
                    canvas.create_text(x+3,y+h/2,text=str(value)[:45],anchor="w",fill="#263746",font=("Segoe UI",max(6,int(8*ratio))),width=max(4,w-6))
                x+=w
            y+=h
        status.set(f"Trang {idx+1}/{len(pages)}  •  {page['range']}")
        prev.configure(state="normal" if idx>0 else "disabled")
        nxt.configure(state="normal" if idx<len(pages)-1 else "disabled")
    def previous():
        state["index"]=max(0,state["index"]-1); draw()
    def next_page():
        state["index"]=min(len(pages)-1,state["index"]+1); draw()
    prev=ttk.Button(bottom,text="◀ Trang trước",command=previous); prev.pack(side="left")
    nxt=ttk.Button(bottom,text="Trang sau ▶",command=next_page); nxt.pack(side="left",padx=6)
    ttk.Button(bottom,text="Đóng",command=win.destroy).pack(side="right")
    canvas.bind("<Configure>",lambda e:draw())
    win.after(100,draw)

def _lxc_add_row_break_064(self,row=None):
    from tkinter import simpledialog
    from openpyxl.worksheet.pagebreak import Break
    ws=self._sheet()
    if row is None: row=simpledialog.askinteger("Ngắt trang","Ngắt trang sau hàng số:",minvalue=1,parent=self.root)
    if row is None:return False
    row=int(row)
    ws.row_breaks.append(Break(id=row)); self._dirty=True
    try:self.status.config(text=f"Đã thêm ngắt trang sau hàng {row}.")
    except Exception:pass
    return True

def _lxc_add_col_break_064(self,col=None):
    from tkinter import simpledialog
    from openpyxl.worksheet.pagebreak import Break
    from openpyxl.utils.cell import column_index_from_string
    ws=self._sheet()
    if col is None:
        value=simpledialog.askstring("Ngắt trang","Ngắt trang sau cột (ví dụ D):",parent=self.root)
        if not value:return False
        col=column_index_from_string(value.strip().upper())
    col=int(col)
    if col<1:raise ValueError("Cột ngắt trang không hợp lệ.")
    ws.col_breaks.append(Break(id=col)); self._dirty=True
    try:self.status.config(text=f"Đã thêm ngắt trang sau cột {col}.")
    except Exception:pass
    return True

def _lxc_clear_page_breaks_064(self):
    ws=self._sheet(); ws.row_breaks.brk=[]; ws.col_breaks.brk=[]
    self._dirty=True
    try:self.status.config(text="Đã xóa ngắt trang thủ công.")
    except Exception:pass
    return True

SpreadsheetApp._lxc_print_pages_064=_lxc_print_pages_064
SpreadsheetApp._lxc_print_preview_064=_lxc_print_preview_064
SpreadsheetApp._lxc_add_row_break_064=_lxc_add_row_break_064
SpreadsheetApp._lxc_add_col_break_064=_lxc_add_col_break_064
SpreadsheetApp._lxc_clear_page_breaks_064=_lxc_clear_page_breaks_064
SpreadsheetApp._lxc_print_original_init_064=SpreadsheetApp.__init__
def _lxc_print_init_064(self,*args,**kwargs):
    SpreadsheetApp._lxc_print_original_init_064(self,*args,**kwargs)
    groups=getattr(self,"_lxc_ribbon_commands_v049",None)
    if isinstance(groups,dict):
        layout=groups.setdefault("Bố trí trang",[])
        commands=[
          ("▤","Xem trước khi in",self._lxc_print_preview_064),
          ("↵","Ngắt trang sau hàng",self._lxc_add_row_break_064),
          ("↳","Ngắt trang sau cột",self._lxc_add_col_break_064),
          ("×","Xóa ngắt trang",self._lxc_clear_page_breaks_064)]
        for item in commands:
            if not any(x[1]==item[1] for x in layout):layout.append(item)
        refresh=getattr(self,"_lxc_refresh_ribbon_bar_v049",None)
        if callable(refresh):refresh()
SpreadsheetApp.__init__=_lxc_print_init_064
'''
candidate=s[:anchor]+runtime+"\n\n"+s[anchor:]
ast.parse(candidate); p.write_text(candidate,encoding="utf-8")
print("Print preview and page break tools installed")
