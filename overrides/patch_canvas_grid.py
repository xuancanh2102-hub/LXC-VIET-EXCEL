from pathlib import Path
import re
p=Path("app.py")
s=p.read_text(encoding="utf-8")
s, version_count = re.subn(r'^APP_VERSION\s*=\s*["\'][^"\']+["\']', 'APP_VERSION = "0.5.2"', s, count=1, flags=re.M)
if version_count != 1: raise SystemExit("Cannot set standalone version to 0.5.2")
s=s.replace('("▦","Mở Calc",self.launch_libreoffice)','("▦","Mở tệp",self.open_dialog)')
# Pack fixed bottom bars before the expanding grid; otherwise Tk's packer can
# allocate all remaining vertical space to the grid and hide both bars.
old_grid_pack = '        self.grid_frame=ttk.Frame(main,padding=(8,0)); self.grid_frame.pack(fill="both",expand=True)' + "\n"
new_grid_pack = '        self.grid_frame=ttk.Frame(main,padding=(8,0))\n'
if s.count(old_grid_pack) != 1:
    raise SystemExit("Cannot locate unique initial grid pack statement")
s = s.replace(old_grid_pack, new_grid_pack, 1)
# Insert the grid pack after the status Label has been instantiated.
status_pack_pattern = r'(?m)^([ \t]*)(.*?)(self\.status\.pack\(.*)$'
status_pack_matches = list(re.finditer(status_pack_pattern, s))
if len(status_pack_matches) != 1:
    raise SystemExit(f"Cannot locate unique status pack statement (found {len(status_pack_matches)})")
status_match = status_pack_matches[0]
indent, prefix, pack_call = status_match.groups()
if "self.status" not in prefix or "=" not in prefix:
    raise SystemExit("Status Label must be created before its pack call")
grid_pack = 'self.grid_frame.pack(fill="both",expand=True,before=self.status)'
replacement = indent + prefix + grid_pack + "; " + pack_call
s = s[:status_match.start()] + replacement + s[status_match.end():]
p.write_text(s,encoding="utf-8")

def _lxc_grid_cell_text(self,value):
    if value is None: return ""
    try: return self._display_value(value)
    except Exception: return str(value)

def _lxc_grid_draw(self):
    if not hasattr(self,"grid_canvas") or not self.grid_canvas.winfo_exists(): return
    c=self.grid_canvas; c.delete("all")
    cw,rh,rowhead,colhead=80,24,44,28
    total_w=rowhead+MAX_COLS*cw; total_h=colhead+MAX_ROWS*rh
    c.configure(scrollregion=(0,0,total_w,total_h))
    left=c.canvasx(0); top=c.canvasy(0)
    right=left+max(1,c.winfo_width()); bottom=top+max(1,c.winfo_height())
    c.create_rectangle(left,top,right,top+colhead,fill="#eaf2f9",outline="")
    c.create_rectangle(left,top,left+rowhead,bottom,fill="#eaf2f9",outline="")
    c.create_rectangle(left,top,left+rowhead,top+colhead,fill="#dce9f5",outline="#c5d3df")
    first_col=max(1,int(max(0,left-rowhead)//cw)+1); last_col=min(MAX_COLS,int(max(0,right-rowhead)//cw)+2)
    first_row=max(1,int(max(0,top-colhead)//rh)+1); last_row=min(MAX_ROWS,int(max(0,bottom-colhead)//rh)+2)
    ws=self._sheet()
    for col in range(first_col,last_col+1):
        x=rowhead+(col-1)*cw
        c.create_rectangle(x,top,x+cw,top+colhead,fill="#eaf2f9",outline="#cbd7e2")
        c.create_text(x+cw/2,top+colhead/2,text=col_name(col),fill="#31536f",font=("Segoe UI",9,"bold"))
    for row in range(first_row,last_row+1):
        y=colhead+(row-1)*rh
        c.create_rectangle(left,y,left+rowhead,y+rh,fill="#f0f5fa",outline="#d4dee7")
        c.create_text(left+rowhead/2,y+rh/2,text=str(row),fill="#60788d",font=("Segoe UI",9))
        for col in range(first_col,last_col+1):
            x=rowhead+(col-1)*cw
            cell=ws._cells.get((row,col))
            value=cell.value if cell is not None else None
            base_fill="#ffffff" if (row+col)%2 else "#fcfdff"
            fill_color=base_fill
            if cell is not None and cell.fill.fill_type=="solid":
                color=cell.fill.fgColor
                if color.type=="rgb" and color.rgb:
                    fill_color="#"+str(color.rgb)[-6:]
            c.create_rectangle(x,y,x+cw,y+rh,fill=fill_color,outline="#dce3ea")
            if value is not None and str(value)!="":
                font_obj=cell.font if cell is not None else None
                font_family=(font_obj.name or "Segoe UI") if font_obj is not None else "Segoe UI"
                font_size=max(6,min(72,int(round(font_obj.sz or 10)))) if font_obj is not None else 10
                font_spec=[font_family,font_size]
                if font_obj is not None and font_obj.bold: font_spec.append("bold")
                if font_obj is not None and font_obj.italic: font_spec.append("italic")
                if font_obj is not None and font_obj.underline: font_spec.append("underline")
                text_color="#263746"
                if font_obj is not None and font_obj.color is not None:
                    color=font_obj.color
                    if color.type=="rgb" and color.rgb: text_color="#"+str(color.rgb)[-6:]
                horizontal=cell.alignment.horizontal if cell is not None else None
                if horizontal=="center": anchor="center"; text_x=x+cw/2
                elif horizontal=="right": anchor="e"; text_x=x+cw-7
                else: anchor="w"; text_x=x+7
                c.create_text(text_x,y+rh/2,text=self._lxc_grid_cell_text(value),
                              anchor=anchor,fill=text_color,font=tuple(font_spec),width=cw-14)
    try:
        cell=ws[self.selected_cell]; x=rowhead+(cell.column-1)*cw; y=colhead+(cell.row-1)*rh
        c.create_rectangle(x+1,y+1,x+cw-1,y+rh-1,outline="#1683d8",width=2)
        c.create_rectangle(x+cw-5,y+rh-5,x+cw+1,y+rh+1,fill="#1683d8",outline="#1683d8")
    except Exception: pass

def _lxc_grid_refresh(self):
    if not hasattr(self,"grid_canvas"):
        self.grid_canvas=tk.Canvas(self.grid_frame,bg="white",highlightthickness=0,xscrollincrement=24,yscrollincrement=28)
        self.grid_vscroll=ttk.Scrollbar(self.grid_frame,orient="vertical",command=self.grid_canvas.yview)
        self.grid_hscroll=ttk.Scrollbar(self.grid_frame,orient="horizontal",command=self.grid_canvas.xview)
        self.grid_canvas.configure(yscrollcommand=self.grid_vscroll.set,xscrollcommand=self.grid_hscroll.set)
        self.grid_canvas.grid(row=0,column=0,sticky="nsew"); self.grid_vscroll.grid(row=0,column=1,sticky="ns"); self.grid_hscroll.grid(row=1,column=0,sticky="ew")
        self.tree.grid_remove(); self.vscroll.grid_remove(); self.hscroll.grid_remove()
        self.grid_canvas.bind("<Button-1>",self._lxc_grid_click)
        self.grid_canvas.bind("<Double-1>",self.begin_edit)
        self.grid_canvas.bind("<Configure>",lambda e:self._lxc_grid_draw())
        self.grid_canvas.bind("<MouseWheel>",lambda e:self.grid_canvas.yview_scroll(int(-e.delta/120),"units"))
        self.grid_canvas.bind("<Shift-MouseWheel>",lambda e:self.grid_canvas.xview_scroll(int(-e.delta/120),"units"))
        for key,dr,dc in [("<Up>",-1,0),("<Down>",1,0),("<Left>",0,-1),("<Right>",0,1)]:
            self.grid_canvas.bind(key,lambda e,r=dr,d=dc:self.move_selection(r,d))
        self.grid_canvas.bind("<F2>",self.begin_edit); self.grid_canvas.bind("<Return>",self.begin_edit)
        self.grid_canvas.bind("<Control-c>",self.copy_cell); self.grid_canvas.bind("<Control-v>",self.paste_cell); self.grid_canvas.bind("<Delete>",self.clear_cell)
    self._lxc_grid_draw()

def _lxc_grid_render_sheet(self):
    if self.wb is None: return
    self._lxc_grid_refresh()
    for child in self.tabs.winfo_children(): child.destroy()
    for name in self.wb.sheetnames:
        active=name==self.current_sheet
        tk.Button(self.tabs,text="▤  "+name,command=lambda n=name:self.switch_sheet(n),bg="#fff" if active else "#e7f0f8",fg="#174a78",relief="flat",bd=0,font=("Segoe UI",9,"bold" if active else "normal"),padx=15,pady=8,cursor="hand2").pack(side="left",padx=(3,1),pady=3)
    tk.Button(self.tabs,text="＋",width=3,command=self.add_sheet,bg="#e7f0f8",fg="#174a78",relief="flat",bd=0,cursor="hand2").pack(side="left",padx=4)
    self.cell_var.set(self.selected_cell); self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))
    self.status.config(text=f"Sẵn sàng  |  {self.current_sheet}  |  {self.selected_cell}  |  Lưới nội bộ")
    # _lxc_grid_refresh already drew the visible viewport; avoid a second full redraw.

def _lxc_grid_click(self,event):
    c=self.grid_canvas; x=c.canvasx(event.x); y=c.canvasy(event.y)
    if x<44 or y<28: return "break"
    col=int((x-44)//80)+1; row=int((y-28)//24)+1
    if 1<=row<=MAX_ROWS and 1<=col<=MAX_COLS:
        self.selected_cell=f"{col_name(col)}{row}"; self.cell_var.set(self.selected_cell)
        self.formula_var.set(str(self._sheet()[self.selected_cell].value or "")); self._lxc_grid_draw(); c.focus_set()
    return "break"

def _lxc_grid_navigate(self,event=None):
    import re
    address=self.cell_var.get().strip().upper(); m=re.fullmatch(r"([A-Z]+)([1-9][0-9]*)",address)
    if not m:
        messagebox.showwarning("Địa chỉ ô","Nhập địa chỉ hợp lệ, ví dụ A1 hoặc Z25.",parent=self.root); return "break"
    col=0
    for ch in m.group(1): col=col*26+ord(ch)-64
    row=int(m.group(2))
    if not (1<=col<=MAX_COLS and 1<=row<=MAX_ROWS):
        messagebox.showwarning("Ngoài phạm vi",f"Phạm vi hiện hỗ trợ đến {col_name(MAX_COLS)}{MAX_ROWS}.",parent=self.root); return "break"
    self.selected_cell=f"{col_name(col)}{row}"; self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))
    self._lxc_grid_draw(); self.grid_canvas.focus_set(); return "break"

def _lxc_grid_move(self,dr,dc):
    cell=self._sheet()[self.selected_cell]; row=max(1,min(MAX_ROWS,cell.row+dr)); col=max(1,min(MAX_COLS,cell.column+dc))
    self.selected_cell=f"{col_name(col)}{row}"; self.cell_var.set(self.selected_cell)
    self.formula_var.set(str(self._sheet()[self.selected_cell].value or "")); self._lxc_grid_draw(); return "break"

def _lxc_grid_begin_edit(self,event=None):
    c=self.grid_canvas
    if event is not None and hasattr(event,"x"): self._lxc_grid_click(event)
    if hasattr(self,"_grid_editor") and self._grid_editor.winfo_exists(): self._grid_editor.destroy()
    cell=self._sheet()[self.selected_cell]; x=44+(cell.column-1)*80-c.canvasx(0); y=28+(cell.row-1)*24-c.canvasy(0)
    self._grid_editor=tk.Entry(c,font=("Segoe UI",10),bd=1,relief="solid")
    self._grid_editor.insert(0,str(cell.value if cell.value is not None else ""))
    c.create_window(x+40,y+12,window=self._grid_editor,width=78,height=22)
    self._grid_editor.focus_set(); self._grid_editor.selection_range(0,"end")
    self._grid_editor.bind("<Return>",lambda e:self._lxc_grid_finish_edit(True))
    self._grid_editor.bind("<FocusOut>",lambda e:self._lxc_grid_finish_edit(True))
    self._grid_editor.bind("<Escape>",lambda e:self._lxc_grid_finish_edit(False))
    return "break"

def _lxc_grid_finish_edit(self,save=True):
    editor=getattr(self,"_grid_editor",None)
    if editor is None or not editor.winfo_exists(): return "break"
    if save:
        value=editor.get()
        try: self._sheet()[self.selected_cell].value=parse_cell_value(value)
        except Exception: self._sheet()[self.selected_cell].value=value
        self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))
    editor.destroy(); self._lxc_grid_draw(); return "break"

def _lxc_grid_commit_formula(self,event=None):
    self._sheet()[self.selected_cell].value=parse_cell_value(self.formula_var.get())
    self._lxc_grid_draw(); self.status.config(text=f"Đã cập nhật {self.selected_cell}"); return "break"

def _lxc_grid_clear(self,event=None):
    self._sheet()[self.selected_cell].value=None; self.formula_var.set(""); self._lxc_grid_draw(); return "break"

def _lxc_grid_copy(self,event=None):
    value=self._sheet()[self.selected_cell].value
    self.root.clipboard_clear(); self.root.clipboard_append("" if value is None else str(value)); return "break"

def _lxc_grid_paste(self,event=None):
    try: value=self.root.clipboard_get()
    except Exception: return "break"
    start=self._sheet()[self.selected_cell]
    for ro,line in enumerate(value.splitlines() or [value]):
        for co,item in enumerate(line.split("\t")):
            row=start.row+ro; col=start.column+co
            if row<=MAX_ROWS and col<=MAX_COLS: self._sheet().cell(row,col).value=parse_cell_value(item)
    self._lxc_grid_render_sheet(); return "break"

# Inject the helpers into app.py; this patcher runs in a separate process.
import ast
patch_source = Path(__file__).read_text(encoding="utf-8")
helper_start = patch_source.rindex("\ndef _lxc_grid_cell_text")
assign_start = patch_source.index("\n# Inject the helpers into app.py;")
runtime_helpers = patch_source[helper_start:assign_start]
runtime_assignments = r"""
SpreadsheetApp._lxc_grid_cell_text=_lxc_grid_cell_text
SpreadsheetApp._lxc_grid_draw=_lxc_grid_draw
SpreadsheetApp._lxc_grid_refresh=_lxc_grid_refresh
SpreadsheetApp._lxc_grid_click=_lxc_grid_click
SpreadsheetApp._navigate_to_cell=_lxc_grid_navigate
SpreadsheetApp.move_selection=_lxc_grid_move
SpreadsheetApp.begin_edit=_lxc_grid_begin_edit
SpreadsheetApp._lxc_grid_finish_edit=_lxc_grid_finish_edit
SpreadsheetApp.commit_formula=_lxc_grid_commit_formula
SpreadsheetApp.clear_cell=_lxc_grid_clear
SpreadsheetApp.copy_cell=_lxc_grid_copy
SpreadsheetApp.paste_cell=_lxc_grid_paste
SpreadsheetApp.render_sheet=_lxc_grid_render_sheet
"""
tree = ast.parse(s)
app_class = next((node.name for node in tree.body
                  if isinstance(node, ast.ClassDef) and node.name == "SpreadsheetApp"), None)
if app_class is None:
    raise SystemExit("Cannot locate SpreadsheetApp class in app.py")
runtime = runtime_helpers + "\n" + runtime_assignments
runtime = runtime.replace("SpreadsheetApp", app_class)
# Force-install current helpers under unique names so legacy helpers cannot suppress this grid.
for old_name, new_name in [
    ("_lxc_grid_cell_text", "_lxc_grid_cell_text_v045"),
    ("_lxc_grid_draw", "_lxc_grid_draw_v045"),
    ("_lxc_grid_refresh", "_lxc_grid_refresh_v045"),
    ("_lxc_grid_render_sheet", "_lxc_grid_render_sheet_v045"),
    ("_lxc_grid_click", "_lxc_grid_click_v045"),
    ("_lxc_grid_navigate", "_lxc_grid_navigate_v045"),
    ("_lxc_grid_move", "_lxc_grid_move_v045"),
    ("_lxc_grid_begin_edit", "_lxc_grid_begin_edit_v045"),
    ("_lxc_grid_finish_edit", "_lxc_grid_finish_edit_v045"),
    ("_lxc_grid_commit_formula", "_lxc_grid_commit_formula_v045"),
    ("_lxc_grid_clear", "_lxc_grid_clear_v045"),
    ("_lxc_grid_copy", "_lxc_grid_copy_v045"),
    ("_lxc_grid_paste", "_lxc_grid_paste_v045"),
]:
    runtime = runtime.replace(old_name, new_name)
# Install the canvas overrides BEFORE the application startup guard.  The old
# patch appended methods after mainloop(), so the visible window kept the legacy grid.
entry = re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", s)
if entry:
    s = s[:entry.start()] + runtime + "\n\n" + s[entry.start():]
else:
    # Some source releases expose a callable main() without a module guard.
    startup = re.search(r"(?m)^main\(\)\s*$", s)
    if not startup:
        raise SystemExit("Cannot locate app startup guard; refusing to build with inactive grid overrides")
    s = s[:startup.start()] + runtime + "\n\n" + s[startup.start():]
p.write_text(s, encoding="utf-8")
print("LXC standalone canvas grid injected before application startup")
status_pack_matches = list(re.finditer(status_pack_pattern, s))
if len(status_pack_matches) != 1:
    raise SystemExit(f"Cannot locate unique status frame pack statement (found {len(status_pack_matches)})")
status_match = status_pack_matches[0]
status_line = status_match.group(0)
status_indent = status_match.group(1)
s = s[:status_match.start()] + status_line + '\n' + status_indent + 'self.grid_frame.pack(fill="both",expand=True)' + s[status_match.end():]
p.write_text(s,encoding="utf-8")

def _lxc_grid_cell_text(self,value):
    if value is None: return ""
    try: return self._display_value(value)
    except Exception: return str(value)

def _lxc_grid_draw(self):
    if not hasattr(self,"grid_canvas") or not self.grid_canvas.winfo_exists(): return
    c=self.grid_canvas; c.delete("all")
    cw,rh,rowhead,colhead=80,24,44,28
    total_w=rowhead+MAX_COLS*cw; total_h=colhead+MAX_ROWS*rh
    c.configure(scrollregion=(0,0,total_w,total_h))
    left=c.canvasx(0); top=c.canvasy(0)
    right=left+max(1,c.winfo_width()); bottom=top+max(1,c.winfo_height())
    c.create_rectangle(left,top,right,top+colhead,fill="#eaf2f9",outline="")
    c.create_rectangle(left,top,left+rowhead,bottom,fill="#eaf2f9",outline="")
    c.create_rectangle(left,top,left+rowhead,top+colhead,fill="#dce9f5",outline="#c5d3df")
    first_col=max(1,int(max(0,left-rowhead)//cw)+1); last_col=min(MAX_COLS,int(max(0,right-rowhead)//cw)+2)
    first_row=max(1,int(max(0,top-colhead)//rh)+1); last_row=min(MAX_ROWS,int(max(0,bottom-colhead)//rh)+2)
    ws=self._sheet()
    for col in range(first_col,last_col+1):
        x=rowhead+(col-1)*cw
        c.create_rectangle(x,top,x+cw,top+colhead,fill="#eaf2f9",outline="#cbd7e2")
        c.create_text(x+cw/2,top+colhead/2,text=col_name(col),fill="#31536f",font=("Segoe UI",9,"bold"))
    for row in range(first_row,last_row+1):
        y=colhead+(row-1)*rh
        c.create_rectangle(left,y,left+rowhead,y+rh,fill="#f0f5fa",outline="#d4dee7")
        c.create_text(left+rowhead/2,y+rh/2,text=str(row),fill="#60788d",font=("Segoe UI",9))
        for col in range(first_col,last_col+1):
            x=rowhead+(col-1)*cw
            cell=ws._cells.get((row,col))
            value=cell.value if cell is not None else None
            base_fill="#ffffff" if (row+col)%2 else "#fcfdff"
            fill_color=base_fill
            if cell is not None and cell.fill.fill_type=="solid":
                color=cell.fill.fgColor
                if color.type=="rgb" and color.rgb:
                    fill_color="#"+str(color.rgb)[-6:]
            c.create_rectangle(x,y,x+cw,y+rh,fill=fill_color,outline="#dce3ea")
            if value is not None and str(value)!="":
                font_obj=cell.font if cell is not None else None
                font_family=(font_obj.name or "Segoe UI") if font_obj is not None else "Segoe UI"
                font_size=max(6,min(72,int(round(font_obj.sz or 10)))) if font_obj is not None else 10
                font_spec=[font_family,font_size]
                if font_obj is not None and font_obj.bold: font_spec.append("bold")
                if font_obj is not None and font_obj.italic: font_spec.append("italic")
                if font_obj is not None and font_obj.underline: font_spec.append("underline")
                text_color="#263746"
                if font_obj is not None and font_obj.color is not None:
                    color=font_obj.color
                    if color.type=="rgb" and color.rgb: text_color="#"+str(color.rgb)[-6:]
                horizontal=cell.alignment.horizontal if cell is not None else None
                if horizontal=="center": anchor="center"; text_x=x+cw/2
                elif horizontal=="right": anchor="e"; text_x=x+cw-7
                else: anchor="w"; text_x=x+7
                c.create_text(text_x,y+rh/2,text=self._lxc_grid_cell_text(value),
                              anchor=anchor,fill=text_color,font=tuple(font_spec),width=cw-14)
    try:
        cell=ws[self.selected_cell]; x=rowhead+(cell.column-1)*cw; y=colhead+(cell.row-1)*rh
        c.create_rectangle(x+1,y+1,x+cw-1,y+rh-1,outline="#1683d8",width=2)
        c.create_rectangle(x+cw-5,y+rh-5,x+cw+1,y+rh+1,fill="#1683d8",outline="#1683d8")
    except Exception: pass

def _lxc_grid_refresh(self):
    if not hasattr(self,"grid_canvas"):
        self.grid_canvas=tk.Canvas(self.grid_frame,bg="white",highlightthickness=0,xscrollincrement=24,yscrollincrement=28)
        self.grid_vscroll=ttk.Scrollbar(self.grid_frame,orient="vertical",command=self.grid_canvas.yview)
        self.grid_hscroll=ttk.Scrollbar(self.grid_frame,orient="horizontal",command=self.grid_canvas.xview)
        self.grid_canvas.configure(yscrollcommand=self.grid_vscroll.set,xscrollcommand=self.grid_hscroll.set)
        self.grid_canvas.grid(row=0,column=0,sticky="nsew"); self.grid_vscroll.grid(row=0,column=1,sticky="ns"); self.grid_hscroll.grid(row=1,column=0,sticky="ew")
        self.tree.grid_remove(); self.vscroll.grid_remove(); self.hscroll.grid_remove()
        self.grid_canvas.bind("<Button-1>",self._lxc_grid_click)
        self.grid_canvas.bind("<Double-1>",self.begin_edit)
        self.grid_canvas.bind("<Configure>",lambda e:self._lxc_grid_draw())
        self.grid_canvas.bind("<MouseWheel>",lambda e:self.grid_canvas.yview_scroll(int(-e.delta/120),"units"))
        self.grid_canvas.bind("<Shift-MouseWheel>",lambda e:self.grid_canvas.xview_scroll(int(-e.delta/120),"units"))
        for key,dr,dc in [("<Up>",-1,0),("<Down>",1,0),("<Left>",0,-1),("<Right>",0,1)]:
            self.grid_canvas.bind(key,lambda e,r=dr,d=dc:self.move_selection(r,d))
        self.grid_canvas.bind("<F2>",self.begin_edit); self.grid_canvas.bind("<Return>",self.begin_edit)
        self.grid_canvas.bind("<Control-c>",self.copy_cell); self.grid_canvas.bind("<Control-v>",self.paste_cell); self.grid_canvas.bind("<Delete>",self.clear_cell)
    self._lxc_grid_draw()

def _lxc_grid_render_sheet(self):
    if self.wb is None: return
    self._lxc_grid_refresh()
    for child in self.tabs.winfo_children(): child.destroy()
    for name in self.wb.sheetnames:
        active=name==self.current_sheet
        tk.Button(self.tabs,text="▤  "+name,command=lambda n=name:self.switch_sheet(n),bg="#fff" if active else "#e7f0f8",fg="#174a78",relief="flat",bd=0,font=("Segoe UI",9,"bold" if active else "normal"),padx=15,pady=8,cursor="hand2").pack(side="left",padx=(3,1),pady=3)
    tk.Button(self.tabs,text="＋",width=3,command=self.add_sheet,bg="#e7f0f8",fg="#174a78",relief="flat",bd=0,cursor="hand2").pack(side="left",padx=4)
    self.cell_var.set(self.selected_cell); self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))
    self.status.config(text=f"Sẵn sàng  |  {self.current_sheet}  |  {self.selected_cell}  |  Lưới nội bộ")
    # _lxc_grid_refresh already drew the visible viewport; avoid a second full redraw.

def _lxc_grid_click(self,event):
    c=self.grid_canvas; x=c.canvasx(event.x); y=c.canvasy(event.y)
    if x<44 or y<28: return "break"
    col=int((x-44)//80)+1; row=int((y-28)//24)+1
    if 1<=row<=MAX_ROWS and 1<=col<=MAX_COLS:
        self.selected_cell=f"{col_name(col)}{row}"; self.cell_var.set(self.selected_cell)
        self.formula_var.set(str(self._sheet()[self.selected_cell].value or "")); self._lxc_grid_draw(); c.focus_set()
    return "break"

def _lxc_grid_navigate(self,event=None):
    import re
    address=self.cell_var.get().strip().upper(); m=re.fullmatch(r"([A-Z]+)([1-9][0-9]*)",address)
    if not m:
        messagebox.showwarning("Địa chỉ ô","Nhập địa chỉ hợp lệ, ví dụ A1 hoặc Z25.",parent=self.root); return "break"
    col=0
    for ch in m.group(1): col=col*26+ord(ch)-64
    row=int(m.group(2))
    if not (1<=col<=MAX_COLS and 1<=row<=MAX_ROWS):
        messagebox.showwarning("Ngoài phạm vi",f"Phạm vi hiện hỗ trợ đến {col_name(MAX_COLS)}{MAX_ROWS}.",parent=self.root); return "break"
    self.selected_cell=f"{col_name(col)}{row}"; self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))
    self._lxc_grid_draw(); self.grid_canvas.focus_set(); return "break"

def _lxc_grid_move(self,dr,dc):
    cell=self._sheet()[self.selected_cell]; row=max(1,min(MAX_ROWS,cell.row+dr)); col=max(1,min(MAX_COLS,cell.column+dc))
    self.selected_cell=f"{col_name(col)}{row}"; self.cell_var.set(self.selected_cell)
    self.formula_var.set(str(self._sheet()[self.selected_cell].value or "")); self._lxc_grid_draw(); return "break"

def _lxc_grid_begin_edit(self,event=None):
    c=self.grid_canvas
    if event is not None and hasattr(event,"x"): self._lxc_grid_click(event)
    if hasattr(self,"_grid_editor") and self._grid_editor.winfo_exists(): self._grid_editor.destroy()
    cell=self._sheet()[self.selected_cell]; x=44+(cell.column-1)*80-c.canvasx(0); y=28+(cell.row-1)*24-c.canvasy(0)
    self._grid_editor=tk.Entry(c,font=("Segoe UI",10),bd=1,relief="solid")
    self._grid_editor.insert(0,str(cell.value if cell.value is not None else ""))
    c.create_window(x+40,y+12,window=self._grid_editor,width=78,height=22)
    self._grid_editor.focus_set(); self._grid_editor.selection_range(0,"end")
    self._grid_editor.bind("<Return>",lambda e:self._lxc_grid_finish_edit(True))
    self._grid_editor.bind("<FocusOut>",lambda e:self._lxc_grid_finish_edit(True))
    self._grid_editor.bind("<Escape>",lambda e:self._lxc_grid_finish_edit(False))
    return "break"

def _lxc_grid_finish_edit(self,save=True):
    editor=getattr(self,"_grid_editor",None)
    if editor is None or not editor.winfo_exists(): return "break"
    if save:
        value=editor.get()
        try: self._sheet()[self.selected_cell].value=parse_cell_value(value)
        except Exception: self._sheet()[self.selected_cell].value=value
        self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))
    editor.destroy(); self._lxc_grid_draw(); return "break"

def _lxc_grid_commit_formula(self,event=None):
    self._sheet()[self.selected_cell].value=parse_cell_value(self.formula_var.get())
    self._lxc_grid_draw(); self.status.config(text=f"Đã cập nhật {self.selected_cell}"); return "break"

def _lxc_grid_clear(self,event=None):
    self._sheet()[self.selected_cell].value=None; self.formula_var.set(""); self._lxc_grid_draw(); return "break"

def _lxc_grid_copy(self,event=None):
    value=self._sheet()[self.selected_cell].value
    self.root.clipboard_clear(); self.root.clipboard_append("" if value is None else str(value)); return "break"

def _lxc_grid_paste(self,event=None):
    try: value=self.root.clipboard_get()
    except Exception: return "break"
    start=self._sheet()[self.selected_cell]
    for ro,line in enumerate(value.splitlines() or [value]):
        for co,item in enumerate(line.split("\t")):
            row=start.row+ro; col=start.column+co
            if row<=MAX_ROWS and col<=MAX_COLS: self._sheet().cell(row,col).value=parse_cell_value(item)
    self._lxc_grid_render_sheet(); return "break"

# Inject the helpers into app.py; this patcher runs in a separate process.
import ast
patch_source = Path(__file__).read_text(encoding="utf-8")
helper_start = patch_source.rindex("\ndef _lxc_grid_cell_text")
assign_start = patch_source.index("\n# Inject the helpers into app.py;")
runtime_helpers = patch_source[helper_start:assign_start]
runtime_assignments = r"""
SpreadsheetApp._lxc_grid_cell_text=_lxc_grid_cell_text
SpreadsheetApp._lxc_grid_draw=_lxc_grid_draw
SpreadsheetApp._lxc_grid_refresh=_lxc_grid_refresh
SpreadsheetApp._lxc_grid_click=_lxc_grid_click
SpreadsheetApp._navigate_to_cell=_lxc_grid_navigate
SpreadsheetApp.move_selection=_lxc_grid_move
SpreadsheetApp.begin_edit=_lxc_grid_begin_edit
SpreadsheetApp._lxc_grid_finish_edit=_lxc_grid_finish_edit
SpreadsheetApp.commit_formula=_lxc_grid_commit_formula
SpreadsheetApp.clear_cell=_lxc_grid_clear
SpreadsheetApp.copy_cell=_lxc_grid_copy
SpreadsheetApp.paste_cell=_lxc_grid_paste
SpreadsheetApp.render_sheet=_lxc_grid_render_sheet
"""
tree = ast.parse(s)
app_class = next((node.name for node in tree.body
                  if isinstance(node, ast.ClassDef) and node.name == "SpreadsheetApp"), None)
if app_class is None:
    raise SystemExit("Cannot locate SpreadsheetApp class in app.py")
runtime = runtime_helpers + "\n" + runtime_assignments
runtime = runtime.replace("SpreadsheetApp", app_class)
# Force-install current helpers under unique names so legacy helpers cannot suppress this grid.
for old_name, new_name in [
    ("_lxc_grid_cell_text", "_lxc_grid_cell_text_v045"),
    ("_lxc_grid_draw", "_lxc_grid_draw_v045"),
    ("_lxc_grid_refresh", "_lxc_grid_refresh_v045"),
    ("_lxc_grid_render_sheet", "_lxc_grid_render_sheet_v045"),
    ("_lxc_grid_click", "_lxc_grid_click_v045"),
    ("_lxc_grid_navigate", "_lxc_grid_navigate_v045"),
    ("_lxc_grid_move", "_lxc_grid_move_v045"),
    ("_lxc_grid_begin_edit", "_lxc_grid_begin_edit_v045"),
    ("_lxc_grid_finish_edit", "_lxc_grid_finish_edit_v045"),
    ("_lxc_grid_commit_formula", "_lxc_grid_commit_formula_v045"),
    ("_lxc_grid_clear", "_lxc_grid_clear_v045"),
    ("_lxc_grid_copy", "_lxc_grid_copy_v045"),
    ("_lxc_grid_paste", "_lxc_grid_paste_v045"),
]:
    runtime = runtime.replace(old_name, new_name)
# Install the canvas overrides BEFORE the application startup guard.  The old
# patch appended methods after mainloop(), so the visible window kept the legacy grid.
entry = re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", s)
if entry:
    s = s[:entry.start()] + runtime + "\n\n" + s[entry.start():]
else:
    # Some source releases expose a callable main() without a module guard.
    startup = re.search(r"(?m)^main\(\)\s*$", s)
    if not startup:
        raise SystemExit("Cannot locate app startup guard; refusing to build with inactive grid overrides")
    s = s[:startup.start()] + runtime + "\n\n" + s[startup.start():]
p.write_text(s, encoding="utf-8")
print("LXC standalone canvas grid injected before application startup")
p.write_text(s,encoding="utf-8")

def _lxc_grid_cell_text(self,value):
    if value is None: return ""
    try: return self._display_value(value)
    except Exception: return str(value)

def _lxc_grid_draw(self):
    if not hasattr(self,"grid_canvas") or not self.grid_canvas.winfo_exists(): return
    c=self.grid_canvas; c.delete("all")
    cw,rh,rowhead,colhead=80,24,44,28
    total_w=rowhead+MAX_COLS*cw; total_h=colhead+MAX_ROWS*rh
    c.configure(scrollregion=(0,0,total_w,total_h))
    left=c.canvasx(0); top=c.canvasy(0)
    right=left+max(1,c.winfo_width()); bottom=top+max(1,c.winfo_height())
    c.create_rectangle(left,top,right,top+colhead,fill="#eaf2f9",outline="")
    c.create_rectangle(left,top,left+rowhead,bottom,fill="#eaf2f9",outline="")
    c.create_rectangle(left,top,left+rowhead,top+colhead,fill="#dce9f5",outline="#c5d3df")
    first_col=max(1,int(max(0,left-rowhead)//cw)+1); last_col=min(MAX_COLS,int(max(0,right-rowhead)//cw)+2)
    first_row=max(1,int(max(0,top-colhead)//rh)+1); last_row=min(MAX_ROWS,int(max(0,bottom-colhead)//rh)+2)
    ws=self._sheet()
    for col in range(first_col,last_col+1):
        x=rowhead+(col-1)*cw
        c.create_rectangle(x,top,x+cw,top+colhead,fill="#eaf2f9",outline="#cbd7e2")
        c.create_text(x+cw/2,top+colhead/2,text=col_name(col),fill="#31536f",font=("Segoe UI",9,"bold"))
    for row in range(first_row,last_row+1):
        y=colhead+(row-1)*rh
        c.create_rectangle(left,y,left+rowhead,y+rh,fill="#f0f5fa",outline="#d4dee7")
        c.create_text(left+rowhead/2,y+rh/2,text=str(row),fill="#60788d",font=("Segoe UI",9))
        for col in range(first_col,last_col+1):
            x=rowhead+(col-1)*cw
            cell=ws._cells.get((row,col))
            value=cell.value if cell is not None else None
            base_fill="#ffffff" if (row+col)%2 else "#fcfdff"
            fill_color=base_fill
            if cell is not None and cell.fill.fill_type=="solid":
                color=cell.fill.fgColor
                if color.type=="rgb" and color.rgb:
                    fill_color="#"+str(color.rgb)[-6:]
            c.create_rectangle(x,y,x+cw,y+rh,fill=fill_color,outline="#dce3ea")
            if value is not None and str(value)!="":
                font_obj=cell.font if cell is not None else None
                font_family=(font_obj.name or "Segoe UI") if font_obj is not None else "Segoe UI"
                font_size=max(6,min(72,int(round(font_obj.sz or 10)))) if font_obj is not None else 10
                font_spec=[font_family,font_size]
                if font_obj is not None and font_obj.bold: font_spec.append("bold")
                if font_obj is not None and font_obj.italic: font_spec.append("italic")
                if font_obj is not None and font_obj.underline: font_spec.append("underline")
                text_color="#263746"
                if font_obj is not None and font_obj.color is not None:
                    color=font_obj.color
                    if color.type=="rgb" and color.rgb: text_color="#"+str(color.rgb)[-6:]
                horizontal=cell.alignment.horizontal if cell is not None else None
                if horizontal=="center": anchor="center"; text_x=x+cw/2
                elif horizontal=="right": anchor="e"; text_x=x+cw-7
                else: anchor="w"; text_x=x+7
                c.create_text(text_x,y+rh/2,text=self._lxc_grid_cell_text(value),
                              anchor=anchor,fill=text_color,font=tuple(font_spec),width=cw-14)
    try:
        cell=ws[self.selected_cell]; x=rowhead+(cell.column-1)*cw; y=colhead+(cell.row-1)*rh
        c.create_rectangle(x+1,y+1,x+cw-1,y+rh-1,outline="#1683d8",width=2)
        c.create_rectangle(x+cw-5,y+rh-5,x+cw+1,y+rh+1,fill="#1683d8",outline="#1683d8")
    except Exception: pass

def _lxc_grid_refresh(self):
    if not hasattr(self,"grid_canvas"):
        self.grid_canvas=tk.Canvas(self.grid_frame,bg="white",highlightthickness=0,xscrollincrement=24,yscrollincrement=28)
        self.grid_vscroll=ttk.Scrollbar(self.grid_frame,orient="vertical",command=self.grid_canvas.yview)
        self.grid_hscroll=ttk.Scrollbar(self.grid_frame,orient="horizontal",command=self.grid_canvas.xview)
        self.grid_canvas.configure(yscrollcommand=self.grid_vscroll.set,xscrollcommand=self.grid_hscroll.set)
        self.grid_canvas.grid(row=0,column=0,sticky="nsew"); self.grid_vscroll.grid(row=0,column=1,sticky="ns"); self.grid_hscroll.grid(row=1,column=0,sticky="ew")
        self.tree.grid_remove(); self.vscroll.grid_remove(); self.hscroll.grid_remove()
        self.grid_canvas.bind("<Button-1>",self._lxc_grid_click)
        self.grid_canvas.bind("<Double-1>",self.begin_edit)
        self.grid_canvas.bind("<Configure>",lambda e:self._lxc_grid_draw())
        self.grid_canvas.bind("<MouseWheel>",lambda e:self.grid_canvas.yview_scroll(int(-e.delta/120),"units"))
        self.grid_canvas.bind("<Shift-MouseWheel>",lambda e:self.grid_canvas.xview_scroll(int(-e.delta/120),"units"))
        for key,dr,dc in [("<Up>",-1,0),("<Down>",1,0),("<Left>",0,-1),("<Right>",0,1)]:
            self.grid_canvas.bind(key,lambda e,r=dr,d=dc:self.move_selection(r,d))
        self.grid_canvas.bind("<F2>",self.begin_edit); self.grid_canvas.bind("<Return>",self.begin_edit)
        self.grid_canvas.bind("<Control-c>",self.copy_cell); self.grid_canvas.bind("<Control-v>",self.paste_cell); self.grid_canvas.bind("<Delete>",self.clear_cell)
    self._lxc_grid_draw()

def _lxc_grid_render_sheet(self):
    if self.wb is None: return
    self._lxc_grid_refresh()
    for child in self.tabs.winfo_children(): child.destroy()
    for name in self.wb.sheetnames:
        active=name==self.current_sheet
        tk.Button(self.tabs,text="▤  "+name,command=lambda n=name:self.switch_sheet(n),bg="#fff" if active else "#e7f0f8",fg="#174a78",relief="flat",bd=0,font=("Segoe UI",9,"bold" if active else "normal"),padx=15,pady=8,cursor="hand2").pack(side="left",padx=(3,1),pady=3)
    tk.Button(self.tabs,text="＋",width=3,command=self.add_sheet,bg="#e7f0f8",fg="#174a78",relief="flat",bd=0,cursor="hand2").pack(side="left",padx=4)
    self.cell_var.set(self.selected_cell); self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))
    self.status.config(text=f"Sẵn sàng  |  {self.current_sheet}  |  {self.selected_cell}  |  Lưới nội bộ")
    # _lxc_grid_refresh already drew the visible viewport; avoid a second full redraw.

def _lxc_grid_click(self,event):
    c=self.grid_canvas; x=c.canvasx(event.x); y=c.canvasy(event.y)
    if x<44 or y<28: return "break"
    col=int((x-44)//80)+1; row=int((y-28)//24)+1
    if 1<=row<=MAX_ROWS and 1<=col<=MAX_COLS:
        self.selected_cell=f"{col_name(col)}{row}"; self.cell_var.set(self.selected_cell)
        self.formula_var.set(str(self._sheet()[self.selected_cell].value or "")); self._lxc_grid_draw(); c.focus_set()
    return "break"

def _lxc_grid_navigate(self,event=None):
    import re
    address=self.cell_var.get().strip().upper(); m=re.fullmatch(r"([A-Z]+)([1-9][0-9]*)",address)
    if not m:
        messagebox.showwarning("Địa chỉ ô","Nhập địa chỉ hợp lệ, ví dụ A1 hoặc Z25.",parent=self.root); return "break"
    col=0
    for ch in m.group(1): col=col*26+ord(ch)-64
    row=int(m.group(2))
    if not (1<=col<=MAX_COLS and 1<=row<=MAX_ROWS):
        messagebox.showwarning("Ngoài phạm vi",f"Phạm vi hiện hỗ trợ đến {col_name(MAX_COLS)}{MAX_ROWS}.",parent=self.root); return "break"
    self.selected_cell=f"{col_name(col)}{row}"; self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))
    self._lxc_grid_draw(); self.grid_canvas.focus_set(); return "break"

def _lxc_grid_move(self,dr,dc):
    cell=self._sheet()[self.selected_cell]; row=max(1,min(MAX_ROWS,cell.row+dr)); col=max(1,min(MAX_COLS,cell.column+dc))
    self.selected_cell=f"{col_name(col)}{row}"; self.cell_var.set(self.selected_cell)
    self.formula_var.set(str(self._sheet()[self.selected_cell].value or "")); self._lxc_grid_draw(); return "break"

def _lxc_grid_begin_edit(self,event=None):
    c=self.grid_canvas
    if event is not None and hasattr(event,"x"): self._lxc_grid_click(event)
    if hasattr(self,"_grid_editor") and self._grid_editor.winfo_exists(): self._grid_editor.destroy()
    cell=self._sheet()[self.selected_cell]; x=44+(cell.column-1)*80-c.canvasx(0); y=28+(cell.row-1)*24-c.canvasy(0)
    self._grid_editor=tk.Entry(c,font=("Segoe UI",10),bd=1,relief="solid")
    self._grid_editor.insert(0,str(cell.value if cell.value is not None else ""))
    c.create_window(x+40,y+12,window=self._grid_editor,width=78,height=22)
    self._grid_editor.focus_set(); self._grid_editor.selection_range(0,"end")
    self._grid_editor.bind("<Return>",lambda e:self._lxc_grid_finish_edit(True))
    self._grid_editor.bind("<FocusOut>",lambda e:self._lxc_grid_finish_edit(True))
    self._grid_editor.bind("<Escape>",lambda e:self._lxc_grid_finish_edit(False))
    return "break"

def _lxc_grid_finish_edit(self,save=True):
    editor=getattr(self,"_grid_editor",None)
    if editor is None or not editor.winfo_exists(): return "break"
    if save:
        value=editor.get()
        try: self._sheet()[self.selected_cell].value=parse_cell_value(value)
        except Exception: self._sheet()[self.selected_cell].value=value
        self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))
    editor.destroy(); self._lxc_grid_draw(); return "break"

def _lxc_grid_commit_formula(self,event=None):
    self._sheet()[self.selected_cell].value=parse_cell_value(self.formula_var.get())
    self._lxc_grid_draw(); self.status.config(text=f"Đã cập nhật {self.selected_cell}"); return "break"

def _lxc_grid_clear(self,event=None):
    self._sheet()[self.selected_cell].value=None; self.formula_var.set(""); self._lxc_grid_draw(); return "break"

def _lxc_grid_copy(self,event=None):
    value=self._sheet()[self.selected_cell].value
    self.root.clipboard_clear(); self.root.clipboard_append("" if value is None else str(value)); return "break"

def _lxc_grid_paste(self,event=None):
    try: value=self.root.clipboard_get()
    except Exception: return "break"
    start=self._sheet()[self.selected_cell]
    for ro,line in enumerate(value.splitlines() or [value]):
        for co,item in enumerate(line.split("\t")):
            row=start.row+ro; col=start.column+co
            if row<=MAX_ROWS and col<=MAX_COLS: self._sheet().cell(row,col).value=parse_cell_value(item)
    self._lxc_grid_render_sheet(); return "break"

# Inject the helpers into app.py; this patcher runs in a separate process.
import ast
patch_source = Path(__file__).read_text(encoding="utf-8")
helper_start = patch_source.rindex("\ndef _lxc_grid_cell_text")
assign_start = patch_source.index("\n# Inject the helpers into app.py;")
runtime_helpers = patch_source[helper_start:assign_start]
runtime_assignments = r"""
SpreadsheetApp._lxc_grid_cell_text=_lxc_grid_cell_text
SpreadsheetApp._lxc_grid_draw=_lxc_grid_draw
SpreadsheetApp._lxc_grid_refresh=_lxc_grid_refresh
SpreadsheetApp._lxc_grid_click=_lxc_grid_click
SpreadsheetApp._navigate_to_cell=_lxc_grid_navigate
SpreadsheetApp.move_selection=_lxc_grid_move
SpreadsheetApp.begin_edit=_lxc_grid_begin_edit
SpreadsheetApp._lxc_grid_finish_edit=_lxc_grid_finish_edit
SpreadsheetApp.commit_formula=_lxc_grid_commit_formula
SpreadsheetApp.clear_cell=_lxc_grid_clear
SpreadsheetApp.copy_cell=_lxc_grid_copy
SpreadsheetApp.paste_cell=_lxc_grid_paste
SpreadsheetApp.render_sheet=_lxc_grid_render_sheet
"""
tree = ast.parse(s)
app_class = next((node.name for node in tree.body
                  if isinstance(node, ast.ClassDef) and node.name == "SpreadsheetApp"), None)
if app_class is None:
    raise SystemExit("Cannot locate SpreadsheetApp class in app.py")
runtime = runtime_helpers + "\n" + runtime_assignments
runtime = runtime.replace("SpreadsheetApp", app_class)
# Force-install current helpers under unique names so legacy helpers cannot suppress this grid.
for old_name, new_name in [
    ("_lxc_grid_cell_text", "_lxc_grid_cell_text_v045"),
    ("_lxc_grid_draw", "_lxc_grid_draw_v045"),
    ("_lxc_grid_refresh", "_lxc_grid_refresh_v045"),
    ("_lxc_grid_render_sheet", "_lxc_grid_render_sheet_v045"),
    ("_lxc_grid_click", "_lxc_grid_click_v045"),
    ("_lxc_grid_navigate", "_lxc_grid_navigate_v045"),
    ("_lxc_grid_move", "_lxc_grid_move_v045"),
    ("_lxc_grid_begin_edit", "_lxc_grid_begin_edit_v045"),
    ("_lxc_grid_finish_edit", "_lxc_grid_finish_edit_v045"),
    ("_lxc_grid_commit_formula", "_lxc_grid_commit_formula_v045"),
    ("_lxc_grid_clear", "_lxc_grid_clear_v045"),
    ("_lxc_grid_copy", "_lxc_grid_copy_v045"),
    ("_lxc_grid_paste", "_lxc_grid_paste_v045"),
]:
    runtime = runtime.replace(old_name, new_name)
# Install the canvas overrides BEFORE the application startup guard.  The old
# patch appended methods after mainloop(), so the visible window kept the legacy grid.
entry = re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", s)
if entry:
    s = s[:entry.start()] + runtime + "\n\n" + s[entry.start():]
else:
    # Some source releases expose a callable main() without a module guard.
    startup = re.search(r"(?m)^main\(\)\s*$", s)
    if not startup:
        raise SystemExit("Cannot locate app startup guard; refusing to build with inactive grid overrides")
    s = s[:startup.start()] + runtime + "\n\n" + s[startup.start():]
p.write_text(s, encoding="utf-8")
print("LXC standalone canvas grid injected before application startup")
status_pack_matches = list(re.finditer(status_pack_pattern, s))
if len(status_pack_matches) != 1:
    raise SystemExit(f"Cannot locate unique status frame pack statement (found {len(status_pack_matches)})")
status_match = status_pack_matches[0]
status_line = status_match.group(0)
status_indent = status_match.group(1)
s = s[:status_match.start()] + status_line + '\n' + status_indent + 'self.grid_frame.pack(fill="both",expand=True)' + s[status_match.end():]
p.write_text(s,encoding="utf-8")

def _lxc_grid_cell_text(self,value):
    if value is None: return ""
    try: return self._display_value(value)
    except Exception: return str(value)

def _lxc_grid_draw(self):
    if not hasattr(self,"grid_canvas") or not self.grid_canvas.winfo_exists(): return
    c=self.grid_canvas; c.delete("all")
    cw,rh,rowhead,colhead=80,24,44,28
    total_w=rowhead+MAX_COLS*cw; total_h=colhead+MAX_ROWS*rh
    c.configure(scrollregion=(0,0,total_w,total_h))
    left=c.canvasx(0); top=c.canvasy(0)
    right=left+max(1,c.winfo_width()); bottom=top+max(1,c.winfo_height())
    c.create_rectangle(left,top,right,top+colhead,fill="#eaf2f9",outline="")
    c.create_rectangle(left,top,left+rowhead,bottom,fill="#eaf2f9",outline="")
    c.create_rectangle(left,top,left+rowhead,top+colhead,fill="#dce9f5",outline="#c5d3df")
    first_col=max(1,int(max(0,left-rowhead)//cw)+1); last_col=min(MAX_COLS,int(max(0,right-rowhead)//cw)+2)
    first_row=max(1,int(max(0,top-colhead)//rh)+1); last_row=min(MAX_ROWS,int(max(0,bottom-colhead)//rh)+2)
    ws=self._sheet()
    for col in range(first_col,last_col+1):
        x=rowhead+(col-1)*cw
        c.create_rectangle(x,top,x+cw,top+colhead,fill="#eaf2f9",outline="#cbd7e2")
        c.create_text(x+cw/2,top+colhead/2,text=col_name(col),fill="#31536f",font=("Segoe UI",9,"bold"))
    for row in range(first_row,last_row+1):
        y=colhead+(row-1)*rh
        c.create_rectangle(left,y,left+rowhead,y+rh,fill="#f0f5fa",outline="#d4dee7")
        c.create_text(left+rowhead/2,y+rh/2,text=str(row),fill="#60788d",font=("Segoe UI",9))
        for col in range(first_col,last_col+1):
            x=rowhead+(col-1)*cw
            cell=ws._cells.get((row,col))
            value=cell.value if cell is not None else None
            base_fill="#ffffff" if (row+col)%2 else "#fcfdff"
            fill_color=base_fill
            if cell is not None and cell.fill.fill_type=="solid":
                color=cell.fill.fgColor
                if color.type=="rgb" and color.rgb:
                    fill_color="#"+str(color.rgb)[-6:]
            c.create_rectangle(x,y,x+cw,y+rh,fill=fill_color,outline="#dce3ea")
            if value is not None and str(value)!="":
                font_obj=cell.font if cell is not None else None
                font_family=(font_obj.name or "Segoe UI") if font_obj is not None else "Segoe UI"
                font_size=max(6,min(72,int(round(font_obj.sz or 10)))) if font_obj is not None else 10
                font_spec=[font_family,font_size]
                if font_obj is not None and font_obj.bold: font_spec.append("bold")
                if font_obj is not None and font_obj.italic: font_spec.append("italic")
                if font_obj is not None and font_obj.underline: font_spec.append("underline")
                text_color="#263746"
                if font_obj is not None and font_obj.color is not None:
                    color=font_obj.color
                    if color.type=="rgb" and color.rgb: text_color="#"+str(color.rgb)[-6:]
                horizontal=cell.alignment.horizontal if cell is not None else None
                if horizontal=="center": anchor="center"; text_x=x+cw/2
                elif horizontal=="right": anchor="e"; text_x=x+cw-7
                else: anchor="w"; text_x=x+7
                c.create_text(text_x,y+rh/2,text=self._lxc_grid_cell_text(value),
                              anchor=anchor,fill=text_color,font=tuple(font_spec),width=cw-14)
    try:
        cell=ws[self.selected_cell]; x=rowhead+(cell.column-1)*cw; y=colhead+(cell.row-1)*rh
        c.create_rectangle(x+1,y+1,x+cw-1,y+rh-1,outline="#1683d8",width=2)
        c.create_rectangle(x+cw-5,y+rh-5,x+cw+1,y+rh+1,fill="#1683d8",outline="#1683d8")
    except Exception: pass

def _lxc_grid_refresh(self):
    if not hasattr(self,"grid_canvas"):
        self.grid_canvas=tk.Canvas(self.grid_frame,bg="white",highlightthickness=0,xscrollincrement=24,yscrollincrement=28)
        self.grid_vscroll=ttk.Scrollbar(self.grid_frame,orient="vertical",command=self.grid_canvas.yview)
        self.grid_hscroll=ttk.Scrollbar(self.grid_frame,orient="horizontal",command=self.grid_canvas.xview)
        self.grid_canvas.configure(yscrollcommand=self.grid_vscroll.set,xscrollcommand=self.grid_hscroll.set)
        self.grid_canvas.grid(row=0,column=0,sticky="nsew"); self.grid_vscroll.grid(row=0,column=1,sticky="ns"); self.grid_hscroll.grid(row=1,column=0,sticky="ew")
        self.tree.grid_remove(); self.vscroll.grid_remove(); self.hscroll.grid_remove()
        self.grid_canvas.bind("<Button-1>",self._lxc_grid_click)
        self.grid_canvas.bind("<Double-1>",self.begin_edit)
        self.grid_canvas.bind("<Configure>",lambda e:self._lxc_grid_draw())
        self.grid_canvas.bind("<MouseWheel>",lambda e:self.grid_canvas.yview_scroll(int(-e.delta/120),"units"))
        self.grid_canvas.bind("<Shift-MouseWheel>",lambda e:self.grid_canvas.xview_scroll(int(-e.delta/120),"units"))
        for key,dr,dc in [("<Up>",-1,0),("<Down>",1,0),("<Left>",0,-1),("<Right>",0,1)]:
            self.grid_canvas.bind(key,lambda e,r=dr,d=dc:self.move_selection(r,d))
        self.grid_canvas.bind("<F2>",self.begin_edit); self.grid_canvas.bind("<Return>",self.begin_edit)
        self.grid_canvas.bind("<Control-c>",self.copy_cell); self.grid_canvas.bind("<Control-v>",self.paste_cell); self.grid_canvas.bind("<Delete>",self.clear_cell)
    self._lxc_grid_draw()

def _lxc_grid_render_sheet(self):
    if self.wb is None: return
    self._lxc_grid_refresh()
    for child in self.tabs.winfo_children(): child.destroy()
    for name in self.wb.sheetnames:
        active=name==self.current_sheet
        tk.Button(self.tabs,text="▤  "+name,command=lambda n=name:self.switch_sheet(n),bg="#fff" if active else "#e7f0f8",fg="#174a78",relief="flat",bd=0,font=("Segoe UI",9,"bold" if active else "normal"),padx=15,pady=8,cursor="hand2").pack(side="left",padx=(3,1),pady=3)
    tk.Button(self.tabs,text="＋",width=3,command=self.add_sheet,bg="#e7f0f8",fg="#174a78",relief="flat",bd=0,cursor="hand2").pack(side="left",padx=4)
    self.cell_var.set(self.selected_cell); self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))
    self.status.config(text=f"Sẵn sàng  |  {self.current_sheet}  |  {self.selected_cell}  |  Lưới nội bộ")
    # _lxc_grid_refresh already drew the visible viewport; avoid a second full redraw.

def _lxc_grid_click(self,event):
    c=self.grid_canvas; x=c.canvasx(event.x); y=c.canvasy(event.y)
    if x<44 or y<28: return "break"
    col=int((x-44)//80)+1; row=int((y-28)//24)+1
    if 1<=row<=MAX_ROWS and 1<=col<=MAX_COLS:
        self.selected_cell=f"{col_name(col)}{row}"; self.cell_var.set(self.selected_cell)
        self.formula_var.set(str(self._sheet()[self.selected_cell].value or "")); self._lxc_grid_draw(); c.focus_set()
    return "break"

def _lxc_grid_navigate(self,event=None):
    import re
    address=self.cell_var.get().strip().upper(); m=re.fullmatch(r"([A-Z]+)([1-9][0-9]*)",address)
    if not m:
        messagebox.showwarning("Địa chỉ ô","Nhập địa chỉ hợp lệ, ví dụ A1 hoặc Z25.",parent=self.root); return "break"
    col=0
    for ch in m.group(1): col=col*26+ord(ch)-64
    row=int(m.group(2))
    if not (1<=col<=MAX_COLS and 1<=row<=MAX_ROWS):
        messagebox.showwarning("Ngoài phạm vi",f"Phạm vi hiện hỗ trợ đến {col_name(MAX_COLS)}{MAX_ROWS}.",parent=self.root); return "break"
    self.selected_cell=f"{col_name(col)}{row}"; self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))
    self._lxc_grid_draw(); self.grid_canvas.focus_set(); return "break"

def _lxc_grid_move(self,dr,dc):
    cell=self._sheet()[self.selected_cell]; row=max(1,min(MAX_ROWS,cell.row+dr)); col=max(1,min(MAX_COLS,cell.column+dc))
    self.selected_cell=f"{col_name(col)}{row}"; self.cell_var.set(self.selected_cell)
    self.formula_var.set(str(self._sheet()[self.selected_cell].value or "")); self._lxc_grid_draw(); return "break"

def _lxc_grid_begin_edit(self,event=None):
    c=self.grid_canvas
    if event is not None and hasattr(event,"x"): self._lxc_grid_click(event)
    if hasattr(self,"_grid_editor") and self._grid_editor.winfo_exists(): self._grid_editor.destroy()
    cell=self._sheet()[self.selected_cell]; x=44+(cell.column-1)*80-c.canvasx(0); y=28+(cell.row-1)*24-c.canvasy(0)
    self._grid_editor=tk.Entry(c,font=("Segoe UI",10),bd=1,relief="solid")
    self._grid_editor.insert(0,str(cell.value if cell.value is not None else ""))
    c.create_window(x+40,y+12,window=self._grid_editor,width=78,height=22)
    self._grid_editor.focus_set(); self._grid_editor.selection_range(0,"end")
    self._grid_editor.bind("<Return>",lambda e:self._lxc_grid_finish_edit(True))
    self._grid_editor.bind("<FocusOut>",lambda e:self._lxc_grid_finish_edit(True))
    self._grid_editor.bind("<Escape>",lambda e:self._lxc_grid_finish_edit(False))
    return "break"

def _lxc_grid_finish_edit(self,save=True):
    editor=getattr(self,"_grid_editor",None)
    if editor is None or not editor.winfo_exists(): return "break"
    if save:
        value=editor.get()
        try: self._sheet()[self.selected_cell].value=parse_cell_value(value)
        except Exception: self._sheet()[self.selected_cell].value=value
        self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))
    editor.destroy(); self._lxc_grid_draw(); return "break"

def _lxc_grid_commit_formula(self,event=None):
    self._sheet()[self.selected_cell].value=parse_cell_value(self.formula_var.get())
    self._lxc_grid_draw(); self.status.config(text=f"Đã cập nhật {self.selected_cell}"); return "break"

def _lxc_grid_clear(self,event=None):
    self._sheet()[self.selected_cell].value=None; self.formula_var.set(""); self._lxc_grid_draw(); return "break"

def _lxc_grid_copy(self,event=None):
    value=self._sheet()[self.selected_cell].value
    self.root.clipboard_clear(); self.root.clipboard_append("" if value is None else str(value)); return "break"

def _lxc_grid_paste(self,event=None):
    try: value=self.root.clipboard_get()
    except Exception: return "break"
    start=self._sheet()[self.selected_cell]
    for ro,line in enumerate(value.splitlines() or [value]):
        for co,item in enumerate(line.split("\t")):
            row=start.row+ro; col=start.column+co
            if row<=MAX_ROWS and col<=MAX_COLS: self._sheet().cell(row,col).value=parse_cell_value(item)
    self._lxc_grid_render_sheet(); return "break"

# Inject the helpers into app.py; this patcher runs in a separate process.
import ast
patch_source = Path(__file__).read_text(encoding="utf-8")
helper_start = patch_source.rindex("\ndef _lxc_grid_cell_text")
assign_start = patch_source.index("\n# Inject the helpers into app.py;")
runtime_helpers = patch_source[helper_start:assign_start]
runtime_assignments = r"""
SpreadsheetApp._lxc_grid_cell_text=_lxc_grid_cell_text
SpreadsheetApp._lxc_grid_draw=_lxc_grid_draw
SpreadsheetApp._lxc_grid_refresh=_lxc_grid_refresh
SpreadsheetApp._lxc_grid_click=_lxc_grid_click
SpreadsheetApp._navigate_to_cell=_lxc_grid_navigate
SpreadsheetApp.move_selection=_lxc_grid_move
SpreadsheetApp.begin_edit=_lxc_grid_begin_edit
SpreadsheetApp._lxc_grid_finish_edit=_lxc_grid_finish_edit
SpreadsheetApp.commit_formula=_lxc_grid_commit_formula
SpreadsheetApp.clear_cell=_lxc_grid_clear
SpreadsheetApp.copy_cell=_lxc_grid_copy
SpreadsheetApp.paste_cell=_lxc_grid_paste
SpreadsheetApp.render_sheet=_lxc_grid_render_sheet
"""
tree = ast.parse(s)
app_class = next((node.name for node in tree.body
                  if isinstance(node, ast.ClassDef) and node.name == "SpreadsheetApp"), None)
if app_class is None:
    raise SystemExit("Cannot locate SpreadsheetApp class in app.py")
runtime = runtime_helpers + "\n" + runtime_assignments
runtime = runtime.replace("SpreadsheetApp", app_class)
# Force-install current helpers under unique names so legacy helpers cannot suppress this grid.
for old_name, new_name in [
    ("_lxc_grid_cell_text", "_lxc_grid_cell_text_v045"),
    ("_lxc_grid_draw", "_lxc_grid_draw_v045"),
    ("_lxc_grid_refresh", "_lxc_grid_refresh_v045"),
    ("_lxc_grid_render_sheet", "_lxc_grid_render_sheet_v045"),
    ("_lxc_grid_click", "_lxc_grid_click_v045"),
    ("_lxc_grid_navigate", "_lxc_grid_navigate_v045"),
    ("_lxc_grid_move", "_lxc_grid_move_v045"),
    ("_lxc_grid_begin_edit", "_lxc_grid_begin_edit_v045"),
    ("_lxc_grid_finish_edit", "_lxc_grid_finish_edit_v045"),
    ("_lxc_grid_commit_formula", "_lxc_grid_commit_formula_v045"),
    ("_lxc_grid_clear", "_lxc_grid_clear_v045"),
    ("_lxc_grid_copy", "_lxc_grid_copy_v045"),
    ("_lxc_grid_paste", "_lxc_grid_paste_v045"),
]:
    runtime = runtime.replace(old_name, new_name)
# Install the canvas overrides BEFORE the application startup guard.  The old
# patch appended methods after mainloop(), so the visible window kept the legacy grid.
entry = re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", s)
if entry:
    s = s[:entry.start()] + runtime + "\n\n" + s[entry.start():]
else:
    # Some source releases expose a callable main() without a module guard.
    startup = re.search(r"(?m)^main\(\)\s*$", s)
    if not startup:
        raise SystemExit("Cannot locate app startup guard; refusing to build with inactive grid overrides")
    s = s[:startup.start()] + runtime + "\n\n" + s[startup.start():]
p.write_text(s, encoding="utf-8")
print("LXC standalone canvas grid injected before application startup")