from pathlib import Path
import ast, re

p=Path("app.py")
s=p.read_text(encoding="utf-8")
marker="# LXC_RIBBON_ACTIONS_060"
if marker in s:
    raise SystemExit("Ribbon actions patch already applied")
anchor=s.find("if __name__")
if anchor < 0:
    raise SystemExit("Cannot locate application startup guard")

runtime=r'''
# LXC_RIBBON_ACTIONS_060
def _lxc_action_bounds_060(self):
    ws=self._sheet()
    cell=ws[self.selected_cell]
    r1,c1,r2,c2=getattr(self,"_lxc_selection_range_v048",(cell.row,cell.column,cell.row,cell.column))
    return min(r1,r2),min(c1,c2),max(r1,r2),max(c1,c2)

def _lxc_action_refresh_060(self,message):
    self._dirty=True
    try:
        if hasattr(self,"_lxc_grid_render_sheet_v048"): self._lxc_grid_render_sheet_v048()
        elif hasattr(self,"_lxc_grid_draw_v048"): self._lxc_grid_draw_v048()
        elif hasattr(self,"render_sheet"): self.render_sheet()
    except Exception: pass
    try: self.status.config(text=message)
    except Exception: pass

def _lxc_merge_cells_060(self):
    from tkinter import messagebox
    ws=self._sheet()
    r1,c1,r2,c2=_lxc_action_bounds_060(self)
    if r1==r2 and c1==c2:
        messagebox.showinfo("Gộp ô","Hãy chọn vùng gồm ít nhất hai ô.",parent=getattr(self,"root",None)); return False
    from openpyxl.utils import get_column_letter
    area=f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}"
    if any(not (r2<rng.min_row or r1>rng.max_row or c2<rng.min_col or c1>rng.max_col) for rng in ws.merged_cells.ranges):
        messagebox.showwarning("Gộp ô","Vùng chọn giao với ô đã gộp. Hãy bỏ gộp trước.",parent=getattr(self,"root",None)); return False
    # openpyxl discards non-anchor cell contents, comments and hyperlinks on merge.
    # Refuse destructive merges instead of silently losing workbook data.
    conflicts=[]
    for row in range(r1,r2+1):
        for col in range(c1,c2+1):
            if row==r1 and col==c1: continue
            cell=ws.cell(row,col)
            if cell.value is not None or cell.comment is not None or cell.hyperlink is not None:
                conflicts.append(cell.coordinate)
    if conflicts:
        messagebox.showwarning("Gộp ô","Không thể gộp vì các ô sau còn dữ liệu, chú thích hoặc liên kết: "+", ".join(conflicts[:12]),parent=getattr(self,"root",None))
        return False
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    ws.merge_cells(area)
    _lxc_action_refresh_060(self,f"Đã gộp vùng {area}.")
    return True

def _lxc_unmerge_cells_060(self):
    ws=self._sheet()
    r1,c1,r2,c2=_lxc_action_bounds_060(self)
    targets=[]
    for rng in list(ws.merged_cells.ranges):
        if not (r2<rng.min_row or r1>rng.max_row or c2<rng.min_col or c1>rng.max_col):
            targets.append(str(rng))
    if not targets:
        try:
            from tkinter import messagebox
            messagebox.showinfo("Bỏ gộp ô","Không có vùng gộp nào trong vùng chọn.",parent=getattr(self,"root",None))
        except Exception: pass
        return False
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    for area in targets: ws.unmerge_cells(area)
    _lxc_action_refresh_060(self,f"Đã bỏ gộp {len(targets)} vùng.")
    return True

def _lxc_clear_contents_060(self):
    ws=self._sheet()
    r1,c1,r2,c2=_lxc_action_bounds_060(self)
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    for row in ws.iter_rows(min_row=r1,max_row=r2,min_col=c1,max_col=c2):
        for cell in row: cell.value=None
    _lxc_action_refresh_060(self,"Đã xóa nội dung; giữ nguyên định dạng ô.")
    return True

def _lxc_clear_formats_060(self):
    from copy import copy
    from openpyxl.styles import Font, PatternFill, Border, Alignment, Protection
    ws=self._sheet()
    r1,c1,r2,c2=_lxc_action_bounds_060(self)
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    for row in ws.iter_rows(min_row=r1,max_row=r2,min_col=c1,max_col=c2):
        for cell in row:
            cell.font=copy(Font())
            cell.fill=copy(PatternFill())
            cell.border=copy(Border())
            cell.alignment=copy(Alignment())
            cell.number_format="General"
            cell.protection=copy(Protection())
    _lxc_action_refresh_060(self,"Đã xóa định dạng; giữ nguyên dữ liệu và công thức.")
    return True

def _lxc_set_row_hidden_060(self,hidden=True):
    ws=self._sheet()
    r1,c1,r2,c2=_lxc_action_bounds_060(self)
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    for row in range(r1,r2+1): ws.row_dimensions[row].hidden=bool(hidden)
    _lxc_action_refresh_060(self,("Đã ẩn" if hidden else "Đã hiện") + f" {r2-r1+1} hàng.")
    return True

def _lxc_set_column_hidden_060(self,hidden=True):
    from openpyxl.utils import get_column_letter
    ws=self._sheet()
    r1,c1,r2,c2=_lxc_action_bounds_060(self)
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    for col in range(c1,c2+1): ws.column_dimensions[get_column_letter(col)].hidden=bool(hidden)
    _lxc_action_refresh_060(self,("Đã ẩn" if hidden else "Đã hiện") + f" {c2-c1+1} cột.")
    return True

def _lxc_create_table_060(self):
    import re
    from tkinter import simpledialog, messagebox
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.utils import get_column_letter
    ws=self._sheet()
    r1,c1,r2,c2=_lxc_action_bounds_060(self)
    if r2<=r1 or c2<c1:
        messagebox.showinfo("Tạo bảng","Chọn vùng có hàng tiêu đề và ít nhất một hàng dữ liệu.",parent=getattr(self,"root",None)); return False
    headers=[ws.cell(r1,col).value for col in range(c1,c2+1)]
    if any(v is None or not str(v).strip() for v in headers):
        messagebox.showwarning("Tạo bảng","Mọi cột phải có tiêu đề. Hãy điền tiêu đề trước.",parent=getattr(self,"root",None)); return False
    normalized=[]
    for i,value in enumerate(headers,1):
        name=re.sub(r"[^A-Za-z0-9_]", "_", str(value).strip())
        if not name or name[0].isdigit(): name="Column_"+str(i)
        base=name; suffix=2
        while name.casefold() in {x.casefold() for x in normalized}:
            name=f"{base}_{suffix}"; suffix+=1
        normalized.append(name)
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    for col,name in zip(range(c1,c2+1),normalized): ws.cell(r1,col).value=name
    base="LXC_Table"
    names={t.displayName.casefold() for sh in self.wb.worksheets for t in sh.tables.values()}
    name=base; suffix=2
    while name.casefold() in names:
        name=f"{base}_{suffix}"; suffix+=1
    area=f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}"
    table=Table(displayName=name,ref=area)
    table.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showFirstColumn=False,
        showLastColumn=False,showRowStripes=True,showColumnStripes=False)
    ws.add_table(table)
    _lxc_action_refresh_060(self,f"Đã tạo bảng {name} ({area}) với bộ lọc tiêu đề XLSX.")
    return table

def _lxc_copy_format_060(self):
    from copy import copy
    cell=self._sheet()[self.selected_cell]
    self._lxc_format_painter_style_060=copy(cell._style)
    try: self.status.config(text=f"Đã sao chép định dạng từ {self.current_sheet}!{self.selected_cell}. Hãy chọn vùng đích.")
    except Exception: pass
    return True

def _lxc_apply_format_060(self):
    from copy import copy
    style=getattr(self,"_lxc_format_painter_style_060",None)
    if style is None:
        try:
            from tkinter import messagebox
            messagebox.showinfo("Sao chép định dạng","Hãy chọn ô nguồn và bấm Sao chép định dạng trước.",parent=getattr(self,"root",None))
        except Exception: pass
        return False
    ws=self._sheet()
    r1,c1,r2,c2=_lxc_action_bounds_060(self)
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    for row in ws.iter_rows(min_row=r1,max_row=r2,min_col=c1,max_col=c2):
        for cell in row: cell._style=copy(style)
    _lxc_action_refresh_060(self,f"Đã áp dụng định dạng cho vùng {ws.cell(r1,c1).coordinate}:{ws.cell(r2,c2).coordinate}.")
    return True

def _lxc_autofit_selected_column_060(self):
    fn=getattr(self,"_lxc_autofit_column_v050",None)
    if not callable(fn): return False
    col=self._sheet()[self.selected_cell].column
    result=fn(col)
    self._lxc_grid_draw_v048()
    return result

def _lxc_autofit_selected_row_060(self):
    fn=getattr(self,"_lxc_autofit_row_v050",None)
    if not callable(fn): return False
    row=self._sheet()[self.selected_cell].row
    result=fn(row)
    self._lxc_grid_draw_v048()
    return result

def _lxc_apply_number_format_060(self,kind):
    formats={"general":"General","integer":"#,##0","decimal":"#,##0.00",
        "currency":'#,##0.00 "₫"',"accounting":'_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
        "percent":"0.00%","date":"dd/mm/yyyy","time":"hh:mm:ss",
        "short_date":"dd/mm/yy","scientific":"0.00E+00","text":"@"}
    if kind not in formats: raise ValueError("Unsupported number format")
    ws=self._sheet()
    r1,c1,r2,c2=_lxc_action_bounds_060(self)
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    for row in ws.iter_rows(min_row=r1,max_row=r2,min_col=c1,max_col=c2):
        for cell in row: cell.number_format=formats[kind]
    _lxc_action_refresh_060(self,f"Đã áp dụng định dạng số: {kind}.")
    return True

def _lxc_install_actions_060(self):
    groups=getattr(self,"_lxc_ribbon_commands_v049",{})
    def add(tab,icon,label,callback):
        items=groups.setdefault(tab,[])
        if callable(callback) and not any(item[1]==label for item in items):
            items.append((icon,label,callback))
    home=groups.setdefault("Trang đầu",[])
    insert=groups.setdefault("Chèn",[])
    layout=groups.setdefault("Bố trí trang",[])
    view=groups.setdefault("Xem",[])
    for icon,label,cb in [
        ("▣","Gộp & căn giữa",getattr(self,"_lxc_merge_cells_060",None)),
        ("▢","Bỏ gộp ô",getattr(self,"_lxc_unmerge_cells_060",None)),
        ("⌫","Xóa nội dung",getattr(self,"_lxc_clear_contents_060",None)),
        ("Tx","Xóa định dạng",getattr(self,"_lxc_clear_formats_060",None)),
    ]: add("Trang đầu",icon,label,cb)
    add("Chèn","▤","Tạo bảng",getattr(self,"_lxc_create_table_060",None))
    add("Trang đầu","🖌","Sao chép định dạng",getattr(self,"_lxc_copy_format_060",None))
    add("Trang đầu","🖌","Áp dụng định dạng",getattr(self,"_lxc_apply_format_060",None))
    add("Bố trí trang","↔","Tự khớp cột",getattr(self,"_lxc_autofit_selected_column_060",None))
    add("Bố trí trang","↕","Tự khớp hàng",getattr(self,"_lxc_autofit_selected_row_060",None))
    add("Bố trí trang","⇔","Tự khớp tất cả",getattr(self,"_lxc_autofit_all_v050",None))
    for icon,label,kind in [
        ("123","Số nguyên","integer"),("0.00","Số thập phân","decimal"),
        ("₫","Tiền tệ","currency"),("%","Phần trăm","percent"),
        ("📅","Ngày ngắn","short_date"),("⌚","Thời gian","time"),
        ("E","Khoa học","scientific"),("@","Văn bản","text"),
    ]:
        add("Bố trí trang",icon,label,lambda k=kind:self._lxc_apply_number_format_060(k))
    for icon,label,cb in [
        ("↕","Ẩn hàng",lambda:self._lxc_set_row_hidden_060(True)),
        ("↕","Hiện hàng",lambda:self._lxc_set_row_hidden_060(False)),
        ("↔","Ẩn cột",lambda:self._lxc_set_column_hidden_060(True)),
        ("↔","Hiện cột",lambda:self._lxc_set_column_hidden_060(False)),
    ]: add("Xem",icon,label,cb)
    refresh=getattr(self,"_lxc_refresh_ribbon_bar_v049",None)
    if callable(refresh): refresh()

SpreadsheetApp._lxc_action_bounds_060=_lxc_action_bounds_060
SpreadsheetApp._lxc_merge_cells_060=_lxc_merge_cells_060
SpreadsheetApp._lxc_unmerge_cells_060=_lxc_unmerge_cells_060
SpreadsheetApp._lxc_clear_contents_060=_lxc_clear_contents_060
SpreadsheetApp._lxc_clear_formats_060=_lxc_clear_formats_060
SpreadsheetApp._lxc_set_row_hidden_060=_lxc_set_row_hidden_060
SpreadsheetApp._lxc_set_column_hidden_060=_lxc_set_column_hidden_060
SpreadsheetApp._lxc_create_table_060=_lxc_create_table_060
SpreadsheetApp._lxc_apply_number_format_060=_lxc_apply_number_format_060
SpreadsheetApp._lxc_copy_format_060=_lxc_copy_format_060
SpreadsheetApp._lxc_apply_format_060=_lxc_apply_format_060
SpreadsheetApp._lxc_autofit_selected_column_060=_lxc_autofit_selected_column_060
SpreadsheetApp._lxc_autofit_selected_row_060=_lxc_autofit_selected_row_060
SpreadsheetApp._lxc_original_init_actions_060=SpreadsheetApp.__init__
def _lxc_init_actions_060(self,*args,**kwargs):
    SpreadsheetApp._lxc_original_init_actions_060(self,*args,**kwargs)
    _lxc_install_actions_060(self)
SpreadsheetApp.__init__=_lxc_init_actions_060
'''
candidate=s[:anchor]+runtime+"\n\n"+s[anchor:]
ast.parse(candidate)
p.write_text(candidate,encoding="utf-8")
print("LXC ribbon actions 0.6.0 installed")
