from pathlib import Path
import ast

p=Path("app.py")
s=p.read_text(encoding="utf-8")
if "LXC_INTERACTIVE_AUTOFILTER_061" in s:
    raise SystemExit("Interactive AutoFilter patch already applied")
anchor=s.find("if __name__")
if anchor < 0:
    raise SystemExit("Cannot locate application startup guard")

runtime=r'''
# LXC_INTERACTIVE_AUTOFILTER_061
def _lxc_filter_apply_061(self, start_row, end_row, start_col, end_col, filter_col, selected_values):
    from openpyxl.worksheet.filters import FilterColumn, Filters
    from openpyxl.utils import get_column_letter
    ws=self._sheet()
    start_row,end_row=sorted((int(start_row),int(end_row)))
    start_col,end_col=sorted((int(start_col),int(end_col)))
    filter_col=int(filter_col)
    if not (start_row < end_row and start_col <= filter_col <= end_col):
        raise ValueError("Vùng lọc phải có hàng tiêu đề và ít nhất một hàng dữ liệu.")
    if not selected_values:
        raise ValueError("Hãy chọn ít nhất một giá trị để lọc.")
    region=(start_row,end_row,start_col,end_col)
    old_ws=getattr(self,"_lxc_filter_ws_061",None)
    old_region=getattr(self,"_lxc_filter_region_061",None)
    if old_ws is not ws or old_region!=region:
        if old_ws is not None:
            self._lxc_filter_restore_061()
            # Restore the prior native AutoFilter metadata rather than
            # destroying filters that existed before the interactive session.
            old_ws.auto_filter= getattr(self,"_lxc_filter_original_autofilter_061",None) or old_ws.auto_filter
        self._lxc_filter_ws_061=ws
        self._lxc_filter_region_061=region
        from copy import deepcopy
        self._lxc_filter_original_autofilter_061=deepcopy(ws.auto_filter)
        self._lxc_filter_original_hidden_061={
            row:bool(ws.row_dimensions[row].hidden) for row in range(start_row+1,end_row+1)
        }
        self._lxc_filter_criteria_061={}
    criteria=getattr(self,"_lxc_filter_criteria_061",{})
    criteria[filter_col]={str(v) for v in selected_values}
    self._lxc_filter_criteria_061=criteria
    hidden_by_filter=0
    for row in range(start_row+1,end_row+1):
        matches=all(str(ws.cell(row,col).value if ws.cell(row,col).value is not None else "") in wanted
                    for col,wanted in criteria.items())
        original_hidden=self._lxc_filter_original_hidden_061.get(row,False)
        ws.row_dimensions[row].hidden=bool(original_hidden or not matches)
        if not original_hidden and not matches:
            hidden_by_filter+=1
    ws.auto_filter.ref=f"{get_column_letter(start_col)}{start_row}:{get_column_letter(end_col)}{end_row}"
    ws.auto_filter.filterColumn=[
        FilterColumn(colId=col-start_col,filters=Filters(filter=sorted(wanted)))
        for col,wanted in sorted(criteria.items())
    ]
    self._dirty=True
    try:
        if hasattr(self,"_lxc_grid_render_sheet_v048"): self._lxc_grid_render_sheet_v048()
        elif hasattr(self,"_lxc_grid_draw_v048"): self._lxc_grid_draw_v048()
    except Exception: pass
    try: self.status.config(text=f"Đã áp dụng {len(criteria)} điều kiện lọc; {hidden_by_filter} hàng bị ẩn.")
    except Exception: pass
    return hidden_by_filter

def _lxc_filter_restore_061(self):
    # Restore the exact worksheet on which the filter was applied. The active
    # sheet may have changed since then; using self._sheet() would alter the
    # wrong sheet and leave filtered rows hidden in the original one.
    ws=getattr(self,"_lxc_filter_ws_061",None)
    if ws is not None:
        for row,was_hidden in getattr(self,"_lxc_filter_original_hidden_061",{}).items():
            ws.row_dimensions[row].hidden=was_hidden
        original=getattr(self,"_lxc_filter_original_autofilter_061",None)
        if original is not None:
            from copy import deepcopy
            ws.auto_filter=deepcopy(original)
    self._lxc_filter_original_autofilter_061=None
    self._lxc_filter_ws_061=None
    self._lxc_filter_original_hidden_061={}
    self._lxc_filter_criteria_061={}
    self._lxc_filter_region_061=None
    return True

def _lxc_filter_clear_061(self):
    # Clear the worksheet that owns the active filter, even if the user has
    # switched to another sheet before pressing Clear Filter.
    ws=getattr(self,"_lxc_filter_ws_061",None) or self._sheet()
    self._lxc_filter_restore_061()
    self._dirty=True
    try:
        if hasattr(self,"_lxc_grid_render_sheet_v048"): self._lxc_grid_render_sheet_v048()
        elif hasattr(self,"_lxc_grid_draw_v048"): self._lxc_grid_draw_v048()
    except Exception: pass
    try: self.status.config(text="Đã xóa bộ lọc.")
    except Exception: pass
    return True

def _lxc_filter_search_values_061(values, query):
    """Return values matching a case-insensitive substring query."""
    needle=str(query or "").casefold().strip()
    if not needle:
        return list(values)
    return [value for value in values if needle in str(value).casefold()]

def _lxc_filter_update_selection_061(selected_values, visible_values, selected_indices):
    """Update only visible choices, preserving selections hidden by search."""
    visible=list(visible_values)
    updated=set(selected_values)
    updated.difference_update(visible)
    updated.update(visible[i] for i in selected_indices if 0 <= i < len(visible))
    return updated

def _lxc_filter_dialog_061(self):
    import tkinter as tk
    from tkinter import ttk, messagebox
    ws=self._sheet()
    bounds=getattr(self,"_lxc_selection_range_v048",None)
    if bounds:
        r1,c1,r2,c2=map(int,bounds)
        top,bottom=sorted((r1,r2)); left,right=sorted((c1,c2))
    else:
        cell=ws[self.selected_cell]
        top=cell.row; left=1
        bottom=max(top+1,ws.max_row); right=max(1,ws.max_column)
    if bottom<=top or right<left:
        messagebox.showinfo("Bộ lọc","Chọn vùng dữ liệu có hàng tiêu đề và các hàng dữ liệu.",parent=self.root); return
    headers=[str(ws.cell(top,c).value or f"Cột {c}") for c in range(left,right+1)]
    win=tk.Toplevel(self.root); win.title("Bộ lọc dữ liệu"); win.transient(self.root); win.grab_set()
    win.geometry("440x470"); win.minsize(380,400)
    tk.Label(win,text="Chọn cột và giá trị cần hiển thị",font=("Segoe UI",11,"bold")).pack(anchor="w",padx=14,pady=(14,8))
    col_var=tk.StringVar(value=headers[0])
    combo=ttk.Combobox(win,textvariable=col_var,values=headers,state="readonly")
    combo.pack(fill="x",padx=14,pady=4)
    search_var=tk.StringVar()
    ttk.Entry(win,textvariable=search_var).pack(fill="x",padx=14,pady=(6,2))
    tk.Label(win,text="Tìm nhanh giá trị (không phân biệt hoa/thường)",fg="#666").pack(anchor="w",padx=14)
    listing=tk.Listbox(win,selectmode="extended",exportselection=False)
    listing.pack(fill="both",expand=True,padx=14,pady=8)
    values=[]; visible_values=[]; selected_values=set()
    def render_values(*_):
        nonlocal visible_values
        visible_values=_lxc_filter_search_values_061(values,search_var.get())
        listing.delete(0,"end")
        for value in visible_values: listing.insert("end",value if value else "(Trống)")
        for i,value in enumerate(visible_values):
            if value in selected_values: listing.selection_set(i)
    def update_visible_selection(_event=None):
        updated=_lxc_filter_update_selection_061(
            selected_values,visible_values,listing.curselection())
        selected_values.clear()
        selected_values.update(updated)
    def refill(*_):
        values.clear()
        idx=headers.index(col_var.get()); col=left+idx
        for row in range(top+1,bottom+1):
            value=ws.cell(row,col).value
            text="" if value is None else str(value)
            if text not in values: values.append(text)
        values.sort(key=lambda x:x.casefold())
        selected_values.clear(); selected_values.update(values)
        search_var.set("")
        render_values()
    search_var.trace_add("write",render_values)
    listing.bind("<<ListboxSelect>>",update_visible_selection)
    combo.bind("<<ComboboxSelected>>",refill); refill()
    def select_all_visible():
        if visible_values: listing.selection_set(0,"end")
        update_visible_selection()
    def clear_visible_selection():
        listing.selection_clear(0,"end")
        update_visible_selection()
    actions=tk.Frame(win); actions.pack(fill="x",padx=14,pady=10)
    def apply():
        chosen=list(selected_values)
        try:
            hidden=self._lxc_filter_apply_061(top,bottom,left,right,left+headers.index(col_var.get()),chosen)
            win.destroy()
            try: self.status.config(text=f"Bộ lọc đã áp dụng; {hidden} hàng được ẩn.")
            except Exception: pass
        except Exception as exc: messagebox.showerror("Bộ lọc",str(exc),parent=win)
    ttk.Button(actions,text="Chọn tất cả",command=select_all_visible).pack(side="left")
    ttk.Button(actions,text="Bỏ chọn",command=clear_visible_selection).pack(side="left",padx=6)
    ttk.Button(actions,text="Áp dụng",command=apply).pack(side="right")
    ttk.Button(actions,text="Đóng",command=win.destroy).pack(side="right",padx=6)

SpreadsheetApp._lxc_filter_search_values_061=staticmethod(_lxc_filter_search_values_061)
SpreadsheetApp._lxc_filter_update_selection_061=staticmethod(_lxc_filter_update_selection_061)
SpreadsheetApp._lxc_filter_apply_061=_lxc_filter_apply_061
SpreadsheetApp._lxc_filter_restore_061=_lxc_filter_restore_061
SpreadsheetApp._lxc_filter_clear_061=_lxc_filter_clear_061
SpreadsheetApp._lxc_filter_dialog_061=_lxc_filter_dialog_061
SpreadsheetApp._lxc_original_init_filter_061=SpreadsheetApp.__init__
def _lxc_init_filter_061(self,*args,**kwargs):
    SpreadsheetApp._lxc_original_init_filter_061(self,*args,**kwargs)
    commands=getattr(self,"_lxc_ribbon_commands_v049",None)
    if isinstance(commands,dict):
        data=commands.setdefault("Dữ liệu",[])
        if not any(item[1]=="Bộ lọc" for item in data):
            data.extend([("▽","Bộ lọc",self._lxc_filter_dialog_061),("×","Xóa lọc",self._lxc_filter_clear_061)])
        refresh=getattr(self,"_lxc_refresh_ribbon_bar_v049",None)
        if callable(refresh): refresh()
SpreadsheetApp.__init__=_lxc_init_filter_061
'''
candidate=s[:anchor]+runtime+"\n\n"+s[anchor:]
ast.parse(candidate)
p.write_text(candidate,encoding="utf-8")
print("Interactive AutoFilter 0.6.1 installed")
