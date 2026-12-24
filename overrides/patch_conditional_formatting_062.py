from pathlib import Path
import ast

p=Path("app.py")
s=p.read_text(encoding="utf-8")
if "LXC_CONDITIONAL_FORMATTING_062" in s:
    raise SystemExit("Conditional formatting patch already applied")
anchor=s.find("if __name__")
if anchor < 0:
    raise SystemExit("Cannot locate application startup guard")

runtime=r'''
# LXC_CONDITIONAL_FORMATTING_062
def _lxc_cf_matches_062(value, operator, formula):
    op=str(operator)
    raw=str(formula[0] if isinstance(formula,(list,tuple)) else formula)
    try:
        left=float(value); right=float(raw)
        numeric=True
    except Exception:
        left=str(value if value is not None else "").casefold()
        right=raw.casefold()
        numeric=False
    if op=="between":
        try: return float(formula[0]) <= float(value) <= float(formula[1])
        except Exception: return False
    if op=="notBetween":
        try: return not (float(formula[0]) <= float(value) <= float(formula[1]))
        except Exception: return False
    if op=="equal": return left==right
    if op=="notEqual": return left!=right
    if op=="greaterThan": return left>right
    if op=="greaterThanOrEqual": return left>=right
    if op=="lessThan": return left<right
    if op=="lessThanOrEqual": return left<=right
    return False

def _lxc_cf_add_rule_062(self, cell_range, operator, formula, fill_color, font_color=None):
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import PatternFill, Font
    from openpyxl.utils.cell import range_boundaries
    from copy import copy
    ws=self._sheet()
    ref=str(cell_range).replace("$","").upper()
    min_col,min_row,max_col,max_row=range_boundaries(ref)
    if not min_col or not min_row or max_col<min_col or max_row<min_row:
        raise ValueError("Vùng áp dụng không hợp lệ.")
    allowed={"equal","notEqual","greaterThan","greaterThanOrEqual","lessThan","lessThanOrEqual","between","notBetween"}
    if operator not in allowed: raise ValueError("Toán tử định dạng có điều kiện không hợp lệ.")
    values=list(formula) if isinstance(formula,(tuple,list)) else [formula]
    if operator in ("between","notBetween") and len(values)!=2:
        raise ValueError("Điều kiện nằm trong/ngoài khoảng cần hai giá trị.")
    if operator not in ("between","notBetween") and len(values)!=1:
        raise ValueError("Điều kiện cần một giá trị.")
    for v in values:
        if v is None or str(v).strip()=="": raise ValueError("Giá trị điều kiện không được để trống.")
    fill=str(fill_color).lstrip("#").upper()
    if len(fill)!=6 or any(ch not in "0123456789ABCDEF" for ch in fill):
        raise ValueError("Màu nền phải là mã HEX 6 ký tự.")
    font=None
    if font_color:
        fc=str(font_color).lstrip("#").upper()
        if len(fc)!=6 or any(ch not in "0123456789ABCDEF" for ch in fc):
            raise ValueError("Màu chữ phải là mã HEX 6 ký tự.")
        font=Font(color=fc)
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    rule=CellIsRule(operator=operator,formula=[str(v) for v in values],
                    fill=PatternFill(fill_type="solid",fgColor=fill),font=font,stopIfTrue=False)
    ws.conditional_formatting.add(ref,rule)
    self._dirty=True
    try: self._lxc_grid_draw_v048()
    except Exception: pass
    try: self.status.config(text=f"Đã thêm định dạng có điều kiện cho {ref}.")
    except Exception: pass
    return rule

def _lxc_cf_clear_062(self, cell_range=None):
    ws=self._sheet()
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    if cell_range:
        target=str(cell_range).replace("$","").upper()
        # Remove every rule whose target range intersects the requested range.
        from openpyxl.utils.cell import range_boundaries
        from copy import copy
        new={}
        a=range_boundaries(target)
        for cf,rules in list(ws.conditional_formatting._cf_rules.items()):
            keep=[]
            for rule in rules:
                overlaps=False
                for item in cf.sqref.ranges:
                    b=range_boundaries(str(item))
                    overlaps=overlaps or not (a[2]<b[0] or b[2]<a[0] or a[3]<b[1] or b[3]<a[1])
                if not overlaps: keep.append(rule)
            if keep: new[cf]=keep
        ws.conditional_formatting._cf_rules=new
    else:
        ws.conditional_formatting._cf_rules.clear()
    self._dirty=True
    try: self._lxc_grid_draw_v048()
    except Exception: pass
    try: self.status.config(text="Đã xóa định dạng có điều kiện.")
    except Exception: pass
    return True

def _lxc_cf_rules_062(self):
    ws=self._sheet()
    return [(str(cf.sqref),rule.type,rule.operator,tuple(rule.formula or ()))
            for cf in ws.conditional_formatting for rule in ws.conditional_formatting[cf]]

def _lxc_cf_grid_draw_062(self):
    from copy import copy
    ws=self._sheet()
    restore=[]
    visible=None
    canvas=getattr(self,"grid_canvas",None)
    metrics=getattr(self,"_lxc_grid_metrics_v048",None)
    if canvas is not None and callable(metrics):
        try:
            cw,rh,rowhead,colhead=metrics()
            left=canvas.canvasx(0); top=canvas.canvasy(0)
            right=left+max(1,canvas.winfo_width()); bottom=top+max(1,canvas.winfo_height())
            visible=(max(1,int(max(0,left-rowhead)//cw)+1),max(1,int(max(0,top-colhead)//rh)+1),
                     int(max(0,right-rowhead)//cw)+2,int(max(0,bottom-colhead)//rh)+2)
        except Exception: visible=None
    try:
        for cf in ws.conditional_formatting:
            rules=sorted(ws.conditional_formatting[cf],key=lambda x:(x.priority or 0))
            ranges=list(cf.sqref.ranges)
            for region in ranges:
                c1,r1,c2,r2=region.min_col,region.min_row,region.max_col,region.max_row
                if visible:
                    c1=max(c1,visible[0]); r1=max(r1,visible[1]); c2=min(c2,visible[2]); r2=min(r2,visible[3])
                if c2<c1 or r2<r1: continue
                for row in ws.iter_rows(min_row=r1,max_row=r2,
                                        min_col=c1,max_col=c2):
                    for cell in row:
                        for rule in rules:
                            if rule.type!="cellIs" or not rule.dxf: continue
                            if not _lxc_cf_matches_062(cell.value,rule.operator,rule.formula or []): continue
                            restore.append((cell,copy(cell.fill),copy(cell.font),copy(cell.border),copy(cell.alignment),cell.number_format))
                            if rule.dxf.fill: cell.fill=copy(rule.dxf.fill)
                            if rule.dxf.font: cell.font=copy(rule.dxf.font)
                            if rule.dxf.border: cell.border=copy(rule.dxf.border)
                            if rule.dxf.alignment: cell.alignment=copy(rule.dxf.alignment)
                            if rule.dxf.numFmt: cell.number_format=rule.dxf.numFmt.formatCode
                            if rule.stopIfTrue: break
        return self._lxc_original_cf_grid_draw_062()
    finally:
        for cell,fill,font,border,alignment,numfmt in reversed(restore):
            cell.fill=fill; cell.font=font; cell.border=border
            cell.alignment=alignment; cell.number_format=numfmt

def _lxc_cf_dialog_062(self):
    import tkinter as tk
    from tkinter import ttk, messagebox, colorchooser
    from openpyxl.utils.cell import range_boundaries
    bounds=getattr(self,"_lxc_selection_range_v048",None)
    if bounds:
        r1,c1,r2,c2=map(int,bounds)
        from openpyxl.utils import get_column_letter
        cell_range=f"{get_column_letter(min(c1,c2))}{min(r1,r2)}:{get_column_letter(max(c1,c2))}{max(r1,r2)}"
    else: cell_range=self.selected_cell
    win=tk.Toplevel(self.root); win.title("Định dạng có điều kiện"); win.transient(self.root); win.grab_set()
    win.geometry("470x360"); win.minsize(420,330)
    body=ttk.Frame(win,padding=14); body.pack(fill="both",expand=True)
    ttk.Label(body,text="Vùng áp dụng").grid(row=0,column=0,sticky="w",pady=5)
    range_var=tk.StringVar(value=cell_range); ttk.Entry(body,textvariable=range_var,width=30).grid(row=0,column=1,sticky="ew",pady=5)
    ttk.Label(body,text="Quy tắc").grid(row=1,column=0,sticky="w",pady=5)
    operators=[("Bằng","equal"),("Khác","notEqual"),("Lớn hơn","greaterThan"),("Lớn hơn hoặc bằng","greaterThanOrEqual"),("Nhỏ hơn","lessThan"),("Nhỏ hơn hoặc bằng","lessThanOrEqual"),("Nằm trong khoảng","between"),("Ngoài khoảng","notBetween")]
    op_var=tk.StringVar(value=operators[2][0])
    combo=ttk.Combobox(body,textvariable=op_var,values=[x[0] for x in operators],state="readonly")
    combo.grid(row=1,column=1,sticky="ew",pady=5)
    ttk.Label(body,text="Giá trị").grid(row=2,column=0,sticky="w",pady=5)
    value_var=tk.StringVar(value="0"); ttk.Entry(body,textvariable=value_var).grid(row=2,column=1,sticky="ew",pady=5)
    ttk.Label(body,text="Giá trị thứ hai (khoảng)").grid(row=3,column=0,sticky="w",pady=5)
    value2_var=tk.StringVar(value="100"); ttk.Entry(body,textvariable=value2_var).grid(row=3,column=1,sticky="ew",pady=5)
    fill_var=tk.StringVar(value="#C6EFCE"); font_var=tk.StringVar(value="#006100")
    def choose(var):
        color=colorchooser.askcolor(color=var.get(),parent=win)[1]
        if color: var.set(color.upper())
    ttk.Label(body,text="Màu nền").grid(row=4,column=0,sticky="w",pady=5)
    row=ttk.Frame(body); row.grid(row=4,column=1,sticky="ew")
    ttk.Entry(row,textvariable=fill_var,width=12).pack(side="left")
    ttk.Button(row,text="Chọn màu",command=lambda:choose(fill_var)).pack(side="left",padx=6)
    ttk.Label(body,text="Màu chữ").grid(row=5,column=0,sticky="w",pady=5)
    row2=ttk.Frame(body); row2.grid(row=5,column=1,sticky="ew")
    ttk.Entry(row2,textvariable=font_var,width=12).pack(side="left")
    ttk.Button(row2,text="Chọn màu",command=lambda:choose(font_var)).pack(side="left",padx=6)
    body.columnconfigure(1,weight=1)
    def add():
        try:
            op=dict(operators)[op_var.get()]
            vals=[value_var.get(),value2_var.get()] if op in ("between","notBetween") else value_var.get()
            self._lxc_cf_add_rule_062(range_var.get(),op,vals,fill_var.get(),font_var.get())
            win.destroy()
        except Exception as exc: messagebox.showerror("Định dạng có điều kiện",str(exc),parent=win)
    buttons=ttk.Frame(body); buttons.grid(row=6,column=0,columnspan=2,sticky="ew",pady=(14,0))
    ttk.Button(buttons,text="Áp dụng",command=add).pack(side="right")
    ttk.Button(buttons,text="Đóng",command=win.destroy).pack(side="right",padx=6)
    ttk.Button(buttons,text="Xóa tất cả quy tắc",command=lambda:self._lxc_cf_clear_062()).pack(side="left")

SpreadsheetApp._lxc_cf_add_rule_062=_lxc_cf_add_rule_062
SpreadsheetApp._lxc_cf_clear_062=_lxc_cf_clear_062
SpreadsheetApp._lxc_cf_rules_062=_lxc_cf_rules_062
SpreadsheetApp._lxc_cf_dialog_062=_lxc_cf_dialog_062
SpreadsheetApp._lxc_cf_grid_draw_062=_lxc_cf_grid_draw_062
if not hasattr(SpreadsheetApp,"_lxc_grid_draw_v048"):
    SpreadsheetApp._lxc_grid_draw_v048=lambda self:None
SpreadsheetApp._lxc_cf_original_grid_draw_062=SpreadsheetApp._lxc_grid_draw_v048
SpreadsheetApp._lxc_original_cf_grid_draw_062=SpreadsheetApp._lxc_grid_draw_v048
SpreadsheetApp._lxc_grid_draw_v048=_lxc_cf_grid_draw_062
SpreadsheetApp._lxc_cf_original_init_062=SpreadsheetApp.__init__
def _lxc_cf_init_062(self,*args,**kwargs):
    SpreadsheetApp._lxc_cf_original_init_062(self,*args,**kwargs)
    groups=getattr(self,"_lxc_ribbon_commands_v049",None)
    if isinstance(groups,dict):
        data=groups.setdefault("Dữ liệu",[])
        if not any(item[1]=="Định dạng có điều kiện" for item in data):
            data.append(("▧","Định dạng có điều kiện",self._lxc_cf_dialog_062))
        if not any(item[1]=="Xóa quy tắc định dạng" for item in data):
            data.append(("×","Xóa quy tắc định dạng",lambda:self._lxc_cf_clear_062()))
        refresh=getattr(self,"_lxc_refresh_ribbon_bar_v049",None)
        if callable(refresh): refresh()
SpreadsheetApp.__init__=_lxc_cf_init_062
'''
candidate=s[:anchor]+runtime+"\n\n"+s[anchor:]
ast.parse(candidate)
p.write_text(candidate,encoding="utf-8")
print("Conditional formatting manager and preview installed")
