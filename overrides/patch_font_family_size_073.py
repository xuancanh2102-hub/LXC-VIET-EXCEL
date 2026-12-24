from pathlib import Path
import re

p=Path("app.py")
s=p.read_text(encoding="utf-8")
anchor=re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:",s)
if not anchor: raise SystemExit("Cannot locate application startup guard")

runtime=r'''
# LXC_FONT_FAMILY_SIZE_073
def _lxc_font_selection_073(self):
    ws=self._sheet()
    cell=ws[self.selected_cell]
    r1,c1,r2,c2=getattr(self,"_lxc_selection_range_v048",(cell.row,cell.column,cell.row,cell.column))
    return ws,min(r1,r2),min(c1,c2),max(r1,r2),max(c1,c2)

def _lxc_apply_font_family_073(self,family):
    from copy import copy
    ws,r1,c1,r2,c2=_lxc_font_selection_073(self)
    family=str(family).strip()
    if not family: return False
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    for row in ws.iter_rows(min_row=r1,max_row=r2,min_col=c1,max_col=c2):
        for cell in row:
            f=copy(cell.font); f.name=family; cell.font=f
    self._dirty=True
    if hasattr(self,"_lxc_grid_draw"): self._lxc_grid_draw()
    elif hasattr(self,"render_sheet"): self.render_sheet()
    self.status.config(text=f"Đã áp dụng phông {family} cho vùng chọn.")
    return True

def _lxc_apply_font_size_073(self,size):
    from copy import copy
    size=float(size)
    if not 6<=size<=72: raise ValueError("Cỡ chữ phải từ 6 đến 72 pt.")
    ws,r1,c1,r2,c2=_lxc_font_selection_073(self)
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    for row in ws.iter_rows(min_row=r1,max_row=r2,min_col=c1,max_col=c2):
        for cell in row:
            f=copy(cell.font); f.sz=size; cell.font=f
    self._dirty=True
    if hasattr(self,"_lxc_grid_draw"): self._lxc_grid_draw()
    elif hasattr(self,"render_sheet"): self.render_sheet()
    self.status.config(text=f"Đã đổi cỡ chữ thành {size:g} pt.")
    return True

def _lxc_install_font_controls_073(self):
    import tkinter as tk
    from tkinter import ttk, font as tkfont
    page=getattr(self,"ribbon_pages",{}).get("Định dạng")
    if page is None or getattr(self,"_lxc_font_controls_ready_073",False): return
    self._lxc_font_controls_ready_073=True
    installed=sorted(set(tkfont.families(self.root)),key=str.casefold)
    preferred=[
      "Arial","Arial Narrow","Arial Unicode MS","Calibri","Cambria","Cambria Math",
      "Candara","Comic Sans MS","Consolas","Constantia","Corbel","Courier New",
      "Georgia","Impact","Lucida Console","Lucida Sans Unicode","Microsoft JhengHei",
      "Microsoft YaHei","Microsoft YaHei UI","MingLiU","NSimSun","Palatino Linotype",
      "Segoe UI","Segoe UI Symbol","SimHei","SimSun","Tahoma","Times New Roman",
      "Trebuchet MS","Verdana","等线","宋体","微软雅黑","黑体","新宋体","仿宋","楷体"
    ]
    families=sorted(set(installed).union(preferred),key=str.casefold)
    bar=tk.Frame(page,bg="#f4f8fc")
    bar.pack(side="left",fill="y",padx=5,pady=4)
    tk.Label(bar,text="Phông chữ",bg="#f4f8fc",fg="#244c70",
             font=("Segoe UI",8,"bold")).pack(anchor="w")
    current=self._sheet()[self.selected_cell].font.name or "Arial"
    self._lxc_font_family_var_073=tk.StringVar(value=current)
    family=ttk.Combobox(bar,textvariable=self._lxc_font_family_var_073,
                        values=families,width=23,state="normal")
    family.pack(anchor="w",pady=(2,4))
    family.bind("<Return>",lambda e:self._lxc_apply_font_family_073(family.get()))
    family.bind("<<ComboboxSelected>>",lambda e:self._lxc_apply_font_family_073(family.get()))
    tk.Label(bar,text="Cỡ chữ (pt)",bg="#f4f8fc",fg="#244c70",
             font=("Segoe UI",8,"bold")).pack(anchor="w")
    self._lxc_font_size_var_073=tk.StringVar(value=str(self._sheet()[self.selected_cell].font.sz or 11))
    sizes=("6","7","8","9","10","11","12","14","16","18","20","22","24","26","28","32","36","40","48","54","60","72")
    size=ttk.Combobox(bar,textvariable=self._lxc_font_size_var_073,
                      values=sizes,width=7,state="normal")
    size.pack(anchor="w",pady=(2,2))
    size.bind("<Return>",lambda e:self._lxc_apply_font_size_073(size.get()))
    size.bind("<<ComboboxSelected>>",lambda e:self._lxc_apply_font_size_073(size.get()))
    tk.Button(bar,text="Áp dụng",command=lambda:self._lxc_apply_font_size_073(size.get()),
              bg="#dceeff",fg="#174a78",relief="flat",bd=0,
              font=("Segoe UI",8,"bold"),padx=8,pady=3).pack(anchor="w",pady=(2,0))
    self._lxc_font_family_combo_073=family
    self._lxc_font_size_combo_073=size

SpreadsheetApp._lxc_apply_font_family_073=_lxc_apply_font_family_073
SpreadsheetApp._lxc_apply_font_size_073=_lxc_apply_font_size_073
SpreadsheetApp._lxc_original_init_font_073=SpreadsheetApp.__init__
def _lxc_init_font_073(self,*args,**kwargs):
    SpreadsheetApp._lxc_original_init_font_073(self,*args,**kwargs)
    _lxc_install_font_controls_073(self)
SpreadsheetApp.__init__=_lxc_init_font_073
'''
if "LXC_FONT_FAMILY_SIZE_073" in s: raise SystemExit("Font controls already patched")
s=s[:anchor.start()]+runtime+"\n\n"+s[anchor.start():]
p.write_text(s,encoding="utf-8")
print("Installed expanded font-family and font-size controls.")
