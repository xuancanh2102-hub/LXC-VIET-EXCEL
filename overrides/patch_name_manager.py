from pathlib import Path
import ast, re

p=Path("app.py")
source=p.read_text(encoding="utf-8")
marker="# LXC_NAME_MANAGER_056"
if marker in source:
    raise SystemExit("Name Manager patch already applied")
anchor=re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:",source)
if not anchor:
    raise SystemExit("Cannot locate app startup guard")
runtime = r'''# LXC_NAME_MANAGER_056
import re as _lxc_nm_re
from openpyxl.workbook.defined_name import DefinedName as _LXC_DefinedName

def _lxc_nm_validate_056(name):
    name=str(name or "").strip()
    if not name or not _lxc_nm_re.fullmatch(r"[A-Za-z_\\][A-Za-z0-9_.\\]*",name):
        raise ValueError("Tên phải bắt đầu bằng chữ cái, dấu gạch dưới hoặc dấu gạch chéo ngược; không chứa dấu cách.")
    if name.casefold().startswith("_xlnm."):
        raise ValueError("Tên bắt đầu bằng _xlnm. được dành riêng cho Excel.")
    from openpyxl.utils.cell import coordinate_from_string
    try: coordinate_from_string(name)
    except Exception: pass
    else: raise ValueError("Tên không được trùng địa chỉ ô.")
    if name.upper() in {"R","C"}: raise ValueError("R và C là tên dành riêng.")
    return name

def _lxc_nm_collection_056(self,scope):
    if scope=="Workbook": return self.wb.defined_names
    if scope not in self.wb.sheetnames: raise ValueError("Trang tính không tồn tại.")
    return self.wb[scope].defined_names

def _lxc_nm_add_056(self,name,refers_to,scope="Workbook",replace=False):
    name=_lxc_nm_validate_056(name)
    refers_to=str(refers_to or "").strip()
    if not refers_to: raise ValueError("Tham chiếu không được để trống.")
    if refers_to.startswith("="): refers_to=refers_to[1:]
    if "\n" in refers_to or "\r" in refers_to: raise ValueError("Tham chiếu không hợp lệ.")
    collection=_lxc_nm_collection_056(self,scope)
    existing=next((key for key in collection.keys() if key.casefold()==name.casefold()),None)
    if existing and not replace: raise ValueError("Tên đã tồn tại trong phạm vi đã chọn.")
    if existing: del collection[existing]
    collection.add(_LXC_DefinedName(name,attr_text=refers_to))
    self._dirty=True
    return name

def _lxc_nm_delete_056(self,name,scope="Workbook"):
    collection=_lxc_nm_collection_056(self,scope)
    existing=next((key for key in collection.keys() if key.casefold()==str(name).casefold()),None)
    if not existing: raise KeyError("Không tìm thấy tên trong phạm vi đã chọn.")
    del collection[existing]
    self._dirty=True

def _lxc_name_manager_056(self):
    import tkinter as tk
    from tkinter import ttk,messagebox
    win=tk.Toplevel(self.root); win.title("Name Manager — Quản lý vùng tên")
    win.transient(self.root); win.geometry("760x470"); win.minsize(620,380)
    cols=("name","scope","refers")
    tree=ttk.Treeview(win,columns=cols,show="headings",height=11)
    for col,label,width in (("name","Tên",150),("scope","Phạm vi",130),("refers","Tham chiếu",390)):
        tree.heading(col,text=label); tree.column(col,width=width,anchor="w")
    tree.pack(fill="both",expand=True,padx=12,pady=(12,8))
    form=ttk.Frame(win); form.pack(fill="x",padx=12,pady=4)
    name_var=tk.StringVar(); scope_var=tk.StringVar(value="Workbook"); ref_var=tk.StringVar()
    ttk.Label(form,text="Tên").grid(row=0,column=0,sticky="w")
    name_entry=ttk.Entry(form,textvariable=name_var,width=22); name_entry.grid(row=1,column=0,sticky="ew",padx=(0,8))
    ttk.Label(form,text="Phạm vi").grid(row=0,column=1,sticky="w")
    scope_box=ttk.Combobox(form,textvariable=scope_var,state="readonly",values=("Workbook",)+tuple(self.wb.sheetnames),width=18)
    scope_box.grid(row=1,column=1,sticky="ew",padx=(0,8))
    ttk.Label(form,text="Tham chiếu (ví dụ Sheet1!$A$1:$A$10)").grid(row=0,column=2,sticky="w")
    ttk.Entry(form,textvariable=ref_var).grid(row=1,column=2,sticky="ew")
    form.columnconfigure(2,weight=1); selected={"key":None}
    def refresh():
        tree.delete(*tree.get_children())
        for key,item in self.wb.defined_names.items(): tree.insert("","end",values=(key,"Workbook",item.attr_text or ""))
        for ws in self.wb.worksheets:
            for key,item in ws.defined_names.items(): tree.insert("","end",values=(key,ws.title,item.attr_text or ""))
    def choose(_event=None):
        item=tree.focus()
        if item:
            name,scope,ref=tree.item(item,"values")
            name_var.set(name); scope_var.set(scope); ref_var.set(ref); selected["key"]=(name,scope)
    def save_name():
        try:
            new_name=_lxc_nm_validate_056(name_var.get())
            new_scope=scope_var.get()
            new_ref=str(ref_var.get() or "").strip()
            if not new_ref: raise ValueError("Tham chiếu không được để trống.")
            old=selected["key"]
            same=bool(old and old[0].casefold()==new_name.casefold() and old[1]==new_scope)
            _lxc_nm_add_056(self,new_name,new_ref,new_scope,replace=same)
            if old and not same: _lxc_nm_delete_056(self,*old)
            selected["key"]=None; refresh(); self.status.config(text="Đã lưu vùng tên.")
        except Exception as exc: messagebox.showerror("Name Manager",str(exc),parent=win)
    def delete_name():
        item=tree.focus()
        if not item: return
        name,scope,_=tree.item(item,"values")
        try:
            _lxc_nm_delete_056(self,name,scope); selected["key"]=None
            name_var.set(""); ref_var.set(""); refresh(); self.status.config(text="Đã xóa vùng tên.")
        except Exception as exc: messagebox.showerror("Name Manager",str(exc),parent=win)
    tree.bind("<<TreeviewSelect>>",choose)
    buttons=ttk.Frame(win); buttons.pack(fill="x",padx=12,pady=(4,12))
    ttk.Button(buttons,text="Thêm / Cập nhật",command=save_name).pack(side="left")
    ttk.Button(buttons,text="Xóa",command=delete_name).pack(side="left",padx=6)
    ttk.Button(buttons,text="Đóng",command=win.destroy).pack(side="right")
    refresh(); name_entry.focus_set()
    return win

SpreadsheetApp._lxc_nm_add_056=_lxc_nm_add_056
SpreadsheetApp._lxc_nm_delete_056=_lxc_nm_delete_056
SpreadsheetApp.name_manager=_lxc_name_manager_056
SpreadsheetApp._lxc_nm_validate_056=staticmethod(_lxc_nm_validate_056)
SpreadsheetApp._lxc_original_refresh_menus_056=SpreadsheetApp._refresh_menus
def _lxc_nm_ensure_menu_056(menu,command):
    label="Name Manager / Quản lý vùng tên"
    try:
        last=menu.index("end")
        if last is not None:
            for index in range(int(last)+1):
                if menu.entrycget(index,"label")==label:
                    return False
    except Exception:
        # Some lightweight test doubles do not expose menu introspection.
        # In production, Tk Menu supports index/entrycget.
        pass
    menu.add_separator()
    menu.add_command(label=label,command=command)
    return True

def _lxc_refresh_menus_056(self):
    result=self._lxc_original_refresh_menus_056()
    _lxc_nm_ensure_menu_056(self.edit_menu,self.name_manager)
    return result
SpreadsheetApp._lxc_nm_ensure_menu_056=staticmethod(_lxc_nm_ensure_menu_056)
SpreadsheetApp._refresh_menus=_lxc_refresh_menus_056
'''
candidate=source[:anchor.start()]+runtime+"\n\n"+source[anchor.start():]
ast.parse(candidate)
p.write_text(candidate,encoding="utf-8")
print("Applied Name Manager patch 0.5.6")
