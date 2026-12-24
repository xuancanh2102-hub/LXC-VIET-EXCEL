from pathlib import Path
import ast,re
p=Path("app.py");s=p.read_text(encoding="utf-8")
if "LXC_TABLE_MANAGER_068" in s:raise SystemExit("Table manager patch already applied")
anchor=s.find("if __name__")
if anchor<0:raise SystemExit("Cannot locate application startup guard")
runtime=r'''
# LXC_TABLE_MANAGER_068
def _lxc_table_list_068(self):
    ws=self._sheet()
    return [{"name":t.displayName,"ref":t.ref,
             "style":t.tableStyleInfo.name if t.tableStyleInfo else None,
             "row_stripes":t.tableStyleInfo.showRowStripes if t.tableStyleInfo else True,
             "column_stripes":t.tableStyleInfo.showColumnStripes if t.tableStyleInfo else False,
             "first_column":t.tableStyleInfo.showFirstColumn if t.tableStyleInfo else False,
             "last_column":t.tableStyleInfo.showLastColumn if t.tableStyleInfo else False}
            for t in ws.tables.values()]

def _lxc_table_set_style_068(self,name,style="TableStyleMedium2",row_stripes=True,column_stripes=False,first_column=False,last_column=False):
    from openpyxl.worksheet.table import TableStyleInfo
    ws=self._sheet()
    table=ws.tables.get(str(name))
    if table is None:raise KeyError("Không tìm thấy bảng: "+str(name))
    allowed=({f"TableStyleLight{i}" for i in range(1,22)} |
             {f"TableStyleMedium{i}" for i in range(1,29)} |
             {f"TableStyleDark{i}" for i in range(1,12)})
    if style not in allowed:raise ValueError("Kiểu bảng không hợp lệ.")
    if hasattr(self,"_lxc_history_push"):self._lxc_history_push()
    table.tableStyleInfo=TableStyleInfo(name=style,showFirstColumn=bool(first_column),
        showLastColumn=bool(last_column),showRowStripes=bool(row_stripes),showColumnStripes=bool(column_stripes))
    self._dirty=True
    try:self.status.config(text=f"Đã đổi kiểu bảng {name}: {style}.")
    except Exception:pass
    return table

def _lxc_table_rename_068(self,name,new_name):
    import re
    ws=self._sheet(); table=ws.tables.get(str(name))
    if table is None:raise KeyError("Không tìm thấy bảng: "+str(name))
    new_name=str(new_name).strip()
    if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]*",new_name):
        raise ValueError("Tên bảng phải bắt đầu bằng chữ hoặc dấu gạch dưới và không chứa khoảng trắng.")
    for sheet in self.wb.worksheets:
        if new_name in sheet.tables and not (sheet is ws and new_name==name):
            raise ValueError("Tên bảng đã tồn tại trong sổ làm việc.")
    if hasattr(self,"_lxc_history_push"):self._lxc_history_push()
    del ws.tables[name];table.name=new_name;table.displayName=new_name;ws.add_table(table)
    self._dirty=True
    return new_name

def _lxc_table_delete_068(self,name):
    ws=self._sheet()
    if name not in ws.tables:return False
    if hasattr(self,"_lxc_history_push"):self._lxc_history_push()
    del ws.tables[name];self._dirty=True
    return True

def _lxc_table_manager_dialog_068(self):
    import tkinter as tk
    from tkinter import ttk,messagebox,simpledialog
    win=tk.Toplevel(self.root);win.title("Quản lý bảng");win.transient(self.root);win.grab_set()
    win.geometry("520x420");win.minsize(450,360)
    body=ttk.Frame(win,padding=12);body.pack(fill="both",expand=True)
    listing=tk.Listbox(body,exportselection=False,height=9);listing.pack(fill="both",expand=True)
    tables=self._lxc_table_list_068()
    def refresh():
        listing.delete(0,"end")
        for item in self._lxc_table_list_068():listing.insert("end",f"{item['name']}   |   {item['ref']}   |   {item['style'] or 'Mặc định'}")
    refresh()
    style_var=tk.StringVar(value="TableStyleMedium2")
    ttk.Label(body,text="Kiểu bảng").pack(anchor="w",pady=(10,2))
    ttk.Combobox(body,textvariable=style_var,state="readonly",
      values=tuple([f"TableStyleLight{i}" for i in range(1,22)]+[f"TableStyleMedium{i}" for i in range(1,29)]+[f"TableStyleDark{i}" for i in range(1,12)])).pack(fill="x")
    stripes=tk.BooleanVar(value=True);ttk.Checkbutton(body,text="Tô sọc hàng",variable=stripes).pack(anchor="w")
    actions=ttk.Frame(body);actions.pack(fill="x",pady=10)
    def selected():
        idx=listing.curselection()
        if not idx:raise ValueError("Chọn một bảng trước.")
        return self._lxc_table_list_068()[idx[0]]["name"]
    def apply():
        try:self._lxc_table_set_style_068(selected(),style_var.get(),row_stripes=stripes.get());refresh()
        except Exception as exc:messagebox.showerror("Quản lý bảng",str(exc),parent=win)
    def rename():
        try:
            old=selected();new=simpledialog.askstring("Đổi tên bảng","Tên mới:",initialvalue=old,parent=win)
            if new:self._lxc_table_rename_068(old,new);refresh()
        except Exception as exc:messagebox.showerror("Quản lý bảng",str(exc),parent=win)
    def delete():
        try:
            name=selected()
            if messagebox.askyesno("Xóa bảng","Chỉ xóa định nghĩa bảng; dữ liệu ô sẽ được giữ nguyên. Tiếp tục?",parent=win):
                self._lxc_table_delete_068(name);refresh()
        except Exception as exc:messagebox.showerror("Quản lý bảng",str(exc),parent=win)
    ttk.Button(actions,text="Áp dụng kiểu",command=apply).pack(side="left")
    ttk.Button(actions,text="Đổi tên",command=rename).pack(side="left",padx=5)
    ttk.Button(actions,text="Xóa định nghĩa bảng",command=delete).pack(side="left")
    ttk.Button(actions,text="Đóng",command=win.destroy).pack(side="right")

SpreadsheetApp._lxc_table_list_068=_lxc_table_list_068
SpreadsheetApp._lxc_table_set_style_068=_lxc_table_set_style_068
SpreadsheetApp._lxc_table_rename_068=_lxc_table_rename_068
SpreadsheetApp._lxc_table_delete_068=_lxc_table_delete_068
SpreadsheetApp._lxc_table_manager_dialog_068=_lxc_table_manager_dialog_068
SpreadsheetApp._lxc_table_original_init_068=SpreadsheetApp.__init__
def _lxc_table_init_068(self,*args,**kwargs):
    SpreadsheetApp._lxc_table_original_init_068(self,*args,**kwargs)
    groups=getattr(self,"_lxc_ribbon_commands_v049",None)
    if isinstance(groups,dict):
        insert=groups.setdefault("Chèn",[])
        if not any(x[1]=="Quản lý bảng" for x in insert):
            insert.append(("▦","Quản lý bảng",self._lxc_table_manager_dialog_068))
        refresh=getattr(self,"_lxc_refresh_ribbon_bar_v049",None)
        if callable(refresh):refresh()
SpreadsheetApp.__init__=_lxc_table_init_068
'''
candidate=s[:anchor]+runtime+"\n\n"+s[anchor:]
ast.parse(candidate);p.write_text(candidate,encoding="utf-8")
print("Table manager installed")
