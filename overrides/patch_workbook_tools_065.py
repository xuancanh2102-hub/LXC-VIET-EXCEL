from pathlib import Path
import ast
p=Path("app.py"); s=p.read_text(encoding="utf-8")
if "LXC_WORKBOOK_TOOLS_065" in s: raise SystemExit("Workbook tools patch already applied")
anchor=s.find("if __name__")
if anchor<0: raise SystemExit("Cannot locate application startup guard")
runtime=r'''
# LXC_WORKBOOK_TOOLS_065
def _lxc_add_comment_065(self,text,author="LXC VIET EXCEL"):
    from openpyxl.comments import Comment
    cell=self._sheet()[self.selected_cell]
    if not str(text).strip(): raise ValueError("Nội dung ghi chú không được để trống.")
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    cell.comment=Comment(str(text),str(author or "LXC VIET EXCEL"))
    self._dirty=True
    try:self.status.config(text=f"Đã thêm ghi chú cho {self.selected_cell}.")
    except Exception:pass
    return cell.comment

def _lxc_remove_comment_065(self):
    cell=self._sheet()[self.selected_cell]
    if cell.comment is None:return False
    if hasattr(self,"_lxc_history_push"):self._lxc_history_push()
    cell.comment=None; self._dirty=True
    return True

def _lxc_set_hyperlink_065(self,url,display=None):
    from urllib.parse import urlsplit
    from copy import copy
    target=str(url).strip()
    parsed=urlsplit(target)
    if parsed.scheme.lower() not in ("http","https","mailto") or (parsed.scheme.lower() in ("http","https") and not parsed.netloc):
        raise ValueError("Chỉ hỗ trợ liên kết http, https hoặc mailto hợp lệ.")
    cell=self._sheet()[self.selected_cell]
    if hasattr(self,"_lxc_history_push"):self._lxc_history_push()
    if display is not None:cell.value=str(display)
    cell.hyperlink=target
    font=copy(cell.font); font.color="0563C1"; font.underline="single"; cell.font=font
    self._dirty=True
    return target

def _lxc_remove_hyperlink_065(self):
    cell=self._sheet()[self.selected_cell]
    if not cell.hyperlink:return False
    if hasattr(self,"_lxc_history_push"):self._lxc_history_push()
    cell.hyperlink=None; self._dirty=True
    return True

def _lxc_protect_sheet_065(self,password):
    from openpyxl.utils.protection import hash_password
    if not str(password):raise ValueError("Mật khẩu không được để trống.")
    ws=self._sheet()
    if hasattr(self,"_lxc_history_push"):self._lxc_history_push()
    ws.protection.set_password(str(password)); ws.protection.sheet=True
    ws.protection.selectLockedCells=True; ws.protection.selectUnlockedCells=True
    self._dirty=True
    return ws.protection.password

def _lxc_unprotect_sheet_065(self,password):
    ws=self._sheet()
    if not ws.protection.sheet:return True
    from openpyxl.utils.protection import hash_password
    if ws.protection.password != hash_password(str(password)):raise ValueError("Mật khẩu bảo vệ trang tính không đúng.")
    if hasattr(self,"_lxc_history_push"):self._lxc_history_push()
    ws.protection.sheet=False; ws.protection._password=None
    self._dirty=True
    return True

def _lxc_protect_workbook_065(self,password):
    wb=self.wb
    if wb is None:raise ValueError("Chưa mở sổ làm việc.")
    if not str(password):raise ValueError("Mật khẩu không được để trống.")
    if hasattr(self,"_lxc_history_push"):self._lxc_history_push()
    wb.security.set_workbook_password(str(password)); wb.security.lockStructure=True
    self._dirty=True
    return wb.security.workbookPassword

def _lxc_unprotect_workbook_065(self,password):
    wb=self.wb
    if wb is None:raise ValueError("Chưa mở sổ làm việc.")
    if not wb.security.lockStructure:return True
    from openpyxl.utils.protection import hash_password
    if wb.security.workbookPassword != hash_password(str(password)):raise ValueError("Mật khẩu bảo vệ cấu trúc sổ làm việc không đúng.")
    if hasattr(self,"_lxc_history_push"):self._lxc_history_push()
    wb.security.lockStructure=False; wb.security._workbook_password=None
    self._dirty=True
    return True

def _lxc_text_to_columns_065(self,delimiter=",",start_row=None,end_row=None,start_col=None):
    from copy import copy
    ws=self._sheet()
    bounds=getattr(self,"_lxc_selection_range_v048",None)
    if bounds:
        r1,c1,r2,c2=map(int,bounds)
        top,bottom=sorted((r1,r2)); left,right=sorted((c1,c2))
    else:
        cell=ws[self.selected_cell]; top=cell.row; bottom=max(cell.row,ws.max_row); left=right=cell.column
    if start_row is not None:top=int(start_row)
    if end_row is not None:bottom=int(end_row)
    if start_col is not None:left=int(start_col)
    if left<1 or top<1 or bottom<top:raise ValueError("Vùng dữ liệu không hợp lệ.")
    delimiter=str(delimiter)
    if len(delimiter)!=1:raise ValueError("Ký tự phân tách phải có đúng một ký tự.")
    from csv import reader
    output=[]
    for row in range(top,bottom+1):
        value=ws.cell(row,left).value
        parts=next(reader([str(value or "")],delimiter=delimiter,skipinitialspace=False))
        output.append(parts)
    width=max((len(x) for x in output),default=0)
    if left+width-1>16384:raise ValueError("Kết quả vượt quá giới hạn cột Excel.")
    for ri,parts in enumerate(output):
        for ci in range(1,len(parts)):
            if ws.cell(top+ri,left+ci).value is not None:
                raise ValueError(f"Tách văn bản sẽ ghi đè dữ liệu tại {ws.cell(top+ri,left+ci).coordinate}. Hãy chuyển dữ liệu hiện có trước.")
    if hasattr(self,"_lxc_history_push"):self._lxc_history_push()
    for ri,parts in enumerate(output):
        source=ws.cell(top+ri,left)
        for ci,value in enumerate(parts):
            target=ws.cell(top+ri,left+ci)
            target.value=value
            if ci>0:
                target._style=copy(source._style)
                if source.number_format:target.number_format=source.number_format
    self._dirty=True
    try:self.status.config(text=f"Đã tách {len(output)} hàng thành tối đa {width} cột.")
    except Exception:pass
    return {"rows":len(output),"columns":width}

def _lxc_trace_precedents_065(self):
    import re
    from tkinter import messagebox
    cell=self._sheet()[self.selected_cell]
    if not (isinstance(cell.value,str) and cell.value.startswith("=")):
        messagebox.showinfo("Truy vết công thức","Ô đang chọn không chứa công thức.",parent=self.root);return []
    refs=[]
    for match in re.finditer(r"(?<![A-Z0-9_])(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_ ]*))?!?\$?([A-Z]{1,3})\$?([1-9][0-9]*)",cell.value):
        sheet=match.group(1) or match.group(2)
        addr=f"{match.group(3).upper()}{match.group(4)}"
        refs.append((sheet,addr))
    refs=list(dict.fromkeys(refs))
    messagebox.showinfo("Ô tiền nhiệm",", ".join((f"{x[0]}!" if x[0] else "")+x[1] for x in refs) or "Không tìm thấy tham chiếu A1.",parent=self.root)
    return refs

def _lxc_trace_dependents_065(self):
    from tkinter import messagebox
    target=self.selected_cell.upper(); ws=self._sheet(); found=[]
    import re
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value,str) and cell.value.startswith("="):
                refs=re.findall(r"(?<![A-Z0-9_])\$?([A-Z]{1,3})\$?([1-9][0-9]*)",cell.value.upper())
                if target in {f"{c}{r}" for c,r in refs}:found.append(cell.coordinate)
    messagebox.showinfo("Ô phụ thuộc",", ".join(found) or "Không tìm thấy công thức phụ thuộc.",parent=self.root)
    return found

def _lxc_comment_dialog_065(self):
    from tkinter import simpledialog,messagebox
    text=simpledialog.askstring("Ghi chú ô",f"Nội dung ghi chú cho {self.selected_cell}:",parent=self.root)
    if text is None:return
    try:self._lxc_add_comment_065(text)
    except Exception as exc:messagebox.showerror("Ghi chú",str(exc),parent=self.root)

def _lxc_hyperlink_dialog_065(self):
    from tkinter import simpledialog,messagebox
    url=simpledialog.askstring("Chèn siêu liên kết","Địa chỉ URL (https://... hoặc mailto:...):",parent=self.root)
    if not url:return
    display=simpledialog.askstring("Chèn siêu liên kết","Nội dung hiển thị (để trống để giữ nguyên):",parent=self.root)
    try:self._lxc_set_hyperlink_065(url,display if display else None)
    except Exception as exc:messagebox.showerror("Siêu liên kết",str(exc),parent=self.root)

def _lxc_sheet_protection_dialog_065(self):
    from tkinter import simpledialog,messagebox
    ws=self._sheet()
    if ws.protection.sheet:
        password=simpledialog.askstring("Bỏ bảo vệ trang tính","Nhập mật khẩu:",show="*",parent=self.root)
        if password is None:return
        try:self._lxc_unprotect_sheet_065(password);messagebox.showinfo("Bảo vệ","Đã bỏ bảo vệ trang tính.",parent=self.root)
        except Exception as exc:messagebox.showerror("Bảo vệ",str(exc),parent=self.root)
    else:
        password=simpledialog.askstring("Bảo vệ trang tính","Đặt mật khẩu:",show="*",parent=self.root)
        if password is None:return
        confirm=simpledialog.askstring("Bảo vệ trang tính","Nhập lại mật khẩu:",show="*",parent=self.root)
        if confirm!=password:
            messagebox.showerror("Bảo vệ","Mật khẩu xác nhận không khớp.",parent=self.root);return
        self._lxc_protect_sheet_065(password)
        messagebox.showinfo("Bảo vệ","Đã bật bảo vệ trang tính. Hãy lưu tệp để giữ thiết lập.",parent=self.root)

def _lxc_workbook_protection_dialog_065(self):
    from tkinter import simpledialog,messagebox
    if self.wb.security.lockStructure:
        password=simpledialog.askstring("Bảo vệ sổ làm việc","Nhập mật khẩu để mở khóa cấu trúc:",show="*",parent=self.root)
        if password is None:return
        try:self._lxc_unprotect_workbook_065(password);messagebox.showinfo("Bảo vệ","Đã mở khóa cấu trúc sổ làm việc.",parent=self.root)
        except Exception as exc:messagebox.showerror("Bảo vệ",str(exc),parent=self.root)
    else:
        password=simpledialog.askstring("Bảo vệ sổ làm việc","Đặt mật khẩu khóa cấu trúc:",show="*",parent=self.root)
        if password is None:return
        self._lxc_protect_workbook_065(password)
        messagebox.showinfo("Bảo vệ","Đã khóa cấu trúc sổ làm việc.",parent=self.root)

def _lxc_text_to_columns_dialog_065(self):
    from tkinter import simpledialog,messagebox
    delimiter=simpledialog.askstring("Tách văn bản thành cột","Ký tự phân tách: , ; | hoặc tab",initialvalue=",",parent=self.root)
    if delimiter is None:return
    if delimiter.lower()=="tab":delimiter="\t"
    try:
        result=self._lxc_text_to_columns_065(delimiter)
        messagebox.showinfo("Tách văn bản",f"Đã tách {result['rows']} hàng thành {result['columns']} cột.",parent=self.root)
    except Exception as exc:messagebox.showerror("Tách văn bản",str(exc),parent=self.root)

SpreadsheetApp._lxc_add_comment_065=_lxc_add_comment_065
SpreadsheetApp._lxc_remove_comment_065=_lxc_remove_comment_065
SpreadsheetApp._lxc_set_hyperlink_065=_lxc_set_hyperlink_065
SpreadsheetApp._lxc_remove_hyperlink_065=_lxc_remove_hyperlink_065
SpreadsheetApp._lxc_protect_sheet_065=_lxc_protect_sheet_065
SpreadsheetApp._lxc_unprotect_sheet_065=_lxc_unprotect_sheet_065
SpreadsheetApp._lxc_protect_workbook_065=_lxc_protect_workbook_065
SpreadsheetApp._lxc_unprotect_workbook_065=_lxc_unprotect_workbook_065
SpreadsheetApp._lxc_text_to_columns_065=_lxc_text_to_columns_065
SpreadsheetApp._lxc_trace_precedents_065=_lxc_trace_precedents_065
SpreadsheetApp._lxc_trace_dependents_065=_lxc_trace_dependents_065
SpreadsheetApp._lxc_comment_dialog_065=_lxc_comment_dialog_065
SpreadsheetApp._lxc_hyperlink_dialog_065=_lxc_hyperlink_dialog_065
SpreadsheetApp._lxc_sheet_protection_dialog_065=_lxc_sheet_protection_dialog_065
SpreadsheetApp._lxc_workbook_protection_dialog_065=_lxc_workbook_protection_dialog_065
SpreadsheetApp._lxc_text_to_columns_dialog_065=_lxc_text_to_columns_dialog_065
SpreadsheetApp._lxc_tools_original_init_065=SpreadsheetApp.__init__
def _lxc_tools_init_065(self,*args,**kwargs):
    SpreadsheetApp._lxc_tools_original_init_065(self,*args,**kwargs)
    groups=getattr(self,"_lxc_ribbon_commands_v049",None)
    if isinstance(groups,dict):
        insert=groups.setdefault("Chèn",[])
        data=groups.setdefault("Dữ liệu",[])
        formulas=groups.setdefault("Công thức",[])
        for items,commands in [
          (insert,[("▤","Ghi chú ô",self._lxc_comment_dialog_065),("↗","Siêu liên kết",self._lxc_hyperlink_dialog_065)]),
          (data,[("⇥","Tách văn bản thành cột",self._lxc_text_to_columns_dialog_065),("🔒","Bảo vệ trang tính",self._lxc_sheet_protection_dialog_065),("▣","Bảo vệ sổ làm việc",self._lxc_workbook_protection_dialog_065)]),
          (formulas,[("←","Ô tiền nhiệm",self._lxc_trace_precedents_065),("→","Ô phụ thuộc",self._lxc_trace_dependents_065)])]:
            for item in commands:
                if not any(x[1]==item[1] for x in items):items.append(item)
        refresh=getattr(self,"_lxc_refresh_ribbon_bar_v049",None)
        if callable(refresh):refresh()
SpreadsheetApp.__init__=_lxc_tools_init_065
'''
candidate=s[:anchor]+runtime+"\n\n"+s[anchor:]
ast.parse(candidate); p.write_text(candidate,encoding="utf-8")
print("Workbook tools installed")
