from pathlib import Path
import ast,re

p=Path("app.py")
source=p.read_text(encoding="utf-8")
marker="# LXC_DATA_VALIDATION_MANAGER_057"
if marker in source:
    raise SystemExit("Data Validation patch already applied")
anchor=re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:",source)
if not anchor: raise SystemExit("Cannot locate app startup guard")
runtime=r'''
# LXC_DATA_VALIDATION_MANAGER_057
from openpyxl.worksheet.datavalidation import DataValidation as _LXC_DataValidation_057

def _lxc_dv_add_057(self, cell_range, validation_type, formula1, formula2=None,
                    operator=None, allow_blank=True, prompt_title="",
                    prompt="Giá trị nhập không đúng quy tắc.",
                    error_title="Dữ liệu không hợp lệ",
                    error="Vui lòng nhập giá trị hợp lệ."):
    ws=self._sheet()
    cell_range=str(cell_range or "").strip()
    if not cell_range: raise ValueError("Vùng áp dụng không được để trống.")
    if validation_type not in ("list","whole","decimal","date","textLength","custom"):
        raise ValueError("Loại kiểm soát dữ liệu không được hỗ trợ.")
    formula1=str(formula1 or "").strip()
    if not formula1: raise ValueError("Điều kiện chính không được để trống.")
    if validation_type=="list":
        if not (formula1.startswith("=") or (formula1.startswith('"') and formula1.endswith('"'))):
            raise ValueError("Danh sách phải là chuỗi dạng \\"Có,Không\\" hoặc tham chiếu bắt đầu bằng =.")
        if formula1.startswith('"') and len(formula1)>255:
            raise ValueError("Danh sách nhập trực tiếp không được vượt quá 255 ký tự; hãy dùng vùng ô làm nguồn.")
    if validation_type=="custom" and not formula1.startswith("="):
        raise ValueError("Công thức tùy chỉnh phải bắt đầu bằng dấu =.")
    if operator and operator not in ("between","notBetween","equal","notEqual","lessThan","lessThanOrEqual","greaterThan","greaterThanOrEqual"):
        raise ValueError("Toán tử so sánh không hợp lệ.")
    if validation_type in ("whole","decimal","date","textLength") and operator in ("between","notBetween") and not str(formula2 or "").strip():
        raise ValueError("Điều kiện Between cần cả giá trị giới hạn thứ hai.")
    dv=_LXC_DataValidation_057(type=validation_type,operator=operator,
        formula1=formula1,formula2=(str(formula2).strip() if formula2 is not None and str(formula2).strip() else None),
        allow_blank=bool(allow_blank))
    dv.showErrorMessage=True
    dv.errorTitle=str(error_title)[:32]
    dv.error=str(error)[:225]
    if prompt or prompt_title:
        dv.showInputMessage=True
        dv.promptTitle=str(prompt_title)[:32]
        dv.prompt=str(prompt)[:225]
    ws.add_data_validation(dv)
    dv.add(cell_range)
    self._dirty=True
    return dv

def _lxc_dv_remove_057(self, cell_range):
    ws=self._sheet()
    target=str(cell_range or "").strip()
    if not target: raise ValueError("Hãy nhập vùng cần xóa quy tắc.")
    kept=[]
    removed=0
    for dv in list(ws.data_validations.dataValidation):
        refs=str(dv.sqref)
        if target in refs.split():
            ws.data_validations.dataValidation.remove(dv)
            removed+=1
    if not removed: raise KeyError("Không tìm thấy quy tắc khớp chính xác vùng đã chọn.")
    self._dirty=True
    return removed

def _lxc_dv_manager_057(self):
    import tkinter as tk
    from tkinter import ttk,messagebox,simpledialog
    win=tk.Toplevel(self.root)
    win.title("Data Validation — Kiểm soát dữ liệu")
    win.transient(self.root); win.geometry("690x500"); win.minsize(600,430)
    ws=self._sheet()
    r1,c1,r2,c2=self._lxc_selected_bounds_054()
    from openpyxl.utils import get_column_letter
    default_range=(f"{get_column_letter(c1)}{r1}" if (r1,c1)==(r2,c2) else
        f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}")
    outer=ttk.Frame(win,padding=12); outer.pack(fill="both",expand=True)
    ttk.Label(outer,text="Vùng áp dụng (ví dụ A2:A100)").grid(row=0,column=0,sticky="w")
    range_var=tk.StringVar(value=default_range)
    ttk.Entry(outer,textvariable=range_var).grid(row=1,column=0,columnspan=2,sticky="ew",pady=(3,10))
    ttk.Label(outer,text="Loại quy tắc").grid(row=2,column=0,sticky="w")
    type_var=tk.StringVar(value="list")
    type_box=ttk.Combobox(outer,textvariable=type_var,state="readonly",
        values=("list","whole","decimal","date","textLength","custom"),width=18)
    type_box.grid(row=3,column=0,sticky="w",pady=(3,10))
    ttk.Label(outer,text="Điều kiện / Công thức").grid(row=4,column=0,sticky="w")
    f1_var=tk.StringVar(value='"Có,Không"')
    ttk.Entry(outer,textvariable=f1_var).grid(row=5,column=0,columnspan=2,sticky="ew",pady=(3,8))
    ttk.Label(outer,text="Toán tử (dùng cho số/ngày/độ dài)").grid(row=6,column=0,sticky="w")
    op_var=tk.StringVar(value="between")
    ttk.Combobox(outer,textvariable=op_var,state="readonly",
        values=("between","notBetween","equal","notEqual","lessThan","lessThanOrEqual","greaterThan","greaterThanOrEqual")).grid(row=7,column=0,sticky="w",pady=(3,8))
    ttk.Label(outer,text="Giá trị thứ hai (nếu Between)").grid(row=8,column=0,sticky="w")
    f2_var=tk.StringVar()
    ttk.Entry(outer,textvariable=f2_var).grid(row=9,column=0,columnspan=2,sticky="ew",pady=(3,8))
    blank_var=tk.BooleanVar(value=True)
    ttk.Checkbutton(outer,text="Cho phép để trống",variable=blank_var).grid(row=10,column=0,sticky="w",pady=4)
    ttk.Label(outer,text="Danh sách: nhập \\"Có,Không\\" hoặc =Sheet1!$A$1:$A$5. Công thức tùy chỉnh bắt đầu bằng =.").grid(row=11,column=0,columnspan=2,sticky="w",pady=6)
    outer.columnconfigure(0,weight=1)
    def apply_rule():
        try:
            self._lxc_dv_add_057(range_var.get(),type_var.get(),f1_var.get(),
                f2_var.get() or None, None if type_var.get() in ("list","custom") else op_var.get(),
                blank_var.get())
            self.status.config(text=f"Đã thêm quy tắc kiểm soát dữ liệu cho {range_var.get()}.")
            messagebox.showinfo("Data Validation","Đã thêm quy tắc. Quy tắc được lưu trong tệp XLSX.",parent=win)
        except Exception as exc: messagebox.showerror("Data Validation",str(exc),parent=win)
    def remove_rule():
        value=simpledialog.askstring("Xóa quy tắc","Nhập chính xác vùng áp dụng cần xóa:",initialvalue=range_var.get(),parent=win)
        if not value:return
        try:
            count=self._lxc_dv_remove_057(value)
            self.status.config(text=f"Đã xóa {count} quy tắc.")
        except Exception as exc: messagebox.showerror("Data Validation",str(exc),parent=win)
    buttons=ttk.Frame(outer); buttons.grid(row=12,column=0,columnspan=2,sticky="ew",pady=(12,0))
    ttk.Button(buttons,text="Áp dụng quy tắc",command=apply_rule).pack(side="left")
    ttk.Button(buttons,text="Xóa quy tắc theo vùng",command=remove_rule).pack(side="left",padx=6)
    ttk.Button(buttons,text="Đóng",command=win.destroy).pack(side="right")
    return win

SpreadsheetApp._lxc_dv_add_057=_lxc_dv_add_057
SpreadsheetApp._lxc_dv_remove_057=_lxc_dv_remove_057
SpreadsheetApp.data_validation_manager=_lxc_dv_manager_057
SpreadsheetApp._lxc_original_refresh_menus_057=SpreadsheetApp._refresh_menus
def _lxc_refresh_menus_057(self):
    result=self._lxc_original_refresh_menus_057()
    self.edit_menu.add_separator()
    self.edit_menu.add_command(label="Data Validation / Kiểm soát dữ liệu",command=self.data_validation_manager)
    return result
SpreadsheetApp._refresh_menus=_lxc_refresh_menus_057
'''
candidate=source[:anchor.start()]+runtime+"\n\n"+source[anchor.start():]
ast.parse(candidate)
p.write_text(candidate,encoding="utf-8")
print("Applied Data Validation Manager 0.5.7")
