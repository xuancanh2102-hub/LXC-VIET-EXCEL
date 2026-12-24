from pathlib import Path
import re

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_TOOLBAR_FUNCTIONALITY_AUDIT_053" in s:
    raise SystemExit("Toolbar functionality patch already applied")

# Keep only commands that have a real implementation in the current Canvas UI.
# AutoFilter and Freeze Panes are workbook metadata only until the Canvas renderer
# supports interactive filter menus and frozen viewport regions.
needle = 'groups["Xem"].extend([("Freeze","Cố định",self._lxc_freeze_panes_v049)])'
if needle in s:
    s = s.replace(needle, '# AutoFilter/Freeze are deliberately not advertised until implemented in the Canvas UI.', 1)
needle2 = '''            ("⊕","Bỏ trùng",self._lxc_remove_duplicates_v049),
            ("▽","Bộ lọc",self._lxc_apply_autofilter_v049),
            ("×","Bỏ lọc",self._lxc_clear_autofilter_v049)])'''
replacement2 = '''            ("⊕","Bỏ trùng",self._lxc_remove_duplicates_v049)])'''
if needle2 in s:
    s = s.replace(needle2, replacement2, 1)

# Replace the former focus-only placeholder in the source before injecting runtime code.
old_function_command = 'groups["Công thức"]=[("ƒx","Chèn hàm",lambda:self.formula_entry.focus_set())]'
new_function_command = 'groups["Công thức"]=[("ƒx","Chèn hàm",self._lxc_function_picker_053)]'
if old_function_command in s:
    s = s.replace(old_function_command, new_function_command, 1)

anchor = re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", s)
if not anchor:
    raise SystemExit("Cannot find application startup guard")

runtime = r"""
# LXC_TOOLBAR_FUNCTIONALITY_AUDIT_053
def _lxc_function_picker_053(self):
    import tkinter as tk
    from tkinter import ttk
    if getattr(self, "wb", None) is None:
        return
    win = tk.Toplevel(self.root)
    win.title("Chèn hàm")
    win.transient(self.root)
    win.grab_set()
    win.geometry("560x430")
    win.minsize(480, 360)
    win.configure(bg="#f4f7fb")
    tk.Label(win, text="CHỌN HÀM TÍNH TOÁN", bg="#f4f7fb", fg="#164a78",
             font=("Segoe UI", 13, "bold")).pack(anchor="w", padx=18, pady=(16, 8))
    search_var = tk.StringVar()
    search = ttk.Entry(win, textvariable=search_var)
    search.pack(fill="x", padx=18, pady=(0, 10))
    body = tk.Frame(win, bg="#f4f7fb")
    body.pack(fill="both", expand=True, padx=18)
    listing = tk.Listbox(body, font=("Segoe UI", 10), activestyle="dotbox",
                         exportselection=False, height=12)
    listing.pack(side="left", fill="both", expand=True)
    scroll = ttk.Scrollbar(body, orient="vertical", command=listing.yview)
    scroll.pack(side="right", fill="y")
    listing.configure(yscrollcommand=scroll.set)
    details = tk.Label(win, text="Chọn hàm để xem mô tả và cú pháp.",
                       bg="#f4f7fb", fg="#50677c", anchor="w", justify="left",
                       wraplength=510)
    details.pack(fill="x", padx=18, pady=8)
    functions = [
        ("SUM", "Tính tổng các số", "=SUM("),
        ("AVERAGE", "Tính trung bình cộng", "=AVERAGE("),
        ("COUNT", "Đếm ô chứa số", "=COUNT("),
        ("COUNTA", "Đếm ô không trống", "=COUNTA("),
        ("MAX", "Tìm giá trị lớn nhất", "=MAX("),
        ("MIN", "Tìm giá trị nhỏ nhất", "=MIN("),
        ("IF", "Kiểm tra điều kiện", "=IF("),
        ("IFERROR", "Trả về giá trị thay thế khi lỗi", "=IFERROR("),
        ("SUMIF", "Tính tổng theo điều kiện", "=SUMIF("),
        ("SUMIFS", "Tính tổng theo nhiều điều kiện", "=SUMIFS("),
        ("COUNTIF", "Đếm theo điều kiện", "=COUNTIF("),
        ("COUNTIFS", "Đếm theo nhiều điều kiện", "=COUNTIFS("),
        ("AVERAGEIF", "Trung bình theo điều kiện", "=AVERAGEIF("),
        ("ROUND", "Làm tròn số", "=ROUND("),
        ("PRODUCT", "Nhân các số", "=PRODUCT("),
        ("MEDIAN", "Tìm trung vị", "=MEDIAN("),
        ("ABS", "Giá trị tuyệt đối", "=ABS("),
        ("SQRT", "Căn bậc hai", "=SQRT("),
        ("POWER", "Lũy thừa", "=POWER("),
        ("MOD", "Phần dư phép chia", "=MOD("),
        ("LEN", "Độ dài văn bản", "=LEN("),
        ("LEFT", "Lấy ký tự bên trái", "=LEFT("),
        ("RIGHT", "Lấy ký tự bên phải", "=RIGHT("),
        ("UPPER", "Chuyển thành chữ hoa", "=UPPER("),
        ("LOWER", "Chuyển thành chữ thường", "=LOWER("),
        ("TRIM", "Loại bỏ khoảng trắng thừa", "=TRIM("),
        ("CONCAT", "Nối chuỗi văn bản", "=CONCAT("),
        ("COUNTBLANK", "Đếm ô trống", "=COUNTBLANK("),
        ("ISBLANK", "Kiểm tra ô trống", "=ISBLANK("),
        ("ISNUMBER", "Kiểm tra dữ liệu số", "=ISNUMBER("),
        ("ISTEXT", "Kiểm tra dữ liệu văn bản", "=ISTEXT("),
        ("ISLOGICAL", "Kiểm tra TRUE/FALSE", "=ISLOGICAL("),
        ("EXACT", "So sánh văn bản chính xác", "=EXACT("),
        ("PROPER", "Viết hoa chữ cái đầu", "=PROPER("),
        ("VALUE", "Chuyển văn bản thành số", "=VALUE("),
        ("MID", "Lấy chuỗi ở giữa", "=MID("),
        ("FIND", "Tìm chuỗi phân biệt hoa thường", "=FIND("),
        ("SEARCH", "Tìm chuỗi không phân biệt hoa thường", "=SEARCH("),
        ("SUBSTITUTE", "Thay thế nội dung", "=SUBSTITUTE("),
        ("REPLACE", "Thay thế theo vị trí", "=REPLACE("),
        ("REPT", "Lặp lại văn bản", "=REPT("),
        ("LARGE", "Giá trị lớn thứ k", "=LARGE("),
        ("SMALL", "Giá trị nhỏ thứ k", "=SMALL("),
        ("SUMPRODUCT", "Tổng tích các mảng", "=SUMPRODUCT("),
        ("ROUNDUP", "Làm tròn lên", "=ROUNDUP("),
        ("ROUNDDOWN", "Làm tròn xuống", "=ROUNDDOWN("),
        ("CEILING", "Làm tròn lên bội số", "=CEILING("),
        ("FLOOR", "Làm tròn xuống bội số", "=FLOOR("),
        ("QUOTIENT", "Phần nguyên phép chia", "=QUOTIENT("),
        ("MROUND", "Làm tròn đến bội số gần nhất", "=MROUND("),
        ("VAR", "Phương sai mẫu", "=VAR("),
        ("STDEV", "Độ lệch chuẩn mẫu", "=STDEV("),
        ("VARP", "Phương sai tổng thể", "=VARP("),
        ("STDEVP", "Độ lệch chuẩn tổng thể", "=STDEVP("),
    ]
    visible = []
    def refresh(*_):
        query = search_var.get().strip().casefold()
        visible.clear()
        listing.delete(0, "end")
        for item in functions:
            if query in item[0].casefold() or query in item[1].casefold():
                visible.append(item)
                listing.insert("end", item[0] + "  —  " + item[1])
        if visible:
            listing.selection_set(0)
            show_details()
        else:
            details.configure(text="Không tìm thấy hàm phù hợp.")
    def show_details(_event=None):
        if not visible:
            return
        sel = listing.curselection()
        if not sel:
            return
        name, desc, template = visible[sel[0]]
        details.configure(text=f"{desc}. Cú pháp bắt đầu: {template} … )")
    def insert_selected(_event=None):
        if not visible or not listing.curselection():
            return
        name, desc, template = visible[listing.curselection()[0]]
        try:
            self.formula_var.set(template)
            self.formula_entry.delete(0, "end")
            self.formula_entry.insert(0, template)
            self.formula_entry.focus_set()
            self.formula_entry.icursor("end")
        except Exception:
            pass
        win.destroy()
    listing.bind("<<ListboxSelect>>", show_details)
    listing.bind("<Double-Button-1>", insert_selected)
    search_var.trace_add("write", refresh)
    actions = tk.Frame(win, bg="#f4f7fb")
    actions.pack(fill="x", padx=18, pady=(4, 14))
    ttk.Button(actions, text="Hủy", command=win.destroy).pack(side="right")
    ttk.Button(actions, text="Chèn hàm", command=insert_selected).pack(side="right", padx=8)
    refresh()
    search.focus_set()

SpreadsheetApp._lxc_function_picker_053 = _lxc_function_picker_053
"""
runtime = runtime.replace("SpreadsheetApp", "SpreadsheetApp")
s = s[:anchor.start()] + runtime + "\n\n" + s[anchor.start():]
p.write_text(s, encoding="utf-8")
print("LXC toolbar audit: function picker wired; unsupported filter/freeze controls withheld")
