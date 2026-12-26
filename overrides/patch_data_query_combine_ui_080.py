from pathlib import Path
import ast

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_QUERY_COMBINE_UI_080" in s:
    print("LXC Query combine UI already present.")
    raise SystemExit(0)
if "LXC_DATA_QUERY_079" not in s:
    raise SystemExit("Query Studio 0.7.9 must be applied before combine UI 0.8.0.")
anchor = s.find("if __name__")
if anchor < 0:
    raise SystemExit("Cannot locate application startup guard")

runtime = r'''
# LXC_QUERY_COMBINE_UI_080 — user-facing Append / Merge dialog for Query Studio.
def _lxc_query_combine_dialog_080(self):
    import tkinter as tk
    from tkinter import ttk, messagebox
    from openpyxl.utils import get_column_letter

    sheets = [name for name in self.wb.sheetnames if name != "_LXC_QUERY_DEFS"]
    if not sheets:
        messagebox.showwarning("LXC Query", "Workbook chưa có trang dữ liệu.", parent=self.root)
        return

    win = tk.Toplevel(self.root)
    win.title("LXC Query Studio — Nối / Gộp bảng")
    win.transient(self.root)
    win.grab_set()
    win.geometry("620x500")
    win.minsize(540, 440)
    body = ttk.Frame(win, padding=16)
    body.pack(fill="both", expand=True)
    ttk.Label(body, text="Nối thêm dòng hoặc gộp hai bảng theo khóa chung.",
              wraplength=570).pack(anchor="w", pady=(0, 12))
    fields = {}

    def field(label, key, value="", choices=None):
        row = ttk.Frame(body)
        row.pack(fill="x", pady=5)
        ttk.Label(row, text=label, width=24).pack(side="left")
        var = tk.StringVar(value=value)
        fields[key] = var
        if choices is None:
            widget = ttk.Entry(row, textvariable=var)
        else:
            widget = ttk.Combobox(row, textvariable=var, values=choices,
                                  state="readonly")
        widget.pack(side="left", fill="x", expand=True)
        return widget

    current = getattr(self, "current_sheet", self.wb.active.title)
    if current not in sheets:
        current = sheets[0]

    field("Thao tác", "operation", "append",
          ["append", "merge"])
    field("Bảng 1 — trang", "left_sheet", current, sheets)
    field("Bảng 1 — vùng", "left_range",
          f"A1:{get_column_letter(max(1, self.wb[current].max_column))}{max(2, self.wb[current].max_row)}")
    field("Bảng 2 — trang", "right_sheet", sheets[1] if len(sheets) > 1 else current, sheets)
    right = fields["right_sheet"].get()
    field("Bảng 2 — vùng", "right_range",
          f"A1:{get_column_letter(max(1, self.wb[right].max_column))}{max(2, self.wb[right].max_row)}")
    field("Khóa gộp (nhiều cột, cách dấu phẩy)", "keys", "")
    field("Kiểu gộp", "join_kind", "inner",
          ["inner", "left", "right", "full"])
    field("Tên trang kết quả", "output_sheet", "Combined")

    ttk.Label(body,
              text="Append: ghép các dòng và tự căn cột theo tên. Merge: ghép theo khóa; hỗ trợ Inner, Left, Right, Full. Dữ liệu nguồn không bị sửa.",
              wraplength=570).pack(anchor="w", pady=12)

    def run():
        try:
            operation = fields["operation"].get().strip().lower()
            left_sheet = fields["left_sheet"].get()
            right_sheet = fields["right_sheet"].get()
            if left_sheet not in self.wb.sheetnames or right_sheet not in self.wb.sheetnames:
                raise ValueError("Hãy chọn hai trang nguồn đang tồn tại.")
            if left_sheet == "_LXC_QUERY_DEFS" or right_sheet == "_LXC_QUERY_DEFS":
                raise ValueError("Không thể dùng trang quản lý truy vấn làm dữ liệu nguồn.")
            keys = [x.strip() for x in fields["keys"].get().split(",") if x.strip()]
            if operation == "merge" and not keys:
                raise ValueError("Merge cần ít nhất một cột khóa chung.")
            result = self._lxc_query_combine_079(
                operation,
                fields["left_range"].get().strip(),
                fields["right_range"].get().strip(),
                output_sheet=fields["output_sheet"].get().strip() or "Combined",
                left_sheet=left_sheet,
                right_sheet=right_sheet,
                keys=keys,
                join_kind=fields["join_kind"].get().strip().lower(),
            )
            messagebox.showinfo(
                "LXC Query",
                f"Đã tạo trang '{result['sheet']}' với {result['stats']['output_rows']} dòng.",
                parent=self.root,
            )
            win.destroy()
        except Exception as exc:
            messagebox.showerror("LXC Query", str(exc), parent=win)

    buttons = ttk.Frame(body)
    buttons.pack(fill="x", pady=(10, 0))
    ttk.Button(buttons, text="Thực hiện", command=run).pack(side="right")
    ttk.Button(buttons, text="Đóng", command=win.destroy).pack(side="right", padx=8)


SpreadsheetApp._lxc_query_combine_dialog_080 = _lxc_query_combine_dialog_080
SpreadsheetApp._lxc_query_combine_original_init_080 = SpreadsheetApp.__init__
def _lxc_query_combine_init_080(self, *args, **kwargs):
    SpreadsheetApp._lxc_query_combine_original_init_080(self, *args, **kwargs)
    groups = getattr(self, "_lxc_ribbon_commands_v049", None)
    if isinstance(groups, dict):
        data = groups.setdefault("Dữ liệu", [])
        if not any(item[1] == "Nối / Gộp bảng" for item in data):
            data.append(("⇄", "Nối / Gộp bảng", self._lxc_query_combine_dialog_080))
        refresh = getattr(self, "_lxc_refresh_ribbon_bar_v049", None)
        if callable(refresh):
            refresh()
SpreadsheetApp.__init__ = _lxc_query_combine_init_080
'''
candidate = s[:anchor] + runtime + "\n\n" + s[anchor:]
ast.parse(candidate)
p.write_text(candidate, encoding="utf-8")
print("LXC Query Append/Merge UI 0.8.0 installed")
