"""Add searchable value filtering to the existing AutoFilter dialog."""
from pathlib import Path
import ast
import re

p = Path("app.py")
source = p.read_text(encoding="utf-8")
marker = "# LXC_AUTOFILTER_SEARCH_082"
if marker in source:
    raise SystemExit("AutoFilter search 0.8.2 is already installed")

runtime = r'''
# LXC_AUTOFILTER_SEARCH_082
def _lxc_filter_value_search_082(values, query=""):
    needle = str(query or "").strip().casefold()
    if not needle:
        return list(values)
    return [value for value in values if needle in str(value).casefold()]


def _lxc_filter_dialog_082(self):
    import tkinter as tk
    from tkinter import ttk, messagebox
    ws = self._sheet()
    bounds = getattr(self, "_lxc_selection_range_v048", None)
    if bounds:
        r1, c1, r2, c2 = map(int, bounds)
        top, bottom = sorted((r1, r2))
        left, right = sorted((c1, c2))
    else:
        cell = ws[self.selected_cell]
        top, left = cell.row, 1
        bottom, right = max(top + 1, ws.max_row), max(1, ws.max_column)
    if bottom <= top or right < left:
        messagebox.showinfo("Bộ lọc", "Chọn vùng dữ liệu có hàng tiêu đề và các hàng dữ liệu.", parent=self.root)
        return
    headers = [str(ws.cell(top, c).value or f"Cột {c}") for c in range(left, right + 1)]
    win = tk.Toplevel(self.root)
    win.title("Bộ lọc dữ liệu")
    win.transient(self.root)
    win.grab_set()
    win.geometry("460x520")
    win.minsize(380, 420)
    ttk.Label(win, text="Chọn cột và giá trị cần hiển thị", font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=14, pady=(14, 8))
    col_var = tk.StringVar(value=headers[0])
    combo = ttk.Combobox(win, textvariable=col_var, values=headers, state="readonly")
    combo.pack(fill="x", padx=14, pady=4)
    ttk.Label(win, text="Tìm nhanh giá trị (không phân biệt hoa/thường)").pack(anchor="w", padx=14, pady=(8, 2))
    search_var = tk.StringVar(value="")
    search_entry = ttk.Entry(win, textvariable=search_var)
    search_entry.pack(fill="x", padx=14, pady=3)
    listing = tk.Listbox(win, selectmode="extended", exportselection=False)
    listing.pack(fill="both", expand=True, padx=14, pady=8)
    values, visible_values = [], []
    def render_values(*_):
        visible_values[:] = _lxc_filter_value_search_082(values, search_var.get())
        listing.delete(0, "end")
        for value in visible_values:
            listing.insert("end", value if value != "" else "(Trống)")
    def refill(*_):
        values.clear()
        idx = headers.index(col_var.get())
        col = left + idx
        for row in range(top + 1, bottom + 1):
            value = ws.cell(row, col).value
            text = "" if value is None else str(value)
            if text not in values:
                values.append(text)
        values.sort(key=lambda value: value.casefold())
        render_values()
    combo.bind("<<ComboboxSelected>>", refill)
    search_var.trace_add("write", render_values)
    refill()
    actions = ttk.Frame(win)
    actions.pack(fill="x", padx=14, pady=10)
    def apply():
        chosen = [visible_values[i] for i in listing.curselection()]
        try:
            hidden = self._lxc_filter_apply_061(
                top, bottom, left, right, left + headers.index(col_var.get()), chosen
            )
            win.destroy()
            try:
                self.status.config(text=f"Bộ lọc đã áp dụng; {hidden} hàng được ẩn.")
            except Exception:
                pass
        except Exception as exc:
            messagebox.showerror("Bộ lọc", str(exc), parent=win)
    ttk.Button(actions, text="Chọn tất cả", command=lambda: listing.selection_set(0, "end")).pack(side="left")
    ttk.Button(actions, text="Bỏ chọn", command=lambda: listing.selection_clear(0, "end")).pack(side="left", padx=6)
    ttk.Button(actions, text="Áp dụng", command=apply).pack(side="right")
    ttk.Button(actions, text="Đóng", command=win.destroy).pack(side="right", padx=6)
    search_entry.focus_set()
    return win


SpreadsheetApp._lxc_filter_value_search_082 = staticmethod(_lxc_filter_value_search_082)
SpreadsheetApp._lxc_filter_dialog_082 = _lxc_filter_dialog_082
SpreadsheetApp._lxc_filter_dialog_061 = _lxc_filter_dialog_082
'''
anchor = re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", source)
if not anchor:
    raise SystemExit("Application startup guard not found")
candidate = source[:anchor.start()] + runtime + "\n\n" + source[anchor.start():]
ast.parse(candidate)
p.write_text(candidate, encoding="utf-8")
print("Searchable AutoFilter dialog 0.8.2 installed")
