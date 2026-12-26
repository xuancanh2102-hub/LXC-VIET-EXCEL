from pathlib import Path
import ast

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_PIVOT_CHART_082" in s:
    raise SystemExit("PivotChart patch already applied")
if "LXC_PIVOT_TABLE_077" not in s or "LXC_CHART_EDITOR_063" not in s:
    raise SystemExit("PivotTable and chart editor patches must be applied first")
anchor = s.find("if __name__")
if anchor < 0:
    raise SystemExit("Cannot locate application startup guard")

runtime = r'''
# LXC_PIVOT_CHART_082 — chart a local PivotTable summary; not a native Excel PivotChart cache.
def _lxc_pivot_chart_create_082(self, sheet_name, chart_type="column", title=None, anchor="G2"):
    from openpyxl.chart import BarChart, LineChart, AreaChart, PieChart, Reference
    from openpyxl.utils import get_column_letter
    from openpyxl.utils.cell import coordinate_to_tuple
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
    from openpyxl.drawing.xdr import XDRPositiveSize2D
    from openpyxl.utils.units import cm_to_EMU

    if sheet_name not in self.wb.sheetnames:
        raise ValueError("Không tìm thấy trang PivotTable.")
    ws = self.wb[sheet_name]
    if ws.max_row < 3 or ws.max_column < 2:
        raise ValueError("PivotTable cần có tiêu đề, ít nhất một dòng dữ liệu và một cột số.")
    last_data_row = ws.max_row
    if str(ws.cell(last_data_row, 1).value or "").strip().casefold() in ("tổng cộng", "grand total"):
        last_data_row -= 1
    if last_data_row < 2:
        raise ValueError("PivotTable không có dòng dữ liệu để vẽ biểu đồ.")
    numeric_cols = []
    for col in range(2, ws.max_column + 1):
        values = [ws.cell(row, col).value for row in range(2, last_data_row + 1)]
        if any(isinstance(v, (int, float)) and not isinstance(v, bool) for v in values):
            numeric_cols.append(col)
    if not numeric_cols:
        raise ValueError("Không tìm thấy cột số liệu trong PivotTable.")
    kinds = {"column": BarChart, "bar": BarChart, "line": LineChart, "area": AreaChart, "pie": PieChart}
    kind = str(chart_type).strip().lower()
    if kind not in kinds:
        raise ValueError("Loại biểu đồ Pivot chưa được hỗ trợ.")
    if kind == "pie" and len(numeric_cols) != 1:
        raise ValueError("Biểu đồ tròn chỉ dùng được khi PivotTable có đúng một chuỗi số liệu.")
    if hasattr(self, "_lxc_history_push"):
        self._lxc_history_push()
    chart = kinds[kind]()
    if kind in ("column", "bar"):
        chart.type = "col" if kind == "column" else "bar"
        chart.grouping = "clustered"
    chart.style = 10
    chart.title = str(title or f"{sheet_name} — PivotChart")
    chart.height = 9
    chart.width = 17
    chart.legend.position = "r"
    first_col, last_col = min(numeric_cols), max(numeric_cols)
    data = Reference(ws, min_col=first_col, max_col=last_col, min_row=1, max_row=last_data_row)
    chart.add_data(data, titles_from_data=True)
    cats = Reference(ws, min_col=1, min_row=2, max_row=last_data_row)
    chart.set_categories(cats)
    try:
        row, col = coordinate_to_tuple(str(anchor).upper())
        if row < 1 or col < 1:
            raise ValueError("Vị trí biểu đồ không hợp lệ.")
    except Exception as exc:
        raise ValueError("Vị trí biểu đồ phải là địa chỉ ô hợp lệ, ví dụ G2.") from exc
    chart.anchor = OneCellAnchor(
        _from=AnchorMarker(col=col - 1, row=row - 1),
        ext=XDRPositiveSize2D(cx=cm_to_EMU(chart.width), cy=cm_to_EMU(chart.height)),
    )
    ws.add_chart(chart)
    self._dirty = True
    try:
        self.status.config(text=f"Đã tạo biểu đồ từ PivotTable '{sheet_name}'.")
    except Exception:
        pass
    return {"sheet": sheet_name, "chart_type": kind, "anchor": str(anchor).upper(), "series": len(numeric_cols), "categories": last_data_row - 1}

def _lxc_pivot_chart_dialog_082(self):
    import tkinter as tk
    from tkinter import ttk, messagebox
    win = tk.Toplevel(self.root)
    win.title("Tạo biểu đồ từ PivotTable")
    win.transient(self.root)
    win.grab_set()
    win.geometry("470x310")
    body = ttk.Frame(win, padding=14)
    body.pack(fill="both", expand=True)
    ttk.Label(body, text="Trang PivotTable").grid(row=0, column=0, sticky="w", pady=6)
    sheet_var = tk.StringVar(value=self.wb.sheetnames[-1] if self.wb.sheetnames else "")
    ttk.Combobox(body, textvariable=sheet_var, values=list(self.wb.sheetnames), state="readonly").grid(row=0, column=1, sticky="ew", pady=6)
    ttk.Label(body, text="Loại biểu đồ").grid(row=1, column=0, sticky="w", pady=6)
    kind_var = tk.StringVar(value="column")
    ttk.Combobox(body, textvariable=kind_var, values=("column", "bar", "line", "area", "pie"), state="readonly").grid(row=1, column=1, sticky="ew", pady=6)
    ttk.Label(body, text="Tiêu đề").grid(row=2, column=0, sticky="w", pady=6)
    title_var = tk.StringVar(value="PivotChart")
    ttk.Entry(body, textvariable=title_var).grid(row=2, column=1, sticky="ew", pady=6)
    ttk.Label(body, text="Vị trí đặt (ô)").grid(row=3, column=0, sticky="w", pady=6)
    anchor_var = tk.StringVar(value="G2")
    ttk.Entry(body, textvariable=anchor_var).grid(row=3, column=1, sticky="ew", pady=6)
    body.columnconfigure(1, weight=1)
    ttk.Label(body, text="Biểu đồ lấy dữ liệu từ bảng tổng hợp hiện có; không tạo PivotCache Excel.", wraplength=420).grid(row=4, column=0, columnspan=2, sticky="w", pady=12)
    def create():
        try:
            result = self._lxc_pivot_chart_create_082(sheet_var.get(), kind_var.get(), title_var.get(), anchor_var.get())
            win.destroy()
            messagebox.showinfo("PivotChart", f"Đã tạo biểu đồ với {result['series']} chuỗi và {result['categories']} danh mục.", parent=self.root)
        except Exception as exc:
            messagebox.showerror("PivotChart", str(exc), parent=win)
    buttons = ttk.Frame(body)
    buttons.grid(row=5, column=0, columnspan=2, sticky="ew")
    ttk.Button(buttons, text="Tạo biểu đồ", command=create).pack(side="right")
    ttk.Button(buttons, text="Đóng", command=win.destroy).pack(side="right", padx=6)

SpreadsheetApp._lxc_pivot_chart_create_082 = _lxc_pivot_chart_create_082
SpreadsheetApp._lxc_pivot_chart_dialog_082 = _lxc_pivot_chart_dialog_082
SpreadsheetApp._lxc_pivot_chart_original_init_082 = SpreadsheetApp.__init__
def _lxc_pivot_chart_init_082(self, *args, **kwargs):
    SpreadsheetApp._lxc_pivot_chart_original_init_082(self, *args, **kwargs)
    groups = getattr(self, "_lxc_ribbon_commands_v049", None)
    if isinstance(groups, dict):
        insert = groups.setdefault("Chèn", [])
        if not any(item[1] == "Biểu đồ Pivot" for item in insert):
            insert.append(("▥", "Biểu đồ Pivot", self._lxc_pivot_chart_dialog_082))
        refresh = getattr(self, "_lxc_refresh_ribbon_bar_v049", None)
        if callable(refresh):
            refresh()
SpreadsheetApp.__init__ = _lxc_pivot_chart_init_082
'''
candidate = s[:anchor] + runtime + "\n\n" + s[anchor:]
ast.parse(candidate)
p.write_text(candidate, encoding="utf-8")
print("PivotChart 0.8.2 installed")
