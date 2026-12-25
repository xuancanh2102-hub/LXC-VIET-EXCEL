from pathlib import Path
import ast

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_PIVOT_TABLE_077" in s:
    raise SystemExit("PivotTable patch already applied")
anchor = s.find("if __name__")
if anchor < 0:
    raise SystemExit("Cannot locate application startup guard")

runtime = r'''
# LXC_PIVOT_TABLE_077 — local PivotTable aggregation (no external runtime)
def _lxc_pivot_aggregate_077(records, row_field, value_field, aggregation="sum", column_field=None):
    """Aggregate records by row/optional column fields; returns headers and rows."""
    import math
    aggregation = str(aggregation).strip().lower()
    allowed = {"sum", "count", "average", "min", "max"}
    if aggregation not in allowed:
        raise ValueError("Phép tổng hợp không được hỗ trợ.")
    if not records:
        raise ValueError("Không có dữ liệu nguồn.")
    fields = list(records[0].keys())
    if row_field not in fields or value_field not in fields:
        raise ValueError("Không tìm thấy trường hàng hoặc trường giá trị.")
    if column_field and column_field not in fields:
        raise ValueError("Không tìm thấy trường cột.")
    row_keys = []
    col_keys = []
    buckets = {}
    for record in records:
        row_key = record.get(row_field)
        row_key = "(Trống)" if row_key in (None, "") else str(row_key)
        col_key = str(record.get(column_field) if record.get(column_field) not in (None, "") else "(Trống)") if column_field else None
        if row_key not in row_keys:
            row_keys.append(row_key)
        if column_field and col_key not in col_keys:
            col_keys.append(col_key)
        key = (row_key, col_key)
        bucket = buckets.setdefault(key, [])
        value = record.get(value_field)
        if aggregation == "count":
            if value not in (None, ""):
                bucket.append(value)
        else:
            if isinstance(value, bool):
                continue
            try:
                number = float(value)
                if math.isfinite(number):
                    bucket.append(number)
            except (TypeError, ValueError):
                continue

    def calculate(values):
        if aggregation == "count":
            return len(values)
        if not values:
            return 0 if aggregation == "sum" else None
        if aggregation == "sum":
            return sum(values)
        if aggregation == "average":
            return sum(values) / len(values)
        if aggregation == "min":
            return min(values)
        return max(values)

    def value_for(row_key, col_key=None):
        return calculate(buckets.get((row_key, col_key), []))

    headers = [row_field]
    if column_field:
        headers.extend(col_keys)
    headers.append(f"{aggregation.title()} of {value_field}")
    output = []
    for row_key in row_keys:
        row = [row_key]
        if column_field:
            row.extend(value_for(row_key, col_key) for col_key in col_keys)
        row.append(calculate([v for (rk, _), vals in buckets.items() if rk == row_key for v in vals]))
        output.append(row)
    grand = ["Tổng cộng"]
    if column_field:
        grand.extend(calculate([v for (rk, ck), vals in buckets.items() if ck == col_key for v in vals]) for col_key in col_keys)
    grand.append(calculate([v for vals in buckets.values() for v in vals]))
    output.append(grand)
    return headers, output


def _lxc_pivot_build_077(self, source_range, row_field, value_field, aggregation="sum", column_field=None, output_sheet=None):
    from openpyxl.utils.cell import range_boundaries
    from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
    ws = self._sheet()
    ref = str(source_range).replace("$", "").strip()
    min_col, min_row, max_col, max_row = range_boundaries(ref)
    if max_row <= min_row:
        raise ValueError("Vùng nguồn phải có hàng tiêu đề và ít nhất một hàng dữ liệu.")
    headers = [str(ws.cell(min_row, col).value or "").strip() for col in range(min_col, max_col + 1)]
    if any(not name for name in headers):
        raise ValueError("Tất cả cột nguồn phải có tiêu đề.")
    if len(set(headers)) != len(headers):
        raise ValueError("Tiêu đề cột nguồn không được trùng nhau.")
    records = []
    for row in range(min_row + 1, max_row + 1):
        records.append({headers[col-min_col]: ws.cell(row, col).value for col in range(min_col, max_col + 1)})
    result_headers, result_rows = _lxc_pivot_aggregate_077(records, str(row_field), str(value_field), aggregation, str(column_field) if column_field else None)
    base = str(output_sheet or "Pivot")
    base = "".join(ch for ch in base if ch not in "[]:*?/\\")[:25].strip() or "Pivot"
    name = base
    suffix = 2
    while name in self.wb.sheetnames:
        name = f"{base[:27-len(str(suffix))]}_{suffix}"
        suffix += 1
    target = self.wb.create_sheet(name)
    target.append(result_headers)
    for row in result_rows:
        target.append(row)
    header_fill = PatternFill("solid", fgColor="174A7E")
    total_fill = PatternFill("solid", fgColor="DCEAF7")
    thin = Side(style="thin", color="D7E0E8")
    for cell in target[1]:
        cell.font = Font(name="Segoe UI", bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for cell in target[target.max_row]:
        cell.font = Font(bold=True, color="17365D")
        cell.fill = total_fill
    for row in target.iter_rows():
        for cell in row:
            cell.border = Border(bottom=thin)
            if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                cell.number_format = '#,##0.00;[Red]-#,##0.00'
    target.freeze_panes = "B2"
    target.auto_filter.ref = target.dimensions
    for col_cells in target.columns:
        letter = col_cells[0].column_letter
        width = min(32, max(12, max(len(str(c.value or "")) for c in col_cells) + 2))
        target.column_dimensions[letter].width = width
    target.sheet_view.showGridLines = False
    self._dirty = True
    try:
        self.status.config(text=f"Đã tạo PivotTable '{name}' từ {len(records)} dòng dữ liệu.")
    except Exception:
        pass
    return {"sheet": name, "headers": result_headers, "rows": result_rows, "source_rows": len(records)}


def _lxc_pivot_dialog_077(self):
    import tkinter as tk
    from tkinter import ttk, messagebox
    from openpyxl.utils import get_column_letter
    ws = self._sheet()
    default_ref = f"A1:{get_column_letter(max(1, ws.max_column))}{max(2, ws.max_row)}"
    win = tk.Toplevel(self.root)
    win.title("Tạo PivotTable")
    win.transient(self.root)
    win.grab_set()
    win.geometry("500x390")
    win.minsize(440, 350)
    body = ttk.Frame(win, padding=14)
    body.pack(fill="both", expand=True)
    ttk.Label(body, text="Tổng hợp dữ liệu theo trường hàng, cột và giá trị").pack(anchor="w", pady=(0, 10))
    fields = {}
    def add_field(label, key, value, choices=None):
        row = ttk.Frame(body)
        row.pack(fill="x", pady=5)
        ttk.Label(row, text=label, width=19).pack(side="left")
        var = tk.StringVar(value=value)
        widget = ttk.Combobox(row, textvariable=var, values=choices or (), state="readonly" if choices else "normal")
        widget.pack(side="left", fill="x", expand=True)
        fields[key] = var
    ttk.Label(body, text="Vùng dữ liệu").pack(anchor="w")
    source_var = tk.StringVar(value=default_ref)
    ttk.Entry(body, textvariable=source_var).pack(fill="x", pady=(2, 8))
    headers = [str(ws.cell(1, c).value or f"Cột {c}") for c in range(1, max(1, ws.max_column)+1)]
    add_field("Trường hàng", "row", headers[0], headers)
    add_field("Trường cột (tùy chọn)", "column", "(Không dùng)", ["(Không dùng)"] + headers)
    add_field("Trường giá trị", "value", headers[-1], headers)
    add_field("Phép tổng hợp", "aggregation", "sum", ["sum", "count", "average", "min", "max"])
    ttk.Label(body, text="Kết quả được tạo thành một trang tính mới; dữ liệu nguồn không bị thay đổi.", foreground="#526579").pack(anchor="w", pady=8)
    def create():
        try:
            result = self._lxc_pivot_build_077(source_var.get(), fields["row"].get(), fields["value"].get(),
                fields["aggregation"].get(), None if fields["column"].get() == "(Không dùng)" else fields["column"].get())
            win.destroy()
            messagebox.showinfo("PivotTable", f"Đã tạo trang '{result['sheet']}' với {len(result['rows'])} dòng tổng hợp.", parent=self.root)
            try:
                if hasattr(self, "_lxc_refresh_sheet_tabs_v048"): self._lxc_refresh_sheet_tabs_v048()
            except Exception: pass
        except Exception as exc:
            messagebox.showerror("PivotTable", str(exc), parent=win)
    buttons = ttk.Frame(body)
    buttons.pack(fill="x", pady=10)
    ttk.Button(buttons, text="Tạo PivotTable", command=create).pack(side="right")
    ttk.Button(buttons, text="Đóng", command=win.destroy).pack(side="right", padx=6)


SpreadsheetApp._lxc_pivot_build_077 = _lxc_pivot_build_077
SpreadsheetApp._lxc_pivot_dialog_077 = _lxc_pivot_dialog_077
SpreadsheetApp._lxc_pivot_original_init_077 = SpreadsheetApp.__init__
def _lxc_pivot_init_077(self, *args, **kwargs):
    SpreadsheetApp._lxc_pivot_original_init_077(self, *args, **kwargs)
    groups = getattr(self, "_lxc_ribbon_commands_v049", None)
    if isinstance(groups, dict):
        data = groups.setdefault("Dữ liệu", [])
        if not any(item[1] == "Tạo PivotTable" for item in data):
            data.append(("▦", "Tạo PivotTable", self._lxc_pivot_dialog_077))
        refresh = getattr(self, "_lxc_refresh_ribbon_bar_v049", None)
        if callable(refresh):
            refresh()
SpreadsheetApp.__init__ = _lxc_pivot_init_077
'''
candidate = s[:anchor] + runtime + "\n\n" + s[anchor:]
ast.parse(candidate)
p.write_text(candidate, encoding="utf-8")
print("PivotTable 0.7.7 installed")
