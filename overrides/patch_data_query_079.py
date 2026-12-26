from pathlib import Path
import ast

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_DATA_QUERY_079" in s:
    print("LXC Query Studio already present.")
    raise SystemExit(0)
anchor = s.find("if __name__")
if anchor < 0:
    raise SystemExit("Cannot locate application startup guard")

runtime = r'''
# LXC_DATA_QUERY_079 — offline, repeatable table transformations (Power Query-style subset)
def _lxc_query_transform_079(headers, rows, spec):
    import math
    headers = [str(h).strip() for h in headers]
    if not headers or any(not h for h in headers):
        raise ValueError("Dữ liệu phải có hàng tiêu đề đầy đủ.")
    if len(set(headers)) != len(headers):
        raise ValueError("Tên cột bị trùng; hãy đổi tên cột trước khi truy vấn.")
    spec = dict(spec or {})
    data = [dict(zip(headers, row)) for row in rows]

    filt = spec.get("filter") or {}
    field = filt.get("field")
    op = str(filt.get("op", "equals")).lower()
    expected = filt.get("value", "")
    if field:
        if field not in headers:
            raise ValueError("Không tìm thấy cột lọc: " + str(field))
        allowed = {"equals", "not_equals", "contains", "not_contains", "starts", "ends",
                   "greater", "greater_equal", "less", "less_equal", "is_empty", "not_empty"}
        if op not in allowed:
            raise ValueError("Phép lọc không được hỗ trợ: " + op)
        def matches(value):
            if op == "is_empty":
                return value is None or str(value).strip() == ""
            if op == "not_empty":
                return value is not None and str(value).strip() != ""
            left, right = value, expected
            if op in {"greater", "greater_equal", "less", "less_equal"}:
                try:
                    left, right = float(left), float(right)
                    if not math.isfinite(left) or not math.isfinite(right):
                        return False
                except (TypeError, ValueError):
                    return False
                return {"greater": left > right, "greater_equal": left >= right,
                        "less": left < right, "less_equal": left <= right}[op]
            a = "" if left is None else str(left).casefold()
            b = "" if right is None else str(right).casefold()
            return {"equals": a == b, "not_equals": a != b, "contains": b in a,
                    "not_contains": b not in a, "starts": a.startswith(b),
                    "ends": a.endswith(b)}[op]
        data = [record for record in data if matches(record.get(field))]

    dedupe_fields = spec.get("dedupe") or []
    if isinstance(dedupe_fields, str):
        dedupe_fields = [x.strip() for x in dedupe_fields.split(",") if x.strip()]
    for name in dedupe_fields:
        if name not in headers:
            raise ValueError("Không tìm thấy cột loại trùng: " + str(name))
    if dedupe_fields:
        seen = set()
        unique = []
        for record in data:
            key = tuple(str(record.get(name, "")) for name in dedupe_fields)
            if key not in seen:
                seen.add(key)
                unique.append(record)
        data = unique

    sort_field = spec.get("sort_field")
    if sort_field:
        if sort_field not in headers:
            raise ValueError("Không tìm thấy cột sắp xếp: " + str(sort_field))
        reverse = str(spec.get("sort_order", "asc")).lower() == "desc"
        def sort_key(record):
            value = record.get(sort_field)
            if value is None or value == "":
                return (1, 0, "")
            try:
                number = float(value)
                if math.isfinite(number):
                    return (0, 0, number)
            except (TypeError, ValueError):
                pass
            return (0, 1, str(value).casefold())
        data.sort(key=sort_key, reverse=reverse)

    group_field = spec.get("group_by")
    value_field = spec.get("value_field")
    aggregation = str(spec.get("aggregation", "sum")).lower()
    if group_field:
        if group_field not in headers or value_field not in headers:
            raise ValueError("Cần chọn đúng cột nhóm và cột giá trị.")
        if aggregation not in {"sum", "count", "average", "min", "max"}:
            raise ValueError("Phép tổng hợp không hợp lệ.")
        groups = {}
        order = []
        for record in data:
            key = record.get(group_field)
            key = "(Trống)" if key is None or key == "" else key
            if key not in groups:
                groups[key] = []
                order.append(key)
            value = record.get(value_field)
            if aggregation == "count":
                if value is not None and str(value).strip() != "":
                    groups[key].append(value)
            else:
                try:
                    number = float(value)
                    if math.isfinite(number):
                        groups[key].append(number)
                except (TypeError, ValueError):
                    pass
        def aggregate(values):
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
        out_headers = [group_field, aggregation.title() + " of " + value_field]
        out_rows = [[key, aggregate(groups[key])] for key in order]
        return out_headers, out_rows, {"input_rows": len(rows), "output_rows": len(out_rows),
                                      "filtered_rows": len(rows) - len(data), "grouped": True}

    selected = spec.get("select_columns") or headers
    if isinstance(selected, str):
        selected = [x.strip() for x in selected.split(",") if x.strip()]
    if not selected:
        selected = headers
    if len(set(selected)) != len(selected) or any(name not in headers for name in selected):
        raise ValueError("Danh sách cột cần giữ không hợp lệ.")
    out_rows = [[record.get(name) for name in selected] for record in data]
    return list(selected), out_rows, {"input_rows": len(rows), "output_rows": len(out_rows),
                                     "filtered_rows": len(rows) - len(data), "grouped": False}


def _lxc_query_registry_079(self):
    name = "_LXC_QUERY_DEFS"
    if name not in self.wb.sheetnames:
        ws = self.wb.create_sheet(name)
        ws.append(["output_sheet", "source_sheet", "source_range", "spec_json"])
        ws.sheet_state = "hidden"
    return self.wb[name]


def _lxc_query_run_079(self, source_range, spec, output_sheet=None, source_sheet=None, save_query=True):
    import json
    from openpyxl.utils.cell import range_boundaries
    from openpyxl.utils import get_column_letter
    from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
    source_name = source_sheet or getattr(self, "current_sheet", self.wb.active.title)
    if source_name not in self.wb.sheetnames:
        raise ValueError("Không tìm thấy trang dữ liệu nguồn.")
    source = self.wb[source_name]
    ref = str(source_range).replace("$", "").strip()
    min_col, min_row, max_col, max_row = range_boundaries(ref)
    if max_row <= min_row or max_col < min_col:
        raise ValueError("Vùng nguồn phải có tiêu đề và ít nhất một hàng dữ liệu.")
    headers = [str(source.cell(min_row, col).value or "").strip()
               for col in range(min_col, max_col + 1)]
    rows = [[source.cell(row, col).value for col in range(min_col, max_col + 1)]
            for row in range(min_row + 1, max_row + 1)]
    out_headers, out_rows, stats = _lxc_query_transform_079(headers, rows, spec)
    base = str(output_sheet or "Query").strip()
    base = "".join(ch for ch in base if ch not in "[]:*?/\\")[:25] or "Query"
    name = base
    if output_sheet and name in self.wb.sheetnames and not save_query:
        target = self.wb[name]
        if name == source_name:
            raise ValueError("Không thể ghi kết quả đè lên trang nguồn.")
        if target.max_row:
            target.delete_rows(1, target.max_row)
    else:
        suffix = 2
        while name in self.wb.sheetnames:
            name = f"{base[:27-len(str(suffix))]}_{suffix}"
            suffix += 1
        target = self.wb.create_sheet(name)
    target.append(out_headers)
    for row in out_rows:
        target.append(row)
    header_fill = PatternFill("solid", fgColor="174A7E")
    thin = Side(style="thin", color="D7E0E8")
    for cell in target[1]:
        cell.font = Font(name="Segoe UI", bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for row in target.iter_rows():
        for cell in row:
            cell.border = Border(bottom=thin)
    target.freeze_panes = "A2"
    target.auto_filter.ref = target.dimensions
    for col_cells in target.columns:
        letter = col_cells[0].column_letter
        width = min(36, max(10, max(len(str(c.value or "")) for c in col_cells) + 2))
        target.column_dimensions[letter].width = width
    target.sheet_view.showGridLines = False
    if save_query:
        registry = _lxc_query_registry_079(self)
        for row in range(2, registry.max_row + 1):
            if registry.cell(row, 1).value == name:
                registry.delete_rows(row, 1)
                break
        registry.append([name, source_name, ref, json.dumps(spec or {}, ensure_ascii=False)])
    # Switch the visible workspace to the generated result so users immediately see it.
    try:
        self.wb.active = self.wb.sheetnames.index(name)
        self.current_sheet = name
        self.selected_cell = "A1"
        if hasattr(self, "_lxc_grid_render_sheet_v048"):
            self._lxc_grid_render_sheet_v048()
        if hasattr(self, "_lxc_refresh_sheet_tabs_v048"):
            self._lxc_refresh_sheet_tabs_v048()
    except Exception:
        pass
    self._dirty = True
    try:
        self.status.config(text=f"LXC Query: {stats['input_rows']} dòng nguồn → {stats['output_rows']} dòng kết quả.")
    except Exception:
        pass
    return {"sheet": name, "headers": out_headers, "rows": out_rows, "stats": stats}


def _lxc_query_refresh_079(self, output_sheet=None):
    import json
    registry = _lxc_query_registry_079(self)
    output_sheet = output_sheet or getattr(self, "current_sheet", self.wb.active.title)
    for row in range(2, registry.max_row + 1):
        if registry.cell(row, 1).value == output_sheet:
            return _lxc_query_run_079(self, registry.cell(row, 3).value,
                json.loads(registry.cell(row, 4).value or "{}"),
                output_sheet=output_sheet, source_sheet=registry.cell(row, 2).value,
                save_query=False)
    raise ValueError("Trang hiện tại không có truy vấn đã lưu để làm mới.")


def _lxc_query_dialog_079(self):
    import tkinter as tk
    from tkinter import ttk, messagebox
    from openpyxl.utils import get_column_letter
    ws = self._sheet()
    headers = [str(ws.cell(1, c).value or "").strip() for c in range(1, max(1, ws.max_column) + 1)]
    headers = [h for h in headers if h]
    if not headers:
        messagebox.showwarning("LXC Query", "Trang tính chưa có hàng tiêu đề.", parent=self.root)
        return
    default_ref = f"A1:{get_column_letter(max(1, ws.max_column))}{max(2, ws.max_row)}"
    win = tk.Toplevel(self.root)
    win.title("LXC Query Studio — Truy vấn và biến đổi dữ liệu")
    win.transient(self.root)
    win.grab_set()
    win.geometry("650x610")
    win.minsize(560, 520)
    body = ttk.Frame(win, padding=14)
    body.pack(fill="both", expand=True)
    ttk.Label(body, text="Truy vấn dữ liệu ngoại tuyến • lọc • chọn cột • sắp xếp • loại trùng • nhóm/tổng hợp",
              wraplength=600).pack(anchor="w", pady=(0, 10))
    fields = {}
    def add(label, key, value="", choices=None):
        row = ttk.Frame(body); row.pack(fill="x", pady=3)
        ttk.Label(row, text=label, width=23).pack(side="left")
        var = tk.StringVar(value=value); fields[key] = var
        widget = ttk.Combobox(row, textvariable=var, values=choices or (), state="readonly" if choices else "normal")
        widget.pack(side="left", fill="x", expand=True)
    ttk.Label(body, text="Vùng nguồn (có hàng tiêu đề)").pack(anchor="w")
    source_var = tk.StringVar(value=default_ref)
    ttk.Entry(body, textvariable=source_var).pack(fill="x", pady=(2, 7))
    add("Lọc theo cột", "filter_field", "(Không lọc)", ["(Không lọc)"] + headers)
    add("Điều kiện", "filter_op", "equals",
        ["equals", "not_equals", "contains", "not_contains", "starts", "ends",
         "greater", "greater_equal", "less", "less_equal", "is_empty", "not_empty"])
    row = ttk.Frame(body); row.pack(fill="x", pady=3)
    ttk.Label(row, text="Giá trị lọc", width=23).pack(side="left")
    fields["filter_value"] = tk.StringVar()
    ttk.Entry(row, textvariable=fields["filter_value"]).pack(side="left", fill="x", expand=True)
    add("Sắp xếp theo", "sort_field", "(Không sắp xếp)", ["(Không sắp xếp)"] + headers)
    add("Thứ tự", "sort_order", "asc", ["asc", "desc"])
    row = ttk.Frame(body); row.pack(fill="x", pady=3)
    ttk.Label(row, text="Giữ các cột (phân cách dấu phẩy)", width=31).pack(side="left")
    fields["select_columns"] = tk.StringVar(value=", ".join(headers))
    ttk.Entry(row, textvariable=fields["select_columns"]).pack(side="left", fill="x", expand=True)
    row = ttk.Frame(body); row.pack(fill="x", pady=3)
    ttk.Label(row, text="Loại trùng theo cột (tùy chọn)", width=31).pack(side="left")
    fields["dedupe"] = tk.StringVar()
    ttk.Entry(row, textvariable=fields["dedupe"]).pack(side="left", fill="x", expand=True)
    add("Nhóm theo (tùy chọn)", "group_by", "(Không nhóm)", ["(Không nhóm)"] + headers)
    add("Cột giá trị", "value_field", headers[-1], headers)
    add("Phép tổng hợp", "aggregation", "sum", ["sum", "count", "average", "min", "max"])
    row = ttk.Frame(body); row.pack(fill="x", pady=3)
    ttk.Label(row, text="Tên trang kết quả", width=23).pack(side="left")
    fields["output"] = tk.StringVar(value="Query")
    ttk.Entry(row, textvariable=fields["output"]).pack(side="left", fill="x", expand=True)
    ttk.Label(body, text="Lưu truy vấn vào workbook ẩn để có thể làm mới sau khi dữ liệu nguồn thay đổi.",
              foreground="#526579", wraplength=600).pack(anchor="w", pady=8)
    def run():
        try:
            spec = {
                "filter": None if fields["filter_field"].get() == "(Không lọc)" else {
                    "field": fields["filter_field"].get(), "op": fields["filter_op"].get(),
                    "value": fields["filter_value"].get()},
                "sort_field": None if fields["sort_field"].get() == "(Không sắp xếp)" else fields["sort_field"].get(),
                "sort_order": fields["sort_order"].get(),
                "select_columns": fields["select_columns"].get(),
                "dedupe": fields["dedupe"].get(),
                "group_by": None if fields["group_by"].get() == "(Không nhóm)" else fields["group_by"].get(),
                "value_field": fields["value_field"].get(),
                "aggregation": fields["aggregation"].get(),
            }
            result = self._lxc_query_run_079(source_var.get(), spec, fields["output"].get())
            try:
                if hasattr(self, "_lxc_refresh_sheet_tabs_v048"): self._lxc_refresh_sheet_tabs_v048()
            except Exception: pass
            messagebox.showinfo("LXC Query", f"Đã tạo '{result['sheet']}': {result['stats']['output_rows']} dòng kết quả.", parent=self.root)
            win.destroy()
        except Exception as exc:
            messagebox.showerror("LXC Query", str(exc), parent=win)
    buttons = ttk.Frame(body); buttons.pack(fill="x", pady=10)
    ttk.Button(buttons, text="Tạo kết quả", command=run).pack(side="right")
    ttk.Button(buttons, text="Đóng", command=win.destroy).pack(side="right", padx=6)


def _lxc_query_combine_data_079(lh, lr, rh, rr, operation="append", keys=None, join_kind="inner"):
    lh=[str(x).strip() for x in lh]; rh=[str(x).strip() for x in rh]
    if not lh or not rh or len(set(lh))!=len(lh) or len(set(rh))!=len(rh) or any(not x for x in lh+rh): raise ValueError("Tiêu đề bảng không hợp lệ.")
    if operation=="append":
        headers=lh+[h for h in rh if h not in lh]; rows=[]
        for source,names in ((lr,lh),(rr,rh)):
            for row in source:
                values=dict(zip(names,row)); rows.append([values.get(h) for h in headers])
        return headers,rows,{"operation":"append","output_rows":len(rows)}
    if operation!="merge": raise ValueError("Chỉ hỗ trợ append hoặc merge.")
    if isinstance(keys,str): keys=[x.strip() for x in keys.split(",") if x.strip()]
    keys=list(keys or [])
    if not keys or any(str(k).casefold() not in {h.casefold() for h in lh} or str(k).casefold() not in {h.casefold() for h in rh} for k in keys): raise ValueError("Cột khóa phải tồn tại ở cả hai bảng.")
    left_key_names = {h.casefold(): h for h in lh}
    right_key_names = {h.casefold(): h for h in rh}
    key_pairs = [(left_key_names[str(k).casefold()], right_key_names[str(k).casefold()]) for k in keys]
    if join_kind not in ("inner","left","right","full"): raise ValueError("Kiểu nối không hợp lệ.")
    extras=[h for h in rh if h not in {pair[1] for pair in key_pairs}]; names=[]; used=set(lh)
    for h in extras:
        n=h if h not in used else h+" (Bảng 2)"; i=2
        while n in used: n=h+" (Bảng 2 "+str(i)+")"; i+=1
        names.append((h,n)); used.add(n)
    headers=lh+[n for _,n in names]
    def key(row,heads,side):
        selected=[pair[0] if side=="left" else pair[1] for pair in key_pairs]
        values=tuple(row[heads.index(k)] if heads.index(k)<len(row) else None for k in selected)
        if any(v is None or str(v).strip() == "" for v in values): return None
        return tuple(str(v).strip().casefold() for v in values)
    index={}
    for i,row in enumerate(rr):
        k=key(row,rh,"right")
        if k is not None: index.setdefault(k,[]).append((i,row))
    matched=set(); out=[]
    for row in lr:
        k=key(row,lh,"left"); found=index.get(k,[]) if k is not None else []
        if found:
            for i,right in found:
                matched.add(i); out.append(list(row)+[right[rh.index(src)] if rh.index(src)<len(right) else None for src,_ in names])
        elif join_kind in ("left","full"): out.append(list(row)+[None]*len(names))
    if join_kind in ("right","full"):
        for i,row in enumerate(rr):
            if i not in matched:
                d=dict(zip(rh,row)); key_right_to_left={right:left for left,right in key_pairs}; out.append([d.get(key_right_to_left[h]) if h in key_right_to_left else None for h in lh]+[d.get(src) for src,_ in names])
    return headers,out,{"operation":"merge","join_kind":join_kind,"output_rows":len(out)}


def _lxc_query_combine_079(self, operation, left_range, right_range, output_sheet="Combined", left_sheet=None, right_sheet=None, keys=None, join_kind="inner"):
    from openpyxl.utils.cell import range_boundaries
    left_name=left_sheet or self.current_sheet; right_name=right_sheet or left_name
    def read(sheet,ref):
        ws=self.wb[sheet]; c1,r1,c2,r2=range_boundaries(str(ref).replace("$",""))
        if r2<=r1 or c2<c1: raise ValueError("Vùng nguồn cần tiêu đề và dữ liệu.")
        heads=[ws.cell(r1,c).value for c in range(c1,c2+1)]
        if any(v is None or not str(v).strip() for v in heads): raise ValueError("Tiêu đề không được trống.")
        return [str(v).strip() for v in heads],[[ws.cell(r,c).value for c in range(c1,c2+1)] for r in range(r1+1,r2+1)]
    lh,lr=read(left_name,left_range); rh,rr=read(right_name,right_range)
    heads,rows,stats=_lxc_query_combine_data_079(lh,lr,rh,rr,operation,keys,join_kind)
    base=str(output_sheet or "Combined").strip()[:25] or "Combined"; name=base; i=2
    while name in self.wb.sheetnames: name=base[:25]+"_"+str(i); i+=1
    ws=self.wb.create_sheet(name); ws.append(heads)
    for row in rows: ws.append(row)
    ws.freeze_panes="A2"; self.wb.active=self.wb.sheetnames.index(name); self.current_sheet=name; self.selected_cell="A1"; self._dirty=True
    for method in ("_lxc_grid_render_sheet_v048","_lxc_refresh_sheet_tabs_v048"):
        try:
            fn=getattr(self,method,None)
            if callable(fn): fn()
        except Exception: pass
    return {"sheet":name,"headers":heads,"rows":rows,"stats":stats}


SpreadsheetApp._lxc_query_combine_079 = _lxc_query_combine_079
SpreadsheetApp._lxc_query_combine_data_079 = staticmethod(_lxc_query_combine_data_079)
SpreadsheetApp._lxc_query_run_079 = _lxc_query_run_079
SpreadsheetApp._lxc_query_refresh_079 = _lxc_query_refresh_079
SpreadsheetApp._lxc_query_dialog_079 = _lxc_query_dialog_079
SpreadsheetApp._lxc_query_original_init_079 = SpreadsheetApp.__init__
def _lxc_query_init_079(self, *args, **kwargs):
    SpreadsheetApp._lxc_query_original_init_079(self, *args, **kwargs)
    groups = getattr(self, "_lxc_ribbon_commands_v049", None)
    if isinstance(groups, dict):
        data = groups.setdefault("Dữ liệu", [])
        if not any(item[1] == "LXC Query Studio" for item in data):
            data.append(("▤", "LXC Query Studio", self._lxc_query_dialog_079))
        if not any(item[1] == "Làm mới truy vấn" for item in data):
            data.append(("↻", "Làm mới truy vấn", self._lxc_query_refresh_079))
        refresh = getattr(self, "_lxc_refresh_ribbon_bar_v049", None)
        if callable(refresh): refresh()
SpreadsheetApp.__init__ = _lxc_query_init_079
'''
candidate = s[:anchor] + runtime + "\n\n" + s[anchor:]
ast.parse(candidate)
p.write_text(candidate, encoding="utf-8")
print("LXC Query Studio 0.7.9 installed")
