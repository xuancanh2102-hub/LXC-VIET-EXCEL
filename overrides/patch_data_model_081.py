from pathlib import Path
import ast

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_DATA_MODEL_081" in s:
    print("LXC Data Model 0.8.1 already present.")
    raise SystemExit(0)
if "LXC_QUERY_COMBINE_UI_080" not in s:
    raise SystemExit("Apply Query Studio 0.8.0 before Data Model 0.8.1.")
anchor = s.find("if __name__")
if anchor < 0:
    raise SystemExit("Cannot locate application startup guard")

runtime = r'''
# LXC_DATA_MODEL_081 — workbook-local one-to-many relationships and validation.
def _lxc_model_norm_081(value):
    return str(value).strip().casefold() if value is not None else ""

def _lxc_model_headers_081(ws):
    headers = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
    if not headers or any(not h for h in headers):
        raise ValueError("Bảng dữ liệu phải có hàng tiêu đề đầy đủ.")
    folded = [h.casefold() for h in headers]
    if len(set(folded)) != len(folded):
        raise ValueError("Tên cột trong bảng không được trùng nhau.")
    return headers

def _lxc_model_load_081(self):
    import json
    name = "_LXC_DATA_MODEL"
    if name not in self.wb.sheetnames:
        return []
    ws = self.wb[name]
    result = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row and row[0]:
            try:
                item = json.loads(row[0])
                if isinstance(item, dict):
                    result.append(item)
            except (ValueError, TypeError):
                continue
    return result

def _lxc_model_save_081(self, relations):
    import json
    name = "_LXC_DATA_MODEL"
    ws = self.wb[name] if name in self.wb.sheetnames else self.wb.create_sheet(name)
    ws.delete_rows(1, ws.max_row)
    ws.append(["relationship_json"])
    for item in relations:
        ws.append([json.dumps(item, ensure_ascii=False, sort_keys=True)])
    ws.sheet_state = "hidden"
    self._dirty = True

def _lxc_model_define_081(self, dimension_sheet, dimension_key, fact_sheet, fact_key, name=None):
    if dimension_sheet == fact_sheet:
        raise ValueError("Bảng chiều và bảng dữ liệu phải là hai trang khác nhau.")
    for sheet_name in (dimension_sheet, fact_sheet):
        if sheet_name not in self.wb.sheetnames or sheet_name in {"_LXC_DATA_MODEL", "_LXC_QUERY_DEFS"}:
            raise ValueError("Không tìm thấy trang dữ liệu hợp lệ: " + str(sheet_name))
    dim_headers = _lxc_model_headers_081(self.wb[dimension_sheet])
    fact_headers = _lxc_model_headers_081(self.wb[fact_sheet])
    if dimension_key not in dim_headers or fact_key not in fact_headers:
        raise ValueError("Không tìm thấy cột khóa được chọn.")
    if dimension_key.casefold() == "" or fact_key.casefold() == "":
        raise ValueError("Khóa quan hệ không được để trống.")
    relations = _lxc_model_load_081(self)
    relation = {
        "name": str(name or f"{dimension_sheet}.{dimension_key} → {fact_sheet}.{fact_key}").strip(),
        "cardinality": "one_to_many",
        "dimension_sheet": dimension_sheet,
        "dimension_key": dimension_key,
        "fact_sheet": fact_sheet,
        "fact_key": fact_key,
    }
    if not relation["name"]:
        raise ValueError("Tên quan hệ không được để trống.")
    relations = [r for r in relations if not (
        r.get("dimension_sheet") == dimension_sheet and r.get("dimension_key") == dimension_key
        and r.get("fact_sheet") == fact_sheet and r.get("fact_key") == fact_key)]
    relations.append(relation)
    _lxc_model_save_081(self, relations)
    return relation

def _lxc_model_validate_081(self, relation=None):
    relations = _lxc_model_load_081(self)
    if relation is None:
        if not relations:
            raise ValueError("Workbook chưa định nghĩa quan hệ dữ liệu.")
        relation = relations[-1]
    for key in ("dimension_sheet", "dimension_key", "fact_sheet", "fact_key"):
        if key not in relation:
            raise ValueError("Định nghĩa quan hệ thiếu trường: " + key)
    dim_ws = self.wb[relation["dimension_sheet"]]
    fact_ws = self.wb[relation["fact_sheet"]]
    dim_headers = _lxc_model_headers_081(dim_ws)
    fact_headers = _lxc_model_headers_081(fact_ws)
    if relation["dimension_key"] not in dim_headers or relation["fact_key"] not in fact_headers:
        raise ValueError("Cột khóa của quan hệ không còn tồn tại.")
    di, fi = dim_headers.index(relation["dimension_key"]), fact_headers.index(relation["fact_key"])
    dim_seen, duplicate_keys = set(), []
    for row_no, row in enumerate(dim_ws.iter_rows(min_row=2, values_only=True), start=2):
        value = row[di] if di < len(row) else None
        key = _lxc_model_norm_081(value)
        if not key:
            continue
        if key in dim_seen:
            duplicate_keys.append({"row": row_no, "key": value})
        dim_seen.add(key)
    orphan_rows, blank_fact_rows = [], []
    for row_no, row in enumerate(fact_ws.iter_rows(min_row=2, values_only=True), start=2):
        value = row[fi] if fi < len(row) else None
        key = _lxc_model_norm_081(value)
        if not key:
            blank_fact_rows.append(row_no)
        elif key not in dim_seen:
            orphan_rows.append({"row": row_no, "key": value})
    return {
        "relation": dict(relation),
        "dimension_rows": max(0, dim_ws.max_row - 1),
        "fact_rows": max(0, fact_ws.max_row - 1),
        "duplicate_dimension_keys": duplicate_keys,
        "orphan_fact_rows": orphan_rows,
        "blank_fact_rows": blank_fact_rows,
        "valid": not duplicate_keys and not orphan_rows and not blank_fact_rows,
    }

def _lxc_model_summarize_081(self, relation, dimension_field, value_field, aggregation="sum", output_sheet="ModelSummary"):
    from openpyxl.styles import Font, PatternFill
    report = _lxc_model_validate_081(self, relation)
    if report["duplicate_dimension_keys"]:
        raise ValueError("Không thể tổng hợp: khóa bảng chiều bị trùng.")
    if report["orphan_fact_rows"]:
        raise ValueError("Không thể tổng hợp: bảng dữ liệu có khóa không khớp.")
    if report["blank_fact_rows"]:
        raise ValueError("Không thể tổng hợp: bảng dữ liệu có khóa trống.")
    dim_ws, fact_ws = self.wb[relation["dimension_sheet"]], self.wb[relation["fact_sheet"]]
    dh, fh = _lxc_model_headers_081(dim_ws), _lxc_model_headers_081(fact_ws)
    if dimension_field not in dh or value_field not in fh:
        raise ValueError("Không tìm thấy trường hiển thị hoặc trường giá trị.")
    aggregation = str(aggregation).strip().lower()
    if aggregation not in {"sum", "count", "average", "min", "max"}:
        raise ValueError("Phép tổng hợp không được hỗ trợ.")
    dim_key_i, dim_label_i = dh.index(relation["dimension_key"]), dh.index(dimension_field)
    fact_key_i, value_i = fh.index(relation["fact_key"]), fh.index(value_field)
    labels = {}
    for row in dim_ws.iter_rows(min_row=2, values_only=True):
        labels[_lxc_model_norm_081(row[dim_key_i])] = row[dim_label_i] if dim_label_i < len(row) else None
    groups, order = {}, []
    for row in fact_ws.iter_rows(min_row=2, values_only=True):
        key = _lxc_model_norm_081(row[fact_key_i] if fact_key_i < len(row) else None)
        label = labels.get(key)
        token = (type(label).__name__, str(label))
        if token not in groups:
            groups[token] = {"label": label, "values": []}
            order.append(token)
        value = row[value_i] if value_i < len(row) else None
        if aggregation == "count":
            if value not in (None, ""):
                groups[token]["values"].append(value)
        else:
            try:
                number = float(value)
                import math
                if math.isfinite(number):
                    groups[token]["values"].append(number)
            except (TypeError, ValueError):
                pass
    def calc(values):
        if aggregation == "count": return len(values)
        if not values: return 0 if aggregation == "sum" else None
        if aggregation == "sum": return sum(values)
        if aggregation == "average": return sum(values) / len(values)
        if aggregation == "min": return min(values)
        return max(values)
    base = "".join(ch for ch in str(output_sheet or "ModelSummary") if ch not in "[]:*?/\\")[:31].strip() or "ModelSummary"
    target_name, suffix = base, 2
    while target_name in self.wb.sheetnames:
        tail = f"_{suffix}"
        target_name = base[:31-len(tail)] + tail
        suffix += 1
    target = self.wb.create_sheet(target_name)
    target.append([dimension_field, f"{aggregation.title()} of {value_field}"])
    for token in order:
        group = groups[token]
        target.append([group["label"], calc(group["values"])])
    target.freeze_panes = "A2"
    target.auto_filter.ref = target.dimensions
    for cell in target[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="174A7E")
    target.column_dimensions["A"].width = 24
    target.column_dimensions["B"].width = 20
    self._dirty = True
    try:
        self.current_sheet = target_name
        if hasattr(self, "_lxc_refresh_sheet_tabs_v048"): self._lxc_refresh_sheet_tabs_v048()
        if hasattr(self, "_lxc_grid_render_sheet_v048"): self._lxc_grid_render_sheet_v048()
    except Exception:
        pass
    return {"sheet": target_name, "rows": len(order), "aggregation": aggregation}

def _lxc_model_dialog_081(self):
    import tkinter as tk
    from tkinter import ttk, messagebox
    sheets = [n for n in self.wb.sheetnames if n not in {"_LXC_DATA_MODEL", "_LXC_QUERY_DEFS"}]
    if len(sheets) < 2:
        messagebox.showwarning("LXC Data Model", "Cần ít nhất hai trang dữ liệu.", parent=self.root)
        return
    win = tk.Toplevel(self.root)
    win.title("LXC Data Model — Quan hệ dữ liệu")
    win.transient(self.root)
    win.grab_set()
    win.geometry("640x560")
    win.minsize(560, 480)
    body = ttk.Frame(win, padding=14)
    body.pack(fill="both", expand=True)
    ttk.Label(body, text="Tạo quan hệ một-nhiều, kiểm tra khóa và tổng hợp dữ liệu từ hai bảng.",
              wraplength=590).pack(anchor="w", pady=(0, 10))
    vars = {}
    def combo(label, key, choices, value):
        row = ttk.Frame(body); row.pack(fill="x", pady=4)
        ttk.Label(row, text=label, width=25).pack(side="left")
        var = tk.StringVar(value=value); vars[key] = var
        ttk.Combobox(row, textvariable=var, values=choices, state="readonly").pack(side="left", fill="x", expand=True)
    combo("Bảng chiều (một)", "dim_sheet", sheets, sheets[0])
    combo("Khóa bảng chiều", "dim_key", [], "")
    combo("Bảng dữ liệu (nhiều)", "fact_sheet", sheets, sheets[1])
    combo("Khóa bảng dữ liệu", "fact_key", [], "")
    combo("Trường hiển thị", "label_field", [], "")
    combo("Trường giá trị", "value_field", [], "")
    combo("Phép tổng hợp", "aggregation", ["sum", "count", "average", "min", "max"], "sum")
    combo("Tên trang kết quả", "output", ["ModelSummary"], "ModelSummary")
    status = tk.StringVar(value="Chưa kiểm tra quan hệ.")
    ttk.Label(body, textvariable=status, wraplength=590).pack(anchor="w", pady=10)
    def fill_fields(*_):
        d, f = vars["dim_sheet"].get(), vars["fact_sheet"].get()
        try:
            dh, fh = _lxc_model_headers_081(self.wb[d]), _lxc_model_headers_081(self.wb[f])
            for key, choices, value in [
                ("dim_key", dh, dh[0]), ("fact_key", fh, fh[0]),
                ("label_field", dh, dh[1] if len(dh) > 1 else dh[0]),
                ("value_field", fh, fh[-1])]:
                widget = next((w for w in body.winfo_children() if isinstance(w, ttk.Frame)
                               and any(isinstance(c, ttk.Label) and c.cget("text") == {
                                   "dim_key":"Khóa bảng chiều","fact_key":"Khóa bảng dữ liệu",
                                   "label_field":"Trường hiển thị","value_field":"Trường giá trị"}[key]
                                   for c in w.winfo_children())), None)
                if widget:
                    for child in widget.winfo_children():
                        if isinstance(child, ttk.Combobox):
                            child.configure(values=choices)
                            vars[key].set(value)
            # Preserve existing selections when the same source remains selected.
        except Exception as exc:
            status.set(str(exc))
    vars["dim_sheet"].trace_add("write", fill_fields)
    vars["fact_sheet"].trace_add("write", fill_fields)
    fill_fields()
    def define():
        try:
            relation = self._lxc_model_define_081(vars["dim_sheet"].get(), vars["dim_key"].get(),
                                                  vars["fact_sheet"].get(), vars["fact_key"].get())
            report = self._lxc_model_validate_081(relation)
            status.set(f"Đã lưu quan hệ. Khóa trùng: {len(report['duplicate_dimension_keys'])}; "
                       f"khóa mồ côi: {len(report['orphan_fact_rows'])}; khóa trống: {len(report['blank_fact_rows'])}.")
            messagebox.showinfo("LXC Data Model", status.get(), parent=win)
        except Exception as exc:
            messagebox.showerror("LXC Data Model", str(exc), parent=win)
    def validate():
        try:
            relations = _lxc_model_load_081(self)
            if not relations: raise ValueError("Chưa có quan hệ để kiểm tra.")
            report = self._lxc_model_validate_081(relations[-1])
            status.set(f"Hợp lệ: {report['valid']} | Khóa trùng: {len(report['duplicate_dimension_keys'])} | "
                       f"Khóa mồ côi: {len(report['orphan_fact_rows'])} | Khóa trống: {len(report['blank_fact_rows'])}")
        except Exception as exc:
            messagebox.showerror("LXC Data Model", str(exc), parent=win)
    def summarize():
        try:
            relations = _lxc_model_load_081(self)
            if not relations: raise ValueError("Hãy tạo quan hệ trước.")
            result = self._lxc_model_summarize_081(relations[-1], vars["label_field"].get(),
                vars["value_field"].get(), vars["aggregation"].get(), vars["output"].get())
            messagebox.showinfo("LXC Data Model", f"Đã tạo trang {result['sheet']} ({result['rows']} nhóm).", parent=win)
        except Exception as exc:
            messagebox.showerror("LXC Data Model", str(exc), parent=win)
    buttons = ttk.Frame(body); buttons.pack(fill="x", pady=10)
    ttk.Button(buttons, text="Tạo quan hệ", command=define).pack(side="left")
    ttk.Button(buttons, text="Kiểm tra", command=validate).pack(side="left", padx=6)
    ttk.Button(buttons, text="Tổng hợp", command=summarize).pack(side="left")
    ttk.Button(buttons, text="Đóng", command=win.destroy).pack(side="right")

SpreadsheetApp._lxc_model_define_081 = _lxc_model_define_081
SpreadsheetApp._lxc_model_validate_081 = _lxc_model_validate_081
SpreadsheetApp._lxc_model_summarize_081 = _lxc_model_summarize_081
SpreadsheetApp._lxc_model_dialog_081 = _lxc_model_dialog_081
SpreadsheetApp._lxc_model_original_init_081 = SpreadsheetApp.__init__
def _lxc_model_init_081(self, *args, **kwargs):
    SpreadsheetApp._lxc_model_original_init_081(self, *args, **kwargs)
    groups = getattr(self, "_lxc_ribbon_commands_v049", None)
    if isinstance(groups, dict):
        data = groups.setdefault("Dữ liệu", [])
        if not any(item[1] == "Data Model" for item in data):
            data.append(("◇", "Data Model", self._lxc_model_dialog_081))
        refresh = getattr(self, "_lxc_refresh_ribbon_bar_v049", None)
        if callable(refresh): refresh()
SpreadsheetApp.__init__ = _lxc_model_init_081
'''
candidate = s[:anchor] + runtime + "\n\n" + s[anchor:]
ast.parse(candidate)
p.write_text(candidate, encoding="utf-8")
print("LXC Data Model 0.8.1 installed")
