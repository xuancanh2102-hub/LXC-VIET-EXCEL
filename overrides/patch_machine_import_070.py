"""Machine-output import service for LXC VIET EXCEL.

Supports CSV/XLSX/XLS input, column-name normalization, source metadata,
preview/validation and duplicate-safe append. No machine-specific protocol is
assumed: vendor-specific exports are handled through explicit column mapping.
"""
from __future__ import annotations

import csv
import json
import re
import io
import math
from dataclasses import dataclass
from pathlib import Path
from typing import Any


ALIASES = {
    "machine": ("machine", "machine_name", "may", "ten_may", "设备", "机台"),
    "process": ("process", "operation", "cong_doan", "cong_doan_may", "工序"),
    "job_id": ("job_id", "order_id", "ma_lenh", "ma_don_hang", "订单号", "工单号"),
    "piece_id": ("piece_id", "glass_id", "ma_tam", "ma_kinh", "玻璃编号", "片号"),
    "timestamp": ("timestamp", "time", "datetime", "thoi_gian", "时间"),
    "width_mm": ("width_mm", "width", "rong", "chieu_rong", "宽度"),
    "height_mm": ("height_mm", "height", "dai", "chieu_dai", "高度"),
    "thickness_mm": ("thickness_mm", "thickness", "day_kinh", "do_day", "厚度"),
    "quantity": ("quantity", "qty", "so_luong", "数量"),
    "status": ("status", "result", "trang_thai", "ket_qua", "状态", "结果"),
    "source_file": ("source_file",),
}
REQUIRED = ("piece_id",)
NUMERIC = ("width_mm", "height_mm", "thickness_mm", "quantity")


def _key(value: Any) -> str:
    value = str(value or "").strip().casefold()
    return re.sub(r"[\s\-./]+", "_", value)


def _read_rows(path: Path, sheet_name: str | None = None):
    suffix = path.suffix.casefold()
    if suffix == ".csv":
        raw = path.read_bytes()
        if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
            content = raw.decode("utf-16")
        elif raw.startswith(b"\xef\xbb\xbf"):
            content = raw.decode("utf-8-sig")
        else:
            try:
                content = raw.decode("utf-8")
            except UnicodeDecodeError:
                content = raw.decode("cp1258")
        # Normalize platform line endings inside quoted multiline fields.
        # csv.reader(newline="") otherwise preserves CRLF in cell values.
        content = content.replace("\r\n", "\n").replace("\r", "\n")
        sample = content[:65536]
        try:
            delimiter = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
        except csv.Error:
            delimiter = ","
        rows = list(csv.reader(io.StringIO(content, newline=""), delimiter=delimiter))
    elif suffix in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        if sheet_name and sheet_name not in wb.sheetnames:
            wb.close()
            raise ValueError(f"Worksheet not found: {sheet_name}")
        ws = wb[sheet_name] if sheet_name else wb.active
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
    elif suffix == ".xls":
        import xlrd
        book = xlrd.open_workbook(str(path), on_demand=True)
        if sheet_name and sheet_name not in book.sheet_names():
            book.release_resources()
            raise ValueError(f"Worksheet not found: {sheet_name}")
        ws = book.sheet_by_name(sheet_name) if sheet_name else book.sheet_by_index(0)
        rows = [ws.row_values(i) for i in range(ws.nrows)]
        book.release_resources()
    else:
        raise ValueError("Unsupported import format. Use CSV, XLSX, XLSM or XLS.")
    return rows


def suggest_machine_mapping(path, sheet_name=None):
    rows = _read_rows(Path(path), sheet_name)
    if not rows:
        raise ValueError("The selected file is empty.")
    headers = [_key(v) for v in rows[0]]
    mapping = {}
    for field, aliases in ALIASES.items():
        candidates = {_key(x) for x in aliases}
        hit = next((i for i, name in enumerate(headers) if name in candidates), None)
        if hit is not None:
            mapping[field] = hit
    return [str(v or "") for v in rows[0]], mapping


def preview_machine_import(path, sheet_name=None, column_mapping=None):
    path = Path(path)
    rows = _read_rows(path, sheet_name)
    if not rows:
        raise ValueError("The selected file is empty.")
    headers = [_key(v) for v in rows[0]]
    mapping = dict(column_mapping or {})
    unknown_fields = sorted(set(mapping) - set(ALIASES))
    if unknown_fields:
        raise ValueError("Unknown target field(s): " + ", ".join(unknown_fields))
    for field, aliases in ALIASES.items():
        if field in mapping:
            continue
        candidates = {_key(x) for x in aliases}
        hit = next((i for i, name in enumerate(headers) if name in candidates), None)
        if hit is not None:
            mapping[field] = hit
    invalid_mapping = [field for field, index in mapping.items()
                       if not isinstance(index, int) or isinstance(index, bool)
                       or index < 0 or index >= len(headers)]
    if invalid_mapping:
        raise ValueError("Invalid column mapping for: " + ", ".join(sorted(invalid_mapping)))
    missing = [field for field in REQUIRED if field not in mapping]
    if missing:
        raise ValueError("Missing required column(s): " + ", ".join(missing) +
                         ". Supply an explicit column mapping to continue.")
    records, errors = [], []
    expected_width = max(mapping.values(), default=-1) + 1
    for line_no, row in enumerate(rows[1:], start=2):
        if not any(v not in (None, "") for v in row):
            continue
        if len(row) < expected_width:
            errors.append({"row": line_no, "field": "*", "error":
                           f"Row has {len(row)} columns; mapping requires at least {expected_width}"})
            continue
        record = {}
        for field, index in mapping.items():
            if not isinstance(index, int) or index < 0 or index >= len(row):
                errors.append({"row": line_no, "field": field, "error": "Invalid column mapping"})
                continue
            value = row[index]
            if isinstance(value, str):
                value = value.strip()
            if field in NUMERIC and value not in (None, ""):
                try:
                    value = float(str(value).replace(",", "."))
                    if not math.isfinite(value) or value < 0:
                        raise ValueError
                except (TypeError, ValueError):
                    errors.append({"row": line_no, "field": field, "error": "Expected a non-negative number"})
                    continue
            record[field] = value
        record["source_file"] = path.name
        record["source_row"] = line_no
        if not str(record.get("piece_id", "")).strip():
            errors.append({"row": line_no, "field": "piece_id", "error": "Piece ID is empty"})
            continue
        records.append(record)
    seen, duplicates = set(), []
    for record in records:
        identity = (str(record.get("job_id", "")).strip(), str(record["piece_id"]).strip())
        if identity in seen:
            duplicates.append({"row": record["source_row"], "key": identity})
        seen.add(identity)
    return {
        "source": str(path),
        "headers": headers,
        "mapping": mapping,
        "records": records,
        "errors": errors,
        "duplicates_in_file": duplicates,
        "valid_count": len(records) - len(duplicates),
        "record_count": len(records),
    }


def append_machine_import(workbook, preview, sheet_name="MachineData", deduplicate=True):
    if preview.get("errors"):
        raise ValueError("Import contains validation errors; fix them before appending.")
    fields = ["machine", "process", "job_id", "piece_id", "timestamp",
              "width_mm", "height_mm", "thickness_mm", "quantity", "status",
              "source_file", "source_row"]
    if sheet_name in workbook.sheetnames:
        ws = workbook[sheet_name]
    else:
        ws = workbook.create_sheet(sheet_name)
    if ws.max_row == 1 and all(cell.value is None for cell in ws[1]):
        for col, field in enumerate(fields, start=1):
            ws.cell(row=1, column=col, value=field)
    header = [cell.value for cell in ws[1]]
    missing = [field for field in fields if field not in header]
    if missing:
        raise ValueError(
            f"Worksheet '{sheet_name}' already contains data but is missing required "
            "machine-import columns: " + ", ".join(missing) +
            ". Choose another worksheet or rename its headers first."
        )
    positions = {field: header.index(field) for field in fields}
    existing = set()
    if deduplicate:
        for row in ws.iter_rows(min_row=2, values_only=True):
            job = row[positions["job_id"]] if positions["job_id"] < len(row) else ""
            piece = row[positions["piece_id"]] if positions["piece_id"] < len(row) else ""
            if piece not in (None, ""):
                existing.add((str(job or "").strip(), str(piece).strip()))
    added = 0
    for record in preview["records"]:
        key = (str(record.get("job_id", "")).strip(), str(record["piece_id"]).strip())
        if deduplicate and key in existing:
            continue
        output = [None] * len(header)
        for field in fields:
            output[positions[field]] = record.get(field)
        ws.append(output)
        existing.add(key)
        added += 1
    return added


APP_INTEGRATION = r'''
from patch_machine_import_070 import preview_machine_import, append_machine_import, suggest_machine_mapping

def _lxc_machine_mapping_dialog_070(self, path):
    from tkinter import ttk, messagebox
    try:
        headers, suggested = suggest_machine_mapping(path)
    except Exception as exc:
        messagebox.showerror("Machine data import", str(exc), parent=self.root)
        return None
    fields = ["piece_id", "job_id", "machine", "process", "timestamp",
              "width_mm", "height_mm", "thickness_mm", "quantity", "status"]
    labels = {
        "vi": {"piece_id":"Mã tấm kính (bắt buộc)","job_id":"Mã đơn hàng","machine":"Tên máy","process":"Công đoạn","timestamp":"Thời gian","width_mm":"Chiều rộng (mm)","height_mm":"Chiều cao (mm)","thickness_mm":"Độ dày (mm)","quantity":"Số lượng","status":"Kết quả"},
        "en": {"piece_id":"Glass piece ID (required)","job_id":"Job ID","machine":"Machine","process":"Process","timestamp":"Timestamp","width_mm":"Width (mm)","height_mm":"Height (mm)","thickness_mm":"Thickness (mm)","quantity":"Quantity","status":"Result"},
        "zh": {"piece_id":"玻璃编号（必填）","job_id":"订单号","machine":"设备","process":"工序","timestamp":"时间","width_mm":"宽度 (mm)","height_mm":"高度 (mm)","thickness_mm":"厚度 (mm)","quantity":"数量","status":"结果"}
    }
    lang = getattr(self, "lang", "vi")
    text = labels.get(lang, labels["vi"])
    win = tk.Toplevel(self.root)
    win.title({"vi":"Ánh xạ cột dữ liệu máy","en":"Map machine data columns","zh":"映射设备数据列"}.get(lang, "Map machine data columns"))
    win.transient(self.root)
    win.grab_set()
    win.geometry("560x470")
    ttk.Label(win, text={"vi":"Chọn cột nguồn tương ứng với từng trường LXC.","en":"Choose the source column for each LXC field.","zh":"为每个 LXC 字段选择对应的源列。"}.get(lang, "Choose source columns."), wraplength=520).pack(anchor="w", padx=12, pady=10)
    body = ttk.Frame(win, padding=10)
    body.pack(fill="both", expand=True)
    variables = {}
    choices = ["—"] + [f"{i}: {name}" for i, name in enumerate(headers)]
    for row, field in enumerate(fields):
        ttk.Label(body, text=text[field], width=25).grid(row=row, column=0, sticky="w", padx=4, pady=4)
        variable = tk.StringVar()
        index = suggested.get(field)
        variable.set(choices[index + 1] if index is not None else "—")
        ttk.Combobox(body, textvariable=variable, values=choices, state="readonly", width=34).grid(row=row, column=1, sticky="ew", padx=4, pady=4)
        variables[field] = variable
    body.columnconfigure(1, weight=1)
    result = {"mapping": None}
    def accept():
        mapping = {}
        for field, variable in variables.items():
            value = variable.get()
            if value != "—":
                mapping[field] = int(value.split(":", 1)[0])
        if "piece_id" not in mapping:
            messagebox.showerror("LXC", text["piece_id"], parent=win)
            return
        result["mapping"] = mapping
        win.destroy()
    buttons = ttk.Frame(win, padding=10)
    buttons.pack(fill="x")
    ttk.Button(buttons, text={"vi":"Xác nhận","en":"Apply mapping","zh":"确认映射"}.get(lang, "Apply mapping"), command=accept).pack(side="right")
    ttk.Button(buttons, text={"vi":"Hủy","en":"Cancel","zh":"取消"}.get(lang, "Cancel"), command=win.destroy).pack(side="right", padx=6)
    win.wait_window()
    return result["mapping"]


def _lxc_machine_import_dialog_070(self):
    from tkinter import ttk, filedialog, messagebox
    from pathlib import Path
    lang = getattr(self, "lang", "vi")
    text = {
      "vi": {"file":"Chọn tệp xuất từ máy cắt/mài","error":"Không thể đọc dữ liệu máy","preview":"Xem trước dữ liệu máy","summary":"Tệp: {file} | Hợp lệ: {valid} | Lỗi: {errors} | Trùng: {duplicates}","import":"Nhập vào trang MachineData","map":"Ánh xạ cột","close":"Đóng","done":"Đã nhập {count} dòng vào MachineData.","empty":"Không có dòng dữ liệu hợp lệ để nhập."},
      "en": {"file":"Select cutting/grinding machine export","error":"Cannot read machine data","preview":"Machine data preview","summary":"File: {file} | Valid: {valid} | Errors: {errors} | Duplicates: {duplicates}","import":"Import into MachineData","map":"Map columns","close":"Close","done":"Imported {count} rows into MachineData.","empty":"No valid rows to import."},
      "zh": {"file":"选择切割/磨边设备导出文件","error":"无法读取设备数据","preview":"设备数据预览","summary":"文件：{file} | 有效：{valid} | 错误：{errors} | 重复：{duplicates}","import":"导入到 MachineData","map":"映射列","close":"关闭","done":"已向 MachineData 导入 {count} 行。","empty":"没有可导入的有效数据。"}
    }.get(lang, {"file":"Select machine export","error":"Import error","preview":"Preview","summary":"Valid: {valid}","import":"Import","map":"Map columns","close":"Close","done":"Imported {count} rows.","empty":"No valid rows."})
    path = filedialog.askopenfilename(parent=self.root, title=text["file"], filetypes=[("Machine data","*.csv *.xlsx *.xlsm *.xls"),("All files","*.*")])
    if not path:
        return
    try:
        preview = preview_machine_import(path)
    except ValueError as exc:
        if "Missing required column" not in str(exc):
            messagebox.showerror(text["error"], str(exc), parent=self.root)
            return
        mapping = self._lxc_machine_mapping_dialog_070(path)
        if mapping is None:
            return
        try:
            preview = preview_machine_import(path, column_mapping=mapping)
        except Exception as mapping_error:
            messagebox.showerror(text["error"], str(mapping_error), parent=self.root)
            return
    except Exception as exc:
        messagebox.showerror(text["error"], str(exc), parent=self.root)
        return
    win = tk.Toplevel(self.root)
    win.title(text["preview"])
    win.transient(self.root)
    win.geometry("980x560")
    summary = ttk.Label(win, text=text["summary"].format(file=Path(path).name, valid=preview["valid_count"], errors=len(preview["errors"]), duplicates=len(preview["duplicates_in_file"])))
    summary.pack(anchor="w", padx=10, pady=8)
    columns = ("job_id","piece_id","machine","process","width_mm","height_mm","thickness_mm","quantity","status")
    tree = ttk.Treeview(win, columns=columns, show="headings", height=18)
    headings = {"job_id":"Job ID","piece_id":"Piece ID","machine":"Machine","process":"Process","width_mm":"Width mm","height_mm":"Height mm","thickness_mm":"Thickness mm","quantity":"Qty","status":"Status"}
    for column in columns:
        tree.heading(column, text=headings[column])
        tree.column(column, width=105, stretch=True)
    scroll = ttk.Scrollbar(win, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=scroll.set)
    tree.pack(side="left", fill="both", expand=True, padx=(10,0), pady=8)
    scroll.pack(side="left", fill="y", pady=8)
    for record in preview["records"][:200]:
        tree.insert("", "end", values=[record.get(column, "") for column in columns])
    error_label = ttk.Label(win, text="", foreground="#b42318", wraplength=940)
    def refresh_error_label():
        if preview["errors"]:
            details = "; ".join(f"row {e['row']} {e['field']}: {e['error']}" for e in preview["errors"][:8])
            error_label.configure(text=details)
            error_label.pack(anchor="w", padx=10)
        else:
            error_label.pack_forget()
    refresh_error_label()
    buttons = ttk.Frame(win, padding=10)
    buttons.pack(side="bottom", fill="x")
    def remap():
        mapping = self._lxc_machine_mapping_dialog_070(path)
        if mapping is None:
            return
        try:
            updated = preview_machine_import(path, column_mapping=mapping)
            preview.clear()
            preview.update(updated)
            summary.configure(text=text["summary"].format(file=Path(path).name, valid=preview["valid_count"], errors=len(preview["errors"]), duplicates=len(preview["duplicates_in_file"])))
            for item in tree.get_children():
                tree.delete(item)
            for record in preview["records"][:200]:
                tree.insert("", "end", values=[record.get(column, "") for column in columns])
            refresh_error_label()
            import_button.configure(state="disabled" if preview["errors"] else "normal")
        except Exception as exc:
            messagebox.showerror(text["error"], str(exc), parent=win)
    def commit():
        if preview["errors"]:
            messagebox.showerror(text["error"], "; ".join(f"row {e['row']} {e['field']}: {e['error']}" for e in preview["errors"][:10]), parent=win)
            return
        if not preview["records"]:
            messagebox.showinfo("LXC", text["empty"], parent=win)
            return
        try:
            if hasattr(self, "_lxc_history_push"):
                self._lxc_history_push()
            added = append_machine_import(self.wb, preview)
            self.current_sheet = "MachineData"
            self.selected_cell = "A1"
            self._dirty = True
            self.render_sheet()
            if hasattr(self, "_lxc_refresh_sheet_tabs_v048"):
                self._lxc_refresh_sheet_tabs_v048()
            self.status.config(text=text["done"].format(count=added))
            win.destroy()
            messagebox.showinfo("LXC", text["done"].format(count=added), parent=self.root)
        except Exception as exc:
            messagebox.showerror(text["error"], str(exc), parent=win)
    ttk.Button(buttons, text=text["close"], command=win.destroy).pack(side="right", padx=4)
    ttk.Button(buttons, text=text["map"], command=remap).pack(side="right", padx=4)
    import_button = ttk.Button(buttons, text=text["import"], command=commit, state="disabled" if preview["errors"] else "normal")
    import_button.pack(side="right", padx=4)


SpreadsheetApp._lxc_machine_mapping_dialog_070 = _lxc_machine_mapping_dialog_070
SpreadsheetApp._lxc_machine_import_dialog_070 = _lxc_machine_import_dialog_070
_lxc_machine_original_refresh_menus_070 = SpreadsheetApp._refresh_menus
def _lxc_machine_refresh_menus_070(self, *args, **kwargs):
    result = _lxc_machine_original_refresh_menus_070(self, *args, **kwargs)
    if hasattr(self, "file_menu"):
        label = {"vi":"Nhập dữ liệu máy…","en":"Import machine data…","zh":"导入设备数据…"}.get(getattr(self, "lang", "vi"), "Import machine data…")
        self.file_menu.add_separator()
        self.file_menu.add_command(label=label, command=self._lxc_machine_import_dialog_070)
    return result
SpreadsheetApp._refresh_menus = _lxc_machine_refresh_menus_070
_lxc_machine_original_init_070 = SpreadsheetApp.__init__
def _lxc_machine_init_070(self, *args, **kwargs):
    _lxc_machine_original_init_070(self, *args, **kwargs)
    groups = getattr(self, "_lxc_ribbon_commands_v049", None)
    if isinstance(groups, dict):
        data = groups.setdefault("Dữ liệu", [])
        if not any(item[1] == "Nhập dữ liệu máy" for item in data):
            data.append(("⇧", "Nhập dữ liệu máy", self._lxc_machine_import_dialog_070))
        refresh = getattr(self, "_lxc_refresh_ribbon_bar_v049", None)
        if callable(refresh):
            refresh()
SpreadsheetApp.__init__ = _lxc_machine_init_070
'''

def apply_to_app_source():
    path = Path("app.py")
    source = path.read_text(encoding="utf-8")
    if "# LXC_MACHINE_IMPORT_070" in source:
        return
    source = source.replace('"Calc tích hợp trong LXC":"Embed Calc in LXC",',
        '"Calc tích hợp trong LXC":"Embed Calc in LXC","Nhập dữ liệu máy":"Import machine data",', 1)
    source = source.replace('"Calc tích hợp trong LXC":"在 LXC 中嵌入 Calc",',
        '"Calc tích hợp trong LXC":"在 LXC 中嵌入 Calc","Nhập dữ liệu máy":"导入设备数据",', 1)
    marker = '\nif __name__=="__main__":\n    main()'
    if marker not in source:
        raise SystemExit("Cannot locate final app entry point for machine-import integration.")
    source = source.replace(marker, "\n# LXC_MACHINE_IMPORT_070\n" + APP_INTEGRATION + marker, 1)
    path.write_text(source, encoding="utf-8")
    print("Machine import UI and service integrated into app.py")

if __name__ == "__main__":
    apply_to_app_source()
