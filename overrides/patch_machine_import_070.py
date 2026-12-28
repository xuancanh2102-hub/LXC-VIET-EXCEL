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
        # Normalize physical line endings before csv.reader. With newline="",
        # the csv module intentionally preserves CRLF inside quoted fields;
        # normalize these embedded newlines for cross-platform workbook data.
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
                    if value < 0:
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
    if sheet_name in workbook.sheetnames:
        ws = workbook[sheet_name]
    else:
        ws = workbook.create_sheet(sheet_name)
    fields = ["machine", "process", "job_id", "piece_id", "timestamp",
              "width_mm", "height_mm", "thickness_mm", "quantity", "status",
              "source_file", "source_row"]
    if ws.max_row == 1 and all(cell.value is None for cell in ws[1]):
        for col, field in enumerate(fields, start=1):
            ws.cell(row=1, column=col, value=field)
    existing = set()
    if deduplicate:
        header = [cell.value for cell in ws[1]]
        if "piece_id" in header:
            pcol = header.index("piece_id")
            jcol = header.index("job_id") if "job_id" in header else None
            for row in ws.iter_rows(min_row=2, values_only=True):
                job = row[jcol] if jcol is not None and jcol < len(row) else ""
                piece = row[pcol] if pcol < len(row) else ""
                if piece not in (None, ""):
                    existing.add((str(job or "").strip(), str(piece).strip()))
    added = 0
    for record in preview["records"]:
        key = (str(record.get("job_id", "")).strip(), str(record["piece_id"]).strip())
        if deduplicate and key in existing:
            continue
        ws.append([record.get(field) for field in fields])
        existing.add(key)
        added += 1
    return added


def install():
    import app
    app.preview_machine_import = preview_machine_import
    app.append_machine_import = append_machine_import
    app.SpreadsheetApp.preview_machine_import = lambda self, path, **kw: preview_machine_import(path, **kw)
    app.SpreadsheetApp.append_machine_import = lambda self, preview, **kw: append_machine_import(self.wb, preview, **kw)
    print("Machine import service installed")


if __name__ == "__main__":
    install()
