"""Install the CSV import preview wizard into app.py."""
from pathlib import Path
import ast
import re

p = Path("app.py")
source = p.read_text(encoding="utf-8")
marker = "# LXC_CSV_IMPORT_WIZARD_081"
if marker in source:
    raise SystemExit("CSV import wizard 0.8.1 is already installed")

runtime = r'''
# LXC_CSV_IMPORT_WIZARD_081
def preview_csv_import(path, encoding="auto", delimiter="auto", has_header=True, preview_limit=100):
    import codecs
    import csv
    from pathlib import Path
    path = Path(path)
    raw = path.read_bytes()
    if not raw:
        raise ValueError("CSV file is empty.")
    encoding_key = str(encoding or "auto").strip().lower()
    if encoding_key == "auto":
        if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
            chosen_encoding = "utf-16"
        elif raw.startswith(b"\xef\xbb\xbf"):
            chosen_encoding = "utf-8-sig"
        else:
            chosen_encoding = None
            for candidate in ("utf-8", "cp1258", "cp1252"):
                try:
                    raw.decode(candidate)
                    chosen_encoding = candidate
                    break
                except UnicodeDecodeError:
                    continue
            if chosen_encoding is None:
                chosen_encoding = "latin-1"
    else:
        chosen_encoding = codecs.lookup(encoding_key).name
    try:
        text = raw.decode(chosen_encoding)
    except UnicodeDecodeError as exc:
        raise ValueError("The selected encoding cannot decode this CSV file.") from exc
    # Normalize physical line endings, including newlines inside quoted fields.
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    delimiter_names = {"comma": ",", "semicolon": ";", "tab": "\t", "pipe": "|"}
    delimiter_key = str(delimiter or "auto").strip().lower()
    if delimiter_key in delimiter_names:
        chosen_delimiter = delimiter_names[delimiter_key]
    elif delimiter_key == "auto":
        try:
            chosen_delimiter = csv.Sniffer().sniff(text[:65536], delimiters=",;\t|").delimiter
        except csv.Error:
            sample = text[:65536]
            scores = {}
            for candidate in (",", ";", "\t", "|"):
                try:
                    parsed = list(csv.reader(sample.splitlines(), delimiter=candidate))
                    widths = [len(row) for row in parsed[:40]]
                    multi = [w for w in widths if w > 1]
                    scores[candidate] = (len(multi), len(set(multi)) == 1, max(multi or [0]))
                except csv.Error:
                    scores[candidate] = (0, False, 0)
            chosen_delimiter = max(scores, key=lambda key: scores[key])
    elif len(delimiter_key) == 1:
        chosen_delimiter = delimiter_key
    else:
        raise ValueError("Delimiter must be auto, comma, semicolon, tab, pipe or one character.")
    rows = list(csv.reader(text.splitlines(keepends=True), delimiter=chosen_delimiter))
    if not rows:
        raise ValueError("CSV file contains no rows.")
    width = max((len(row) for row in rows), default=0)
    if width == 0:
        raise ValueError("CSV file contains no columns.")
    warnings = []
    ragged = [i + 1 for i, row in enumerate(rows) if len(row) != width]
    if ragged:
        warnings.append("Rows with different column counts were padded or clipped: " +
                        ", ".join(str(x) for x in ragged[:20]))
    normalized = [list(row[:width]) + [""] * max(0, width - len(row)) for row in rows]
    normalized = [row for row in normalized if any(str(value).strip() for value in row)]
    if has_header:
        raw_headers = [str(v).strip() for v in normalized[0]]
        headers = []
        used = {}
        for index, value in enumerate(raw_headers, start=1):
            base = value or "Column " + str(index)
            used[base] = used.get(base, 0) + 1
            headers.append(base if used[base] == 1 else base + " (" + str(used[base]) + ")")
        data_rows = normalized[1:]
    else:
        headers = ["Column " + str(i) for i in range(1, width + 1)]
        data_rows = normalized
    if not data_rows:
        warnings.append("The file contains a header but no data rows." if has_header else "No data rows found.")
    return {
        "source": str(path),
        "encoding": chosen_encoding,
        "delimiter": chosen_delimiter,
        "has_header": bool(has_header),
        "headers": headers,
        "rows": normalized,
        "data_rows": data_rows,
        "row_count": len(data_rows),
        "column_count": width,
        "preview_rows": data_rows[:max(1, min(int(preview_limit), 500))],
        "warnings": warnings,
        "errors": [],
    }


def _lxc_csv_convert(value, kind="general", decimal_separator=".", thousands_separator=None):
    import datetime
    import re
    if value is None or value == "":
        return None
    text = str(value).strip()
    kind = str(kind or "general").lower()
    if kind == "text":
        return str(value)
    if kind == "boolean":
        lowered = text.casefold()
        if lowered in ("true", "yes", "1", "đúng", "是"):
            return True
        if lowered in ("false", "no", "0", "sai", "否"):
            return False
        raise ValueError("Expected TRUE/FALSE, YES/NO or 1/0.")
    if kind in ("integer", "decimal", "number", "general"):
        candidate = text
        if thousands_separator:
            candidate = candidate.replace(str(thousands_separator), "")
        if decimal_separator != ".":
            candidate = candidate.replace(str(decimal_separator), ".")
        if kind == "general" and re.fullmatch(r"[+-]?0\d+", candidate):
            return str(value)
        if kind == "general" and not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?", candidate):
            if text.casefold() in ("true", "false"):
                return text.casefold() == "true"
            return value
        try:
            number = float(candidate)
        except ValueError:
            if kind == "general":
                return value
            raise ValueError("Expected a number.")
        if kind == "integer":
            if not number.is_integer():
                raise ValueError("Expected an integer.")
            return int(number)
        if number.is_integer() and "." not in candidate and "e" not in candidate.lower():
            return int(number)
        return number
    if kind == "date":
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%Y/%m/%d"):
            try:
                return datetime.datetime.strptime(text, fmt).date()
            except ValueError:
                continue
        raise ValueError("Expected a recognizable date.")
    raise ValueError("Unsupported column type: " + kind)


def import_csv_to_workbook(workbook, preview, sheet_name=None, column_types=None,
                           decimal_separator=".", thousands_separator=None):
    if preview.get("errors"):
        raise ValueError("CSV preview contains errors; import was cancelled.")
    headers = list(preview.get("headers") or [])
    data_rows = list(preview.get("data_rows") or [])
    if not headers:
        raise ValueError("CSV preview has no columns.")
    base_name = str(sheet_name or "CSV Import").strip() or "CSV Import"
    name = base_name[:31]
    suffix = 2
    while name in workbook.sheetnames:
        tail = " " + str(suffix)
        name = base_name[:31-len(tail)] + tail
        suffix += 1
    types = dict(column_types or {})
    allowed = {"general", "text", "integer", "decimal", "date", "boolean"}
    invalid = {str(k): str(v) for k, v in types.items() if str(v).lower() not in allowed}
    if invalid:
        raise ValueError("Unsupported column type(s): " + ", ".join(sorted(invalid)))
    converted = []
    for row_no, row in enumerate(data_rows, start=2 if preview.get("has_header") else 1):
        result = []
        for col_no, header in enumerate(headers):
            value = row[col_no] if col_no < len(row) else ""
            kind = str(types.get(header, "general")).lower()
            try:
                result.append(_lxc_csv_convert(value, kind, decimal_separator, thousands_separator))
            except ValueError as exc:
                raise ValueError("Row " + str(row_no) + ", column " + str(header) + ": " + str(exc)) from exc
        converted.append(result)
    ws = workbook.create_sheet(name)
    ws.append(headers)
    for row in converted:
        ws.append(row)
    if ws.max_row >= 1:
        from openpyxl.styles import Font
        from copy import copy
        for cell in ws[1]:
            font = copy(cell.font)
            font.bold = True
            cell.font = font
        for row_index, row in enumerate(converted, start=2):
            for col_index, value in enumerate(row, start=1):
                cell = ws.cell(row=row_index, column=col_index)
                if isinstance(value, str) and value.startswith(("=", "+", "-", "@")):
                    cell.data_type = "s"
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    return ws


def _lxc_csv_import_wizard(self):
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    from pathlib import Path
    selected = filedialog.askopenfilename(
        parent=self.root,
        title="Import CSV",
        filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
    )
    if not selected:
        return
    dialog = tk.Toplevel(self.root)
    dialog.title("CSV Import Wizard")
    dialog.geometry("980x620")
    dialog.minsize(760, 480)
    dialog.transient(self.root)
    dialog.grab_set()
    controls = ttk.Frame(dialog, padding=10)
    controls.pack(fill="x")
    encoding_var = tk.StringVar(value="auto")
    delimiter_var = tk.StringVar(value="auto")
    header_var = tk.BooleanVar(value=True)
    decimal_var = tk.StringVar(value=".")
    ttk.Label(controls, text="Encoding").grid(row=0, column=0, sticky="w")
    ttk.Combobox(controls, textvariable=encoding_var, values=("auto","utf-8-sig","utf-16","cp1258","cp1252"), state="readonly", width=14).grid(row=0, column=1, padx=5)
    ttk.Label(controls, text="Delimiter").grid(row=0, column=2, sticky="w")
    ttk.Combobox(controls, textvariable=delimiter_var, values=("auto","comma","semicolon","tab","pipe"), state="readonly", width=12).grid(row=0, column=3, padx=5)
    ttk.Checkbutton(controls, text="First row contains headers", variable=header_var).grid(row=0, column=4, padx=8)
    ttk.Label(controls, text="Decimal separator").grid(row=1, column=0, sticky="w", pady=8)
    ttk.Combobox(controls, textvariable=decimal_var, values=(".",","), state="readonly", width=5).grid(row=1, column=1, sticky="w", padx=5)
    ttk.Label(controls, text=Path(selected).name).grid(row=1, column=2, columnspan=3, sticky="w")
    status = tk.StringVar(value="Choose import options and preview the file.")
    ttk.Label(dialog, textvariable=status, padding=(10,0)).pack(fill="x")
    table_frame = ttk.Frame(dialog, padding=10)
    table_frame.pack(fill="both", expand=True)
    tree = ttk.Treeview(table_frame, show="headings")
    ybar = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
    xbar = ttk.Scrollbar(table_frame, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=ybar.set, xscrollcommand=xbar.set)
    tree.grid(row=0,column=0,sticky="nsew")
    ybar.grid(row=0,column=1,sticky="ns")
    xbar.grid(row=1,column=0,sticky="ew")
    table_frame.rowconfigure(0,weight=1)
    table_frame.columnconfigure(0,weight=1)
    type_frame = ttk.Frame(dialog, padding=(10,0,10,8))
    type_frame.pack(fill="x")
    type_vars = {}
    preview_state = {"value": None}
    def refresh():
        try:
            data = preview_csv_import(selected, encoding_var.get(), delimiter_var.get(), header_var.get())
            preview_state["value"] = data
            tree.delete(*tree.get_children())
            columns = ["csv_col_" + str(index) for index in range(len(data["headers"]))]
            tree["columns"] = columns
            for index, header in enumerate(data["headers"]):
                tree.heading(columns[index], text=header)
                tree.column(columns[index], width=130, minwidth=70, stretch=True)
            for row in data["preview_rows"]:
                tree.insert("", "end", values=row)
            for child in type_frame.winfo_children():
                child.destroy()
            type_vars.clear()
            ttk.Label(type_frame, text="Column types:").pack(side="left", padx=(0,8))
            for header in data["headers"][:12]:
                group = ttk.Frame(type_frame)
                group.pack(side="left", padx=3)
                ttk.Label(group, text=header[:14]).pack()
                variable = tk.StringVar(value="general")
                ttk.Combobox(group, textvariable=variable, values=("general","text","integer","decimal","date","boolean"), state="readonly", width=10).pack()
                type_vars[header] = variable
            status.set(str(data["row_count"]) + " rows, " + str(data["column_count"]) +
                       " columns | " + data["encoding"] + " | " +
                       repr(data["delimiter"]) + " | preview " + str(len(data["preview_rows"])) + " rows")
            if data["warnings"]:
                status.set(status.get() + " | " + " ".join(data["warnings"]))
        except Exception as exc:
            preview_state["value"] = None
            status.set("Preview error: " + str(exc))
            tree.delete(*tree.get_children())
    def do_import():
        data = preview_state.get("value")
        if data is None:
            refresh()
            data = preview_state.get("value")
        if data is None:
            messagebox.showerror("CSV Import", status.get(), parent=dialog)
            return
        types = {name: variable.get() for name, variable in type_vars.items()}
        try:
            if hasattr(self, "_lxc_history_push"):
                self._lxc_history_push()
            ws = import_csv_to_workbook(self.wb, data, column_types=types,
                                        decimal_separator=decimal_var.get())
            self.current_sheet = ws.title
            self.selected_cell = "A1"
            self.render_sheet()
            messagebox.showinfo("CSV Import", "Imported " + str(data["row_count"]) +
                                " rows into " + ws.title + ".", parent=dialog)
            dialog.destroy()
        except Exception as exc:
            messagebox.showerror("CSV Import", str(exc), parent=dialog)
    buttons = ttk.Frame(dialog, padding=10)
    buttons.pack(fill="x")
    ttk.Button(buttons, text="Refresh preview", command=refresh).pack(side="left")
    ttk.Button(buttons, text="Import", command=do_import).pack(side="right", padx=5)
    ttk.Button(buttons, text="Cancel", command=dialog.destroy).pack(side="right")
    encoding_var.trace_add("write", lambda *_: refresh())
    delimiter_var.trace_add("write", lambda *_: refresh())
    header_var.trace_add("write", lambda *_: refresh())
    refresh()
    return dialog


SpreadsheetApp.import_csv_wizard = _lxc_csv_import_wizard
SpreadsheetApp.preview_csv_import = staticmethod(preview_csv_import)
SpreadsheetApp.import_csv_to_workbook = staticmethod(import_csv_to_workbook)

# Register after the full ribbon has been assembled; after_idle handles later wrappers.
def _lxc_csv_register_ribbon_081(self):
    groups = getattr(self, "_lxc_ribbon_commands_v049", None)
    if isinstance(groups, dict):
        items = groups.setdefault("Dữ liệu", [])
        if not any(item[1] == "Nhập CSV" for item in items):
            items.append(("⇩", "Nhập CSV", self.import_csv_wizard))
        refresh = getattr(self, "_lxc_refresh_ribbon_bar_v049", None)
        if callable(refresh):
            refresh()

_lxc_csv_original_init_081 = SpreadsheetApp.__init__
def _lxc_csv_init_081(self, *args, **kwargs):
    _lxc_csv_original_init_081(self, *args, **kwargs)
    _lxc_csv_register_ribbon_081(self)
    try:
        self.root.after_idle(lambda: _lxc_csv_register_ribbon_081(self))
    except Exception:
        pass
SpreadsheetApp.__init__ = _lxc_csv_init_081
'''
anchor = re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", source)
if not anchor:
    raise SystemExit("Application startup guard not found")
candidate = source[:anchor.start()] + runtime + "\n\n" + source[anchor.start():]
ast.parse(candidate)
p.write_text(candidate, encoding="utf-8")
print("CSV import wizard 0.8.1 installed")
