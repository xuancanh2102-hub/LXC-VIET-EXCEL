from pathlib import Path
import re

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_AUTOFIT_RESIZE_050" in s:
    raise SystemExit("AutoFit/column resize patch already applied")
if "class SpreadsheetApp" not in s:
    raise SystemExit("SpreadsheetApp class missing")

runtime = r'''
# LXC_AUTOFIT_RESIZE_050
# Logical (100% zoom) sizes are stored sparsely; untouched rows and columns
# retain the normal Excel-like default dimensions.
def _lxc_size_maps_v050(self):
    if not hasattr(self, "_lxc_col_widths_v050"):
        self._lxc_col_widths_v050 = {}
    if not hasattr(self, "_lxc_row_heights_v050"):
        self._lxc_row_heights_v050 = {}
    if not hasattr(self, "_lxc_size_prefix_cache_v050"):
        self._lxc_size_prefix_cache_v050 = {}

def _lxc_store_col_dimension_v050(self, col, logical):
    ws = self._sheet()
    dimension = ws.column_dimensions[col_name(int(col))]
    dimension.width = max(1.0, float(logical) / 7.0)

def _lxc_store_row_dimension_v050(self, row, logical):
    ws = self._sheet()
    ws.row_dimensions[int(row)].height = max(1.0, float(logical) * 0.75)

def _lxc_load_sheet_sizes_v050(self, ws=None):
    if ws is None:
        ws = self._sheet()
    self._lxc_col_widths_v050 = {}
    self._lxc_row_heights_v050 = {}
    for key, dimension in ws.column_dimensions.items():
        try:
            if dimension.width is not None and dimension.customWidth:
                first = int(dimension.min or 0)
                last = int(dimension.max or 0)
                # A ColumnDimension created through ws.column_dimensions["C"]
                # may not have min/max populated until the workbook is serialized.
                # Recover its index from the dictionary key in that case.
                if first <= 0:
                    try:
                        from openpyxl.utils.cell import column_index_from_string
                        first = column_index_from_string(str(key))
                    except (TypeError, ValueError):
                        first = 0
                if last < first:
                    last = first
                if first > 0:
                    for index in range(first, last + 1):
                        self._lxc_col_widths_v050[index] = max(40, min(480, int(round(dimension.width * 7.0))))
        except (TypeError, ValueError, AttributeError):
            continue
    for key, dimension in ws.row_dimensions.items():
        try:
            if dimension.height is not None and dimension.customHeight:
                self._lxc_row_heights_v050[int(key)] = max(20, min(360, int(round(dimension.height / 0.75))))
        except (TypeError, ValueError, AttributeError):
            continue
    self._lxc_size_prefix_cache_v050 = {}
    return bool(self._lxc_col_widths_v050 or self._lxc_row_heights_v050)

def _lxc_size_prefix_v050(self, axis):
    _lxc_size_maps_v050(self)
    zoom = max(70, min(160, int(getattr(self, "_zoom_percent", 100))))
    cw, rh, _, _ = _lxc_grid_metrics_v048(self)
    default = cw if axis == "col" else rh
    source = self._lxc_col_widths_v050 if axis == "col" else self._lxc_row_heights_v050
    key = (axis, zoom, tuple(sorted(source.items())))
    cached = self._lxc_size_prefix_cache_v050.get(axis)
    if cached is not None and cached[0] == key:
        return default, cached[1], cached[2]
    keys = []
    prefix = [0]
    scale = zoom / 100.0
    for index, logical_size in sorted(source.items()):
        if index < 1:
            continue
        delta = int(round(logical_size * scale)) - default
        if delta:
            keys.append(index)
            prefix.append(prefix[-1] + delta)
    self._lxc_size_prefix_cache_v050[axis] = (key, keys, prefix)
    return default, keys, prefix

def _lxc_grid_col_x_v050(self, col):
    from bisect import bisect_left
    _, _, rowhead, _ = _lxc_grid_metrics_v048(self)
    default, keys, prefix = _lxc_size_prefix_v050(self, "col")
    col = max(1, min(MAX_COLS + 1, int(col)))
    return rowhead + (col - 1) * default + prefix[bisect_left(keys, col)]

def _lxc_grid_row_y_v050(self, row):
    from bisect import bisect_left
    _, _, _, colhead = _lxc_grid_metrics_v048(self)
    default, keys, prefix = _lxc_size_prefix_v050(self, "row")
    row = max(1, min(MAX_ROWS + 1, int(row)))
    return colhead + (row - 1) * default + prefix[bisect_left(keys, row)]

def _lxc_grid_find_col_v050(self, x):
    lo, hi = 1, MAX_COLS
    while lo <= hi:
        mid = (lo + hi) // 2
        left = _lxc_grid_col_x_v050(self, mid)
        right = _lxc_grid_col_x_v050(self, mid + 1)
        if x < left:
            hi = mid - 1
        elif x >= right:
            lo = mid + 1
        else:
            return mid
    return max(1, min(MAX_COLS, lo))

def _lxc_grid_find_row_v050(self, y):
    lo, hi = 1, MAX_ROWS
    while lo <= hi:
        mid = (lo + hi) // 2
        top = _lxc_grid_row_y_v050(self, mid)
        bottom = _lxc_grid_row_y_v050(self, mid + 1)
        if y < top:
            hi = mid - 1
        elif y >= bottom:
            lo = mid + 1
        else:
            return mid
    return max(1, min(MAX_ROWS, lo))

def _lxc_font_for_cell_v050(self, cell, cache):
    import tkinter.font as tkfont
    font = cell.font
    family = font.name or "Segoe UI"
    size = max(7, min(24, int(font.sz or 10)))
    weight = "bold" if font.bold else "normal"
    slant = "italic" if font.italic else "roman"
    key = (family, size, weight, slant)
    if key not in cache:
        root = getattr(self, "root", None)
        # Headless compatibility tests use a lightweight root stub without Tcl.
        # Keep AutoFit deterministic there instead of constructing a Tk font.
        if root is None or not callable(getattr(getattr(root, "tk", None), "call", None)):
            class _LxcFallbackFont:
                def measure(self, value):
                    return max(1, int(round(len(str(value)) * size * 0.62)))
                def metrics(self, metric=None):
                    value = max(10, int(round(size * 1.4)))
                    return value if metric == "linespace" else {"linespace": value}
            cache[key] = _LxcFallbackFont()
        else:
            cache[key] = tkfont.Font(root=root, family=family, size=size,
                                     weight=weight, slant=slant)
    return cache[key]

def _lxc_measure_cell_v050(self, cell, cache):
    try:
        value = _lxc_cell_display_v048(self, cell)
    except Exception:
        value = "" if cell.value is None else str(cell.value)
    font = _lxc_font_for_cell_v050(self, cell, cache)
    lines = str(value).splitlines() or [""]
    width = max((font.measure(line) for line in lines), default=0)
    return width, max(1, len(lines)), font.metrics("linespace"), lines, font

def _lxc_autofit_column_v050(self, col):
    _lxc_size_maps_v050(self)
    ws = self._sheet()
    cache = {}
    best = 48
    for cell in getattr(ws, "_cells", {}).values():
        if cell.column != col or cell.value is None:
            continue
        width, _, _, _, _ = _lxc_measure_cell_v050(self, cell, cache)
        best = max(best, width + 18 + int((cell.alignment.indent or 0) * 12))
    zoom = max(70, min(160, int(getattr(self, "_zoom_percent", 100))))
    logical = max(48, min(360, int(round(best / (zoom / 100.0)))))
    self._lxc_col_widths_v050[col] = logical
    _lxc_store_col_dimension_v050(self, col, logical)
    self._lxc_size_prefix_cache_v050.clear()
    return logical

def _lxc_autofit_row_v050(self, row):
    _lxc_size_maps_v050(self)
    ws = self._sheet()
    cache = {}
    required = 26
    zoom = max(70, min(160, int(getattr(self, "_zoom_percent", 100))))
    for cell in getattr(ws, "_cells", {}).values():
        if cell.row != row or cell.value is None:
            continue
        _, explicit_lines, line_height, lines, font = _lxc_measure_cell_v050(self, cell, cache)
        col_left = _lxc_grid_col_x_v050(self, cell.column)
        col_right = _lxc_grid_col_x_v050(self, cell.column + 1)
        available = max(24, col_right - col_left - 16)
        line_count = explicit_lines
        if cell.alignment.wrap_text:
            wrapped = 0
            for line in lines:
                wrapped += max(1, (font.measure(line) + available - 1) // available)
            line_count = max(line_count, wrapped)
        required = max(required, line_count * line_height + 8)
    logical = max(24, min(260, int(round(required / (zoom / 100.0)))))
    self._lxc_row_heights_v050[row] = logical
    _lxc_store_row_dimension_v050(self, row, logical)
    self._lxc_size_prefix_cache_v050.clear()
    return logical

def _lxc_autofit_all_v050(self):
    _lxc_size_maps_v050(self)
    ws = self._sheet()
    cache = {}
    col_widths = {}
    row_cells = {}
    cells = list(getattr(ws, "_cells", {}).values())
    truncated = len(cells) > 100000
    for cell in cells[:100000]:
        if cell.value is None:
            continue
        width, lines, line_height, parts, font = _lxc_measure_cell_v050(self, cell, cache)
        width += 18 + int((cell.alignment.indent or 0) * 12)
        col_widths[cell.column] = max(col_widths.get(cell.column, 48), width)
        row_cells.setdefault(cell.row, []).append((cell, lines, line_height, parts, font))
    zoom = max(70, min(160, int(getattr(self, "_zoom_percent", 100))))
    scale = zoom / 100.0
    self._lxc_col_widths_v050 = {
        col: max(48, min(360, int(round(width / scale))))
        for col, width in col_widths.items()
    }
    for col, logical in self._lxc_col_widths_v050.items():
        _lxc_store_col_dimension_v050(self, col, logical)
    self._lxc_size_prefix_cache_v050.clear()
    row_heights = {}
    for row, items in row_cells.items():
        required = 26
        for cell, explicit_lines, line_height, parts, font in items:
            available = max(24, _lxc_grid_col_x_v050(self, cell.column + 1)
                            - _lxc_grid_col_x_v050(self, cell.column) - 16)
            line_count = explicit_lines
            if cell.alignment.wrap_text:
                wrapped = sum(max(1, (font.measure(line) + available - 1) // available)
                              for line in parts)
                line_count = max(line_count, wrapped)
            required = max(required, line_count * line_height + 8)
        row_heights[row] = max(24, min(260, int(round(required / scale))))
    self._lxc_row_heights_v050 = row_heights
    for row, logical in self._lxc_row_heights_v050.items():
        _lxc_store_row_dimension_v050(self, row, logical)
    self._lxc_size_prefix_cache_v050.clear()
    self._lxc_autofit_sheet_key_v050 = (id(self.wb), self.current_sheet)
    try:
        if truncated:
            self.status.config(text="AutoFit đã tính 100.000 ô đầu tiên để giữ tốc độ; hãy AutoFit lại theo vùng nhỏ hơn nếu cần.")
        else:
            self.status.config(text="Đã tự động căn kích thước hàng và cột theo nội dung.")
    except Exception:
        pass
    self._lxc_grid_draw_v048()
    return len(cells)

def _lxc_autofit_cell_v050(self, coordinate):
    try:
        cell = self._sheet()[coordinate]
        _lxc_autofit_column_v050(self, cell.column)
        _lxc_autofit_row_v050(self, cell.row)
        self._lxc_grid_draw_v048()
    except Exception:
        pass

def _lxc_header_boundary_v050(self, x, y, tolerance=5):
    _, _, rowhead, colhead = _lxc_grid_metrics_v048(self)
    if y < 0 or x < 0:
        return None
    if y < colhead and x >= rowhead:
        col = _lxc_grid_find_col_v050(self, x)
        candidates = []
        if col > 1:
            candidates.append((abs(x - _lxc_grid_col_x_v050(self, col)), col - 1))
        candidates.append((abs(x - _lxc_grid_col_x_v050(self, col + 1)), col))
        distance, index = min(candidates)
        if distance <= tolerance:
            return ("col", index)
    if x < rowhead and y >= colhead:
        row = _lxc_grid_find_row_v050(self, y)
        candidates = []
        if row > 1:
            candidates.append((abs(y - _lxc_grid_row_y_v050(self, row)), row - 1))
        candidates.append((abs(y - _lxc_grid_row_y_v050(self, row + 1)), row))
        distance, index = min(candidates)
        if distance <= tolerance:
            return ("row", index)
    return None

def _lxc_grid_resize_hover_v050(self, event):
    try:
        x = self.grid_canvas.canvasx(event.x)
        y = self.grid_canvas.canvasy(event.y)
        hit = _lxc_header_boundary_v050(self, x, y)
        if hit and hit[0] == "col":
            self.grid_canvas.configure(cursor="sb_h_double_arrow")
        elif hit and hit[0] == "row":
            self.grid_canvas.configure(cursor="sb_v_double_arrow")
        else:
            self.grid_canvas.configure(cursor="")
    except Exception:
        pass

def _lxc_grid_click_autofit_v050(self, event):
    canvas = self.grid_canvas
    x = canvas.canvasx(event.x)
    y = canvas.canvasy(event.y)
    cw, rh, rowhead, colhead = _lxc_grid_metrics_v048(self)
    hit = _lxc_header_boundary_v050(self, x, y)
    if hit:
        kind, index = hit
        if kind == "col":
            self._lxc_resize_drag_v050 = ("col", index, x, self._lxc_grid_col_x_v050(self, index + 1)
                                          - self._lxc_grid_col_x_v050(self, index))
        else:
            self._lxc_resize_drag_v050 = ("row", index, y, self._lxc_grid_row_y_v050(self, index + 1)
                                          - self._lxc_grid_row_y_v050(self, index))
        return "break"
    if y < colhead and x >= rowhead:
        col = _lxc_grid_find_col_v050(self, x)
        current = self._sheet()[self.selected_cell]
        row = current.row
        self.selected_cell = f"{col_name(col)}{row}"
        self.cell_var.set(self.selected_cell)
        value = self._sheet()[self.selected_cell].value
        self.formula_var.set("" if value is None else str(value))
        self._lxc_selection_anchor_v048 = (1, col)
        self._lxc_selection_range_v048 = (1, col, MAX_ROWS, col)
        self._lxc_grid_draw_v048()
        return "break"
    if x < rowhead and y >= colhead:
        row = _lxc_grid_find_row_v050(self, y)
        current = self._sheet()[self.selected_cell]
        col = current.column
        self.selected_cell = f"{col_name(col)}{row}"
        self.cell_var.set(self.selected_cell)
        value = self._sheet()[self.selected_cell].value
        self.formula_var.set("" if value is None else str(value))
        self._lxc_selection_anchor_v048 = (row, 1)
        self._lxc_selection_range_v048 = (row, 1, row, MAX_COLS)
        self._lxc_grid_draw_v048()
        return "break"
    if x < rowhead or y < colhead:
        return "break"
    col = _lxc_grid_find_col_v050(self, x)
    row = _lxc_grid_find_row_v050(self, y)
    if 1 <= row <= MAX_ROWS and 1 <= col <= MAX_COLS:
        self.selected_cell = f"{col_name(col)}{row}"
        self._lxc_selection_anchor_v048 = (row, col)
        self._lxc_selection_range_v048 = (row, col, row, col)
        self.cell_var.set(self.selected_cell)
        value = self._sheet()[self.selected_cell].value
        self.formula_var.set("" if value is None else str(value))
        self._lxc_grid_draw_v048()
        canvas.focus_set()
    return "break"

def _lxc_grid_drag_autofit_v050(self, event):
    resize = getattr(self, "_lxc_resize_drag_v050", None)
    if not resize:
        anchor = getattr(self, "_lxc_selection_anchor_v048", None)
        if not anchor:
            return "break"
        x = self.grid_canvas.canvasx(event.x)
        y = self.grid_canvas.canvasy(event.y)
        row = _lxc_grid_find_row_v050(self, y)
        col = _lxc_grid_find_col_v050(self, x)
        self._lxc_selection_range_v048 = (anchor[0], anchor[1], row, col)
        self.selected_cell = f"{col_name(col)}{row}"
        self.cell_var.set(self.selected_cell)
        value = self._sheet()[self.selected_cell].value
        self.formula_var.set("" if value is None else str(value))
        self._lxc_grid_draw_v048()
        return "break"
    kind, index, start, original = resize
    zoom = max(70, min(160, int(getattr(self, "_zoom_percent", 100))))
    if kind == "col":
        current = self.grid_canvas.canvasx(event.x)
    else:
        current = self.grid_canvas.canvasy(event.y)
    logical = max(40, min(480, int(round((original + current - start) / (zoom / 100.0)))))
    if kind == "col":
        self._lxc_col_widths_v050[index] = logical
        _lxc_store_col_dimension_v050(self, index, logical)
    else:
        self._lxc_row_heights_v050[index] = logical
        _lxc_store_row_dimension_v050(self, index, logical)
    self._lxc_size_prefix_cache_v050.clear()
    self._lxc_grid_draw_v048()
    return "break"

def _lxc_grid_release_resize_v050(self, event=None):
    self._lxc_resize_drag_v050 = None
    return "break"

def _lxc_grid_begin_edit_autofit_v050(self, event=None):
    if event is not None and hasattr(event, "x"):
        x = self.grid_canvas.canvasx(event.x)
        y = self.grid_canvas.canvasy(event.y)
        hit = _lxc_header_boundary_v050(self, x, y)
        if hit:
            if hit[0] == "col":
                _lxc_autofit_column_v050(self, hit[1])
                self.status.config(text=f"Đã AutoFit cột {col_name(hit[1])}.")
            else:
                _lxc_autofit_row_v050(self, hit[1])
                self.status.config(text=f"Đã AutoFit hàng {hit[1]}.")
            self._lxc_grid_draw_v048()
            return "break"
    editor = getattr(self, "_grid_editor", None)
    if editor is not None and editor.winfo_exists():
        self._lxc_grid_finish_edit_v048(True)
    cell = self._sheet()[self.selected_cell]
    x = _lxc_grid_col_x_v050(self, cell.column) - self.grid_canvas.canvasx(0)
    y = _lxc_grid_row_y_v050(self, cell.row) - self.grid_canvas.canvasy(0)
    width = _lxc_grid_col_x_v050(self, cell.column + 1) - _lxc_grid_col_x_v050(self, cell.column)
    height = _lxc_grid_row_y_v050(self, cell.row + 1) - _lxc_grid_row_y_v050(self, cell.row)
    self._grid_editor = tk.Entry(self.grid_canvas, font=("Segoe UI", 10), bd=1, relief="solid")
    self._grid_editor.insert(0, "" if cell.value is None else str(cell.value))
    self._grid_editor_window_v050 = self.grid_canvas.create_window(
        x + width / 2, y + height / 2, window=self._grid_editor,
        width=max(40, width - 2), height=max(18, height - 2))
    self._grid_editor.focus_set()
    self._grid_editor.selection_range(0, "end")
    self._grid_editor.bind("<Return>", lambda e: _lxc_grid_finish_edit_v048(self, True))
    self._grid_editor.bind("<FocusOut>", lambda e: _lxc_grid_finish_edit_v048(self, True))
    self._grid_editor.bind("<Escape>", lambda e: _lxc_grid_finish_edit_v048(self, False))
    return "break"

def _lxc_cell_color_v048(color, default):
    """Convert an openpyxl Color to a Tk-safe #RRGGBB value."""
    if color is None:
        return default
    try:
        kind = getattr(color, "type", None)
        if kind == "rgb":
            value = str(getattr(color, "rgb", "") or "")
            if len(value) in (6, 8):
                return "#" + value[-6:]
        if kind == "indexed":
            from openpyxl.styles.colors import COLOR_INDEX
            index = int(color.indexed)
            if 0 <= index < len(COLOR_INDEX):
                return "#" + COLOR_INDEX[index][-6:]
        if kind == "theme":
            # Theme indices are workbook-specific; retain the neutral default
            # rather than applying a misleading hard-coded theme palette.
            return default
    except (TypeError, ValueError, AttributeError, IndexError):
        pass
    return default

def _lxc_grid_draw_autofit_v050(self):
    zoom = max(70, min(160, int(getattr(self, "_zoom_percent", 100))))
    self._zoom_percent = zoom
    if not hasattr(self, "grid_canvas") or not self.grid_canvas.winfo_exists():
        return
    _lxc_size_maps_v050(self)
    canvas = self.grid_canvas
    canvas.delete("all")
    _, _, rowhead, colhead = _lxc_grid_metrics_v048(self)
    total_w = _lxc_grid_col_x_v050(self, MAX_COLS + 1)
    total_h = _lxc_grid_row_y_v050(self, MAX_ROWS + 1)
    canvas.configure(scrollregion=(0, 0, total_w, total_h))
    left = canvas.canvasx(0)
    top = canvas.canvasy(0)
    right = left + max(1, canvas.winfo_width())
    bottom = top + max(1, canvas.winfo_height())
    canvas.create_rectangle(left, top, right, top + colhead, fill="#e6f0fa", outline="")
    canvas.create_rectangle(left, top, left + rowhead, bottom, fill="#eaf2f8", outline="")
    canvas.create_rectangle(left, top, left + rowhead, top + colhead, fill="#d7e6f4", outline="#c3d3e1")
    first_col = _lxc_grid_find_col_v050(self, max(left, rowhead))
    last_col = min(MAX_COLS, _lxc_grid_find_col_v050(self, max(right, rowhead)) + 1)
    first_row = _lxc_grid_find_row_v050(self, max(top, colhead))
    last_row = min(MAX_ROWS, _lxc_grid_find_row_v050(self, max(bottom, colhead)) + 1)
    ws = self._sheet()
    selected = ws[self.selected_cell]
    sel_row, sel_col = selected.row, selected.column
    rrange = getattr(self, "_lxc_selection_range_v048", (sel_row, sel_col, sel_row, sel_col))
    r1, c1, r2, c2 = rrange
    if r1 > r2: r1, r2 = r2, r1
    if c1 > c2: c1, c2 = c2, c1
    for col in range(first_col, last_col + 1):
        x = _lxc_grid_col_x_v050(self, col)
        width = _lxc_grid_col_x_v050(self, col + 1) - x
        fill = "#d3e8fb" if c1 <= col <= c2 else "#e6f0fa"
        canvas.create_rectangle(x, top, x + width, top + colhead, fill=fill, outline="#c4d4e2")
        canvas.create_text(x + width / 2, top + colhead / 2, text=col_name(col),
                           fill="#244f75", font=("Segoe UI", max(7, round(9 * zoom / 100)), "bold"))
    for row in range(first_row, last_row + 1):
        y = _lxc_grid_row_y_v050(self, row)
        height = _lxc_grid_row_y_v050(self, row + 1) - y
        canvas.create_rectangle(left, y, left + rowhead, y + height,
                                fill="#d3e8fb" if r1 <= row <= r2 else "#eff5fa",
                                outline="#d4e0e9")
        canvas.create_text(left + rowhead / 2, y + height / 2, text=str(row),
                           fill="#55718a", font=("Segoe UI", max(7, round(9 * zoom / 100))))
        col = first_col
        while col <= last_col:
            cell = ws.cell(row, col)
            x = _lxc_grid_col_x_v050(self, col)
            merge_cols = 1
            merge_rows = 1
            skip = False
            for merged in ws.merged_cells.ranges:
                if cell.coordinate in merged:
                    if cell.coordinate != merged.start_cell.coordinate:
                        skip = True
                    else:
                        merge_cols = merged.max_col - merged.min_col + 1
                        merge_rows = merged.max_row - merged.min_row + 1
                    break
            if skip:
                col += 1
                continue
            width = _lxc_grid_col_x_v050(self, col + merge_cols) - x
            height = _lxc_grid_row_y_v050(self, row + merge_rows) - y
            default_fill = "#ffffff" if (row + col) % 2 else "#fbfdff"
            fill = _lxc_cell_color_v048(cell.fill.fgColor, default_fill) if cell.fill and cell.fill.fill_type else default_fill
            in_selection = r1 <= row <= r2 and c1 <= col <= c2
            display_fill = "#cfe5ff" if in_selection else fill
            canvas.create_rectangle(x, y, x + width, y + height, fill=display_fill,
                                    outline="#b8cfe5",
                                    tags=("lxc-cell", f"lxc-cell-{cell.coordinate}"))
            value = _lxc_cell_display_v048(self, cell)
            if value:
                font = cell.font
                fg = _lxc_cell_color_v048(font.color, "#23384a")
                family = font.name or "Segoe UI"
                size = max(7, min(20, round((font.sz or 9) * zoom / 100)))
                style = []
                if font.bold: style.append("bold")
                if font.italic: style.append("italic")
                anchor = "w"
                align = cell.alignment.horizontal
                if align == "center": anchor = "center"
                elif align == "right": anchor = "e"
                elif align == "left": anchor = "w"
                elif isinstance(cell.value, (int, float)): anchor = "e"
                text_x = x + 7 if anchor == "w" else (x + width / 2 if anchor == "center" else x + width - 7)
                wrap_width = max(5, width - 14) if cell.alignment.wrap_text else 0
                canvas.create_text(text_x, y + height / 2, text=value, anchor=anchor,
                                   fill=fg, font=(family, size, *style), width=wrap_width)
            col += merge_cols
    x1 = _lxc_grid_col_x_v050(self, c1)
    y1 = _lxc_grid_row_y_v050(self, r1)
    x2 = _lxc_grid_col_x_v050(self, c2 + 1)
    y2 = _lxc_grid_row_y_v050(self, r2 + 1)
    canvas.create_rectangle(x1 + 1, y1 + 1, x2 - 1, y2 - 1,
                            outline="#77aee0", width=2, dash=(3, 2))
    x = _lxc_grid_col_x_v050(self, sel_col)
    y = _lxc_grid_row_y_v050(self, sel_row)
    width = _lxc_grid_col_x_v050(self, sel_col + 1) - x
    height = _lxc_grid_row_y_v050(self, sel_row + 1) - y
    canvas.create_rectangle(x + 1, y + 1, x + width - 1, y + height - 1,
                            outline="#087bd2", width=2)
    canvas.create_rectangle(x + width - 5, y + height - 5, x + width + 1, y + height + 1,
                            fill="#087bd2", outline="#087bd2")

def _lxc_grid_scroll_to_autofit_v050(self, row, col):
    _, _, rowhead, colhead = _lxc_grid_metrics_v048(self)
    x = _lxc_grid_col_x_v050(self, col)
    y = _lxc_grid_row_y_v050(self, row)
    total_w = _lxc_grid_col_x_v050(self, MAX_COLS + 1)
    total_h = _lxc_grid_row_y_v050(self, MAX_ROWS + 1)
    width = max(1, self.grid_canvas.winfo_width())
    height = max(1, self.grid_canvas.winfo_height())
    max_x = max(0, total_w - width)
    max_y = max(0, total_h - height)
    target_x = max(0, min(max_x, x - rowhead - 16))
    target_y = max(0, min(max_y, y - colhead - 16))
    self.grid_canvas.xview_moveto(target_x / max(1, total_w))
    self.grid_canvas.yview_moveto(target_y / max(1, total_h))

def _lxc_grid_refresh_autofit_v050(self):
    # Call the preserved concrete Canvas refresh directly. The module-level
    # _lxc_grid_refresh_v048 name is not defined by the patch chain; resolving
    # it raises NameError before the selection handlers can be attached.
    base_refresh = getattr(SpreadsheetApp, "_lxc_grid_refresh_v045", None)
    if not callable(base_refresh):
        raise RuntimeError("AutoFit cannot locate the preserved Canvas refresh method")
    base_refresh(self)
    if not hasattr(self, "_lxc_selection_anchor_v048"):
        self._lxc_selection_anchor_v048 = (1, 1)
    if not hasattr(self, "_lxc_selection_range_v048"):
        self._lxc_selection_range_v048 = (1, 1, 1, 1)
    # Rebind the real Canvas to the final AutoFit-aware handlers. The base
    # v045 refresh installs its legacy single-cell click callback and does not
    # provide a drag-selection binding, leaving the range state uninitialized.
    self.grid_canvas.bind("<Button-1>", self._lxc_grid_click_v048)
    self.grid_canvas.bind("<B1-Motion>", self._lxc_grid_drag_v048)
    self.grid_canvas.bind("<Motion>", self._lxc_grid_resize_hover_v050, add="+")
    self.grid_canvas.bind("<ButtonRelease-1>", self._lxc_grid_release_resize_v050, add="+")
    return None

def _lxc_grid_render_autofit_v050(self):
    if self.wb is None:
        return
    key = (id(self.wb), self.current_sheet)
    if getattr(self, "_lxc_autofit_sheet_key_v050", None) != key:
        restored = _lxc_load_sheet_sizes_v050(self)
        if not restored:
            _lxc_autofit_all_v050(self)
        self._lxc_autofit_sheet_key_v050 = key
    # patch_canvas_grid.py installs the concrete canvas renderer before this
    # patch runs. Capture that method on the class before replacing render_sheet
    # below; looking up self.render_sheet here would resolve to this wrapper and
    # recurse indefinitely.
    renderer = getattr(self, "_lxc_autofit_base_renderer_v050", None)
    if not callable(renderer):
        raise RuntimeError("AutoFit could not locate the original worksheet renderer")
    renderer()
    # patch_canvas_grid's generated renderer calls the preserved v045 refresh
    # directly (not self._lxc_grid_refresh), so the wrapper above is bypassed.
    # Install the final mouse handlers here, after the Canvas exists.
    canvas = getattr(self, "grid_canvas", None)
    if canvas is not None:
        self._lxc_selection_anchor_v048 = getattr(self, "_lxc_selection_anchor_v048", (1, 1))
        self._lxc_selection_range_v048 = getattr(self, "_lxc_selection_range_v048", (1, 1, 1, 1))
        canvas.bind("<Button-1>", self._lxc_grid_click_v048)
        canvas.bind("<B1-Motion>", self._lxc_grid_drag_v048)
        canvas.bind("<ButtonRelease-1>", self._lxc_grid_release_resize_v050, add="+")
    # The legacy Canvas setup binds <Configure> to the v045 painter. That
    # painter clears the canvas and redraws untagged cells, overwriting the
    # AutoFit viewport after Tk finishes layout. Replace that stale binding
    # with the active (image-aware) renderer before the first mapped redraw.
    canvas = getattr(self, "grid_canvas", None)
    if canvas is not None:
        try:
            if canvas.winfo_exists():
                canvas.bind("<Configure>", lambda event: self._lxc_grid_draw_v048())
        except Exception:
            pass
    # The legacy renderer creates and maps the Canvas; force one final draw
    # through the current AutoFit renderer after widget geometry is established.
    # This guarantees the tagged cell layer is present for startup, hit-testing,
    # and accessibility/automation checks instead of leaving only headers.
    canvas = getattr(self, "grid_canvas", None)
    if canvas is not None:
        try:
            if canvas.winfo_exists():
                self._lxc_grid_draw_v048()
                # Tk may deliver the first Configure event before the grid's
                # geometry is final. Redraw once after idle layout so the first
                # visible viewport always contains selectable worksheet cells.
                def _lxc_first_viewport_draw_v050():
                    try:
                        if canvas.winfo_exists():
                            self._lxc_grid_draw_v048()
                    except Exception:
                        pass
                self.root.after_idle(_lxc_first_viewport_draw_v050)
        except Exception:
            pass

def _lxc_wrap_commit_formula_v050(original):
    def wrapped(self, *args, **kwargs):
        result = original(self, *args, **kwargs)
        _lxc_autofit_cell_v050(self, self.selected_cell)
        return result
    return wrapped

def _lxc_wrap_finish_edit_v050(original):
    def wrapped(self, save=True, *args, **kwargs):
        coordinate = self.selected_cell
        result = original(self, save, *args, **kwargs)
        if save:
            _lxc_autofit_cell_v050(self, coordinate)
        return result
    return wrapped

def _lxc_wrap_paste_v050(original):
    def wrapped(self, *args, **kwargs):
        result = original(self, *args, **kwargs)
        try:
            top, left, bottom, right = self._lxc_selection_range_v048
            if (bottom - top + 1) * (right - left + 1) <= 1000:
                for col in range(min(left, right), max(left, right) + 1):
                    _lxc_autofit_column_v050(self, col)
                for row in range(min(top, bottom), max(top, bottom) + 1):
                    _lxc_autofit_row_v050(self, row)
                self._lxc_grid_draw_v048()
            else:
                self._lxc_autofit_all_v050()
        except Exception:
            pass
        return result
    return wrapped

def _lxc_autofit_build_ui_v050(original):
    def wrapped(self, *args, **kwargs):
        result = original(self, *args, **kwargs)
        try:
            button = ttk.Button(self.formula_frame, text="↔ Tự khớp",
                                command=self._lxc_autofit_all_v050)
            button.pack(side="right", padx=(6, 0))
            self._lxc_autofit_button_v050 = button
        except Exception:
            pass
        _lxc_size_maps_v050(self)
        return result
    return wrapped

def _lxc_autofit_set_language_v050(original):
    def wrapped(self, code, *args, **kwargs):
        result = original(self, code, *args, **kwargs)
        label = {"vi": "↔ Tự khớp", "VI": "↔ Tự khớp",
                 "en": "↔ AutoFit", "EN": "↔ AutoFit",
                 "zh": "↔ 自动调整", "中文": "↔ 自动调整"}.get(str(code), "↔ Tự khớp")
        button = getattr(self, "_lxc_autofit_button_v050", None)
        if button is not None:
            try: button.configure(text=label)
            except Exception: pass
        return result
    return wrapped

# LXC compatibility bridge: keep the v048 names used by the UI, tests and later patches.
def _lxc_grid_metrics_v048(self):
    zoom = max(70, min(160, int(getattr(self, "_zoom_percent", 100))))
    scale = zoom / 100.0
    return max(1, int(round(80 * scale))), max(1, int(round(24 * scale))), max(1, int(round(44 * scale))), max(1, int(round(28 * scale)))

def _lxc_cell_display_v048(self, cell):
    value = getattr(cell, "value", None)
    if value is None:
        return ""
    number_format = str(getattr(cell, "number_format", "") or "General")
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        import re as _re
        if "%" in number_format:
            match = _re.search(r"\.([0#]+)", number_format)
            decimals = len(match.group(1)) if match else 0
            return f"{value * 100:,.{decimals}f}%"
        suffix = ""
        quoted = _re.findall(r'"([^"]*)"', number_format)
        if quoted:
            suffix = "".join(quoted)
        if any(token in number_format for token in (",", "0", "#")):
            match = _re.search(r"\.([0#]+)", number_format)
            decimals = len(match.group(1)) if match else 0
            rendered = f"{value:,.{decimals}f}"
            return rendered + suffix
    try:
        return self._display_value(value)
    except Exception:
        return str(value)

_lxc_original_save_to_compat_v048 = SpreadsheetApp.save_to
def _lxc_save_to_clean_v048(self, *args, **kwargs):
    workbook = getattr(self, "wb", None)
    if workbook is not None:
        try:
            workbook.calculation.calcMode = "auto"
            workbook.calculation.fullCalcOnLoad = True
            workbook.calculation.forceFullCalc = True
        except (AttributeError, TypeError):
            pass
    result = _lxc_original_save_to_compat_v048(self, *args, **kwargs)
    if result:
        self._dirty = False
    return result
SpreadsheetApp.save_to = _lxc_save_to_clean_v048

SpreadsheetApp._lxc_grid_metrics_v048 = _lxc_grid_metrics_v048
def _lxc_grid_copy_v048(self, event=None):
    ws = self._sheet()
    selection = getattr(self, "_lxc_selection_range_v048", None)
    if selection:
        r1, c1, r2, c2 = selection
        r1, r2 = min(r1, r2), max(r1, r2)
        c1, c2 = min(c1, c2), max(c1, c2)
    else:
        cell = ws[self.selected_cell]
        r1 = r2 = cell.row
        c1 = c2 = cell.column
    rows = []
    for row in range(r1, r2 + 1):
        values = []
        for col in range(c1, c2 + 1):
            value = ws.cell(row, col).value
            values.append("" if value is None else str(value))
        rows.append("\t".join(values))
    self.root.clipboard_clear()
    self.root.clipboard_append("\n".join(rows))
    return "break"

def _lxc_grid_drag_v048(self, event):
    return _lxc_grid_drag_autofit_v050(self, event)

SpreadsheetApp._lxc_grid_copy_v048 = _lxc_grid_copy_v048

# Module-level compatibility entrypoint retained for older callers/tests.
# The application method owns clipboard parsing, selection expansion and
# workbook history handling; keep one implementation instead of duplicating it.
def _lxc_grid_paste_v048(self, event=None):
    # Headless workbook integrations have no Tk grid to redraw after paste.
    # Keep the data operation usable without invoking the real Canvas renderer.
    if not hasattr(self, "grid_frame") or not hasattr(self, "grid_canvas"):
        self._lxc_grid_render_sheet_v045 = lambda: None
    # Older paste_cell implementations call the v045 renderer directly.
    # Lightweight callers and compatibility tests may only expose the current
    # renderer, so bridge that legacy name before entering the shared paste path.
    if not callable(getattr(self, "_lxc_grid_render_sheet_v045", None)):
        # Prefer an instance-provided renderer (used by lightweight integrations
        # and tests). The class-level v048 alias is the AutoFit wrapper itself and
        # must never be installed as its own v045 fallback.
        renderer = self.__dict__.get("render_sheet") if hasattr(self, "__dict__") else None
        if not callable(renderer):
            renderer = getattr(self, "_lxc_grid_render_sheet_v048", None)
            if getattr(renderer, "__func__", None) is _lxc_grid_render_autofit_v050:
                renderer = None
        if not callable(renderer):
            renderer = getattr(self, "render_sheet", None)
            if getattr(renderer, "__func__", None) is _lxc_grid_render_autofit_v050:
                renderer = None
        if callable(renderer):
            self._lxc_grid_render_sheet_v045 = renderer
    return self.paste_cell()

SpreadsheetApp._lxc_grid_paste_v048 = _lxc_grid_paste_v048

SpreadsheetApp._lxc_grid_drag_v048 = _lxc_grid_drag_v048
SpreadsheetApp._lxc_grid_click_v048 = _lxc_grid_click_autofit_v050
_lxc_grid_click_v048 = _lxc_grid_click_autofit_v050
_lxc_cell_display_v048 = _lxc_cell_display_v048

# Assign helpers first so wrappers and event bindings always resolve the same code.
SpreadsheetApp._lxc_size_maps_v050 = _lxc_size_maps_v050
SpreadsheetApp._lxc_store_col_dimension_v050 = _lxc_store_col_dimension_v050
SpreadsheetApp._lxc_store_row_dimension_v050 = _lxc_store_row_dimension_v050
SpreadsheetApp._lxc_load_sheet_sizes_v050 = _lxc_load_sheet_sizes_v050
SpreadsheetApp._lxc_grid_col_x_v050 = _lxc_grid_col_x_v050
SpreadsheetApp._lxc_grid_row_y_v050 = _lxc_grid_row_y_v050
SpreadsheetApp._lxc_grid_find_col_v050 = _lxc_grid_find_col_v050
SpreadsheetApp._lxc_grid_find_row_v050 = _lxc_grid_find_row_v050
SpreadsheetApp._lxc_autofit_column_v050 = _lxc_autofit_column_v050
SpreadsheetApp._lxc_autofit_row_v050 = _lxc_autofit_row_v050
SpreadsheetApp._lxc_autofit_all_v050 = _lxc_autofit_all_v050
SpreadsheetApp._lxc_grid_resize_hover_v050 = _lxc_grid_resize_hover_v050
SpreadsheetApp._lxc_grid_release_resize_v050 = _lxc_grid_release_resize_v050
SpreadsheetApp._lxc_grid_click_v048 = _lxc_grid_click_autofit_v050
SpreadsheetApp._lxc_grid_drag_v048 = _lxc_grid_drag_autofit_v050
SpreadsheetApp._lxc_grid_begin_edit_v048 = _lxc_grid_begin_edit_autofit_v050
SpreadsheetApp._lxc_grid_draw_v048 = _lxc_grid_draw_autofit_v050
SpreadsheetApp._lxc_grid_scroll_to_v048 = _lxc_grid_scroll_to_autofit_v050
SpreadsheetApp._lxc_grid_refresh_v048 = _lxc_grid_refresh_autofit_v050
SpreadsheetApp._lxc_grid_render_sheet_v048 = _lxc_grid_render_autofit_v050
SpreadsheetApp._lxc_grid_draw = _lxc_grid_draw_autofit_v050
SpreadsheetApp._lxc_grid_refresh = _lxc_grid_refresh_autofit_v050
SpreadsheetApp.render_sheet = _lxc_grid_render_autofit_v050
SpreadsheetApp.begin_edit = _lxc_grid_begin_edit_autofit_v050
SpreadsheetApp.commit_formula = _lxc_wrap_commit_formula_v050(SpreadsheetApp.commit_formula)
SpreadsheetApp._lxc_grid_finish_edit_v048 = _lxc_wrap_finish_edit_v050(SpreadsheetApp._lxc_grid_finish_edit_v048)
SpreadsheetApp.paste_cell = _lxc_wrap_paste_v050(SpreadsheetApp.paste_cell)
SpreadsheetApp._lxc_grid_autofit_all_v050 = _lxc_autofit_all_v050
'''
anchor = re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", s)
if not anchor:
    raise SystemExit("Cannot locate application startup guard")
# Assign the final UI wrappers before the application startup guard executes.
runtime += r'''

# Preserve the actual canvas renderer installed by patch_canvas_grid.py.
SpreadsheetApp._lxc_autofit_base_renderer_v050 = SpreadsheetApp._lxc_grid_render_sheet_v045
SpreadsheetApp._lxc_autofit_original_build_ui_v050 = SpreadsheetApp._build_ui
SpreadsheetApp._build_ui = _lxc_autofit_build_ui_v050(SpreadsheetApp._build_ui)
SpreadsheetApp._lxc_autofit_original_set_language_v050 = SpreadsheetApp.set_language
SpreadsheetApp.set_language = _lxc_autofit_set_language_v050(SpreadsheetApp.set_language)
'''
s = s[:anchor.start()] + runtime + "\n\n" + s[anchor.start():]
p.write_text(s, encoding="utf-8")
print("LXC AutoFit and drag-resize patch installed")
