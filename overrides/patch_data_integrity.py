"""Data-integrity upgrade for row sorting and duplicate removal.

Moves complete worksheet rows (values, formulas, styles, comments, links and
row properties) instead of moving values alone. Formula references are
translated to the destination row. Merged-cell intersections are rejected
rather than silently corrupting the worksheet.
"""
from pathlib import Path
import re

p = Path("app.py")
s = p.read_text(encoding="utf-8")
marker = "LXC_DATA_INTEGRITY_V054"
if marker in s:
    raise SystemExit("Data-integrity patch already applied")

anchor = re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", s)
if not anchor:
    raise SystemExit("Cannot find application startup guard")

runtime = r'''
# LXC_DATA_INTEGRITY_V054
def _lxc_assert_rows_unmerged_v054(ws, top, bottom):
    """Refuse row-wide moves that intersect merged cells."""
    for merged in ws.merged_cells.ranges:
        if not (merged.max_row < top or merged.min_row > bottom):
            raise ValueError(
                "Vùng dữ liệu giao với ô đã gộp ({}). Hãy bỏ gộp ô trước khi thao tác.".format(merged)
            )


def _lxc_row_snapshot_v054(ws, row, max_col):
    from copy import copy
    cells = []
    for col in range(1, max_col + 1):
        cell = ws.cell(row, col)
        cells.append({
            "value": cell.value,
            "style": copy(cell._style) if cell.has_style else None,
            "number_format": cell.number_format,
            "hyperlink": copy(cell.hyperlink) if cell.hyperlink else None,
            "comment": copy(cell.comment) if cell.comment else None,
            "protection": copy(cell.protection),
        })
    dim = ws.row_dimensions[row]
    row_props = {
        "height": dim.height,
        "hidden": dim.hidden,
        "outlineLevel": dim.outlineLevel,
        "collapsed": dim.collapsed,
        "thickTop": dim.thickTop,
        "thickBot": dim.thickBot,
        "row_style": copy(dim._style) if dim.has_style else None,
    }
    return {"cells": cells, "row_props": row_props, "source_row": row}


def _lxc_restore_row_v054(ws, snapshot, target_row):
    from copy import copy
    from openpyxl.formula.translate import Translator
    source_row = snapshot["source_row"]
    for col, item in enumerate(snapshot["cells"], start=1):
        cell = ws.cell(target_row, col)
        value = item["value"]
        if isinstance(value, str) and value.startswith("=") and source_row != target_row:
            try:
                value = Translator(value, origin=ws.cell(source_row, col).coordinate).translate_formula(
                    ws.cell(target_row, col).coordinate
                )
            except Exception:
                # Preserve the original formula if translation is unsupported.
                pass
        cell.value = value
        cell._style = copy(item["style"]) if item["style"] is not None else None
        cell.number_format = item["number_format"]
        cell.hyperlink = copy(item["hyperlink"]) if item["hyperlink"] else None
        cell.comment = copy(item["comment"]) if item["comment"] else None
        cell.protection = copy(item["protection"])
    props = snapshot["row_props"]
    dim = ws.row_dimensions[target_row]
    dim._style = copy(props["row_style"]) if props["row_style"] is not None else None
    for name, value in props.items():
        if name == "row_style":
            continue
        setattr(dim, name, value)


def _lxc_clear_row_v054(ws, row, max_col):
    for col in range(1, max_col + 1):
        cell = ws.cell(row, col)
        cell.value = None
        cell.hyperlink = None
        cell.comment = None
        cell._style = None
    dim = ws.row_dimensions[row]
    dim.height = None
    dim.hidden = False
    dim.outlineLevel = 0
    dim.collapsed = False
    dim.thickTop = False
    dim.thickBot = False
    dim._style = None


def _lxc_header_candidate_v054(ws, top, left, right, bottom):
    """Conservative header heuristic: unique text labels above typed data."""
    if bottom <= top:
        return False
    labels = [ws.cell(top, col).value for col in range(left, right + 1)]
    if not labels or any(not isinstance(value, str) or not value.strip() for value in labels):
        return False
    normalized = [value.strip().casefold() for value in labels]
    if len(set(normalized)) != len(normalized):
        return False
    for col in range(left, right + 1):
        first_data = next(
            (ws.cell(row, col).value for row in range(top + 1, bottom + 1)
             if ws.cell(row, col).value not in (None, "")),
            None,
        )
        if first_data is not None and not isinstance(first_data, str):
            return True
    return False


def _lxc_confirm_header_v054(ws, top, left, right, bottom, parent):
    """Ask only when the first row looks like labels above typed values."""
    if not _lxc_header_candidate_v054(ws, top, left, right, bottom):
        return False
    return bool(messagebox.askyesno(
        APP_NAME,
        "Dòng đầu tiên có vẻ là tiêu đề cột. Bạn có muốn giữ nguyên dòng này và chỉ sắp xếp dữ liệu bên dưới không?",
        parent=parent,
    ))


def _lxc_sort_selection_v049(self, reverse=False):
    """Sort by selected columns, left-to-right, while moving complete worksheet rows."""
    try:
        ws = self._sheet()
        r1, c1, r2, c2 = getattr(
            self, "_lxc_selection_range_v048",
            (1, 1, max(1, ws.max_row), max(1, ws.max_column))
        )
        top, bottom = sorted((r1, r2))
        left, right = sorted((c1, c2))
        if bottom <= top:
            messagebox.showinfo(APP_NAME, "Chọn ít nhất hai hàng dữ liệu trước khi sắp xếp.", parent=self.root)
            return
        _lxc_assert_rows_unmerged_v054(ws, top, bottom)
        if _lxc_confirm_header_v054(ws, top, left, right, bottom, getattr(self, "root", None)):
            top += 1
            if bottom <= top:
                messagebox.showinfo(APP_NAME, "Không có dòng dữ liệu để sắp xếp bên dưới tiêu đề.", parent=self.root)
                return
        max_col = max(1, ws.max_column)
        snapshots = [_lxc_row_snapshot_v054(ws, row, max_col) for row in range(top, bottom + 1)]

        def value_sort_key(value):
            if value is None or value == "":
                return (5, "")
            if isinstance(value, bool):
                return (0, int(value))
            if isinstance(value, (int, float)):
                return (0, float(value))
            try:
                from datetime import date, datetime
                if isinstance(value, (date, datetime)):
                    return (1, value.isoformat())
            except Exception:
                pass
            try:
                numeric = float(str(value).replace(",", "").strip())
                return (0, numeric)
            except Exception:
                return (2, str(value).casefold())

        # Selected columns are evaluated left-to-right as stable sort priorities.
        # Rows with every selected key blank remain at the bottom in either direction.
        def sort_key(snapshot):
            return tuple(
                value_sort_key(snapshot["cells"][col - 1]["value"])
                for col in range(left, right + 1)
            )

        populated = [
            row for row in snapshots
            if any(row["cells"][col - 1]["value"] not in (None, "") for col in range(left, right + 1))
        ]
        blanks = [
            row for row in snapshots
            if all(row["cells"][col - 1]["value"] in (None, "") for col in range(left, right + 1))
        ]
        from functools import cmp_to_key

        def compare_rows(first, second):
            first_keys, second_keys = sort_key(first), sort_key(second)
            for first_key, second_key in zip(first_keys, second_keys):
                if first_key[0] == 5 and second_key[0] != 5:
                    return 1
                if second_key[0] == 5 and first_key[0] != 5:
                    return -1
                if first_key == second_key:
                    continue
                result = -1 if first_key < second_key else 1
                return -result if reverse else result
            return 0

        populated.sort(key=cmp_to_key(compare_rows))
        ordered = populated + blanks

        self._lxc_history_push()
        for offset, snapshot in enumerate(ordered):
            _lxc_restore_row_v054(ws, snapshot, top + offset)
        self._dirty = True
        if hasattr(self, "grid_canvas"):
            self._lxc_grid_render_sheet_v048()
        else:
            self.render_sheet()
        try:
            self.status.config(text="Đã sắp xếp toàn bộ hàng; công thức và định dạng được giữ theo dữ liệu.")
        except Exception:
            pass
    except Exception as exc:
        messagebox.showerror(APP_NAME, "Không thể sắp xếp vùng chọn: " + str(exc), parent=getattr(self, "root", None))


def _lxc_remove_duplicates_v049(self):
    """Remove duplicate keys but compact complete rows to keep adjacent data aligned."""
    try:
        ws = self._sheet()
        r1, c1, r2, c2 = getattr(
            self, "_lxc_selection_range_v048",
            (1, 1, max(1, ws.max_row), max(1, ws.max_column))
        )
        top, bottom = sorted((r1, r2))
        left, right = sorted((c1, c2))
        if bottom < top:
            return
        _lxc_assert_rows_unmerged_v054(ws, top, bottom)
        if _lxc_confirm_header_v054(ws, top, left, right, bottom, getattr(self, "root", None)):
            top += 1
            if bottom < top:
                return
        max_col = max(1, ws.max_column)
        snapshots = [_lxc_row_snapshot_v054(ws, row, max_col) for row in range(top, bottom + 1)]
        seen = set()
        unique = []
        for snapshot in snapshots:
            key_values = tuple(snapshot["cells"][col - 1]["value"] for col in range(left, right + 1))
            try:
                hash(key_values)
                key = key_values
            except TypeError:
                key = tuple(repr(value) for value in key_values)
            if key not in seen:
                seen.add(key)
                unique.append(snapshot)
        removed = len(snapshots) - len(unique)
        if removed == 0:
            messagebox.showinfo(APP_NAME, "Không tìm thấy dòng trùng trong vùng chọn.", parent=self.root)
            return
        self._lxc_history_push()
        for offset, snapshot in enumerate(unique):
            _lxc_restore_row_v054(ws, snapshot, top + offset)
        for row in range(top + len(unique), bottom + 1):
            _lxc_clear_row_v054(ws, row, max_col)
        self._dirty = True
        if hasattr(self, "grid_canvas"):
            self._lxc_grid_render_sheet_v048()
        else:
            self.render_sheet()
        messagebox.showinfo(
            APP_NAME,
            "Đã loại bỏ {} dòng trùng; toàn bộ dữ liệu cùng hàng, công thức và định dạng đã được giữ.".format(removed),
            parent=getattr(self, "root", None),
        )
    except Exception as exc:
        messagebox.showerror(APP_NAME, "Không thể loại bỏ dòng trùng: " + str(exc), parent=getattr(self, "root", None))


SpreadsheetApp._lxc_sort_selection_v049 = _lxc_sort_selection_v049
SpreadsheetApp._lxc_remove_duplicates_v049 = _lxc_remove_duplicates_v049
'''
s = s[:anchor.start()] + runtime + "\n\n" + s[anchor.start():]
p.write_text(s, encoding="utf-8")
print("LXC row sort and duplicate removal now move complete rows with styles and translated formulas")
