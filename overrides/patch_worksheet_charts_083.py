"""Render saved XLSX charts as native canvas objects in the worksheet grid."""
from pathlib import Path
import ast
import re

p = Path("app.py")
source = p.read_text(encoding="utf-8")
marker = "# LXC_WORKSHEET_CHART_RENDER_083"
if marker in source:
    raise SystemExit("Worksheet chart renderer 0.8.3 is already installed")

runtime = r'''
# LXC_WORKSHEET_CHART_RENDER_083
def _lxc_chart_range_values_083(ws, formula):
    import re
    from openpyxl.utils.cell import range_boundaries
    if not formula:
        return []
    match = re.search(r"!?\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)", str(formula).upper())
    if not match:
        return []
    ref = f"{match.group(1)}{match.group(2)}:{match.group(3)}{match.group(4)}"
    min_col, min_row, max_col, max_row = range_boundaries(ref)
    values = []
    for row in range(min_row, max_row + 1):
        for col in range(min_col, max_col + 1):
            values.append(ws.cell(row, col).value)
    return values


def _lxc_chart_title_083(chart):
    title = getattr(chart, "title", None)
    if isinstance(title, str):
        return title
    try:
        paragraphs = title.tx.rich.p
        parts = []
        for paragraph in paragraphs:
            for run in getattr(paragraph, "r", []):
                if run.t:
                    parts.append(run.t)
        return "".join(parts) or "Biểu đồ"
    except Exception:
        return "Biểu đồ"


def _lxc_chart_specs_083(ws, charts, scroll_x=0, scroll_y=0):
    import re
    specs = []
    for chart in list(charts or []):
        anchor = getattr(chart, "anchor", None)
        if isinstance(anchor, str):
            match = re.match(r"^([A-Z]+)(\d+)$", anchor.upper())
            if not match:
                continue
            col = 0
            for char in match.group(1):
                col = col * 26 + ord(char) - 64
            row = int(match.group(2))
            col_offset = row_offset = 0
        else:
            marker = getattr(anchor, "_from", None)
            if marker is None:
                continue
            col, row = int(marker.col) + 1, int(marker.row) + 1
            col_offset = int(getattr(marker, "colOff", 0) or 0) / 9525
            row_offset = int(getattr(marker, "rowOff", 0) or 0) / 9525
        series_data = []
        for index, series in enumerate(getattr(chart, "ser", []) or []):
            value_ref = getattr(getattr(series, "val", None), "numRef", None)
            value_formula = getattr(value_ref, "f", None)
            raw_values = _lxc_chart_range_values_083(ws, value_formula)
            values = []
            for value in raw_values:
                try:
                    number = float(value)
                    if number == number and abs(number) != float("inf"):
                        values.append(number)
                    else:
                        values.append(0.0)
                except (TypeError, ValueError):
                    values.append(0.0)
            cat = getattr(series, "cat", None)
            cat_ref = getattr(cat, "strRef", None) or getattr(cat, "numRef", None)
            categories = _lxc_chart_range_values_083(ws, getattr(cat_ref, "f", None))
            if len(categories) < len(values):
                categories.extend(str(i + 1) for i in range(len(categories), len(values)))
            series_data.append({
                "name": f"Chuỗi {index + 1}",
                "values": values,
                "categories": [str(v if v is not None else "") for v in categories[:len(values)]],
            })
        if not series_data or not any(item["values"] for item in series_data):
            continue
        kind = "column"
        name = type(chart).__name__.lower()
        if "pie" in name or "doughnut" in name:
            kind = "doughnut" if "doughnut" in name else "pie"
        elif "line" in name:
            kind = "line"
        elif "area" in name:
            kind = "area"
        elif "bar" in name:
            kind = "bar" if getattr(chart, "type", "col") == "bar" else "column"
        width = max(260, min(900, float(getattr(chart, "width", 16) or 16) * 37.795))
        height = max(180, min(620, float(getattr(chart, "height", 8) or 8) * 37.795))
        specs.append({
            "x": 44 + (col - 1) * 80 + col_offset,
            "y": 28 + (row - 1) * 24 + row_offset,
            "width": width,
            "height": height,
            "kind": kind,
            "title": _lxc_chart_title_083(chart),
            "series": series_data,
        })
    return specs


def _lxc_chart_draw_083(canvas, ws, charts):
    palette = ["#2676c9", "#18a58b", "#f0a43a", "#8a68c7", "#d65b65", "#48a5b8"]
    for chart_index, spec in enumerate(_lxc_chart_specs_083(ws, charts)):
        x, y = spec["x"], spec["y"]
        width, height = spec["width"], spec["height"]
        tag = f"lxc_chart_083_{chart_index}"
        canvas.create_rectangle(x + 3, y + 4, x + width + 3, y + height + 4,
                                fill="#dce5ed", outline="", tags=(tag,))
        canvas.create_rectangle(x, y, x + width, y + height,
                                fill="#ffffff", outline="#9aabba", width=1, tags=(tag,))
        canvas.create_text(x + width / 2, y + 19, text=spec["title"],
                           fill="#24394b", font=("Segoe UI", 10, "bold"), tags=(tag,))
        plot_left, plot_top = x + 48, y + 42
        plot_right, plot_bottom = x + width - 18, y + height - 42
        plot_width, plot_height = max(1, plot_right - plot_left), max(1, plot_bottom - plot_top)
        series = spec["series"]
        all_values = [v for item in series for v in item["values"]]
        maximum = max([0.0] + all_values)
        minimum = min([0.0] + all_values)
        if maximum == minimum:
            maximum = minimum + 1.0
        if spec["kind"] in ("pie", "doughnut"):
            values = [max(0.0, v) for v in series[0]["values"]]
            total = sum(values)
            if total <= 0:
                canvas.create_text(x + width / 2, y + height / 2,
                                   text="Không có dữ liệu dương", fill="#687b8c", tags=(tag,))
                continue
            diameter = min(plot_height, plot_width, 220)
            cx, cy = plot_left + plot_width / 2, plot_top + plot_height / 2
            start = 0.0
            for i, value in enumerate(values):
                extent = 360.0 * value / total
                canvas.create_arc(cx - diameter / 2, cy - diameter / 2,
                                  cx + diameter / 2, cy + diameter / 2,
                                  start=start, extent=extent, style="pieslice",
                                  fill=palette[i % len(palette)], outline="#ffffff", width=1, tags=(tag,))
                start += extent
            if spec["kind"] == "doughnut":
                hole = diameter * 0.48
                canvas.create_oval(cx - hole / 2, cy - hole / 2, cx + hole / 2, cy + hole / 2,
                                   fill="#ffffff", outline="#ffffff", tags=(tag,))
            continue
        for tick in range(5):
            gy = plot_bottom - plot_height * tick / 4
            canvas.create_line(plot_left, gy, plot_right, gy, fill="#e6edf3", tags=(tag,))
        count = max(len(item["values"]) for item in series)
        if count <= 0:
            continue
        group_width = plot_width / count
        for item_index, item in enumerate(series):
            values = item["values"]
            points = []
            for point_index, value in enumerate(values):
                px = plot_left + group_width * (point_index + 0.5)
                py = plot_bottom - (value - minimum) / (maximum - minimum) * plot_height
                points.append((px, py))
                if spec["kind"] in ("column", "bar"):
                    if spec["kind"] == "bar":
                        band = plot_height / count
                        bx1 = plot_left
                        bx2 = plot_left + (value - minimum) / (maximum - minimum) * plot_width
                        by1 = plot_top + band * point_index + band * item_index / max(1, len(series))
                        by2 = plot_top + band * point_index + band * (item_index + 0.82) / max(1, len(series))
                        canvas.create_rectangle(bx1, by1, max(bx1 + 1, bx2), by2,
                                                fill=palette[item_index % len(palette)], outline="", tags=(tag,))
                    else:
                        bar_width = max(2, group_width * 0.72 / max(1, len(series)))
                        bx1 = px - group_width * 0.36 + item_index * bar_width
                        canvas.create_rectangle(bx1, min(py, plot_bottom), bx1 + bar_width - 1,
                                                max(py, plot_bottom), fill=palette[item_index % len(palette)],
                                                outline="", tags=(tag,))
            if spec["kind"] in ("line", "area") and len(points) > 1:
                flat = [coordinate for point in points for coordinate in point]
                if spec["kind"] == "area":
                    polygon = [points[0][0], plot_bottom] + flat + [points[-1][0], plot_bottom]
                    canvas.create_polygon(*polygon, fill=palette[item_index % len(palette)],
                                           outline="", stipple="gray25", tags=(tag,))
                canvas.create_line(*flat, fill=palette[item_index % len(palette)],
                                   width=2, smooth=False, tags=(tag,))
                for px, py in points:
                    canvas.create_oval(px - 3, py - 3, px + 3, py + 3,
                                       fill=palette[item_index % len(palette)], outline="#ffffff", tags=(tag,))
        canvas.create_line(plot_left, plot_bottom, plot_right, plot_bottom,
                           fill="#8294a4", tags=(tag,))
        canvas.create_line(plot_left, plot_top, plot_left, plot_bottom,
                           fill="#8294a4", tags=(tag,))
        if series[0]["categories"]:
            step = max(1, int(len(series[0]["categories"]) / 8))
            for i in range(0, len(series[0]["categories"]), step):
                tx = plot_left + group_width * (i + 0.5)
                canvas.create_text(tx, plot_bottom + 13, text=series[0]["categories"][i][:12],
                                   fill="#526879", font=("Segoe UI", 8), tags=(tag,))
        if len(series) > 1:
            legend_y = y + height - 15
            legend_x = plot_left
            for i, item in enumerate(series[:6]):
                lx = legend_x + i * min(130, plot_width / len(series))
                canvas.create_rectangle(lx, legend_y - 4, lx + 9, legend_y + 5,
                                        fill=palette[i % len(palette)], outline="", tags=(tag,))
                canvas.create_text(lx + 14, legend_y, text=item["name"], anchor="w",
                                   fill="#526879", font=("Segoe UI", 8), tags=(tag,))


SpreadsheetApp._lxc_chart_range_values_083 = staticmethod(_lxc_chart_range_values_083)
SpreadsheetApp._lxc_chart_specs_083 = staticmethod(_lxc_chart_specs_083)
SpreadsheetApp._lxc_chart_draw_083 = staticmethod(_lxc_chart_draw_083)
SpreadsheetApp._lxc_chart_original_grid_draw_083 = SpreadsheetApp._lxc_grid_draw
def _lxc_grid_draw_with_charts_083(self):
    self._lxc_chart_original_grid_draw_083()
    try:
        if self.wb is not None and hasattr(self, "grid_canvas"):
            canvas = self.grid_canvas
            for index in range(100):
                canvas.delete(f"lxc_chart_083_{index}")
            _lxc_chart_draw_083(canvas, self._sheet(), getattr(self._sheet(), "_charts", []))
    except Exception as exc:
        try:
            self.status.config(text=f"Không thể vẽ biểu đồ: {exc}")
        except Exception:
            pass
SpreadsheetApp._lxc_grid_draw = _lxc_grid_draw_with_charts_083
'''
anchor = re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", source)
if not anchor:
    raise SystemExit("Application startup guard not found")
candidate = source[:anchor.start()] + runtime + "\n\n" + source[anchor.start():]
ast.parse(candidate)
p.write_text(candidate, encoding="utf-8")
print("Worksheet chart renderer 0.8.3 installed")
