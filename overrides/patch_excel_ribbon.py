"""Excel-style Ribbon command groups backed by existing LXC operations."""
from pathlib import Path
import ast
import re

path = Path("app.py")
source = path.read_text(encoding="utf-8")
marker = "LXC_EXCEL_RIBBON_EXPANSION_058"
if marker in source:
    raise SystemExit("Excel Ribbon expansion already applied")
anchor = re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", source)
if not anchor:
    raise SystemExit("Cannot locate application startup guard")

runtime = r'''
# LXC_EXCEL_RIBBON_EXPANSION_058
def _lxc_ribbon_select_used_range_058(self):
    ws = self._sheet()
    max_row = max(1, ws.max_row)
    max_col = max(1, ws.max_column)
    self.selected_cell = "A1"
    self._lxc_selection_range_v048 = (1, 1, max_row, max_col)
    self._lxc_selection_anchor_v048 = (1, 1)
    draw = getattr(self, "_lxc_grid_draw_v048", None)
    if callable(draw):
        draw()
    else:
        render = getattr(self, "_lxc_grid_render_sheet_v048", None)
        if callable(render):
            render()
    self.status.config(text=f"Đã chọn vùng dữ liệu A1:{col_name(max_col)}{max_row}")

def _lxc_ribbon_install_excel_058(self):
    if getattr(self, "_lxc_excel_ribbon_installed_058", False):
        return
    if not hasattr(self, "ribbon") or not hasattr(self, "command_bar"):
        return
    import tkinter as tk
    from tkinter import ttk

    pages = getattr(self, "ribbon_pages", {})
    # Create familiar Excel tabs only when the current application does not
    # already expose an equivalent tab.
    aliases = {
        "Trang đầu": ("Trang đầu", "Home"),
        "Bố trí trang": ("Bố trí trang", "Page Layout"),
        "Công thức": ("Công thức", "Formulas"),
    }
    for key, labels in aliases.items():
        if key not in pages:
            page = tk.Frame(self.ribbon, bg="#f4f8fc", height=64)
            self.ribbon.add(page, text=labels[0])
            pages[key] = page

    groups = getattr(self, "_lxc_ribbon_commands_v049", {})
    def command(name):
        fn = getattr(self, name, None)
        return fn if callable(fn) else None
    def fmt(kind):
        fn = command("format_cell")
        return (lambda k=kind: fn(k)) if fn else None

    home = [
        ("✂", "Cắt", command("cut_cell_v048")),
        ("▣", "Sao chép", command("copy_cell")),
        ("▤", "Dán", command("paste_cell")),
        ("↶", "Hoàn tác", command("undo")),
        ("↷", "Làm lại", command("redo")),
        ("B", "Đậm", fmt("bold")),
        ("I", "Nghiêng", fmt("italic")),
        ("U", "Gạch chân", fmt("underline")),
        ("≡", "Căn trái", fmt("align_left")),
        ("☷", "Căn giữa", fmt("align_center")),
        ("≣", "Căn phải", fmt("align_right")),
        ("↵", "Ngắt dòng", fmt("wrap")),
        ("▦", "Viền ô", fmt("all_borders")),
        ("▰", "Màu nền", fmt("fill_color")),
        ("A", "Màu chữ", fmt("font_color")),
        ("₫", "Tiền tệ", fmt("number_currency")),
        ("%", "Phần trăm", fmt("number_percent")),
        ("📅", "Ngày", fmt("number_date")),
    ]
    insert = [
        ("＋", "Thêm trang", command("add_sheet")),
        ("Σ", "Tự tính tổng", command("_lxc_autosum_v048")),
        ("ƒx", "Chèn hàm", command("_lxc_function_picker_053")),
        ("▥", "Biểu đồ", command("_lxc_insert_chart_v049")),
        ("▧", "Ảnh", command("_lxc_insert_image_v050")),
        ("×", "Xóa ảnh", command("_lxc_remove_image_v050")),
    ]
    layout = [
        ("↤", "Căn trái", fmt("align_left")),
        ("↔", "Căn giữa", fmt("align_center")),
        ("↦", "Căn phải", fmt("align_right")),
        ("↵", "Ngắt dòng", fmt("wrap")),
        ("▦", "Viền ô", fmt("all_borders")),
        ("₫", "Tiền tệ", fmt("number_currency")),
        ("%", "Phần trăm", fmt("number_percent")),
        ("📅", "Ngày", fmt("number_date")),
    ]
    data = [
        ("A→Z", "Sắp xếp tăng", command("_lxc_sort_selection_v049")),
        ("Z→A", "Sắp xếp giảm", command("_lxc_sort_selection_v049")),
        ("⊕", "Xóa trùng", command("_lxc_remove_duplicates_v049")),
        ("✓", "Kiểm soát dữ liệu", command("data_validation_manager")),
        ("▣", "Chọn vùng dữ liệu", command("_lxc_ribbon_select_used_range_058")),
    ]
    formulas = [
        ("ƒx", "Chèn hàm", command("_lxc_function_picker_053")),
        ("Σ", "Tự tính tổng", command("_lxc_autosum_v048")),
        ("▣", "Quản lý tên", command("name_manager")),
    ]
    view = [
        ("＋", "Phóng to", (lambda: self._zoom(1)) if callable(command("_zoom")) else None),
        ("－", "Thu nhỏ", (lambda: self._zoom(-1)) if callable(command("_zoom")) else None),
        ("100%", "Đặt lại Zoom", (lambda: self._zoom(0)) if callable(command("_zoom")) else None),
    ]
    # Drop any unavailable command instead of showing a dead toolbar button.
    groups["Trang đầu"] = [item for item in home if callable(item[2])]
    groups["Chèn"] = [item for item in insert if callable(item[2])]
    groups["Bố trí trang"] = [item for item in layout if callable(item[2])]
    groups["Dữ liệu"] = [item for item in data if callable(item[2])]
    groups["Công thức"] = [item for item in formulas if callable(item[2])]
    groups["Xem"] = [item for item in view if callable(item[2])]
    self._lxc_ribbon_commands_v049 = groups
    self._lxc_excel_ribbon_installed_058 = True
    self._lxc_refresh_ribbon_bar_v049()

def _lxc_ribbon_translate_058(self):
    lang = getattr(self, "lang", "vi")
    translations = {
        "en": {
            "Trang đầu":"Home", "Bố trí trang":"Page Layout", "Công thức":"Formulas",
            "Cắt":"Cut", "Sao chép":"Copy", "Dán":"Paste", "Hoàn tác":"Undo", "Làm lại":"Redo",
            "Đậm":"Bold", "Nghiêng":"Italic", "Gạch chân":"Underline", "Căn trái":"Align Left",
            "Căn giữa":"Center", "Căn phải":"Align Right", "Ngắt dòng":"Wrap Text", "Viền ô":"Borders",
            "Màu nền":"Fill Color", "Màu chữ":"Font Color", "Tiền tệ":"Currency", "Phần trăm":"Percent",
            "Ngày":"Date", "Thêm trang":"New Sheet", "Tự tính tổng":"AutoSum", "Chèn hàm":"Insert Function",
            "Biểu đồ":"Chart", "Ảnh":"Picture", "Xóa ảnh":"Delete Picture", "Sắp xếp tăng":"Sort A to Z",
            "Sắp xếp giảm":"Sort Z to A", "Xóa trùng":"Remove Duplicates",
            "Kiểm soát dữ liệu":"Data Validation", "Chọn vùng dữ liệu":"Select Data Range",
            "Quản lý tên":"Name Manager", "Phóng to":"Zoom In", "Thu nhỏ":"Zoom Out",
            "Đặt lại Zoom":"Reset Zoom"
        },
        "zh": {
            "Trang đầu":"开始", "Bố trí trang":"页面布局", "Công thức":"公式",
            "Cắt":"剪切", "Sao chép":"复制", "Dán":"粘贴", "Hoàn tác":"撤销", "Làm lại":"重做",
            "Đậm":"加粗", "Nghiêng":"斜体", "Gạch chân":"下划线", "Căn trái":"左对齐",
            "Căn giữa":"居中", "Căn phải":"右对齐", "Ngắt dòng":"自动换行", "Viền ô":"边框",
            "Màu nền":"填充颜色", "Màu chữ":"字体颜色", "Tiền tệ":"货币", "Phần trăm":"百分比",
            "Ngày":"日期", "Thêm trang":"新建工作表", "Tự tính tổng":"自动求和", "Chèn hàm":"插入函数",
            "Biểu đồ":"图表", "Ảnh":"图片", "Xóa ảnh":"删除图片", "Sắp xếp tăng":"升序",
            "Sắp xếp giảm":"降序", "Xóa trùng":"删除重复项", "Kiểm soát dữ liệu":"数据验证",
            "Chọn vùng dữ liệu":"选择数据区域", "Quản lý tên":"名称管理器",
            "Phóng to":"放大", "Thu nhỏ":"缩小", "Đặt lại Zoom":"重置缩放"
        }
    }
    mapping = translations.get(lang, {})
    # Re-label the visible notebook tabs and command buttons without changing
    # their callbacks. Rebuild from canonical Vietnamese labels on each refresh.
    pages = getattr(self, "ribbon_pages", {})
    for key, page in pages.items():
        try:
            self.ribbon.tab(page, text=mapping.get(key, key))
        except Exception:
            pass
    for child in self.command_bar.winfo_children():
        try:
            text = str(child.cget("text"))
            if "\n" in text:
                icon, label = text.split("\n", 1)
                child.configure(text=icon + "\n" + mapping.get(label, label))
        except Exception:
            pass

SpreadsheetApp._lxc_ribbon_select_used_range_058 = _lxc_ribbon_select_used_range_058
SpreadsheetApp._lxc_ribbon_install_excel_058 = _lxc_ribbon_install_excel_058
SpreadsheetApp._lxc_ribbon_original_build_ui_058 = SpreadsheetApp._build_ui
def _lxc_ribbon_build_ui_058(self):
    result = self._lxc_ribbon_original_build_ui_058()
    self._lxc_ribbon_install_excel_058()
    return result
SpreadsheetApp._build_ui = _lxc_ribbon_build_ui_058

SpreadsheetApp._lxc_ribbon_original_refresh_058 = SpreadsheetApp._lxc_refresh_ribbon_bar_v049
def _lxc_ribbon_refresh_058(self):
    result = self._lxc_ribbon_original_refresh_058()
    _lxc_ribbon_translate_058(self)
    return result
SpreadsheetApp._lxc_refresh_ribbon_bar_v049 = _lxc_ribbon_refresh_058
'''
source = source[:anchor.start()] + runtime + "\n\n" + source[anchor.start():]
candidate = ast.parse(source)
if not any(isinstance(node, ast.ClassDef) and node.name == "SpreadsheetApp" for node in candidate.body):
    raise SystemExit("SpreadsheetApp class not found")
path.write_text(source, encoding="utf-8")
print("Installed Excel-style Ribbon command groups 0.5.8")
