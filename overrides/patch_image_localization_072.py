from pathlib import Path
import ast
import re

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_UI_LOCALIZATION_PERFORMANCE_072" in s:
    raise SystemExit("Localization/performance patch already applied")
if "class SpreadsheetApp" not in s or "LXC_IMAGE_EDITOR_059" not in s:
    raise SystemExit("Required application/image editor baseline missing")

runtime = r'''
# LXC_UI_LOCALIZATION_PERFORMANCE_072
from io import BytesIO
from PIL import Image, ImageOps

_LXC_UI_TEXT_072 = {
    "Trang chủ": ("Home", "主页"), "DANH MỤC": ("NAVIGATION", "导航"),
    "TÍNH NĂNG": ("FEATURES", "功能"), "Mở tệp": ("Open File", "打开文件"),
    "Lưu tệp": ("Save File", "保存文件"), "Chuyển đổi": ("Convert", "转换"),
    "Cài đặt": ("Settings", "设置"), "Giới thiệu": ("About", "关于"),
    "Thoát": ("Exit", "退出"), "Mở bản vẽ DWG": ("Open DWG Drawing", "打开 DWG 图纸"),
    "Trợ lý AI": ("AI Assistant", "AI 助手"), "BẢNG TÍNH NỘI BỘ": ("SPREADSHEET", "电子表格"),
    "Lưới ô có hàng / cột": ("Worksheet grid", "工作表网格"),
    "Tệp XLSX / CSV": ("XLSX / CSV files", "XLSX / CSV 文件"),
    "Làm việc offline": ("Work offline", "离线工作"),
    "Bảng tính mạnh mẽ  •  Dễ sử dụng  •  Đa ngôn ngữ": ("Powerful spreadsheets  •  Easy to use  •  Multilingual", "强大的电子表格  •  易于使用  •  多语言"),
    "Tiếng Việt": ("Vietnamese", "越南语"), "English": ("English", "英语"), "中文": ("Chinese", "中文"),
    "Tệp": ("File", "文件"), "Trang đầu": ("Home", "开始"), "Chèn": ("Insert", "插入"),
    "Bố trí trang": ("Page Layout", "页面布局"), "Công thức": ("Formulas", "公式"),
    "Dữ liệu": ("Data", "数据"), "CAD & AI": ("CAD & AI", "CAD 与 AI"),
    "Xem": ("View", "视图"), "Trợ giúp": ("Help", "帮助"),
    "Chỉnh sửa": ("Edit", "编辑"), "Định dạng": ("Format", "格式"), "Cửa sổ": ("Window", "窗口"),
    "Mới": ("New", "新建"), "Mở": ("Open", "打开"), "Lưu": ("Save", "保存"),
    "Xuất PDF": ("Export PDF", "导出 PDF"), "Sao chép": ("Copy", "复制"),
    "Dán": ("Paste", "粘贴"), "Tìm": ("Find", "查找"), "Thay thế": ("Replace", "替换"),
    "Phóng to": ("Zoom In", "放大"), "Thu nhỏ": ("Zoom Out", "缩小"),
    "Mặc định": ("Default", "默认"), "Thêm trang": ("Add Sheet", "添加工作表"),
    "Hàm": ("Function", "函数"), "Đậm": ("Bold", "粗体"), "Nghiêng": ("Italic", "斜体"),
    "Màu chữ": ("Font Color", "字体颜色"), "Màu nền": ("Fill Color", "填充颜色"),
    "Tìm kiếm": ("Search", "搜索"), "Chèn hàm": ("Insert Function", "插入函数"),
    "Mở DWG/DXF": ("Open DWG/DXF", "打开 DWG/DXF"),
    "Kiểm tra cập nhật…": ("Check for Updates…", "检查更新…"),
    "LXC VIET EXCEL - Bảng tính thông minh": ("LXC VIET EXCEL - Smart Spreadsheet", "LXC VIET EXCEL - 智能电子表格"),
    "Phông": ("Font", "字体"), "Cỡ chữ": ("Font Size", "字号"),
    "Cắt": ("Cut", "剪切"), "Hoàn tác": ("Undo", "撤销"), "Làm lại": ("Redo", "重做"),
    "Gạch chân": ("Underline", "下划线"), "Căn trái": ("Align Left", "左对齐"),
    "Căn giữa": ("Center", "居中"), "Căn phải": ("Align Right", "右对齐"),
    "Ngắt dòng": ("Wrap Text", "自动换行"), "Viền ô": ("Borders", "边框"),
    "Trái": ("Left", "左"), "Giữa": ("Center", "中"), "Phải": ("Right", "右"),
    "Tiền tệ": ("Currency", "货币"), "Phần trăm": ("Percent", "百分比"), "Ngày": ("Date", "日期"),
    "Sắp xếp tăng": ("Sort A to Z", "升序"), "Sắp xếp giảm": ("Sort Z to A", "降序"),
    "Tăng dần": ("Sort Ascending", "升序"), "Giảm dần": ("Sort Descending", "降序"),
    "Xóa trùng": ("Remove Duplicates", "删除重复项"), "Bỏ trùng": ("Remove Duplicates", "删除重复项"),
    "Kiểm soát dữ liệu": ("Data Validation", "数据验证"), "Quản lý vùng tên": ("Name Manager", "名称管理器"),
    "Đặt lại Zoom": ("Reset Zoom", "重置缩放"), "Thiết lập in": ("Page Setup", "页面设置"),
    "Ảnh": ("Picture", "图片"), "Xóa ảnh": ("Delete Picture", "删除图片"),
    "Đổi kích thước ảnh": ("Resize Picture", "调整图片大小"), "Di chuyển ảnh": ("Move Picture", "移动图片"),
    "Giữ tỷ lệ ảnh": ("Lock Aspect Ratio", "锁定纵横比"), "Xóa ảnh đã chọn": ("Delete Selected Picture", "删除所选图片"),
    "Biểu đồ": ("Chart", "图表"), "Quản lý bảng": ("Table Manager", "表格管理器"),
    "Bộ lọc": ("Filter", "筛选"), "Lọc": ("Filter", "筛选"),
    "Định dạng có điều kiện": ("Conditional Formatting", "条件格式"),
    "Xem trước khi in": ("Print Preview", "打印预览"), "Tìm mục tiêu": ("Goal Seek", "单变量求解"),
    "Nhập dữ liệu máy": ("Import Machine Data", "导入设备数据"), "Xem trước dữ liệu": ("Preview Data", "预览数据"),
    "Thiết lập trang in": ("Page Setup", "页面设置"), "Chèn ảnh": ("Insert Picture", "插入图片"),
    "Sẵn sàng": ("Ready", "就绪"), "Đã lưu": ("Saved", "已保存"),
    "Đã chèn ảnh tại": ("Inserted picture at", "已插入图片于"),
    "Đã xóa ảnh tại": ("Deleted picture at", "已删除图片于"),
    "Đã di chuyển ảnh tới": ("Moved picture to", "已移动图片到"),
    "Đã cập nhật": ("Updated", "已更新"), "Đã định dạng vùng": ("Formatted range", "已设置区域格式"),
    "Kích thước ảnh": ("Picture size", "图片尺寸"), "Đã xóa ảnh được chọn.": ("Selected picture deleted.", "已删除所选图片。"),
    "Đã cập nhật thiết lập trang in; lưu XLSX để giữ thay đổi.": ("Page setup updated; save the XLSX to keep changes.", "页面设置已更新；请保存 XLSX 以保留更改。"),
}

_LXC_UI_LANGUAGE_072 = "vi"

def _lxc_text_triplet_072(text):
    if text is None:
        return None
    raw = str(text)
    prefix = ""
    body = raw
    match = re.match(r"^(\s*(?:[^\w\s]{1,4}\s+)+)(.*)$", raw, re.UNICODE)
    if match:
        prefix, body = match.group(1), match.group(2)
    canonical = body
    for vi, pair in _LXC_UI_TEXT_072.items():
        if body == pair[0] or body == pair[1]:
            canonical = vi
            break
    pair = _LXC_UI_TEXT_072.get(canonical)
    if pair is None:
        return raw
    translated = pair[0] if _LXC_UI_LANGUAGE_072 == "en" else pair[1] if _LXC_UI_LANGUAGE_072 == "zh" else canonical
    return prefix + translated

def _lxc_translate_widget_tree_072(root, language):
    global _LXC_UI_LANGUAGE_072
    _LXC_UI_LANGUAGE_072 = language if language in ("vi", "en", "zh") else "vi"
    pending = [root]
    while pending:
        widget = pending.pop()
        try:
            pending.extend(widget.winfo_children())
        except Exception:
            pass
        try:
            widget_type = widget.winfo_class()
        except Exception:
            widget_type = ""
        if widget_type == "TNotebook":
            try:
                for tab in widget.tabs():
                    widget.tab(tab, text=_lxc_text_triplet_072(widget.tab(tab, "text")))
            except Exception:
                pass
        elif widget_type == "Treeview":
            try:
                for column in widget["columns"]:
                    heading = widget.heading(column, "text")
                    if heading:
                        widget.heading(column, text=_lxc_text_triplet_072(heading))
                heading = widget.heading("#0", "text")
                if heading:
                    widget.heading("#0", text=_lxc_text_triplet_072(heading))
            except Exception:
                pass
        elif widget_type == "Canvas":
            try:
                if widget.winfo_height() <= 180 and widget.winfo_width() >= 600:
                    for item in widget.find_all():
                        if widget.type(item) == "text":
                            current = widget.itemcget(item, "text")
                            if current:
                                widget.itemconfigure(item, text=_lxc_text_triplet_072(current))
            except Exception:
                pass
        elif widget_type == "Menu":
            try:
                last = widget.index("end")
                count = last + 1 if isinstance(last, int) else 0
                for index in range(count):
                    try:
                        if widget.type(index) in ("command", "checkbutton", "radiobutton", "cascade"):
                            label = widget.entrycget(index, "label")
                            widget.entryconfigure(index, label=_lxc_text_triplet_072(label))
                    except Exception:
                        continue
            except Exception:
                pass
        else:
            try:
                label = widget.cget("text")
                if label:
                    widget.configure(text=_lxc_text_triplet_072(label))
            except Exception:
                pass
            try:
                values = widget.cget("values")
                if values:
                    widget.configure(values=tuple(_lxc_text_triplet_072(value) for value in values))
            except Exception:
                pass
    try:
        root.title(_lxc_text_triplet_072("LXC VIET EXCEL - Bảng tính thông minh"))
    except Exception:
        pass

def _lxc_status_text_072(text):
    if text is None:
        return text
    parts = re.split(r"(\s+[|•]\s+)", str(text))
    return "".join(_lxc_text_triplet_072(part) for part in parts)

def _lxc_install_status_localizer_072(self):
    status = getattr(self, "status", None)
    if status is None:
        return
    if not getattr(self, "_lxc_status_localizer_installed_072", False):
        original = status.configure
        def localized_config(*args, **kwargs):
            if "text" in kwargs:
                kwargs["text"] = _lxc_status_text_072(kwargs["text"])
            return original(*args, **kwargs)
        status.configure = localized_config
        status.config = localized_config
        self._lxc_status_localizer_installed_072 = True
    try:
        status.configure(text=_lxc_status_text_072(status.cget("text")))
    except Exception:
        pass

def _lxc_prepare_image_bytes_072(path, max_width=1200, max_height=900):
    with Image.open(path) as source:
        try:
            source.seek(0)
        except Exception:
            pass
        image = ImageOps.exif_transpose(source).convert("RGBA")
        image.thumbnail((int(max_width), int(max_height)), getattr(Image, "Resampling", Image).LANCZOS)
        output = BytesIO()
        image.save(output, format="PNG", optimize=True)
        return output.getvalue(), image.width, image.height

def _lxc_add_image_072(self, path=None):
    from tkinter import filedialog, messagebox
    try:
        from openpyxl.drawing.image import Image as XLImage
        if path is None:
            path = filedialog.askopenfilename(parent=self.root, title="Chèn ảnh vào trang tính",
                filetypes=[("Ảnh", "*.png *.jpg *.jpeg *.gif *.bmp *.tif *.tiff"), ("Tất cả tệp", "*.*")])
        if not path:
            return False
        data, width, height = _lxc_prepare_image_bytes_072(path)
        image = XLImage(BytesIO(data))
        image.width = width
        image.height = height
        self._lxc_history_push()
        image.anchor = self.selected_cell
        self._sheet().add_image(image)
        self._dirty = True
        self._lxc_image_photo_cache_072 = {}
        self._lxc_grid_draw_v048()
        self.status.config(text=f"Đã chèn ảnh tại {self.current_sheet}!{self.selected_cell}")
        return True
    except Exception as exc:
        messagebox.showerror("LXC VIET EXCEL", "Không thể chèn ảnh: " + str(exc), parent=self.root)
        return False

def _lxc_set_language_072(self, code):
    original = getattr(self, "_lxc_original_set_language_072", None)
    if callable(original):
        original(code)
    self._lxc_language_code_072 = code if code in ("vi", "en", "zh") else "vi"
    _lxc_translate_widget_tree_072(self.root, self._lxc_language_code_072)
    _lxc_install_status_localizer_072(self)
    return self._lxc_language_code_072

SpreadsheetApp._lxc_original_set_language_072 = getattr(SpreadsheetApp, "set_language", None)
SpreadsheetApp._lxc_prepare_image_bytes_072 = staticmethod(_lxc_prepare_image_bytes_072)
SpreadsheetApp._lxc_add_image_v050 = _lxc_add_image_072
SpreadsheetApp._lxc_insert_image_v050 = _lxc_add_image_072
SpreadsheetApp.set_language = _lxc_set_language_072
'''

anchor = re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", s)
if not anchor:
    raise SystemExit("Application startup guard missing")
candidate = s[:anchor.start()] + runtime + "\n\n" + s[anchor.start():]
ast.parse(candidate)
p.write_text(candidate, encoding="utf-8")
print("LXC image normalization and full UI localization installed")
