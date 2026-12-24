from pathlib import Path
import ast, re

p=Path("app.py")
source=p.read_text(encoding="utf-8")
marker="# LXC_RIBBON_TOOLS_058"
if marker in source:
    raise SystemExit("Ribbon tools patch already applied")
anchor=re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:",source)
if not anchor:
    raise SystemExit("Cannot locate application startup guard")

runtime=r'''
# LXC_RIBBON_TOOLS_058
def _lxc_install_ribbon_tools_058(self):
    groups=getattr(self,"_lxc_ribbon_commands_v049",None)
    if not isinstance(groups,dict):
        return
    def add_once(items,label,callback,icon):
        if callable(callback) and not any(item[1]==label for item in items):
            items.append((icon,label,callback))
    home=groups.setdefault("Trang đầu",[])
    edit=groups.setdefault("Chỉnh sửa",[])
    insert=groups.setdefault("Chèn",[])
    layout=groups.setdefault("Bố trí trang",[])
    formulas=groups.setdefault("Công thức",[])
    data=groups.setdefault("Dữ liệu",[])
    view=groups.setdefault("Xem",[])

    # Home — clipboard, history and common cell formatting.
    for icon,label,callback in [
        ("▣","Sao chép",getattr(self,"copy_cell",None)),
        ("▤","Dán",getattr(self,"paste_cell",None)),
        ("✂","Cắt",getattr(self,"cut_cell_v048",None)),
        ("↶","Hoàn tác",getattr(self,"undo",None)),
        ("↷","Làm lại",getattr(self,"redo",None)),
        ("B","Đậm",lambda:self.format_cell("bold") if callable(getattr(self,"format_cell",None)) else None),
        ("I","Nghiêng",lambda:self.format_cell("italic") if callable(getattr(self,"format_cell",None)) else None),
        ("U","Gạch chân",lambda:self.format_cell("underline") if callable(getattr(self,"format_cell",None)) else None),
        ("≡","Căn trái",lambda:self.format_cell("align_left") if callable(getattr(self,"format_cell",None)) else None),
        ("☷","Căn giữa",lambda:self.format_cell("align_center") if callable(getattr(self,"format_cell",None)) else None),
        ("≣","Căn phải",lambda:self.format_cell("align_right") if callable(getattr(self,"format_cell",None)) else None),
        ("↵","Ngắt dòng",lambda:self.format_cell("wrap") if callable(getattr(self,"format_cell",None)) else None),
        ("▦","Viền ô",lambda:self.format_cell("all_borders") if callable(getattr(self,"format_cell",None)) else None),
        ("▰","Màu nền",lambda:self.format_cell("fill_color") if callable(getattr(self,"format_cell",None)) else None),
        ("A","Màu chữ",lambda:self.format_cell("font_color") if callable(getattr(self,"format_cell",None)) else None),
    ]:
        add_once(home,label,callback,icon)

    # Edit — find and replace are already implemented by the workbook UI.
    add_once(edit,"Tìm",getattr(self,"find_replace",None),"⌕")
    add_once(edit,"Thay thế",lambda:self.find_replace(True) if callable(getattr(self,"find_replace",None)) else None,"⇄")

    # Insert — connect only existing, implemented operations.
    for icon,label,callback in [
        ("＋","Thêm trang",getattr(self,"add_sheet",None)),
        ("Σ","Tự tính tổng",getattr(self,"_lxc_autosum_v048",None)),
        ("ƒx","Chèn hàm",getattr(self,"_lxc_function_picker_053",None)),
        ("▥","Biểu đồ",getattr(self,"_lxc_insert_chart_v049",None)),
        ("▧","Ảnh",getattr(self,"_lxc_insert_image_v050",None)),
        ("×","Xóa ảnh",getattr(self,"_lxc_remove_image_v050",None)),
    ]:
        add_once(insert,label,callback,icon)

    # Page layout — formatting operations supported by the cell formatter.
    for icon,label,kind in [
        ("↤","Căn trái","align_left"),("↔","Căn giữa","align_center"),
        ("↦","Căn phải","align_right"),("↵","Ngắt dòng","wrap"),
        ("▦","Viền ô","all_borders"),("₫","Tiền tệ","number_currency"),
        ("%","Phần trăm","number_percent"),("📅","Ngày","number_date")
    ]:
        add_once(layout,label,
            (lambda k=kind:self.format_cell(k)) if callable(getattr(self,"format_cell",None)) else None,
            icon)

    # Data — full-row sort and duplicate removal preserve row integrity.
    add_once(data,"Sắp xếp tăng",
        (lambda:self._lxc_sort_selection_v049(False)) if callable(getattr(self,"_lxc_sort_selection_v049",None)) else None,
        "A→Z")
    add_once(data,"Sắp xếp giảm",
        (lambda:self._lxc_sort_selection_v049(True)) if callable(getattr(self,"_lxc_sort_selection_v049",None)) else None,
        "Z→A")
    add_once(data,"Xóa trùng",getattr(self,"_lxc_remove_duplicates_v049",None),"⊕")
    add_once(data,"Kiểm soát dữ liệu",getattr(self,"data_validation_manager",None),"✓")

    # Formula tools — function picker and workbook/sheet defined names.
    add_once(formulas,"Chèn hàm",getattr(self,"_lxc_function_picker_053",None),"ƒx")
    add_once(formulas,"Tự tính tổng",getattr(self,"_lxc_autosum_v048",None),"Σ")
    add_once(formulas,"Quản lý vùng tên",getattr(self,"name_manager",None),"⌘")

    # View — zoom changes the spreadsheet renderer's display scale.
    zoom=getattr(self,"_zoom",None)
    if callable(zoom):
        add_once(view,"Phóng to",lambda:self._zoom(1),"＋")
        add_once(view,"Thu nhỏ",lambda:self._zoom(-1),"－")
        add_once(view,"Đặt lại Zoom",lambda:self._zoom(0),"100%")

    refresh=getattr(self,"_lxc_refresh_ribbon_bar_v049",None)
    if callable(refresh):
        refresh()

def _lxc_ribbon_translate_tools_058(self):
    lang=getattr(self,"lang","vi")
    translations={
      "en":{
        "Sao chép":"Copy","Dán":"Paste","Cắt":"Cut","Hoàn tác":"Undo","Làm lại":"Redo",
        "Đậm":"Bold","Nghiêng":"Italic","Gạch chân":"Underline","Căn trái":"Align Left",
        "Căn giữa":"Center","Căn phải":"Align Right","Ngắt dòng":"Wrap Text","Viền ô":"Borders",
        "Màu nền":"Fill Color","Màu chữ":"Font Color","Tìm":"Find","Thay thế":"Replace",
        "Thêm trang":"New Sheet","Tự tính tổng":"AutoSum","Chèn hàm":"Insert Function",
        "Biểu đồ":"Chart","Ảnh":"Picture","Xóa ảnh":"Delete Picture","Tiền tệ":"Currency",
        "Phần trăm":"Percent","Ngày":"Date","Sắp xếp tăng":"Sort A to Z",
        "Sắp xếp giảm":"Sort Z to A","Xóa trùng":"Remove Duplicates",
        "Kiểm soát dữ liệu":"Data Validation","Quản lý vùng tên":"Name Manager",
        "Phóng to":"Zoom In","Thu nhỏ":"Zoom Out","Đặt lại Zoom":"Reset Zoom"
      },
      "zh":{
        "Sao chép":"复制","Dán":"粘贴","Cắt":"剪切","Hoàn tác":"撤销","Làm lại":"重做",
        "Đậm":"加粗","Nghiêng":"斜体","Gạch chân":"下划线","Căn trái":"左对齐",
        "Căn giữa":"居中","Căn phải":"右对齐","Ngắt dòng":"自动换行","Viền ô":"边框",
        "Màu nền":"填充颜色","Màu chữ":"字体颜色","Tìm":"查找","Thay thế":"替换",
        "Thêm trang":"新建工作表","Tự tính tổng":"自动求和","Chèn hàm":"插入函数",
        "Biểu đồ":"图表","Ảnh":"图片","Xóa ảnh":"删除图片","Tiền tệ":"货币",
        "Phần trăm":"百分比","Ngày":"日期","Sắp xếp tăng":"升序","Sắp xếp giảm":"降序",
        "Xóa trùng":"删除重复项","Kiểm soát dữ liệu":"数据验证",
        "Quản lý vùng tên":"名称管理器","Phóng to":"放大","Thu nhỏ":"缩小","Đặt lại Zoom":"重置缩放"
      }
    }
    mapping=translations.get(lang,{})
    try:
        for child in self.command_bar.winfo_children():
            if not getattr(child,"_lxc_ribbon_dynamic_v049",False):
                continue
            text=str(child.cget("text"))
            if "\n" in text:
                icon,label=text.split("\n",1)
                child.configure(text=icon+"\n"+mapping.get(label,label))
    except Exception:
        pass

SpreadsheetApp._lxc_install_ribbon_tools_058=_lxc_install_ribbon_tools_058
SpreadsheetApp._lxc_original_init_ribbon_tools_058=SpreadsheetApp.__init__
def _lxc_init_ribbon_tools_058(self,*args,**kwargs):
    SpreadsheetApp._lxc_original_init_ribbon_tools_058(self,*args,**kwargs)
    _lxc_install_ribbon_tools_058(self)
SpreadsheetApp.__init__=_lxc_init_ribbon_tools_058

SpreadsheetApp._lxc_original_refresh_ribbon_tools_058=SpreadsheetApp._lxc_refresh_ribbon_bar_v049
def _lxc_refresh_ribbon_tools_058(self):
    result=SpreadsheetApp._lxc_original_refresh_ribbon_tools_058(self)
    _lxc_ribbon_translate_tools_058(self)
    return result
SpreadsheetApp._lxc_refresh_ribbon_bar_v049=_lxc_refresh_ribbon_tools_058
'''
candidate=source[:anchor.start()]+runtime+"\n\n"+source[anchor.start():]
ast.parse(candidate)
p.write_text(candidate,encoding="utf-8")
print("Expanded Excel Ribbon: clipboard, formatting, find/replace, insert, data, formulas and zoom.")
