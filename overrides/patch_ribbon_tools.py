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
    def format_command(kind):
        fn=getattr(self,"format_cell",None)
        return (lambda k=kind:fn(k)) if callable(fn) else None
    home=groups.setdefault("Trang đầu",[])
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
        ("B","Đậm",format_command("bold")),
        ("I","Nghiêng",format_command("italic")),
        ("U","Gạch chân",format_command("underline")),
        ("≡","Căn trái",format_command("align_left")),
        ("☷","Căn giữa",format_command("align_center")),
        ("≣","Căn phải",format_command("align_right")),
        ("↵","Ngắt dòng",format_command("wrap")),
        ("▦","Viền ô",format_command("all_borders")),
        ("▰","Màu nền",format_command("fill_color")),
        ("A","Màu chữ",format_command("font_color")),
    ]:
        add_once(home,label,callback,icon)

    # Find and Replace are grouped on Home, like Excel's Editing tools.
    find_replace=getattr(self,"find_replace",None)
    add_once(home,"Tìm",find_replace,"⌕")
    add_once(home,"Thay thế",(lambda:find_replace(True)) if callable(find_replace) else None,"⇄")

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
        ("↤","Trái","align_left"),("↔","Giữa","align_center"),
        ("↦","Phải","align_right"),("↵","Ngắt dòng","wrap"),
        ("▦","Viền ô","all_borders"),("₫","Tiền tệ","number_currency"),
        ("%","Phần trăm","number_percent"),("📅","Ngày","number_date")
    ]:
        add_once(layout,label,format_command(kind),icon)

    # Data — full-row sort and duplicate removal preserve row integrity.
    add_once(data,"Tăng dần",
        (lambda:self._lxc_sort_selection_v049(False)) if callable(getattr(self,"_lxc_sort_selection_v049",None)) else None,
        "A→Z")
    add_once(data,"Giảm dần",
        (lambda:self._lxc_sort_selection_v049(True)) if callable(getattr(self,"_lxc_sort_selection_v049",None)) else None,
        "Z→A")
    add_once(data,"Bỏ trùng",getattr(self,"_lxc_remove_duplicates_v049",None),"⊕")
    add_once(data,"Kiểm soát dữ liệu",getattr(self,"data_validation_manager",None),"✓")

    # Formula tools — function picker and workbook/sheet defined names.
    add_once(formulas,"Chèn hàm",getattr(self,"_lxc_function_picker_053",None),"ƒx")
    add_once(formulas,"Tự tính tổng",getattr(self,"_lxc_autosum_v048",None),"Σ")
    add_once(formulas,"Quản lý vùng tên",getattr(self,"name_manager",None),"⌘")

    # Page setup — expose only the real worksheet print settings operation.
    add_once(layout,"Thiết lập in",getattr(self,"_lxc_page_setup_058",None),"🖨")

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
        "Sắp xếp giảm":"Sort Z to A","Xóa trùng":"Remove Duplicates","Bỏ trùng":"Remove Duplicates",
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
        "Xóa trùng":"删除重复项","Bỏ trùng":"删除重复项","Kiểm soát dữ liệu":"数据验证",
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

def _lxc_apply_page_setup_058(self, orientation="portrait", paper="A4", fit_width=1, fit_height=0, print_area=None, margins=None):
    """Apply durable Excel worksheet print settings; safe to test without Tk."""
    from openpyxl.worksheet.page import PageMargins
    ws=self._sheet()
    orientation=str(orientation).lower()
    if orientation not in ("portrait","landscape"): raise ValueError("orientation must be portrait or landscape")
    paper_codes={"letter":"1","legal":"5","a4":"9","a3":"8","a5":"11"}
    paper_key=str(paper).strip().lower()
    if paper_key not in paper_codes: raise ValueError("Unsupported paper size")
    fw=max(0,int(fit_width)); fh=max(0,int(fit_height))
    if fw==0 and fh==0: raise ValueError("At least one fit dimension must be non-zero")
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    ws.page_setup.orientation=orientation
    ws.page_setup.paperSize=paper_codes[paper_key]
    ws.page_setup.fitToWidth=fw
    ws.page_setup.fitToHeight=fh
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    if margins is not None:
        values=dict(margins); allowed=("left","right","top","bottom","header","footer")
        if set(values)-set(allowed): raise ValueError("Unknown page margin")
        current={name:getattr(ws.page_margins,name) for name in allowed}; current.update(values)
        if any(float(v)<0 for v in current.values()): raise ValueError("Page margins cannot be negative")
        ws.page_margins=PageMargins(**current)
    if print_area: ws.print_area=str(print_area)
    elif getattr(self,"_lxc_selection_range_v048",None):
        r1,c1,r2,c2=self._lxc_selection_range_v048
        from openpyxl.utils import get_column_letter
        top,bottom=sorted((int(r1),int(r2))); left,right=sorted((int(c1),int(c2)))
        if top>=1 and left>=1: ws.print_area=f"{get_column_letter(left)}{top}:{get_column_letter(right)}{bottom}"
    self._dirty=True
    status=getattr(self,"status",None)
    if status is not None and hasattr(status,"config"): status.config(text="Đã cập nhật thiết lập trang in; lưu XLSX để giữ thay đổi.")
    return ws

def _lxc_page_setup_058(self):
    from tkinter import simpledialog, messagebox
    orientation=simpledialog.askstring("Thiết lập trang in","Hướng giấy: portrait (dọc) hoặc landscape (ngang)",initialvalue="portrait",parent=self.root)
    if orientation is None: return
    paper=simpledialog.askstring("Thiết lập trang in","Khổ giấy: A4, A3, A5, Letter hoặc Legal",initialvalue="A4",parent=self.root)
    if paper is None: return
    fit_width=simpledialog.askinteger("Thiết lập trang in","Số trang chiều ngang (1 = vừa một trang, 0 = không ép)",initialvalue=1,minvalue=0,maxvalue=100,parent=self.root)
    if fit_width is None: return
    fit_height=simpledialog.askinteger("Thiết lập trang in","Số trang chiều dọc (0 = tự động)",initialvalue=0,minvalue=0,maxvalue=100,parent=self.root)
    if fit_height is None: return
    try:
        self._lxc_apply_page_setup_058(orientation,paper,fit_width,fit_height)
        messagebox.showinfo("Thiết lập trang in","Đã áp dụng thiết lập trang in cho trang tính hiện tại.",parent=self.root)
    except Exception as exc: messagebox.showerror("Thiết lập trang in",str(exc),parent=self.root)

def _lxc_cut_cell_v048(self):
    """Cut the selected cell/range using the existing copy path, then clear values."""
    ws=self._sheet()
    cell=ws[self.selected_cell]
    r1,c1,r2,c2=getattr(self,"_lxc_selection_range_v048",
                        (cell.row,cell.column,cell.row,cell.column))
    r1,c1,r2,c2=min(r1,r2),min(c1,c2),max(r1,r2),max(c1,c2)
    copier=getattr(self,"copy_cell",None)
    if not callable(copier):
        raise RuntimeError("Lệnh sao chép hiện không khả dụng; không thể cắt vùng chọn.")
    copier()
    if hasattr(self,"_lxc_history_push"):
        self._lxc_history_push()
    for row in ws.iter_rows(min_row=r1,max_row=r2,min_col=c1,max_col=c2):
        for item in row:
            item.value=None
    self._dirty=True
    redraw=getattr(self,"_lxc_grid_draw_v048",None) or getattr(self,"_lxc_grid_draw_v045",None)
    if callable(redraw): redraw()
    status=getattr(self,"status",None)
    if status is not None and hasattr(status,"config"):
        status.config(text=f"Đã cắt vùng {ws.cell(r1,c1).coordinate}:{ws.cell(r2,c2).coordinate}.")
    return True

SpreadsheetApp.cut_cell_v048=_lxc_cut_cell_v048

SpreadsheetApp._lxc_apply_page_setup_058=_lxc_apply_page_setup_058
SpreadsheetApp._lxc_page_setup_058=_lxc_page_setup_058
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
