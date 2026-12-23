from pathlib import Path
import re, ast

p=Path("app.py")
s=p.read_text(encoding="utf-8")

def once(old,new,label):
    global s
    if old not in s:
        raise SystemExit("Ribbon upgrade anchor missing: "+label)
    s=s.replace(old,new,1)

# Blank cells stay genuinely blank in the formula evaluator. COUNT must not
# treat a visually empty cell as numeric zero.
once("vals[c.coordinate]=c.value if c.value is not None else 0",
     "vals[c.coordinate]=c.value",
     "formula blank-cell semantics")

old_groups = '''        groups["Công thức"]=[("ƒx","Chèn hàm",lambda:self.formula_entry.focus_set())]
        for tab,items in groups.items():
            for ico,label,cmd in items:
                tk.Button(self.ribbon_pages[tab],text=f"{ico}\\\\n{label}",command=cmd,bg="#f4f8fc",fg="#24577f",activebackground="#dceeff",relief="flat",bd=0,font=("Segoe UI",9),width=10,height=3,cursor="hand2").pack(side="left",padx=3,pady=3)'''
new_groups = '''        groups["Công thức"]=[("ƒx","Chèn hàm",lambda:self.formula_entry.focus_set())]
        groups["Tệp"].extend([
            ("↗","Lưu thành",self.save_as),("▣","Sao lưu",self.backup),("↧","Khôi phục",self.restore_dialog)])
        groups["Trang đầu"].extend([
            ("✂","Cắt",self.cut_cell_v048),("↶","Hoàn tác",self.undo),("↷","Làm lại",self.redo),
            ("B","Đậm",lambda:self.format_cell("bold")),("I","Nghiêng",lambda:self.format_cell("italic")),
            ("U","Gạch chân",lambda:self.format_cell("underline")),("≡","Căn giữa",lambda:self.format_cell("align_center")),
            ("▰","Màu nền",lambda:self.format_cell("fill_color")),("A","Màu chữ",lambda:self.format_cell("font_color"))])
        groups["Chèn"].extend([
            ("▥","Biểu đồ",self._lxc_insert_chart_v049),("Σ","Tự tính tổng",self._lxc_autosum_v048),
            ("▧","Ảnh",self._lxc_insert_image_v050),("×","Xóa ảnh",self._lxc_remove_image_v050)])
        groups["Bố trí trang"].extend([
            ("←","Trái",lambda:self.format_cell("align_left")),("↔","Giữa",lambda:self.format_cell("align_center")),
            ("→","Phải",lambda:self.format_cell("align_right")),("↵","Ngắt dòng",lambda:self.format_cell("wrap")),
            ("▦","Viền ô",lambda:self.format_cell("all_borders")),("₫","Tiền tệ",lambda:self.format_cell("number_currency")),
            ("%","Phần trăm",lambda:self.format_cell("number_percent")),("📅","Ngày",lambda:self.format_cell("number_date"))])
        groups["Dữ liệu"].extend([
            ("A→Z","Tăng dần",lambda:self._lxc_sort_selection_v049(False)),
            ("Z→A","Giảm dần",lambda:self._lxc_sort_selection_v049(True)),
            ("⊕","Bỏ trùng",self._lxc_remove_duplicates_v049),
            ("▽","Bộ lọc",self._lxc_apply_autofilter_v049),
            ("×","Bỏ lọc",self._lxc_clear_autofilter_v049)])
        groups["Xem"].extend([("Freeze","Cố định",self._lxc_freeze_panes_v049)])
        self._lxc_ribbon_commands_v049=groups
        for page in self.ribbon_pages.values():
            page.configure(height=2)
            page.pack_propagate(False)
        self.ribbon.bind("<<NotebookTabChanged>>",lambda e:self._lxc_refresh_ribbon_bar_v049())
        self._lxc_refresh_ribbon_bar_v049()'''
groups_start=s.index('        groups["Công thức"]')
loop_start=s.index('        for tab,items in groups.items():',groups_start)
loop_end=s.index("\n\n        self.formula_frame=",loop_start)
s=s[:groups_start]+new_groups+s[loop_end:]

helpers = r'''
def _lxc_refresh_ribbon_bar_v049(self):
    bar=getattr(self,"command_bar",None)
    if bar is None: return
    # Preserve permanent controls (font family/size selectors and common formatting
    # buttons). Only remove buttons created by the previous dynamic Ribbon refresh.
    for child in bar.winfo_children():
        if getattr(child, "_lxc_ribbon_dynamic_v049", False):
            child.destroy()
    selected=str(self.ribbon.select())
    key=next((name for name,page in self.ribbon_pages.items() if str(page)==selected),"Tệp")
    items=getattr(self,"_lxc_ribbon_commands_v049",{}).get(key,[])
    translations={
      "en":{"Mới":"New","Mở":"Open","Lưu":"Save","Xuất PDF":"Export PDF","Lưu thành":"Save As",
            "Sao lưu":"Backup","Khôi phục":"Restore","Cắt":"Cut","Sao chép":"Copy","Dán":"Paste",
            "Tìm":"Find","Thay thế":"Replace","Hoàn tác":"Undo","Làm lại":"Redo","Đậm":"Bold",
            "Nghiêng":"Italic","Gạch chân":"Underline","Căn giữa":"Center","Trái":"Left","Giữa":"Center",
            "Phải":"Right","Màu nền":"Fill","Màu chữ":"Font color","Tiền tệ":"Currency",
            "Phần trăm":"Percent","Ngày":"Date","Biểu đồ":"Chart","Tự tính tổng":"AutoSum","Ảnh":"Picture","Xóa ảnh":"Delete picture",
            "Tăng dần":"Sort A–Z","Giảm dần":"Sort Z–A","Bỏ trùng":"Remove duplicates",
            "Bộ lọc":"AutoFilter","Bỏ lọc":"Clear filter","Cố định":"Freeze panes",
            "Thêm trang":"New sheet","Chèn hàm":"Insert function","Mở DWG/DXF":"Open DWG/DXF",
            "CAD AI":"CAD AI","AutoCAD 2007":"AutoCAD 2007","Trợ lý AI":"AI assistant"},
      "zh":{"Mới":"新建","Mở":"打开","Lưu":"保存","Xuất PDF":"导出 PDF","Lưu thành":"另存为",
            "Sao lưu":"备份","Khôi phục":"恢复","Cắt":"剪切","Sao chép":"复制","Dán":"粘贴",
            "Tìm":"查找","Thay thế":"替换","Hoàn tác":"撤销","Làm lại":"重做","Đậm":"加粗",
            "Nghiêng":"斜体","Gạch chân":"下划线","Căn giữa":"居中","Trái":"左对齐","Giữa":"居中",
            "Phải":"右对齐","Màu nền":"填充颜色","Màu chữ":"字体颜色","Tiền tệ":"货币",
            "Phần trăm":"百分比","Ngày":"日期","Biểu đồ":"图表","Tự tính tổng":"自动求和","Ảnh":"图片","Xóa ảnh":"删除图片",
            "Tăng dần":"升序","Giảm dần":"降序","Bỏ trùng":"删除重复项","Bộ lọc":"筛选",
            "Bỏ lọc":"清除筛选","Cố định":"冻结窗格","Thêm trang":"新建工作表",
            "Chèn hàm":"插入函数","Mở DWG/DXF":"打开 DWG/DXF","CAD AI":"CAD AI",
            "AutoCAD 2007":"AutoCAD 2007","Trợ lý AI":"AI 助手"}
    }
    lang=getattr(self,"lang","vi")
    mapping=translations.get(lang,{})
    for ico,label,callback in items:
        button=tk.Button(bar,text=f"{ico}\n{mapping.get(label,label)}",command=callback,
            bg="#f7faff",fg="#1e496f",activebackground="#d9ebfc",activeforeground="#163d63",
            relief="flat",bd=0,font=("Segoe UI",9,"bold" if ico in ("B","I","U","Σ") else "normal"),
            padx=7,pady=4,cursor="hand2",takefocus=True)
        button._lxc_ribbon_dynamic_v049=True
        button.pack(side="left",fill="y",padx=1,pady=2)
        button.bind("<Enter>",lambda e,w=button:w.configure(bg="#e5f2fe"))
        button.bind("<Leave>",lambda e,w=button:w.configure(bg="#f7faff"))

def _lxc_insert_chart_v049(self):
    try:
        from openpyxl.chart import BarChart, Reference
        ws=self._sheet()
        r1,c1,r2,c2=getattr(self,"_lxc_selection_range_v048",(1,1,max(2,ws.max_row),max(2,ws.max_column)))
        top,bottom=sorted((r1,r2)); left,right=sorted((c1,c2))
        if bottom-top<1 or right-left<1:
            top,left=1,1
            bottom=max(2,ws.max_row); right=max(2,ws.max_column)
        self._lxc_history_push()
        chart=BarChart()
        chart.type="col"
        chart.style=10
        chart.title="Biểu đồ dữ liệu"
        chart.y_axis.title="Giá trị"
        chart.x_axis.title="Danh mục"
        data=Reference(ws,min_col=left+1,max_col=right,min_row=top,max_row=bottom)
        cats=Reference(ws,min_col=left,min_row=top+1,max_row=bottom)
        chart.add_data(data,titles_from_data=True)
        chart.set_categories(cats)
        chart.height=8
        chart.width=16
        anchor=f"{col_name(right+2)}{top}"
        ws.add_chart(chart,anchor)
        self._dirty=True
        self.status.config(text=f"Đã chèn biểu đồ tại {anchor}")
    except Exception as exc:
        messagebox.showerror(APP_NAME,"Không thể tạo biểu đồ: "+str(exc),parent=self.root)

def _lxc_sort_selection_v049(self,reverse=False):
    try:
        ws=self._sheet()
        r1,c1,r2,c2=getattr(self,"_lxc_selection_range_v048",(1,1,max(1,ws.max_row),max(1,ws.max_column)))
        top,bottom=sorted((r1,r2)); left,right=sorted((c1,c2))
        if bottom<=top:
            messagebox.showinfo(APP_NAME,"Chọn ít nhất hai hàng dữ liệu trước khi sắp xếp.",parent=self.root)
            return
        self._lxc_history_push()
        rows=[]
        for row in range(top,bottom+1):
            values=[ws.cell(row,col).value for col in range(left,right+1)]
            rows.append(values)
        def key(values):
            value=values[0]
            if value is None: return (2,"")
            if isinstance(value,(int,float)): return (0,float(value))
            try: return (0,float(str(value).replace(",","")))
            except Exception: return (1,str(value).casefold())
        rows.sort(key=key,reverse=bool(reverse))
        for offset,values in enumerate(rows):
            for col_offset,value in enumerate(values):
                ws.cell(top+offset,left+col_offset).value=value
        self._dirty=True
        if hasattr(self,"grid_canvas"): self._lxc_grid_render_sheet_v048()
        else: self.render_sheet()
    except Exception as exc:
        messagebox.showerror(APP_NAME,"Không thể sắp xếp vùng chọn: "+str(exc),parent=self.root)

def _lxc_remove_duplicates_v049(self):
    try:
        ws=self._sheet()
        r1,c1,r2,c2=getattr(self,"_lxc_selection_range_v048",(1,1,max(1,ws.max_row),max(1,ws.max_column)))
        top,bottom=sorted((r1,r2)); left,right=sorted((c1,c2))
        seen=set(); unique=[]
        for row in range(top,bottom+1):
            values=tuple(ws.cell(row,col).value for col in range(left,right+1))
            if values not in seen:
                seen.add(values); unique.append(values)
        self._lxc_history_push()
        for offset in range(bottom-top+1):
            values=unique[offset] if offset<len(unique) else tuple(None for _ in range(right-left+1))
            for col_offset,value in enumerate(values):
                ws.cell(top+offset,left+col_offset).value=value
        self._dirty=True
        if hasattr(self,"grid_canvas"): self._lxc_grid_render_sheet_v048()
        else: self.render_sheet()
        messagebox.showinfo(APP_NAME,f"Đã loại bỏ {bottom-top+1-len(unique)} dòng trùng trong vùng chọn.",parent=self.root)
    except Exception as exc:
        messagebox.showerror(APP_NAME,"Không thể loại bỏ dòng trùng: "+str(exc),parent=self.root)

def _lxc_apply_autofilter_v049(self):
    ws=self._sheet()
    r1,c1,r2,c2=getattr(self,"_lxc_selection_range_v048",(1,1,max(1,ws.max_row),max(1,ws.max_column)))
    top,bottom=sorted((r1,r2)); left,right=sorted((c1,c2))
    self._lxc_history_push()
    ws.auto_filter.ref=f"{col_name(left)}{top}:{col_name(right)}{bottom}"
    self._dirty=True
    self.status.config(text="Đã bật AutoFilter cho vùng chọn.")

def _lxc_clear_autofilter_v049(self):
    self._lxc_history_push()
    self._sheet().auto_filter.ref=None
    self._dirty=True
    self.status.config(text="Đã bỏ AutoFilter.")

def _lxc_freeze_panes_v049(self):
    self._lxc_history_push()
    self._sheet().freeze_panes=self.selected_cell
    self._dirty=True
    self.status.config(text=f"Đã cố định hàng/cột tại {self.selected_cell}.")

def _lxc_find_replace_v049(self,replace=False):
    needle=simpledialog.askstring(self.tr("find"),self.tr("find_text"),parent=self.root)
    if needle is None or needle=="": return
    replacement=""
    if replace:
        replacement=simpledialog.askstring(self.tr("replace"),self.tr("replace_text"),parent=self.root)
        if replacement is None: return
        self._lxc_history_push()
    matches=[]
    changed=0
    for ws in self.wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value,str) and needle.casefold() in cell.value.casefold():
                    matches.append((ws.title,cell.coordinate))
                    if replace:
                        cell.value=re.sub(re.escape(needle),lambda _:replacement,cell.value,flags=re.I)
                        changed+=1
    if replace:
        self._dirty=True
        self._lxc_grid_render_sheet_v048()
        messagebox.showinfo(APP_NAME,f"Đã thay thế {changed} vị trí.",parent=self.root)
    elif matches:
        sheet,address=matches[0]
        self.current_sheet=sheet
        self.selected_cell=address
        row=self._sheet()[address].row
        col=self._sheet()[address].column
        self._lxc_selection_range_v048=(row,col,row,col)
        self._lxc_selection_anchor_v048=(row,col)
        _lxc_grid_scroll_to_v048(self,row,col)
        self._lxc_grid_render_sheet_v048()
        messagebox.showinfo(APP_NAME,f"Tìm thấy {len(matches)} vị trí. Đã chuyển tới {sheet}!{address}.",parent=self.root)
    else:
        messagebox.showinfo(APP_NAME,self.tr("no_match"),parent=self.root)

'''
assignments = r'''
SpreadsheetApp._lxc_refresh_ribbon_bar_v049=_lxc_refresh_ribbon_bar_v049
SpreadsheetApp._lxc_insert_chart_v049=_lxc_insert_chart_v049
SpreadsheetApp._lxc_sort_selection_v049=_lxc_sort_selection_v049
SpreadsheetApp._lxc_remove_duplicates_v049=_lxc_remove_duplicates_v049
SpreadsheetApp._lxc_apply_autofilter_v049=_lxc_apply_autofilter_v049
SpreadsheetApp._lxc_clear_autofilter_v049=_lxc_clear_autofilter_v049
SpreadsheetApp._lxc_freeze_panes_v049=_lxc_freeze_panes_v049
SpreadsheetApp.find_replace=_lxc_find_replace_v049
'''
tree=ast.parse(s)
if not any(isinstance(n,ast.ClassDef) and n.name=="SpreadsheetApp" for n in tree.body):
    raise SystemExit("SpreadsheetApp class missing")
# Wrap language changes so the selected Ribbon page is rebuilt in the chosen language.
helpers += r'''
SpreadsheetApp._lxc_original_set_language_v049=SpreadsheetApp.set_language
def _lxc_set_language_ribbon_v049(self,code):
    result=self._lxc_original_set_language_v049(code)
    self._lxc_refresh_ribbon_bar_v049()
    return result
SpreadsheetApp.set_language=_lxc_set_language_ribbon_v049
'''
runtime=helpers+"\n"+assignments
entry=re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:",s)
if not entry: raise SystemExit("Cannot find module startup guard for Ribbon patch")
s=s[:entry.start()]+runtime+"\n\n"+s[entry.start():]
s, version_count = re.subn(r"(?m)^APP_VERSION\s*=\s*['\"][^'\"]+['\"]", 'APP_VERSION = "0.5.1"', s, count=1)
if version_count != 1:
    raise SystemExit("Cannot set release version to 0.5.0")
p.write_text(s,encoding="utf-8")
print("LXC 0.5.1 Ribbon polish and large-scale regression pipeline, AutoFilter, sort, remove duplicates, freeze panes, charts and improved find/replace added")
