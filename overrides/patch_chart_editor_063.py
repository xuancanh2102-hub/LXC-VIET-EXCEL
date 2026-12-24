from pathlib import Path
import ast
p=Path("app.py"); s=p.read_text(encoding="utf-8")
if "LXC_CHART_EDITOR_063" in s: raise SystemExit("Chart editor patch already applied")
anchor=s.find("if __name__")
if anchor<0: raise SystemExit("Cannot locate application startup guard")
runtime=r'''
# LXC_CHART_EDITOR_063
def _lxc_chart_create_063(self,data_range,chart_type="column",title="Biểu đồ",x_title="Danh mục",y_title="Giá trị",anchor=None,width=16,height=8,style=10,legend="right"):
    from openpyxl.chart import BarChart,LineChart,AreaChart,PieChart,DoughnutChart,Reference
    from openpyxl.utils.cell import range_boundaries
    from openpyxl.utils import get_column_letter
    ws=self._sheet()
    ref=str(data_range).replace("$","").upper()
    min_col,min_row,max_col,max_row=range_boundaries(ref)
    if not min_col or min_row<1 or max_row-min_row<1 or max_col-min_col<1:
        raise ValueError("Chọn ít nhất hai cột và hai hàng (bao gồm tiêu đề).")
    kinds={"column":BarChart,"bar":BarChart,"line":LineChart,"area":AreaChart,"pie":PieChart,"doughnut":DoughnutChart}
    if chart_type not in kinds: raise ValueError("Loại biểu đồ chưa được hỗ trợ.")
    if chart_type in ("pie","doughnut") and max_col-min_col!=1:
        raise ValueError("Biểu đồ tròn chỉ nhận một chuỗi dữ liệu; chọn một cột số liệu.")
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    chart=kinds[chart_type]()
    if chart_type in ("column","bar"):
        chart.type="col" if chart_type=="column" else "bar"
        chart.grouping="clustered"
    chart.style=max(1,min(48,int(style)))
    chart.title=str(title or "Biểu đồ")
    if chart_type not in ("pie","doughnut"):
        chart.x_axis.title=str(x_title or "")
        chart.y_axis.title=str(y_title or "")
    chart.height=max(4,min(30,float(height)))
    chart.width=max(6,min(40,float(width)))
    chart.legend.position=legend if legend in ("b","t","l","r","tr") else "r"
    data=Reference(ws,min_col=min_col+1,max_col=max_col,min_row=min_row,max_row=max_row)
    chart.add_data(data,titles_from_data=True)
    cats=Reference(ws,min_col=min_col,min_row=min_row+1,max_row=max_row)
    chart.set_categories(cats)
    if anchor is None or not str(anchor).strip():
        anchor=f"{get_column_letter(max_col+2)}{min_row}"
    ws.add_chart(chart,str(anchor).upper())
    self._dirty=True
    try: self.status.config(text=f"Đã tạo biểu đồ {chart_type} từ {ref} tại {anchor}.")
    except Exception: pass
    return chart

def _lxc_chart_update_063(self,index,title=None,style=None,width=None,height=None,anchor=None,legend=None):
    ws=self._sheet()
    charts=ws._charts
    index=int(index)
    if index<0 or index>=len(charts): raise IndexError("Không tìm thấy biểu đồ đã chọn.")
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    chart=charts[index]
    if title is not None: chart.title=str(title)
    if style is not None: chart.style=max(1,min(48,int(style)))
    if width is not None: chart.width=max(6,min(40,float(width)))
    if height is not None: chart.height=max(4,min(30,float(height)))
    if legend is not None and chart.legend is not None and legend in ("b","t","l","r","tr"): chart.legend.position=legend
    if anchor is not None:
        from openpyxl.utils.cell import coordinate_to_tuple
        from openpyxl.drawing.spreadsheet_drawing import AnchorMarker,OneCellAnchor
        from openpyxl.drawing.xdr import XDRPositiveSize2D
        from openpyxl.utils.units import cm_to_EMU
        rr,cc=coordinate_to_tuple(str(anchor).upper())
        chart.anchor=OneCellAnchor(_from=AnchorMarker(col=cc-1,row=rr-1),
            ext=XDRPositiveSize2D(cx=cm_to_EMU(chart.width),cy=cm_to_EMU(chart.height)))
    self._dirty=True
    try: self.status.config(text=f"Đã cập nhật biểu đồ {index+1}.")
    except Exception: pass
    return chart

def _lxc_chart_delete_063(self,index=None):
    ws=self._sheet()
    if not ws._charts: return 0
    if hasattr(self,"_lxc_history_push"): self._lxc_history_push()
    if index is None:
        count=len(ws._charts); ws._charts=[]
    else:
        index=int(index)
        if index<0 or index>=len(ws._charts): raise IndexError("Không tìm thấy biểu đồ.")
        ws._charts.pop(index); count=1
    self._dirty=True
    try: self.status.config(text=f"Đã xóa {count} biểu đồ.")
    except Exception: pass
    return count

def _lxc_chart_dialog_063(self):
    import tkinter as tk
    from tkinter import ttk,messagebox
    ws=self._sheet()
    win=tk.Toplevel(self.root); win.title("Trình sửa biểu đồ"); win.transient(self.root); win.grab_set()
    win.geometry("520x520"); win.minsize(470,480)
    body=ttk.Frame(win,padding=14); body.pack(fill="both",expand=True)
    from openpyxl.utils import get_column_letter
    defaults=f"A1:{get_column_letter(max(2,ws.max_column))}{max(2,ws.max_row)}"
    fields={}
    def field(label,key,value,row):
        ttk.Label(body,text=label).grid(row=row,column=0,sticky="w",pady=4)
        var=tk.StringVar(value=str(value)); ttk.Entry(body,textvariable=var).grid(row=row,column=1,sticky="ew",pady=4)
        fields[key]=var
    field("Vùng dữ liệu (gồm tiêu đề)","range",defaults,0)
    ttk.Label(body,text="Loại biểu đồ").grid(row=1,column=0,sticky="w",pady=4)
    kind_var=tk.StringVar(value="column")
    ttk.Combobox(body,textvariable=kind_var,values=("column","bar","line","area","pie","doughnut"),state="readonly").grid(row=1,column=1,sticky="ew",pady=4)
    field("Tiêu đề","title","Biểu đồ dữ liệu",2)
    field("Tên trục ngang","x","Danh mục",3)
    field("Tên trục dọc","y","Giá trị",4)
    field("Ô đặt biểu đồ","anchor","",5)
    field("Chiều rộng","width","16",6)
    field("Chiều cao","height","8",7)
    field("Kiểu màu (1–48)","style","10",8)
    ttk.Label(body,text="Vị trí chú giải").grid(row=9,column=0,sticky="w",pady=4)
    legend_var=tk.StringVar(value="r")
    ttk.Combobox(body,textvariable=legend_var,values=("r","l","t","b","tr"),state="readonly").grid(row=9,column=1,sticky="ew",pady=4)
    body.columnconfigure(1,weight=1)
    def create():
        try:
            chart=self._lxc_chart_create_063(fields["range"].get(),kind_var.get(),fields["title"].get(),fields["x"].get(),fields["y"].get(),fields["anchor"].get() or None,fields["width"].get(),fields["height"].get(),fields["style"].get(),legend_var.get())
            win.destroy()
            messagebox.showinfo("Trình sửa biểu đồ","Đã tạo biểu đồ. Lưu tệp XLSX để xem đầy đủ và chỉnh sửa biểu đồ.",parent=self.root)
        except Exception as exc: messagebox.showerror("Trình sửa biểu đồ",str(exc),parent=win)
    buttons=ttk.Frame(body); buttons.grid(row=10,column=0,columnspan=2,sticky="ew",pady=12)
    ttk.Button(buttons,text="Tạo biểu đồ",command=create).pack(side="right")
    ttk.Button(buttons,text="Đóng",command=win.destroy).pack(side="right",padx=6)
    ttk.Button(buttons,text="Quản lý biểu đồ hiện có",command=lambda:self._lxc_chart_manage_063()).pack(side="left")

def _lxc_chart_manage_063(self):
    import tkinter as tk
    from tkinter import ttk,messagebox,simpledialog
    ws=self._sheet()
    win=tk.Toplevel(self.root); win.title("Quản lý biểu đồ"); win.transient(self.root); win.grab_set()
    win.geometry("460x360")
    listing=tk.Listbox(win,exportselection=False); listing.pack(fill="both",expand=True,padx=12,pady=12)
    charts=ws._charts
    for i,ch in enumerate(charts):
        title=str(getattr(ch,"title",None) or "Không có tiêu đề")
        listing.insert("end",f"{i+1}. {title} — {type(ch).__name__}")
    actions=ttk.Frame(win); actions.pack(fill="x",padx=12,pady=(0,12))
    def selected():
        sel=listing.curselection()
        if not sel: raise ValueError("Chọn một biểu đồ trước.")
        return sel[0]
    def edit():
        try:
            i=selected(); ch=charts[i]
            title=simpledialog.askstring("Sửa biểu đồ","Tiêu đề:",initialvalue=str(ch.title or ""),parent=win)
            if title is None:return
            style=simpledialog.askinteger("Sửa biểu đồ","Kiểu màu (1–48):",initialvalue=ch.style or 10,minvalue=1,maxvalue=48,parent=win)
            if style is None:return
            self._lxc_chart_update_063(i,title=title,style=style)
            win.destroy()
        except Exception as exc: messagebox.showerror("Quản lý biểu đồ",str(exc),parent=win)
    def delete():
        try:
            i=selected(); self._lxc_chart_delete_063(i); win.destroy()
        except Exception as exc: messagebox.showerror("Quản lý biểu đồ",str(exc),parent=win)
    ttk.Button(actions,text="Sửa tiêu đề/màu",command=edit).pack(side="left")
    ttk.Button(actions,text="Xóa biểu đồ",command=delete).pack(side="left",padx=6)
    ttk.Button(actions,text="Đóng",command=win.destroy).pack(side="right")

SpreadsheetApp._lxc_chart_create_063=_lxc_chart_create_063
SpreadsheetApp._lxc_chart_update_063=_lxc_chart_update_063
SpreadsheetApp._lxc_chart_delete_063=_lxc_chart_delete_063
SpreadsheetApp._lxc_chart_dialog_063=_lxc_chart_dialog_063
SpreadsheetApp._lxc_chart_manage_063=_lxc_chart_manage_063
SpreadsheetApp._lxc_chart_original_init_063=SpreadsheetApp.__init__
def _lxc_chart_init_063(self,*args,**kwargs):
    SpreadsheetApp._lxc_chart_original_init_063(self,*args,**kwargs)
    groups=getattr(self,"_lxc_ribbon_commands_v049",None)
    if isinstance(groups,dict):
        insert=groups.setdefault("Chèn",[])
        if not any(item[1]=="Trình sửa biểu đồ" for item in insert):
            insert.append(("▥","Trình sửa biểu đồ",self._lxc_chart_dialog_063))
        if not any(item[1]=="Quản lý biểu đồ" for item in insert):
            insert.append(("✎","Quản lý biểu đồ",self._lxc_chart_manage_063))
        refresh=getattr(self,"_lxc_refresh_ribbon_bar_v049",None)
        if callable(refresh): refresh()
SpreadsheetApp.__init__=_lxc_chart_init_063
'''
candidate=s[:anchor]+runtime+"\n\n"+s[anchor:]
ast.parse(candidate); p.write_text(candidate,encoding="utf-8")
print("Chart editor and manager installed")
