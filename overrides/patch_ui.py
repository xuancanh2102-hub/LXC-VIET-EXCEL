from pathlib import Path
import re

p = Path("app.py")
s = p.read_text(encoding="utf-8")

def replace_method(name, next_name, body):
    global s
    start = s.index(f"    def {name}(")
    end = s.index(f"    def {next_name}(", start)
    s = s[:start] + body.rstrip() + "\n\n" + s[end:]

s,n=re.subn(r'^APP_VERSION\s*=\s*["\'][^"\']+["\']','APP_VERSION = "0.3.14"',s,count=1,flags=re.M)
if n != 1: raise SystemExit("APP_VERSION anchor missing")
s=s.replace("MAX_COLS = 26","MAX_COLS = 40",1)

replace_method("_build_ui","set_language",'''    def _build_ui(self):
        self.buttons = {}
        self.root.configure(bg="#eaf3fb")
        self.root.title(f"{APP_NAME} - Bảng tính thông minh")
        self.root.geometry("1440x900")
        self.root.minsize(1100, 720)
        st=ttk.Style(self.root)
        try: st.theme_use("clam")
        except tk.TclError: pass
        st.configure("TFrame",background="#edf4fb")
        st.configure("TLabel",background="#edf4fb",foreground="#17365d",font=("Segoe UI",9))
        st.configure("TButton",font=("Segoe UI",9),padding=(8,5),background="#f5f9fd",foreground="#17365d")
        st.map("TButton",background=[("active","#dceeff"),("pressed","#c8e2fa")])
        st.configure("Treeview",background="#fff",fieldbackground="#fff",foreground="#1f2937",rowheight=27,font=("Segoe UI",10))
        st.configure("Treeview.Heading",background="#dcecf9",foreground="#164477",font=("Segoe UI",9,"bold"),padding=(5,7))
        st.map("Treeview",background=[("selected","#b8d9f5")],foreground=[("selected","#12395e")])

        self.banner=tk.Canvas(self.root,height=116,highlightthickness=0,bd=0,bg="#075d9b")
        self.banner.pack(fill="x")
        self.top=self.banner
        self.banner.bind("<Configure>",self._paint_banner)
        try:
            root=Path(getattr(sys,"_MEIPASS",Path(__file__).resolve().parent))
            self._brand_logo=tk.PhotoImage(file=str(root/"assets"/"lxc-icon.png"))
            factor=max(1,(self._brand_logo.height()+83)//84)
            if factor>1: self._brand_logo=self._brand_logo.subsample(factor,factor)
            self.banner.create_image(18,58,image=self._brand_logo,anchor="w")
        except Exception:
            self._brand_logo=None
            self.banner.create_text(56,58,text="LXC",fill="#ffffff",font=("Segoe UI",27,"bold"),anchor="w")
        self.banner.create_text(122,42,text="LXC VIET EXCEL",fill="#ffffff",font=("Segoe UI",26,"bold"),anchor="w")
        self.banner.create_text(124,79,text="Bảng tính mạnh mẽ  •  Dễ sử dụng  •  Đa ngôn ngữ",fill="#ffe36a",font=("Segoe UI",12,"bold"),anchor="w")
        self.lang_var=tk.StringVar(value="VI")
        for x,code,label,flag in [(1130,"vi","Tiếng Việt","🇻🇳"),(1260,"en","English","🇬🇧"),(1380,"zh","中文","🇨🇳")]:
            b=tk.Button(self.banner,text=f"{flag}  {label}",command=lambda c=code:self.set_language(c),bg="#e8f4ff",fg="#164477",activebackground="#d2e9ff",relief="flat",font=("Segoe UI",10,"bold"),padx=9,pady=8,cursor="hand2")
            window_id=self.banner.create_window(x,58,window=b,anchor="center")
            if not hasattr(self,"_lang_window_ids"): self._lang_window_ids=[]
            self._lang_window_ids.append(window_id)

        body=tk.Frame(self.root,bg="#edf4fb"); body.pack(fill="both",expand=True)
        side=tk.Frame(body,bg="#e2effa",width=190,highlightbackground="#c7dced",highlightthickness=1)
        side.pack(side="left",fill="y"); side.pack_propagate(False)
        tk.Label(side,text="DANH MỤC",bg="#e2effa",fg="#47759c",font=("Segoe UI",9,"bold")).pack(anchor="w",padx=15,pady=(16,8))
        for sym,label,cmd in [("⌂","Trang chủ",self.home_view),("▣","Mở tệp",self.open_dialog),("▤","Lưu tệp",self.save),("⇄","Chuyển đổi",self.save_as),("⚙","Cài đặt",self.settings_dialog),("ⓘ","Giới thiệu",self.about),("⏻","Thoát",self.on_exit)]:
            tk.Button(side,text=f" {sym}   {label}",anchor="w",command=cmd,bg="#d4e8f8" if label=="Trang chủ" else "#e2effa",fg="#174a78",activebackground="#c5e1f5",relief="flat",bd=0,font=("Segoe UI",10,"bold"),padx=13,pady=10,cursor="hand2").pack(fill="x",padx=8,pady=2)
        tk.Frame(side,bg="#c7dced",height=1).pack(fill="x",padx=12,pady=14)
        tk.Label(side,text="TÍNH NĂNG",bg="#e2effa",fg="#47759c",font=("Segoe UI",9,"bold")).pack(anchor="w",padx=15,pady=(0,7))
        for label, command in [
            ("✦  CAD AI", self.open_cad_ai),
            ("▣  Mở bản vẽ DWG", self.open_cad_drawing),
            ("◈  Trợ lý AI", self.open_ai_assistant),
            ("⌁  AutoCAD 2007", self.launch_autocad),
        ]:
            tk.Button(side,text=label,command=command,anchor="w",bg="#d6e9f8",
                      fg="#174a78",activebackground="#c1def4",relief="flat",bd=0,
                      font=("Segoe UI",9,"bold"),padx=12,pady=8,
                      cursor="hand2").pack(fill="x",padx=8,pady=2)
        tk.Label(side,text="BẢNG TÍNH NỘI BỘ",bg="#e2effa",fg="#47759c",
                 font=("Segoe UI",8,"bold")).pack(anchor="w",padx=13,pady=(12,4))
        for x in ["✓  Lưới ô có hàng / cột","✓  Tệp XLSX / CSV","✓  Làm việc offline"]:
            tk.Label(side,text=x,bg="#e2effa",fg="#26754b",
                     font=("Segoe UI",8),anchor="w").pack(fill="x",padx=13,pady=3)
        tk.Label(side,text="© 2026 LXC VIET EXCEL",bg="#e2effa",fg="#66839b",font=("Segoe UI",8)).pack(side="bottom",pady=12)

        main=tk.Frame(body,bg="white"); main.pack(side="left",fill="both",expand=True,padx=(8,0),pady=8)
        self.ribbon=ttk.Notebook(main); self.ribbon.pack(fill="x")
        self.ribbon_pages={}
        for name in ["Tệp","Chỉnh sửa","Xem","Chèn","Định dạng","Dữ liệu","Công cụ","Cửa sổ","Trợ giúp"]:
            page=tk.Frame(self.ribbon,bg="#f4f8fc",height=65)
            self.ribbon.add(page,text=name); self.ribbon_pages[name]=page
        groups={
        "Tệp":[("＋","Mới",self.new_workbook),("▣","Mở",self.open_dialog),("💾","Lưu",self.save),("PDF","Xuất PDF",self.export_pdf)],
        "Chỉnh sửa":[("▣","Sao chép",self.copy_cell),("▤","Dán",self.paste_cell),("⌕","Tìm",self.find_replace),("⇄","Thay thế",lambda:self.find_replace(True))],
        "Xem":[("＋","Phóng to",lambda:self._zoom(1)),("－","Thu nhỏ",lambda:self._zoom(-1)),("100%","Mặc định",lambda:self._zoom(0))],
        "Chèn":[("＋","Thêm trang",self.add_sheet),("ƒx","Hàm",lambda:self.formula_entry.focus_set())],
        "Định dạng":[("B","Đậm",lambda:self.format_cell("bold")),("I","Nghiêng",lambda:self.format_cell("italic")),("A","Màu chữ",lambda:self.format_cell("font_color")),("▰","Màu nền",lambda:self.format_cell("fill_color"))],
        "Dữ liệu":[("⌕","Tìm kiếm",self.find_replace),("⇄","Thay thế",lambda:self.find_replace(True))],
        "CAD & AI":[("✦","CAD AI",self.open_cad_ai),("DWG","Mở DWG/DXF",self.open_cad_drawing),("CAD","AutoCAD 2007",self.launch_autocad),("AI","Trợ lý AI",self.open_ai_assistant)],
        "Cửa sổ":[("▤","Trang tính",lambda:self.status.config(text="Chọn trang tính ở thanh dưới"))],
        "Trợ giúp":[("ⓘ","Giới thiệu",self.about),("⚙","Cài đặt",self.settings_dialog)]}
        groups["Công thức"]=[("ƒx","Chèn hàm",lambda:self.formula_entry.focus_set())]
        for tab,items in groups.items():
            for ico,label,cmd in items:
                tk.Button(self.ribbon_pages[tab],text=f"{ico}\\n{label}",command=cmd,bg="#f4f8fc",fg="#24577f",activebackground="#dceeff",relief="flat",bd=0,font=("Segoe UI",9),width=10,height=3,cursor="hand2").pack(side="left",padx=3,pady=3)

        self.formula_frame=ttk.Frame(main,padding=(10,8)); self.formula_frame.pack(fill="x")
        self.cell_var=tk.StringVar(value="A1")
        self.name_entry=ttk.Entry(self.formula_frame,textvariable=self.cell_var,width=10,font=("Segoe UI",10,"bold"))
        self.name_entry.pack(side="left",padx=(0,8))
        self.name_entry.bind("<Return>",self._navigate_to_cell)
        self.name_entry.bind("<FocusOut>",lambda e:self.cell_var.set(self.selected_cell))
        ttk.Label(self.formula_frame,text="fx",font=("Segoe UI",11,"italic")).pack(side="left",padx=7)
        self.formula_var=tk.StringVar()
        self.formula_entry=ttk.Entry(self.formula_frame,textvariable=self.formula_var,font=("Segoe UI",10))
        self.formula_entry.pack(side="left",fill="x",expand=True); self.formula_entry.bind("<Return>",self.commit_formula)
        self.grid_frame=ttk.Frame(main,padding=(8,0)); self.grid_frame.pack(fill="both",expand=True)
        self.tree=ttk.Treeview(self.grid_frame,show="headings",selectmode="browse")
        self.vscroll=ttk.Scrollbar(self.grid_frame,orient="vertical",command=self.tree.yview)
        self.hscroll=ttk.Scrollbar(self.grid_frame,orient="horizontal",command=self.tree.xview)
        self.tree.configure(yscrollcommand=self.vscroll.set,xscrollcommand=self.hscroll.set)
        self.tree.grid(row=0,column=0,sticky="nsew"); self.vscroll.grid(row=0,column=1,sticky="ns"); self.hscroll.grid(row=1,column=0,sticky="ew")
        self.grid_frame.rowconfigure(0,weight=1); self.grid_frame.columnconfigure(0,weight=1)
        self.tree.bind("<ButtonRelease-1>",self.on_select); self.tree.bind("<Double-1>",self.begin_edit)
        self.tree.bind("<F2>",self.begin_edit); self.tree.bind("<Return>",self.begin_edit)
        self.tree.bind("<Control-c>",self.copy_cell); self.tree.bind("<Control-v>",self.paste_cell); self.tree.bind("<Delete>",self.clear_cell)
        self.tree.bind("<Up>",lambda e:self.move_selection(-1,0)); self.tree.bind("<Down>",lambda e:self.move_selection(1,0))
        self.tree.bind("<Left>",lambda e:self.move_selection(0,-1)); self.tree.bind("<Right>",lambda e:self.move_selection(0,1))
        self.root.bind("<Control-s>",lambda e:self.save())
        self.root.bind("<Control-o>",lambda e:self.open_dialog())
        self.root.bind("<Control-n>",lambda e:self.new_workbook())
        self.root.bind("<Control-f>",lambda e:self.find_replace())
        self.root.bind("<Control-Shift-S>",lambda e:self.save_as())
        self.tree.tag_configure("title",background="#cfe7fb",foreground="#174a78",font=("Segoe UI",10,"bold"))
        self.tree.tag_configure("header",background="#e3f0fb",foreground="#174a78",font=("Segoe UI",9,"bold"))
        self.tree.tag_configure("total",background="#e4f3e9",foreground="#17623c",font=("Segoe UI",10,"bold"))
        self.tabs=tk.Frame(main,bg="#edf4fb"); self.tabs.pack(fill="x")
        self.status_frame=ttk.Frame(main,height=40); self.status_frame.pack(fill="x",side="bottom")
        self.status_frame.pack_propagate(False)
        self.status=ttk.Label(self.status_frame,text="Sẵn sàng",anchor="w",padding=(8,6))
        self.status.pack(side="left",fill="x",expand=True)
        self.zoom_var=tk.IntVar(value=100)
        self.zoom_label=ttk.Label(self.status_frame,text="100%",width=5,anchor="e")
        self.zoom_label.pack(side="right",padx=(4,10))
        self.zoom_slider=ttk.Scale(self.status_frame,from_=70,to=160,
            variable=self.zoom_var,command=self._lxc_zoom_changed_v048,length=130)
        self.zoom_slider.pack(side="right",padx=(8,4),pady=7)
        ttk.Label(self.status_frame,text="Zoom",anchor="e").pack(side="right",padx=(10,2))
        self.calc_host=ttk.Frame(main,relief="sunken")

    def _paint_banner(self,event=None):
        width=max(900,int(event.width) if event is not None else 1440)
        self.banner.delete("gradient")
        if hasattr(self,"_lang_window_ids"):
            for window_id,x in zip(self._lang_window_ids,(width-320,width-210,width-115)):
                self.banner.coords(window_id,x,58)
        top=(7,82,153); bottom=(5,139,132)
        for y in range(116):
            t=y/115
            rgb=tuple(round(top[i]*(1-t)+bottom[i]*t) for i in range(3))
            color="#"+"".join(f"{v:02x}" for v in rgb)
            self.banner.create_line(0,y,width,y,fill=color,tags=("gradient",))
        self.banner.create_rectangle(0,0,width,28,fill="#ffffff",stipple="gray75",outline="",tags=("gradient",))
        self.banner.tag_lower("gradient")

    def _navigate_to_cell(self,event=None):
        address=self.cell_var.get().strip()
        match=re.fullmatch(r"([A-Za-z]+)([1-9][0-9]*)",address)
        if not match:
            messagebox.showwarning("Địa chỉ ô","Nhập địa chỉ hợp lệ, ví dụ A1 hoặc Z25.",parent=self.root)
            return "break"
        col=0
        for char in match.group(1).upper():
            col=col*26+ord(char)-64
        row=int(match.group(2))
        if col<1 or col>MAX_COLS or row<1 or row>MAX_ROWS:
            messagebox.showwarning("Ngoài phạm vi",f"Phiên bản hiện hỗ trợ tối đa {col_name(MAX_COLS)}{MAX_ROWS}.",parent=self.root)
            return "break"
        self.selected_cell=f"{col_name(col)}{row}"
        self.tree.selection_set(str(row)); self.tree.focus(str(row)); self.tree.see(str(row))
        self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))
        self.tree.focus_set()
        return "break"

    def home_view(self):
        self.ribbon.select(self.ribbon_pages["Tệp"])
        self.status.config(text="Trang chủ — mở tệp hoặc tạo bảng tính mới.")

    def settings_dialog(self):
        messagebox.showinfo("Cài đặt LXC VIET EXCEL","Hỗ trợ Tiếng Việt / English / 中文. Calc và AutoCAD mở ở cửa sổ riêng. AI chỉ kết nối Internet khi bạn chủ động gửi câu hỏi.",parent=self.root)

    def _zoom(self,delta):
        current=27 if not hasattr(self,"_rowheight") else self._rowheight
        self._rowheight=max(18,min(40,current+delta*2 if delta else 27))
        ttk.Style(self.root).configure("Treeview",rowheight=self._rowheight)
        self._zoom_percent=max(70,min(160,getattr(self,"_zoom_percent",100)+(delta*10 if delta else 100-getattr(self,"_zoom_percent",100))))
        self.status.config(text=f"Zoom hiển thị: {self._zoom_percent}%")
''')

# Improve visible sheet styling and navigation while retaining existing workbook engine.
start=s.index("    def render_sheet("); end=s.index("    def switch_sheet(",start)
s=s[:start]+'''    def render_sheet(self):
        if self.wb is None: return
        cols=["row"]+[col_name(i) for i in range(1,MAX_COLS+1)]
        self.tree.delete(*self.tree.get_children()); self.tree["columns"]=cols
        self.tree.heading("row",text="№"); self.tree.column("row",width=48,stretch=False,anchor="center")
        for c in cols[1:]:
            self.tree.heading(c,text=c); self.tree.column(c,width=112,stretch=False,anchor="w")
        ws=self._sheet()
        for r in range(1,MAX_ROWS+1):
            vals=[str(r)]+[self._display_value(ws.cell(r,c).value) for c in range(1,MAX_COLS+1)]
            tags=()
            if r==1 and any(ws.cell(r,c).value for c in range(1,MAX_COLS+1)): tags=("title",)
            elif r==2 and any(ws.cell(r,c).value for c in range(1,MAX_COLS+1)): tags=("header",)
            elif any(str(ws.cell(r,c).value or "").strip().lower() in ("tổng cộng","tổng","total") for c in range(1,4)): tags=("total",)
            self.tree.insert("","end",iid=str(r),values=vals,tags=tags)
        for child in self.tabs.winfo_children(): child.destroy()
        for name in self.wb.sheetnames:
            selected=name==self.current_sheet
            tk.Button(self.tabs,text="▤  "+name,command=lambda n=name:self.switch_sheet(n),bg="#fff" if selected else "#dceaf7",fg="#174a78",relief="flat",bd=0,font=("Segoe UI",9,"bold" if selected else "normal"),padx=13,pady=7).pack(side="left",padx=(3,1),pady=3)
        tk.Button(self.tabs,text="＋",width=3,command=self.add_sheet,bg="#dceaf7",fg="#174a78",relief="flat",bd=0).pack(side="left",padx=4)
        self.cell_var.set(self.selected_cell); self.formula_var.set(str(ws[self.selected_cell].value or ""))
        try:
            active_row=ws[self.selected_cell].row
            self.tree.selection_set(str(active_row)); self.tree.focus(str(active_row)); self.tree.see(str(active_row))
        except Exception: pass
        self.status.config(text=f"Sẵn sàng     |     {self.current_sheet}     |     {self.selected_cell}     |     Zoom 100%")

'''+s[end:]
# Cell selection uses exact clicked row and column.
start=s.index("    def on_select("); end=s.index("    def begin_edit(",start)
s=s[:start]+'''    def on_select(self,event=None):
        if event is None: return
        rowid=self.tree.identify_row(event.y); colid=self.tree.identify_column(event.x)
        if not rowid or not colid or colid=="#1": return
        col=max(1,min(MAX_COLS,int(colid[1:])-1))
        self.selected_cell=f"{col_name(col)}{int(rowid)}"
        self.cell_var.set(self.selected_cell); self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))

'''+s[end:]
# Keyboard navigation and paste as a rectangular TSV range.
s=s.replace('''    def paste_cell(self,event=None):
        try: value=self.root.clipboard_get()
        except Exception: return "break"
        self._sheet()[self.selected_cell]=value; self.render_sheet(); return "break"''','''    def paste_cell(self,event=None):
        try: value=self.root.clipboard_get()
        except Exception: return "break"
        start=self._sheet()[self.selected_cell]
        for ro,row in enumerate(csv.reader(value.splitlines(),delimiter="\t")):
            for co,item in enumerate(row):
                rr,cc=start.row+ro,start.column+co
                if rr<=MAX_ROWS and cc<=MAX_COLS: self._sheet().cell(rr,cc).value=parse_cell_value(item)
        self.render_sheet(); return "break"

    def move_selection(self,dr,dc):
        cell=self._sheet()[self.selected_cell]
        rr=max(1,min(MAX_ROWS,cell.row+dr)); cc=max(1,min(MAX_COLS,cell.column+dc))
        self.selected_cell=f"{col_name(cc)}{rr}"
        self.tree.selection_set(str(rr)); self.tree.see(str(rr))
        self.cell_var.set(self.selected_cell); self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))
        return "break"''',1)
# Remove obsolete embedded-Calc actions from File menu.
s=s.replace('("backup",self.backup),("calc_engine",self.open_in_calc),("calc_open_file",self.open_file_directly_in_calc),("restore",self.restore_dialog),','("backup",self.backup),("restore",self.restore_dialog),',1)
# Include XLS in Save As.
s=s.replace('filetypes=[("Excel Workbook","*.xlsx"),("LXC Viet Excel","*.lxcve"),("CSV","*.csv")])','filetypes=[("Excel Workbook","*.xlsx"),("LXC Viet Excel","*.lxcve"),("CSV","*.csv")])',1)




# Add the language handler to the generated application module (not this patch script).
language_source = "def _lxc_set_language(self, code):\n    code = {\"VI\": \"vi\", \"EN\": \"en\", \"ZH\": \"zh\"}.get(str(code).upper(), str(code).lower())\n    if code not in (\"vi\", \"en\", \"zh\"):\n        code = \"vi\"\n    self.lang = code\n    translations = {\n        \"en\": {\n            \"DANH MỤC\":\"MENU\", \"TÍNH NĂNG\":\"FEATURES\", \"Trang chủ\":\"Home\",\n            \"Mở tệp\":\"Open file\", \"Lưu tệp\":\"Save file\", \"Chuyển đổi\":\"Convert\",\n            \"Cài đặt\":\"Settings\", \"Giới thiệu\":\"About\", \"Thoát\":\"Exit\",\n            \"Bộ máy bảng tính LXC\":\"Calc integrated\", \"Tệp XLSX / CSV\":\"XLSX, ODS support\",\n            \"Hoạt động offline\":\"Works offline\", \"Tệp\":\"File\", \"Chỉnh sửa\":\"Edit\",\n            \"Xem\":\"View\", \"Chèn\":\"Insert\", \"Định dạng\":\"Format\", \"Dữ liệu\":\"Data\",\n            \"Công cụ\":\"Tools\", \"Cửa sổ\":\"Window\", \"Trợ giúp\":\"Help\",\n            \"Mới\":\"New\", \"Mở\":\"Open\", \"Lưu\":\"Save\", \"Xuất PDF\":\"Export PDF\",\n            \"Sao chép\":\"Copy\", \"Dán\":\"Paste\", \"Tìm\":\"Find\", \"Thay thế\":\"Replace\",\n            \"Phóng to\":\"Zoom in\", \"Thu nhỏ\":\"Zoom out\", \"Mặc định\":\"Default\",\n            \"Thêm trang\":\"Add sheet\", \"Hàm\":\"Function\", \"Đậm\":\"Bold\",\n            \"Nghiêng\":\"Italic\", \"Màu chữ\":\"Font color\", \"Màu nền\":\"Fill color\",\n            \"Mở Calc\":\"Open Calc\", \"Trợ lý AI\":\"AI assistant\",\n            \"Sẵn sàng\":\"Ready\", \"Bảng tính mạnh mẽ - Dễ sử dụng - Đa ngôn ngữ\":\"Powerful - Easy to use - Multilingual\",\n            \"Tổng cộng\":\"Grand total\"\n        },\n        \"zh\": {\n            \"DANH MỤC\":\"菜单\", \"TÍNH NĂNG\":\"功能\", \"Trang chủ\":\"首页\",\n            \"Mở tệp\":\"打开文件\", \"Lưu tệp\":\"保存文件\", \"Chuyển đổi\":\"转换\",\n            \"Cài đặt\":\"设置\", \"Giới thiệu\":\"关于\", \"Thoát\":\"退出\",\n            \"Bộ máy bảng tính LXC\":\"集成 Calc\", \"Tệp XLSX / CSV\":\"支持 XLSX、ODS\",\n            \"Hoạt động offline\":\"离线使用\", \"Tệp\":\"文件\", \"Chỉnh sửa\":\"编辑\",\n            \"Xem\":\"视图\", \"Chèn\":\"插入\", \"Định dạng\":\"格式\", \"Dữ liệu\":\"数据\",\n            \"Công cụ\":\"工具\", \"Cửa sổ\":\"窗口\", \"Trợ giúp\":\"帮助\",\n            \"Mới\":\"新建\", \"Mở\":\"打开\", \"Lưu\":\"保存\", \"Xuất PDF\":\"导出 PDF\",\n            \"Sao chép\":\"复制\", \"Dán\":\"粘贴\", \"Tìm\":\"查找\", \"Thay thế\":\"替换\",\n            \"Phóng to\":\"放大\", \"Thu nhỏ\":\"缩小\", \"Mặc định\":\"默认\",\n            \"Thêm trang\":\"添加工作表\", \"Hàm\":\"函数\", \"Đậm\":\"加粗\",\n            \"Nghiêng\":\"斜体\", \"Màu chữ\":\"字体颜色\", \"Màu nền\":\"填充颜色\",\n            \"Mở Calc\":\"打开 Calc\", \"Trợ lý AI\":\"AI 助手\",\n            \"Sẵn sàng\":\"就绪\", \"Bảng tính mạnh mẽ - Dễ sử dụng - Đa ngôn ngữ\":\"强大 · 易用 · 多语言\",\n            \"Tổng cộng\":\"合计\"\n        }\n    }\n    mapping = translations.get(code, {})\n    def canonical_text(value):\n        result = value\n        for source_code in ('en', 'zh'):\n            for vietnamese, translated in translations[source_code].items():\n                result = result.replace(translated, vietnamese)\n        for vietnamese, translated in mapping.items():\n            result = result.replace(vietnamese, translated)\n        return result\n    def visit(widget):\n        try:\n            current = widget.cget(\"text\")\n            if current:\n                updated = canonical_text(current)\n                if updated != current:\n                    widget.configure(text=updated)\n        except Exception:\n            pass\n        try:\n            if widget.winfo_class() == \"TNotebook\":\n                for i in range(widget.index(\"end\")):\n                    tab = canonical_text(widget.tab(i, \"text\"))\n                    widget.tab(i, text=tab)\n        except Exception:\n            pass\n        for child in widget.winfo_children():\n            visit(child)\n    visit(self.root)\n    self.render_sheet()\n    self.status.config(text={\"vi\":\"Sẵn sàng\",\"en\":\"Ready\",\"zh\":\"就绪\"}[code])\n\nSpreadsheetApp.set_language = _lxc_set_language"
# Record real startup failures from the packaged GUI executable (which has no console).
startup_diag = r'''
import traceback

def _lxc_startup_diag(message):
    try:
        import tempfile, datetime, traceback
        from pathlib import Path
        path = Path(tempfile.gettempdir()) / "LXC_VIET_EXCEL_startup.log"
        with path.open("a", encoding="utf-8") as stream:
            stream.write(datetime.datetime.now().isoformat() + " " + str(message) + "\\n")
    except Exception:
        pass

_lxc_original_build_ui = SpreadsheetApp._build_ui
def _lxc_diagnostic_build_ui(self, *args, **kwargs):
    _lxc_startup_diag("_build_ui: begin")
    try:
        result = _lxc_original_build_ui(self, *args, **kwargs)
        try:
            self.root.update_idletasks()
            _lxc_startup_diag("UI built; title=" + repr(self.root.title()) +
                              "; exists=" + str(self.root.winfo_exists()) +
                              "; viewable=" + str(self.root.winfo_viewable()) +
                              "; geometry=" + repr(self.root.winfo_geometry()))
        except Exception:
            _lxc_startup_diag("UI state check failed: " + traceback.format_exc())
        return result
    except Exception:
        _lxc_startup_diag("_build_ui exception: " + traceback.format_exc())
        raise
SpreadsheetApp._build_ui = _lxc_diagnostic_build_ui

_lxc_original_init = SpreadsheetApp.__init__
def _lxc_diagnostic_init(self, *args, **kwargs):
    _lxc_startup_diag("SpreadsheetApp.__init__: begin")
    try:
        result = _lxc_original_init(self, *args, **kwargs)
        _lxc_startup_diag("SpreadsheetApp.__init__: complete")
        return result
    except Exception:
        _lxc_startup_diag("SpreadsheetApp.__init__ exception: " + traceback.format_exc())
        raise
SpreadsheetApp.__init__ = _lxc_diagnostic_init
_lxc_startup_diag("module loaded; entering application")
'''
entry = s.rfind("\nif __name__")
if entry < 0:
    entry = len(s)
s = s[:entry] + "\n\n" + startup_diag + "\n\n" + language_source + "\n" + s[entry:]
p.write_text(s, encoding="utf-8")
print("LXC 0.3.13 UI patch applied")
