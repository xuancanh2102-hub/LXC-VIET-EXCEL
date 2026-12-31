from pathlib import Path
import re, ast

p = Path("app.py")
s = p.read_text(encoding="utf-8")

def once(old, new, label):
    global s
    if old not in s:
        raise SystemExit("Experience patch anchor missing: " + label)
    s = s.replace(old, new, 1)

# Version is controlled by the same patch pipeline as the final installer.
s, n = re.subn(r"(?m)^APP_VERSION\s*=\s*['\"][^'\"]+['\"]", 'APP_VERSION = "0.5.4"', s, count=1)
if n != 1:
    raise SystemExit("Cannot set app version to 0.5.4")

# Rebuild the language selector with crisp, vector-drawn flags. This avoids
# dependence on the Windows emoji font and follows the user's LXC demo.
old_flags = '''        self.lang_var=tk.StringVar(value="VI")
        for x,code,label,flag in [(1130,"vi","Tiếng Việt","🇻🇳"),(1260,"en","English","🇬🇧"),(1380,"zh","中文","🇨🇳")]:
            b=tk.Button(self.banner,text=f"{flag}  {label}",command=lambda c=code:self.set_language(c),bg="#e8f4ff",fg="#164477",activebackground="#d2e9ff",relief="flat",font=("Segoe UI",10,"bold"),padx=9,pady=8,cursor="hand2")
            window_id=self.banner.create_window(x,58,window=b,anchor="center")
            if not hasattr(self,"_lang_window_ids"): self._lang_window_ids=[]
            self._lang_window_ids.append(window_id)'''
new_flags = '''        self.lang_var=tk.StringVar(value="VI")
        self._lang_controls={}
        self._lang_window_ids=[]
        # Compact pill selectors: less visual weight, rounded corners and a clear active state.
        for code,label,width in [("vi","Tiếng Việt",104),("en","English",84),("zh","中文",76)]:
            card=tk.Canvas(self.banner,width=width,height=32,highlightthickness=0,
                           bd=0,bg="#17618c",cursor="hand2")
            # Smooth polygon with short corner segments creates a compact rounded pill.
            shape=card.create_polygon(8,1,width-8,1,width-5,2,width-2,5,
                width-1,8,width-1,24,width-2,27,width-5,30,width-8,31,
                8,31,5,30,2,27,1,24,1,8,2,5,5,2,8,1,
                fill="#fff4d2" if code=="vi" else "#f3f8ff",
                outline="#f1bd28" if code=="vi" else "#c5dced",
                width=1.2,smooth=True,splinesteps=20)
            flag=tk.Canvas(card,width=26,height=18,bg="#f3f8ff",highlightthickness=0,bd=0)
            _lxc_draw_flag_v048(flag,code)
            card.create_window(8,7,window=flag,anchor="nw")
            main_id=card.create_text(40,16,text=label,anchor="w",fill="#12395f",
                                     font=("Segoe UI",8,"bold"))
            for widget in (card,flag):
                widget.bind("<Button-1>",lambda e,c=code:self.set_language(c))
            card.bind("<Enter>",lambda e,w=card:self._lxc_language_hover_v049(w,True))
            card.bind("<Leave>",lambda e,w=card:self._lxc_language_hover_v049(w,False))
            wid=self.banner.create_window(0,58,window=card,anchor="center")
            self._lang_window_ids.append(wid)
            self._lang_controls[code]={"frame":card,"shape":shape,"main":main_id,
                                       "window":wid}
        self._lxc_refresh_language_controls_v048()'''
once(old_flags,new_flags,"custom language flag cards")

# A full icon-command strip gives the common actions a visible home like the demo.
once('''        self.ribbon=ttk.Notebook(main); self.ribbon.pack(fill="x")
        self.ribbon_pages={}''',
'''        self.ribbon=ttk.Notebook(main); self.ribbon.pack(fill="x")
        self.command_bar=tk.Frame(main,bg="#f5f8fc",height=48,
                                  highlightbackground="#d9e3ed",highlightthickness=1)
        self.command_bar.pack(fill="x")
        command_items=[
            ("＋","Mới",self.new_workbook),("📂","Mở",self.open_dialog),("💾","Lưu",self.save),
            ("↶","Hoàn tác",self.undo),("↷","Làm lại",self.redo),("B","Đậm",lambda:self.format_cell("bold")),
            ("I","Nghiêng",lambda:self.format_cell("italic")),("U","Gạch chân",lambda:self.format_cell("underline")),
            ("≡","Trái",lambda:self.format_cell("align_left")),("☷","Giữa",lambda:self.format_cell("align_center")),
            ("≣","Phải",lambda:self.format_cell("align_right")),("₫","Tiền tệ",lambda:self.format_cell("number_currency")),
            ("%","Phần trăm",lambda:self.format_cell("number_percent")),("▰","Màu nền",lambda:self.format_cell("fill_color")),
            ("A","Màu chữ",lambda:self.format_cell("font_color")),("Σ","Tự tính tổng",self._lxc_autosum_v048),
            ("PDF","Xuất PDF",self.export_pdf)]
        for icon,label,callback in command_items:
            button=tk.Button(self.command_bar,text=f"{icon}\\n{label}",command=callback,
                bg="#f5f8fc",fg="#244f76",activebackground="#dbeeff",activeforeground="#123d64",
                relief="flat",bd=0,font=("Segoe UI",8,"bold" if icon in ("B","I","U","Σ") else "normal"),
                padx=6,pady=3,cursor="hand2",takefocus=True)
            button.pack(side="left",fill="y",padx=1,pady=2)
            button.bind("<Enter>",lambda e,w=button:w.configure(bg="#e4f1fc"))
            button.bind("<Leave>",lambda e,w=button:w.configure(bg="#f5f8fc"))
        self.ribbon_pages={}''',"command strip")

# Replace status line with a responsive status + real Canvas zoom slider.
# patch_canvas_grid.py moves the expanding grid pack onto the same source line as
# the original status Label. Accept both the pristine and already-reordered form.
status_block = '''        self.status_frame=tk.Frame(main,bg="#f3f7fb",highlightbackground="#d6e1eb",highlightthickness=1)
        self.status=ttk.Label(self.status_frame,text="Sẵn sàng",anchor="w",padding=(9,5))
        self.grid_frame.pack(fill="both",expand=True,before=self.status_frame)
        self.status.pack(side="left",fill="x",expand=True)
        tk.Button(self.status_frame,text="−",command=lambda:self._zoom(-1),bg="#f3f7fb",
                  fg="#315c80",relief="flat",bd=0,width=2).pack(side="left")
        self.zoom_var=tk.IntVar(value=100)
        self.zoom_slider=tk.Scale(self.status_frame,from_=70,to=160,orient="horizontal",
            showvalue=False,resolution=5,length=145,variable=self.zoom_var,
            command=self._lxc_zoom_changed_v048,bg="#f3f7fb",fg="#315c80",
            highlightthickness=0,troughcolor="#d6e5f2",sliderlength=16)
        self.zoom_slider.pack(side="left",padx=3)
        self.zoom_label=tk.Label(self.status_frame,text="100%",bg="#f3f7fb",fg="#315c80",
                                 font=("Segoe UI",9,"bold"),width=5)
        self.zoom_label.pack(side="left",padx=(0,8))
        tk.Button(self.status_frame,text="+",command=lambda:self._zoom(1),bg="#f3f7fb",
                  fg="#315c80",relief="flat",bd=0,width=2).pack(side="left")
        self.status_frame.pack(fill="x",side="bottom")'''
legacy_status = '''        self.status=ttk.Label(main,text="Sẵn sàng     |     Zoom 100%",anchor="w",padding=(8,6)); self.status.pack(fill="x",side="bottom")'''
if legacy_status in s:
    s=s.replace(legacy_status,status_block,1)
else:
    # Earlier grid patch revisions place the status label and grid pack calls
    # on one physical line. Match the stable widget constructor instead of
    # compiling a brittle multi-line regular expression.
    status_line = next((line for line in s.splitlines()
                        if 'self.status=ttk.Label(main' in line), None)
    if status_line is None:
        raise SystemExit("Cannot locate existing Status Bar widget")
    s = s.replace(status_line, status_block, 1)

# Helpers and replacement Canvas methods are inserted before the main guard so
# the application uses them at first launch, not after mainloop().
helpers = r'''
def _lxc_draw_flag_v048(canvas, code):
    canvas.delete("all")
    if code == "vi":
        canvas.create_rectangle(0,0,34,22,fill="#da251d",outline="#b31e18")
        canvas.create_polygon(17,3,19.8,9,26.5,9.5,21.4,13.7,23.2,20,
                              17,16.1,10.8,20,12.6,13.7,7.5,9.5,14.2,9,
                              fill="#ffdf00",outline="")
    elif code == "zh":
        canvas.create_rectangle(0,0,34,22,fill="#de2910",outline="#b71f0b")
        canvas.create_polygon(7,3,8.2,6,11.5,6.2,9,8.2,9.8,11.3,7,9.5,4.2,11.3,5,8.2,2.5,6.2,5.8,6,
                              fill="#ffde00",outline="")
        for x,y in ((14,3),(18,6),(18,11),(14,15)):
            canvas.create_polygon(x,y-1.6,x+0.5,y-0.5,x+1.7,y-0.4,x+0.8,y+0.5,
                                  x+1,y+1.7,x,y+1,x-1,y+1.7,x-0.8,y+0.5,
                                  x-1.7,y-0.4,x-0.5,y-0.5,fill="#ffde00",outline="")
    else:
        canvas.create_rectangle(0,0,34,22,fill="#17356b",outline="#10264e")
        canvas.create_line(0,0,34,22,fill="#ffffff",width=7)
        canvas.create_line(34,0,0,22,fill="#ffffff",width=7)
        canvas.create_line(0,0,34,22,fill="#c8102e",width=2.7)
        canvas.create_line(34,0,0,22,fill="#c8102e",width=2.7)
        canvas.create_rectangle(12,0,22,22,fill="#ffffff",outline="")
        canvas.create_rectangle(0,7,34,15,fill="#ffffff",outline="")
        canvas.create_rectangle(14.5,0,19.5,22,fill="#c8102e",outline="")
        canvas.create_rectangle(0,9,34,13,fill="#c8102e",outline="")
    canvas.create_rectangle(0,0,34,22,outline="#c4d4e3")

def _lxc_language_hover_v049(self, canvas, hovered):
    code=next((key for key,item in getattr(self,"_lang_controls",{}).items()
               if item["frame"] is canvas),None)
    active=(code==getattr(self,"lang","vi"))
    fill="#e2f1ff" if hovered and not active else ("#fff4d2" if active else "#f3f8ff")
    outline="#e7ad19" if active else ("#8bb9dc" if hovered else "#c5dced")
    item=getattr(self,"_lang_controls",{}).get(code,{})
    if item:
        canvas.itemconfigure(item["shape"],fill=fill,outline=outline)

def _lxc_refresh_language_controls_v048(self):
    controls=getattr(self,"_lang_controls",{})
    for code,item in controls.items():
        active=(code==getattr(self,"lang","vi"))
        bg="#fff4d2" if active else "#f3f8ff"
        border="#f1bd28" if active else "#c5dced"
        item["frame"].itemconfigure(item["shape"],fill=bg,outline=border,width=1.5 if active else 1)
        item["frame"].itemconfigure(item["main"],fill="#12395f" if active else "#214c73")

def _lxc_localize_tree_v048(self):
    lang=getattr(self,"lang","vi")
    maps={
      "en":{
        "DANH MỤC":"MENU","TÍNH NĂNG":"FEATURES","Trang chủ":"Home","Mở tệp":"Open file",
        "Lưu tệp":"Save file","Chuyển đổi":"Convert","Cài đặt":"Settings","Giới thiệu":"About",
        "Thoát":"Exit","Mở bản vẽ DWG":"Open DWG drawing","Trợ lý AI":"AI assistant",
        "BẢNG TÍNH NỘI BỘ":"BUILT-IN SHEET","Tích hợp Calc":"Calc integration",
        "Hỗ trợ XLSX, ODS":"XLSX, ODS support","Hoạt động offline":"Offline operation",
        "Sẵn sàng":"Ready","Bảng tính mạnh mẽ  •  Dễ sử dụng  •  Đa ngôn ngữ":"Powerful spreadsheet • Easy to use • Multilingual"
      },
      "zh":{
        "DANH MỤC":"菜单","TÍNH NĂNG":"功能","Trang chủ":"主页","Mở tệp":"打开文件",
        "Lưu tệp":"保存文件","Chuyển đổi":"转换","Cài đặt":"设置","Giới thiệu":"关于",
        "Thoát":"退出","Mở bản vẽ DWG":"打开 DWG 图纸","Trợ lý AI":"AI 助手",
        "BẢNG TÍNH NỘI BỘ":"内置表格","Tích hợp Calc":"Calc 集成",
        "Hỗ trợ XLSX, ODS":"支持 XLSX、ODS","Hoạt động offline":"离线工作",
        "Sẵn sàng":"就绪","Bảng tính mạnh mẽ  •  Dễ sử dụng  •  Đa ngôn ngữ":"强大表格 • 易于使用 • 多语言"
      }
    }
    mapping=maps.get(lang,{})
    def walk(widget):
        for child in widget.winfo_children():
            try:
                if isinstance(child,(tk.Label,tk.Button)):
                    original=getattr(child,"_lxc_original_text_v048",None)
                    if original is None:
                        original=child.cget("text")
                        child._lxc_original_text_v048=original
                    if original in mapping:
                        child.configure(text=mapping[original])
                    elif lang=="vi":
                        child.configure(text=original)
                walk(child)
            except Exception:
                pass
    walk(self.root)
    labels={"en":{"Tệp":"File","Trang đầu":"Home","Chèn":"Insert","Bố trí trang":"Page Layout",
                  "Công thức":"Formulas","Dữ liệu":"Data","CAD & AI":"CAD & AI","Xem":"View","Trợ giúp":"Help"},
            "zh":{"Tệp":"文件","Trang đầu":"开始","Chèn":"插入","Bố trí trang":"页面布局",
                  "Công thức":"公式","Dữ liệu":"数据","CAD & AI":"CAD 与 AI","Xem":"视图","Trợ giúp":"帮助"}}
    for key,page in getattr(self,"ribbon_pages",{}).items():
        try: self.ribbon.tab(page,text=labels.get(lang,{}).get(key,key))
        except Exception: pass

def _lxc_set_language_v048(self, code):
    code={"VI":"vi","EN":"en","中文":"zh"}.get(str(code),str(code).lower())
    if code not in ("vi","en","zh"): code="vi"
    self.lang=code
    if hasattr(self,"lang_var"):
        self.lang_var.set({"vi":"VI","en":"EN","zh":"中文"}[code])
    try: self._refresh_menus()
    except Exception: pass
    for key,button in getattr(self,"buttons",{}).items():
        try: button.config(text=self.tr(key))
        except Exception: pass
    _lxc_localize_tree_v048(self)
    _lxc_refresh_language_controls_v048(self)
    try: self.render_sheet()
    except Exception: pass

def _lxc_grid_metrics_v048(self):
    zoom=max(70,min(160,int(getattr(self,"_zoom_percent",100))))
    scale=zoom/100.0
    return (max(56,int(80*scale)),max(20,int(24*scale)),
            max(34,int(44*scale)),max(22,int(28*scale)))

def _lxc_cell_color_v048(color, default):
    try:
        if color is None: return default
        if getattr(color,"type",None)=="rgb" and color.rgb:
            value=str(color.rgb)[-6:]
            if len(value)==6: return "#"+value
        if isinstance(color,str) and re.fullmatch(r"[0-9A-Fa-f]{6}",color):
            return "#"+color
    except Exception: pass
    return default

def _lxc_cell_display_v048(self, cell):
    value=cell.value
    fmt=str(cell.number_format or "General")
    if isinstance(value,str) and value.startswith("="):
        try:
            value=self._display_value(value)
            try: value=float(value)
            except (TypeError,ValueError): return str(value)
        except Exception: return "#VALUE!"
    if cell.is_date:
        try: return value.strftime("%d/%m/%Y")
        except Exception: pass
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)):
        if "%" in fmt:
            decimals=len(fmt.split(".")[-1].split("%")[0]) if "." in fmt else 0
            return f"{value*100:,.{min(decimals,8)}f}%"
        if "₫" in fmt or "$" in fmt or "€" in fmt:
            symbol="₫" if "₫" in fmt else ("$" if "$" in fmt else "€")
            decimals=2 if "#,##0.00" in fmt else 0
            return f"{value:,.{decimals}f} {symbol}"
        if "#,##0.00" in fmt: return f"{value:,.2f}"
        if "#,##0" in fmt: return f"{value:,.0f}"
    return self._lxc_grid_cell_text_v045(value)

def _lxc_grid_draw_v048(self):
    # First render may run before the zoom slider callback initializes state.
    zoom=max(70,min(160,int(getattr(self,"_zoom_percent",100))))
    self._zoom_percent=zoom
    if not hasattr(self,"grid_canvas") or not self.grid_canvas.winfo_exists(): return
    canvas=self.grid_canvas
    canvas.delete("all")
    cw,rh,rowhead,colhead=_lxc_grid_metrics_v048(self)
    total_w=rowhead+MAX_COLS*cw; total_h=colhead+MAX_ROWS*rh
    canvas.configure(scrollregion=(0,0,total_w,total_h))
    left=canvas.canvasx(0); top=canvas.canvasy(0)
    right=left+max(1,canvas.winfo_width()); bottom=top+max(1,canvas.winfo_height())
    canvas.create_rectangle(left,top,right,top+colhead,fill="#e6f0fa",outline="")
    canvas.create_rectangle(left,top,left+rowhead,bottom,fill="#eaf2f8",outline="")
    canvas.create_rectangle(left,top,left+rowhead,top+colhead,fill="#d7e6f4",outline="#c3d3e1")
    first_col=max(1,int(max(0,left-rowhead)//cw)+1)
    last_col=min(MAX_COLS,int(max(0,right-rowhead)//cw)+2)
    first_row=max(1,int(max(0,top-colhead)//rh)+1)
    last_row=min(MAX_ROWS,int(max(0,bottom-colhead)//rh)+2)
    ws=self._sheet()
    selected=ws[self.selected_cell]
    sel_row,sel_col=selected.row,selected.column
    rrange=getattr(self,"_lxc_selection_range_v048",(sel_row,sel_col,sel_row,sel_col))
    r1,c1,r2,c2=rrange
    if r1>r2: r1,r2=r2,r1
    if c1>c2: c1,c2=c2,c1
    for col in range(first_col,last_col+1):
        x=rowhead+(col-1)*cw
        fill="#d3e8fb" if c1<=col<=c2 else "#e6f0fa"
        canvas.create_rectangle(x,top,x+cw,top+colhead,fill=fill,outline="#c4d4e2")
        canvas.create_text(x+cw/2,top+colhead/2,text=col_name(col),fill="#244f75",
                           font=("Segoe UI",max(7,int(9*zoom/100)),"bold"))
    for row in range(first_row,last_row+1):
        y=colhead+(row-1)*rh
        canvas.create_rectangle(left,y,left+rowhead,y+rh,
                                fill="#d3e8fb" if r1<=row<=r2 else "#eff5fa",
                                outline="#d4e0e9")
        canvas.create_text(left+rowhead/2,y+rh/2,text=str(row),fill="#55718a",
                           font=("Segoe UI",max(7,int(9*zoom/100))))
        col=first_col
        while col<=last_col:
            cell=ws.cell(row,col)
            x=rowhead+(col-1)*cw
            # Merged areas are painted once from their upper-left cell.
            merge_cols=1; merge_rows=1
            skip=False
            for merged in ws.merged_cells.ranges:
                if cell.coordinate in merged:
                    if cell.coordinate != merged.start_cell.coordinate:
                        skip=True
                    else:
                        merge_cols=merged.max_col-merged.min_col+1
                        merge_rows=merged.max_row-merged.min_row+1
                    break
            if skip:
                col+=1
                continue
            width=cw*merge_cols
            height=rh*merge_rows
            default_fill="#ffffff" if (row+col)%2 else "#fbfdff"
            fill=_lxc_cell_color_v048(cell.fill.fgColor,default_fill) if cell.fill and cell.fill.fill_type else default_fill
            # Show a real Excel-like selection fill instead of only a faint dashed outline.
            in_selection=(r1<=row<=r2 and c1<=col<=c2)
            display_fill="#cfe5ff" if in_selection else fill
            canvas.create_rectangle(x,y,x+width,y+height,fill=display_fill,outline="#b8cfe5",
                                    tags=("lxc-cell",f"lxc-cell-{cell.coordinate}"))
            value=_lxc_cell_display_v048(self,cell)
            if value:
                font=cell.font
                fg=_lxc_cell_color_v048(font.color,"#23384a")
                family=font.name or "Segoe UI"
                size=max(7,min(20,int((font.sz or 9)*zoom/100)))
                style=[]
                if font.bold: style.append("bold")
                if font.italic: style.append("italic")
                anchor="w"
                align=cell.alignment.horizontal
                if align=="center": anchor="center"
                elif align=="right": anchor="e"
                elif align=="left": anchor="w"
                elif isinstance(cell.value,(int,float)): anchor="e"
                text_x=x+7 if anchor=="w" else (x+width/2 if anchor=="center" else x+width-7)
                canvas.create_text(text_x,y+min(height,rh)/2,text=value,anchor=anchor,
                    fill=fg,font=(family,size,*style),width=max(5,width-14))
            col+=merge_cols
    # Range border then active-cell border. They remain readable over fills.
    x1=rowhead+(c1-1)*cw; y1=colhead+(r1-1)*rh
    x2=rowhead+c2*cw; y2=colhead+r2*rh
    canvas.create_rectangle(x1+1,y1+1,x2-1,y2-1,outline="#77aee0",width=2,dash=(3,2))
    x=rowhead+(sel_col-1)*cw; y=colhead+(sel_row-1)*rh
    canvas.create_rectangle(x+1,y+1,x+cw-1,y+rh-1,outline="#087bd2",width=2)
    canvas.create_rectangle(x+cw-5,y+rh-5,x+cw+1,y+rh+1,fill="#087bd2",outline="#087bd2")

def _lxc_grid_scroll_to_v048(self,row,col):
    cw,rh,rowhead,colhead=_lxc_grid_metrics_v048(self)
    x=rowhead+(col-1)*cw; y=colhead+(row-1)*rh
    total_w=rowhead+MAX_COLS*cw; total_h=colhead+MAX_ROWS*rh
    vx=max(0,min(1,(x-2*cw)/max(1,total_w)))
    vy=max(0,min(1,(y-2*rh)/max(1,total_h)))
    self.grid_canvas.xview_moveto(vx); self.grid_canvas.yview_moveto(vy)

def _lxc_grid_click_v048(self,event):
    canvas=self.grid_canvas
    x=canvas.canvasx(event.x); y=canvas.canvasy(event.y)
    cw,rh,rowhead,colhead=_lxc_grid_metrics_v048(self)
    if x<rowhead or y<colhead: return "break"
    col=int((x-rowhead)//cw)+1; row=int((y-colhead)//rh)+1
    if 1<=row<=MAX_ROWS and 1<=col<=MAX_COLS:
        self.selected_cell=f"{col_name(col)}{row}"
        self._lxc_selection_anchor_v048=(row,col)
        self._lxc_selection_range_v048=(row,col,row,col)
        self.cell_var.set(self.selected_cell)
        value=self._sheet()[self.selected_cell].value
        self.formula_var.set("" if value is None else str(value))
        self._lxc_grid_draw_v048()
        canvas.focus_set()
    return "break"

def _lxc_grid_drag_v048(self,event):
    anchor=getattr(self,"_lxc_selection_anchor_v048",None)
    if not anchor: return "break"
    cw,rh,rowhead,colhead=_lxc_grid_metrics_v048(self)
    x=self.grid_canvas.canvasx(event.x); y=self.grid_canvas.canvasy(event.y)
    row=max(1,min(MAX_ROWS,int(max(0,y-colhead)//rh)+1))
    col=max(1,min(MAX_COLS,int(max(0,x-rowhead)//cw)+1))
    self._lxc_selection_range_v048=(anchor[0],anchor[1],row,col)
    self.selected_cell=f"{col_name(col)}{row}"
    self.cell_var.set(self.selected_cell)
    value=self._sheet()[self.selected_cell].value
    self.formula_var.set("" if value is None else str(value))
    self._lxc_grid_draw_v048()
    return "break"

def _lxc_grid_refresh_v048(self):
    if not hasattr(self,"grid_canvas"):
        self.grid_canvas=tk.Canvas(self.grid_frame,bg="white",highlightthickness=0,
                                   xscrollincrement=16,yscrollincrement=16)
        self.grid_vscroll=ttk.Scrollbar(self.grid_frame,orient="vertical",command=self.grid_canvas.yview)
        self.grid_hscroll=ttk.Scrollbar(self.grid_frame,orient="horizontal",command=self.grid_canvas.xview)
        self.grid_canvas.configure(yscrollcommand=self.grid_vscroll.set,xscrollcommand=self.grid_hscroll.set)
        self.grid_canvas.grid(row=0,column=0,sticky="nsew")
        self.grid_vscroll.grid(row=0,column=1,sticky="ns")
        self.grid_hscroll.grid(row=1,column=0,sticky="ew")
        self.tree.grid_remove(); self.vscroll.grid_remove(); self.hscroll.grid_remove()
        self.grid_canvas.bind("<Button-1>",self._lxc_grid_click_v048)
        self.grid_canvas.bind("<B1-Motion>",self._lxc_grid_drag_v048)
        self.grid_canvas.bind("<Double-1>",self.begin_edit)
        self.grid_canvas.bind("<Configure>",lambda e:self._lxc_grid_draw_v048())
        self.grid_canvas.bind("<MouseWheel>",lambda e:self.grid_canvas.yview_scroll(int(-e.delta/120),"units"))
        self.grid_canvas.bind("<Shift-MouseWheel>",lambda e:self.grid_canvas.xview_scroll(int(-e.delta/120),"units"))
        self.grid_canvas.bind("<F2>",self.begin_edit)
        self.grid_canvas.bind("<Return>",self.begin_edit)
        self.grid_canvas.bind("<Delete>",self.clear_cell)
        self.grid_canvas.bind("<Control-c>",self.copy_cell)
        self.grid_canvas.bind("<Control-x>",self.cut_cell_v048)
        self.grid_canvas.bind("<Control-v>",self.paste_cell)
        for key,dr,dc in [("<Up>",-1,0),("<Down>",1,0),("<Left>",0,-1),("<Right>",0,1)]:
            self.grid_canvas.bind(key,lambda e,r=dr,d=dc:self.move_selection(r,d))
        self.grid_canvas.bind("<Tab>",lambda e:self.move_selection(0,1))
        self.grid_canvas.bind("<Shift-Tab>",lambda e:self.move_selection(0,-1))
    self._lxc_grid_draw_v048()

def _lxc_grid_render_sheet_v048(self):
    if self.wb is None: return
    if not hasattr(self,"_lxc_selection_range_v048"):
        cell=self._sheet()[self.selected_cell]
        self._lxc_selection_range_v048=(cell.row,cell.column,cell.row,cell.column)
    self._lxc_grid_refresh_v048()
    for child in self.tabs.winfo_children(): child.destroy()
    for name in self.wb.sheetnames:
        selected=name==self.current_sheet
        tab_color="#ffffff" if selected else "#e8f1f8"
        try:
            color=self.wb[name].sheet_properties.tabColor
            if color and color.type=="rgb" and color.rgb:
                tab_color="#"+str(color.rgb)[-6:]
        except Exception: pass
        button=tk.Button(self.tabs,text="▤  "+name,command=lambda n=name:self.switch_sheet(n),
            bg=tab_color,fg="#154c7a",relief="flat",bd=0,
            font=("Segoe UI",9,"bold" if selected else "normal"),
            padx=14,pady=7,cursor="hand2")
        button.pack(side="left",padx=(3,1),pady=3)
        button.bind("<Button-3>",lambda e,n=name:self._lxc_sheet_context_v048(n,e))
    tk.Button(self.tabs,text="＋",width=3,command=self.add_sheet,bg="#e8f1f8",
              fg="#174a78",relief="flat",bd=0,cursor="hand2").pack(side="left",padx=4)
    value=self._sheet()[self.selected_cell].value
    self.cell_var.set(self.selected_cell)
    self.formula_var.set("" if value is None else str(value))
    zoom=getattr(self,"_zoom_percent",100)
    self.status.config(text=f"Sẵn sàng  |  {self.current_sheet}  |  {self.selected_cell}  |  Zoom {zoom}%")
    self._lxc_grid_draw_v048()

def _lxc_sheet_context_v048(self,name,event):
    self.current_sheet=name
    menu=tk.Menu(self.root,tearoff=0)
    menu.add_command(label="Đổi tên trang tính",command=self.rename_sheet)
    menu.add_command(label="Xóa trang tính",command=self.delete_sheet)
    menu.add_separator()
    menu.add_command(label="Đặt màu tab",command=self._lxc_sheet_color_v048)
    menu.tk_popup(event.x_root,event.y_root)

def _lxc_sheet_color_v048(self):
    from tkinter import colorchooser
    selected=colorchooser.askcolor(title="Màu trang tính",parent=self.root)[1]
    if selected:
        from openpyxl.styles import Color
        self._lxc_history_push()
        self._sheet().sheet_properties.tabColor=Color(rgb=selected.replace("#",""))
        self._lxc_grid_render_sheet_v048()

def _lxc_grid_navigate_v048(self,event=None):
    address=self.cell_var.get().strip().upper()
    match=re.fullmatch(r"([A-Z]+)([1-9][0-9]*)",address)
    if not match:
        messagebox.showwarning("Địa chỉ ô","Nhập địa chỉ hợp lệ, ví dụ A1 hoặc XFD1048576.",parent=self.root)
        return "break"
    col=0
    for char in match.group(1):
        col=col*26+ord(char)-64
    row=int(match.group(2))
    if not (1<=row<=MAX_ROWS and 1<=col<=MAX_COLS):
        messagebox.showwarning("Ngoài phạm vi","Địa chỉ vượt giới hạn trang tính Excel.",parent=self.root)
        return "break"
    self.selected_cell=f"{col_name(col)}{row}"
    self._lxc_selection_anchor_v048=(row,col)
    self._lxc_selection_range_v048=(row,col,row,col)
    value=self._sheet()[self.selected_cell].value
    self.formula_var.set("" if value is None else str(value))
    _lxc_grid_scroll_to_v048(self,row,col)
    self._lxc_grid_draw_v048()
    self.grid_canvas.focus_set()
    return "break"

def _lxc_grid_move_v048(self,dr,dc):
    cell=self._sheet()[self.selected_cell]
    row=max(1,min(MAX_ROWS,cell.row+dr))
    col=max(1,min(MAX_COLS,cell.column+dc))
    self.selected_cell=f"{col_name(col)}{row}"
    self.cell_var.set(self.selected_cell)
    self.formula_var.set("" if self._sheet()[self.selected_cell].value is None else str(self._sheet()[self.selected_cell].value))
    self._lxc_selection_anchor_v048=(row,col)
    self._lxc_selection_range_v048=(row,col,row,col)
    _lxc_grid_scroll_to_v048(self,row,col)
    self._lxc_grid_draw_v048()
    return "break"

def _lxc_grid_begin_edit_v048(self,event=None):
    if hasattr(self,"_grid_editor") and self._grid_editor.winfo_exists():
        self._lxc_grid_finish_edit_v048(True)
    cw,rh,rowhead,colhead=_lxc_grid_metrics_v048(self)
    cell=self._sheet()[self.selected_cell]
    x=rowhead+(cell.column-1)*cw-self.grid_canvas.canvasx(0)
    y=colhead+(cell.row-1)*rh-self.grid_canvas.canvasy(0)
    self._grid_editor=tk.Entry(self.grid_canvas,font=("Segoe UI",10),bd=1,relief="solid")
    self._grid_editor.insert(0,"" if cell.value is None else str(cell.value))
    self.grid_canvas.create_window(x+cw/2,y+rh/2,window=self._grid_editor,width=max(40,cw-2),height=max(18,rh-2))
    self._grid_editor.focus_set()
    self._grid_editor.selection_range(0,"end")
    self._grid_editor.bind("<Return>",lambda e:self._lxc_grid_finish_edit_v048(True))
    self._grid_editor.bind("<FocusOut>",lambda e:self._lxc_grid_finish_edit_v048(True))
    self._grid_editor.bind("<Escape>",lambda e:self._lxc_grid_finish_edit_v048(False))
    return "break"

def _lxc_grid_finish_edit_v048(self,save=True):
    editor=getattr(self,"_grid_editor",None)
    if editor is None or not editor.winfo_exists(): return "break"
    if save:
        text=editor.get()
        self._lxc_history_push()
        self._sheet()[self.selected_cell].value=parse_cell_value(text)
        self.formula_var.set(text)
        self._dirty=True
    editor.destroy()
    self._lxc_grid_draw_v048()
    return "break"

def _lxc_grid_commit_formula_v048(self,event=None):
    self._lxc_history_push()
    self._sheet()[self.selected_cell].value=parse_cell_value(self.formula_var.get())
    self._dirty=True
    self._lxc_grid_draw_v048()
    self.status.config(text=f"Đã cập nhật {self.selected_cell}")
    return "break"

def _lxc_grid_copy_v048(self,event=None):
    r1,c1,r2,c2=getattr(self,"_lxc_selection_range_v048",(
        self._sheet()[self.selected_cell].row,self._sheet()[self.selected_cell].column,
        self._sheet()[self.selected_cell].row,self._sheet()[self.selected_cell].column))
    top,bottom=sorted((r1,r2)); left,right=sorted((c1,c2))
    rows=[]
    for row in range(top,bottom+1):
        values=[]
        for col in range(left,right+1):
            value=self._sheet().cell(row,col).value
            values.append("" if value is None else str(value))
        rows.append("\t".join(values))
    self.root.clipboard_clear()
    self.root.clipboard_append("\n".join(rows))
    return "break"

def _lxc_grid_cut_v048(self,event=None):
    _lxc_grid_copy_v048(self,event)
    return _lxc_grid_clear_v048(self,event)

def _lxc_grid_clear_v048(self,event=None):
    r1,c1,r2,c2=getattr(self,"_lxc_selection_range_v048",(
        self._sheet()[self.selected_cell].row,self._sheet()[self.selected_cell].column,
        self._sheet()[self.selected_cell].row,self._sheet()[self.selected_cell].column))
    top,bottom=sorted((r1,r2)); left,right=sorted((c1,c2))
    self._lxc_history_push()
    for row in range(top,bottom+1):
        for col in range(left,right+1):
            self._sheet().cell(row,col).value=None
    self._dirty=True
    self._lxc_grid_draw_v048()
    return "break"

def _lxc_grid_paste_v048(self,event=None):
    try: text=self.root.clipboard_get()
    except Exception: return "break"
    start=self._sheet()[self.selected_cell]
    rows=list(csv.reader(text.splitlines(),delimiter="\t")) or [[""]]
    self._lxc_history_push()
    for ro,row in enumerate(rows):
        for co,item in enumerate(row):
            r=start.row+ro; c=start.column+co
            if r<=MAX_ROWS and c<=MAX_COLS:
                self._sheet().cell(r,c).value=parse_cell_value(item)
    self._dirty=True
    self._lxc_selection_anchor_v048=(start.row,start.column)
    self._lxc_selection_range_v048=(start.row,start.column,
                                    min(MAX_ROWS,start.row+len(rows)-1),
                                    min(MAX_COLS,start.column+max((len(r) for r in rows),default=1)-1))
    if hasattr(self,"grid_canvas"):
        self._lxc_grid_render_sheet_v048()
    else:
        self.render_sheet()
    return "break"

def _lxc_zoom_changed_v048(self,value):
    self._zoom_percent=max(70,min(160,int(float(value))))
    if hasattr(self,"zoom_label"): self.zoom_label.config(text=f"{self._zoom_percent}%")
    if hasattr(self,"zoom_var") and self.zoom_var.get()!=self._zoom_percent:
        self.zoom_var.set(self._zoom_percent)
    if hasattr(self,"grid_canvas"): self._lxc_grid_draw_v048()

def _lxc_zoom_v048(self,delta):
    current=getattr(self,"_zoom_percent",100)
    target=100 if delta==0 else max(70,min(160,current+delta*10))
    self._zoom_percent=target
    if hasattr(self,"zoom_slider"): self.zoom_slider.set(target)
    _lxc_zoom_changed_v048(self,target)

def _lxc_autosum_v048(self):
    cell=self._sheet()[self.selected_cell]
    if cell.row<=1:
        formula=f"=SUM({col_name(cell.column)}1:{col_name(cell.column)}1)"
    else:
        start=cell.row-1
        while start>1 and self._sheet().cell(start-1,cell.column).value not in (None,""):
            start-=1
        formula=f"=SUM({col_name(cell.column)}{start}:{col_name(cell.column)}{cell.row-1})"
    self.formula_var.set(formula)
    return self.commit_formula()

def _lxc_format_cell_v048(self,kind):
    try:
        from copy import copy
        from openpyxl.styles import PatternFill, Border, Side
        from tkinter import colorchooser, simpledialog, messagebox
        cell=self._sheet()[self.selected_cell]
        self._lxc_history_push()
        if kind in ("bold","italic","underline","font_color","font_size"):
            font=copy(cell.font)
            if kind=="bold": font.bold=not bool(font.bold)
            elif kind=="italic": font.italic=not bool(font.italic)
            elif kind=="underline": font.underline=None if font.underline else "single"
            elif kind=="font_color":
                color=colorchooser.askcolor(parent=self.root)[1]
                if color: font.color=color.replace("#","")
            elif kind=="font_size":
                size=simpledialog.askinteger(APP_NAME,"Cỡ chữ (6–72):",minvalue=6,maxvalue=72,parent=self.root)
                if size: font.sz=size
            cell.font=font
        elif kind=="fill_color":
            color=colorchooser.askcolor(parent=self.root)[1]
            if color: cell.fill=PatternFill("solid",fgColor=color.replace("#",""))
        elif kind in ("align_left","align_center","align_right","wrap"):
            alignment=copy(cell.alignment)
            if kind=="wrap": alignment.wrap_text=not bool(alignment.wrap_text)
            else: alignment.horizontal={"align_left":"left","align_center":"center","align_right":"right"}[kind]
            cell.alignment=alignment
        elif kind=="all_borders":
            side=Side(style="thin",color="A6B6C6")
            cell.border=Border(left=side,right=side,top=side,bottom=side)
        elif kind=="number_integer": cell.number_format="#,##0"
        elif kind=="number_decimal": cell.number_format="#,##0.00"
        elif kind=="number_currency": cell.number_format='#,##0" ₫"'
        elif kind=="number_percent": cell.number_format="0.00%"
        elif kind=="number_date": cell.number_format="dd/mm/yyyy"
        self._dirty=True
        self._lxc_grid_draw_v048()
    except Exception as exc:
        messagebox.showerror(APP_NAME,str(exc),parent=self.root)

def _lxc_history_push_v048(self):
    result=self._lxc_history_push_v045()
    self._dirty=True
    return result

def _lxc_confirm_unsaved_v048(self):
    if not getattr(self,"_dirty",False): return True
    answer=messagebox.askyesnocancel(APP_NAME,"Bảng tính đã thay đổi. Bạn có muốn lưu trước khi tiếp tục?")
    if answer is None: return False
    if answer is True:
        return bool(self.save())
    return True

def _lxc_wrap_new_workbook_v048(self):
    if not _lxc_confirm_unsaved_v048(self): return
    self._dirty=False
    return self._lxc_original_new_workbook_v048()

def _lxc_wrap_open_file_v048(self,path):
    if not _lxc_confirm_unsaved_v048(self): return
    self._dirty=False
    return self._lxc_original_open_file_v048(path)

def _lxc_wrap_save_to_v048(self,path):
    try:
        calc=getattr(self.wb,"calculation",None)
        if calc is not None:
            calc.fullCalcOnLoad=True
            calc.forceFullCalc=True
            calc.calcMode="auto"
    except Exception: pass
    result=self._lxc_original_save_to_v048(path)
    if result:
        self._dirty=False
    return result

def _lxc_wrap_on_exit_v048(self):
    if not _lxc_confirm_unsaved_v048(self): return
    if getattr(self,"_calc_poll_id",None):
        try: self.root.after_cancel(self._calc_poll_id)
        except Exception: pass
    try: self.detach_calc()
    except Exception: pass
    self.root.destroy()
'''
# Append methods and assignments before app start.
tree=ast.parse(s)
cls=next((n for n in tree.body if isinstance(n,ast.ClassDef) and n.name=="SpreadsheetApp"),None)
if cls is None: raise SystemExit("SpreadsheetApp class not found")
assignments = r'''
SpreadsheetApp._lxc_draw_flag_v048=staticmethod(_lxc_draw_flag_v048)
SpreadsheetApp._lxc_language_hover_v049=_lxc_language_hover_v049
SpreadsheetApp._lxc_refresh_language_controls_v048=_lxc_refresh_language_controls_v048
SpreadsheetApp._lxc_localize_tree_v048=_lxc_localize_tree_v048
SpreadsheetApp.set_language=_lxc_set_language_v048
SpreadsheetApp._lxc_grid_metrics_v048=_lxc_grid_metrics_v048
SpreadsheetApp._lxc_grid_draw_v048=_lxc_grid_draw_v048
SpreadsheetApp._lxc_grid_scroll_to_v048=_lxc_grid_scroll_to_v048
SpreadsheetApp._lxc_grid_click_v048=_lxc_grid_click_v048
SpreadsheetApp._lxc_grid_drag_v048=_lxc_grid_drag_v048
SpreadsheetApp._lxc_grid_refresh_v048=_lxc_grid_refresh_v048
SpreadsheetApp._lxc_grid_render_sheet_v048=_lxc_grid_render_sheet_v048
# Route the actual application lifecycle through the v048 grid. Without these
# aliases, SpreadsheetApp.render_sheet and the collapsible ribbon still called
# the older v045 renderer, so the new drag-selection handlers never reached UI.
SpreadsheetApp.render_sheet=_lxc_grid_render_sheet_v048
SpreadsheetApp._lxc_grid_draw=_lxc_grid_draw_v048
SpreadsheetApp._lxc_grid_refresh=_lxc_grid_refresh_v048
SpreadsheetApp._lxc_sheet_context_v048=_lxc_sheet_context_v048
SpreadsheetApp._lxc_sheet_color_v048=_lxc_sheet_color_v048
SpreadsheetApp._navigate_to_cell=_lxc_grid_navigate_v048
SpreadsheetApp.move_selection=_lxc_grid_move_v048
SpreadsheetApp.begin_edit=_lxc_grid_begin_edit_v048
SpreadsheetApp._lxc_grid_finish_edit_v048=_lxc_grid_finish_edit_v048
SpreadsheetApp.commit_formula=_lxc_grid_commit_formula_v048
SpreadsheetApp.copy_cell=_lxc_grid_copy_v048
SpreadsheetApp.cut_cell_v048=_lxc_grid_cut_v048
SpreadsheetApp.clear_cell=_lxc_grid_clear_v048
SpreadsheetApp.paste_cell=_lxc_grid_paste_v048
SpreadsheetApp._lxc_zoom_changed_v048=_lxc_zoom_changed_v048
SpreadsheetApp._zoom=_lxc_zoom_v048
SpreadsheetApp._lxc_autosum_v048=_lxc_autosum_v048
SpreadsheetApp.format_cell=_lxc_format_cell_v048
# Keep the original core methods for save/open/new wrappers.
SpreadsheetApp._lxc_original_new_workbook_v048=SpreadsheetApp.new_workbook
SpreadsheetApp._lxc_original_open_file_v048=SpreadsheetApp.open_file
SpreadsheetApp._lxc_original_save_to_v048=SpreadsheetApp.save_to
SpreadsheetApp._lxc_history_push_v045=SpreadsheetApp._lxc_history_push
SpreadsheetApp.new_workbook=_lxc_wrap_new_workbook_v048
SpreadsheetApp.open_file=_lxc_wrap_open_file_v048
SpreadsheetApp.save_to=_lxc_wrap_save_to_v048
SpreadsheetApp.on_exit=_lxc_wrap_on_exit_v048
SpreadsheetApp._lxc_history_push=_lxc_history_push_v048
'''
runtime = helpers + "\n" + assignments
entry=re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:",s)
if not entry: raise SystemExit("Cannot locate main startup guard")
s=s[:entry.start()]+runtime+"\n\n"+s[entry.start():]
p.write_text(s,encoding="utf-8")
print("LXC VIET EXCEL 0.4.8 colorful language flags, command strip, styled grid, ranges, zoom, history and safety prompts installed")
)
    if not packed_status.search(s):
        raise SystemExit("Experience patch anchor missing: status zoom strip (pristine and grid-reordered forms)")
    s=packed_status.sub(status_block,s,count=1)

# Helpers and replacement Canvas methods are inserted before the main guard so
# the application uses them at first launch, not after mainloop().
helpers = r'''
def _lxc_draw_flag_v048(canvas, code):
    canvas.delete("all")
    if code == "vi":
        canvas.create_rectangle(0,0,34,22,fill="#da251d",outline="#b31e18")
        canvas.create_polygon(17,3,19.8,9,26.5,9.5,21.4,13.7,23.2,20,
                              17,16.1,10.8,20,12.6,13.7,7.5,9.5,14.2,9,
                              fill="#ffdf00",outline="")
    elif code == "zh":
        canvas.create_rectangle(0,0,34,22,fill="#de2910",outline="#b71f0b")
        canvas.create_polygon(7,3,8.2,6,11.5,6.2,9,8.2,9.8,11.3,7,9.5,4.2,11.3,5,8.2,2.5,6.2,5.8,6,
                              fill="#ffde00",outline="")
        for x,y in ((14,3),(18,6),(18,11),(14,15)):
            canvas.create_polygon(x,y-1.6,x+0.5,y-0.5,x+1.7,y-0.4,x+0.8,y+0.5,
                                  x+1,y+1.7,x,y+1,x-1,y+1.7,x-0.8,y+0.5,
                                  x-1.7,y-0.4,x-0.5,y-0.5,fill="#ffde00",outline="")
    else:
        canvas.create_rectangle(0,0,34,22,fill="#17356b",outline="#10264e")
        canvas.create_line(0,0,34,22,fill="#ffffff",width=7)
        canvas.create_line(34,0,0,22,fill="#ffffff",width=7)
        canvas.create_line(0,0,34,22,fill="#c8102e",width=2.7)
        canvas.create_line(34,0,0,22,fill="#c8102e",width=2.7)
        canvas.create_rectangle(12,0,22,22,fill="#ffffff",outline="")
        canvas.create_rectangle(0,7,34,15,fill="#ffffff",outline="")
        canvas.create_rectangle(14.5,0,19.5,22,fill="#c8102e",outline="")
        canvas.create_rectangle(0,9,34,13,fill="#c8102e",outline="")
    canvas.create_rectangle(0,0,34,22,outline="#c4d4e3")

def _lxc_language_hover_v049(self, canvas, hovered):
    code=next((key for key,item in getattr(self,"_lang_controls",{}).items()
               if item["frame"] is canvas),None)
    active=(code==getattr(self,"lang","vi"))
    fill="#e2f1ff" if hovered and not active else ("#fff4d2" if active else "#f3f8ff")
    outline="#e7ad19" if active else ("#8bb9dc" if hovered else "#c5dced")
    item=getattr(self,"_lang_controls",{}).get(code,{})
    if item:
        canvas.itemconfigure(item["shape"],fill=fill,outline=outline)

def _lxc_refresh_language_controls_v048(self):
    controls=getattr(self,"_lang_controls",{})
    for code,item in controls.items():
        active=(code==getattr(self,"lang","vi"))
        bg="#fff4d2" if active else "#f3f8ff"
        border="#f1bd28" if active else "#c5dced"
        item["frame"].itemconfigure(item["shape"],fill=bg,outline=border,width=1.5 if active else 1)
        item["frame"].itemconfigure(item["main"],fill="#12395f" if active else "#214c73")

def _lxc_localize_tree_v048(self):
    lang=getattr(self,"lang","vi")
    maps={
      "en":{
        "DANH MỤC":"MENU","TÍNH NĂNG":"FEATURES","Trang chủ":"Home","Mở tệp":"Open file",
        "Lưu tệp":"Save file","Chuyển đổi":"Convert","Cài đặt":"Settings","Giới thiệu":"About",
        "Thoát":"Exit","Mở bản vẽ DWG":"Open DWG drawing","Trợ lý AI":"AI assistant",
        "BẢNG TÍNH NỘI BỘ":"BUILT-IN SHEET","Tích hợp Calc":"Calc integration",
        "Hỗ trợ XLSX, ODS":"XLSX, ODS support","Hoạt động offline":"Offline operation",
        "Sẵn sàng":"Ready","Bảng tính mạnh mẽ  •  Dễ sử dụng  •  Đa ngôn ngữ":"Powerful spreadsheet • Easy to use • Multilingual"
      },
      "zh":{
        "DANH MỤC":"菜单","TÍNH NĂNG":"功能","Trang chủ":"主页","Mở tệp":"打开文件",
        "Lưu tệp":"保存文件","Chuyển đổi":"转换","Cài đặt":"设置","Giới thiệu":"关于",
        "Thoát":"退出","Mở bản vẽ DWG":"打开 DWG 图纸","Trợ lý AI":"AI 助手",
        "BẢNG TÍNH NỘI BỘ":"内置表格","Tích hợp Calc":"Calc 集成",
        "Hỗ trợ XLSX, ODS":"支持 XLSX、ODS","Hoạt động offline":"离线工作",
        "Sẵn sàng":"就绪","Bảng tính mạnh mẽ  •  Dễ sử dụng  •  Đa ngôn ngữ":"强大表格 • 易于使用 • 多语言"
      }
    }
    mapping=maps.get(lang,{})
    def walk(widget):
        for child in widget.winfo_children():
            try:
                if isinstance(child,(tk.Label,tk.Button)):
                    original=getattr(child,"_lxc_original_text_v048",None)
                    if original is None:
                        original=child.cget("text")
                        child._lxc_original_text_v048=original
                    if original in mapping:
                        child.configure(text=mapping[original])
                    elif lang=="vi":
                        child.configure(text=original)
                walk(child)
            except Exception:
                pass
    walk(self.root)
    labels={"en":{"Tệp":"File","Trang đầu":"Home","Chèn":"Insert","Bố trí trang":"Page Layout",
                  "Công thức":"Formulas","Dữ liệu":"Data","CAD & AI":"CAD & AI","Xem":"View","Trợ giúp":"Help"},
            "zh":{"Tệp":"文件","Trang đầu":"开始","Chèn":"插入","Bố trí trang":"页面布局",
                  "Công thức":"公式","Dữ liệu":"数据","CAD & AI":"CAD 与 AI","Xem":"视图","Trợ giúp":"帮助"}}
    for key,page in getattr(self,"ribbon_pages",{}).items():
        try: self.ribbon.tab(page,text=labels.get(lang,{}).get(key,key))
        except Exception: pass

def _lxc_set_language_v048(self, code):
    code={"VI":"vi","EN":"en","中文":"zh"}.get(str(code),str(code).lower())
    if code not in ("vi","en","zh"): code="vi"
    self.lang=code
    if hasattr(self,"lang_var"):
        self.lang_var.set({"vi":"VI","en":"EN","zh":"中文"}[code])
    try: self._refresh_menus()
    except Exception: pass
    for key,button in getattr(self,"buttons",{}).items():
        try: button.config(text=self.tr(key))
        except Exception: pass
    _lxc_localize_tree_v048(self)
    _lxc_refresh_language_controls_v048(self)
    try: self.render_sheet()
    except Exception: pass

def _lxc_grid_metrics_v048(self):
    zoom=max(70,min(160,int(getattr(self,"_zoom_percent",100))))
    scale=zoom/100.0
    return (max(56,int(80*scale)),max(20,int(24*scale)),
            max(34,int(44*scale)),max(22,int(28*scale)))

def _lxc_cell_color_v048(color, default):
    try:
        if color is None: return default
        if getattr(color,"type",None)=="rgb" and color.rgb:
            value=str(color.rgb)[-6:]
            if len(value)==6: return "#"+value
        if isinstance(color,str) and re.fullmatch(r"[0-9A-Fa-f]{6}",color):
            return "#"+color
    except Exception: pass
    return default

def _lxc_cell_display_v048(self, cell):
    value=cell.value
    fmt=str(cell.number_format or "General")
    if isinstance(value,str) and value.startswith("="):
        try:
            value=self._display_value(value)
            try: value=float(value)
            except (TypeError,ValueError): return str(value)
        except Exception: return "#VALUE!"
    if cell.is_date:
        try: return value.strftime("%d/%m/%Y")
        except Exception: pass
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)):
        if "%" in fmt:
            decimals=len(fmt.split(".")[-1].split("%")[0]) if "." in fmt else 0
            return f"{value*100:,.{min(decimals,8)}f}%"
        if "₫" in fmt or "$" in fmt or "€" in fmt:
            symbol="₫" if "₫" in fmt else ("$" if "$" in fmt else "€")
            decimals=2 if "#,##0.00" in fmt else 0
            return f"{value:,.{decimals}f} {symbol}"
        if "#,##0.00" in fmt: return f"{value:,.2f}"
        if "#,##0" in fmt: return f"{value:,.0f}"
    return self._lxc_grid_cell_text_v045(value)

def _lxc_grid_draw_v048(self):
    # First render may run before the zoom slider callback initializes state.
    zoom=max(70,min(160,int(getattr(self,"_zoom_percent",100))))
    self._zoom_percent=zoom
    if not hasattr(self,"grid_canvas") or not self.grid_canvas.winfo_exists(): return
    canvas=self.grid_canvas
    canvas.delete("all")
    cw,rh,rowhead,colhead=_lxc_grid_metrics_v048(self)
    total_w=rowhead+MAX_COLS*cw; total_h=colhead+MAX_ROWS*rh
    canvas.configure(scrollregion=(0,0,total_w,total_h))
    left=canvas.canvasx(0); top=canvas.canvasy(0)
    right=left+max(1,canvas.winfo_width()); bottom=top+max(1,canvas.winfo_height())
    canvas.create_rectangle(left,top,right,top+colhead,fill="#e6f0fa",outline="")
    canvas.create_rectangle(left,top,left+rowhead,bottom,fill="#eaf2f8",outline="")
    canvas.create_rectangle(left,top,left+rowhead,top+colhead,fill="#d7e6f4",outline="#c3d3e1")
    first_col=max(1,int(max(0,left-rowhead)//cw)+1)
    last_col=min(MAX_COLS,int(max(0,right-rowhead)//cw)+2)
    first_row=max(1,int(max(0,top-colhead)//rh)+1)
    last_row=min(MAX_ROWS,int(max(0,bottom-colhead)//rh)+2)
    ws=self._sheet()
    selected=ws[self.selected_cell]
    sel_row,sel_col=selected.row,selected.column
    rrange=getattr(self,"_lxc_selection_range_v048",(sel_row,sel_col,sel_row,sel_col))
    r1,c1,r2,c2=rrange
    if r1>r2: r1,r2=r2,r1
    if c1>c2: c1,c2=c2,c1
    for col in range(first_col,last_col+1):
        x=rowhead+(col-1)*cw
        fill="#d3e8fb" if c1<=col<=c2 else "#e6f0fa"
        canvas.create_rectangle(x,top,x+cw,top+colhead,fill=fill,outline="#c4d4e2")
        canvas.create_text(x+cw/2,top+colhead/2,text=col_name(col),fill="#244f75",
                           font=("Segoe UI",max(7,int(9*zoom/100)),"bold"))
    for row in range(first_row,last_row+1):
        y=colhead+(row-1)*rh
        canvas.create_rectangle(left,y,left+rowhead,y+rh,
                                fill="#d3e8fb" if r1<=row<=r2 else "#eff5fa",
                                outline="#d4e0e9")
        canvas.create_text(left+rowhead/2,y+rh/2,text=str(row),fill="#55718a",
                           font=("Segoe UI",max(7,int(9*zoom/100))))
        col=first_col
        while col<=last_col:
            cell=ws.cell(row,col)
            x=rowhead+(col-1)*cw
            # Merged areas are painted once from their upper-left cell.
            merge_cols=1; merge_rows=1
            skip=False
            for merged in ws.merged_cells.ranges:
                if cell.coordinate in merged:
                    if cell.coordinate != merged.start_cell.coordinate:
                        skip=True
                    else:
                        merge_cols=merged.max_col-merged.min_col+1
                        merge_rows=merged.max_row-merged.min_row+1
                    break
            if skip:
                col+=1
                continue
            width=cw*merge_cols
            height=rh*merge_rows
            default_fill="#ffffff" if (row+col)%2 else "#fbfdff"
            fill=_lxc_cell_color_v048(cell.fill.fgColor,default_fill) if cell.fill and cell.fill.fill_type else default_fill
            # Show a real Excel-like selection fill instead of only a faint dashed outline.
            in_selection=(r1<=row<=r2 and c1<=col<=c2)
            display_fill="#cfe5ff" if in_selection else fill
            canvas.create_rectangle(x,y,x+width,y+height,fill=display_fill,outline="#b8cfe5",
                                    tags=("lxc-cell",f"lxc-cell-{cell.coordinate}"))
            value=_lxc_cell_display_v048(self,cell)
            if value:
                font=cell.font
                fg=_lxc_cell_color_v048(font.color,"#23384a")
                family=font.name or "Segoe UI"
                size=max(7,min(20,int((font.sz or 9)*zoom/100)))
                style=[]
                if font.bold: style.append("bold")
                if font.italic: style.append("italic")
                anchor="w"
                align=cell.alignment.horizontal
                if align=="center": anchor="center"
                elif align=="right": anchor="e"
                elif align=="left": anchor="w"
                elif isinstance(cell.value,(int,float)): anchor="e"
                text_x=x+7 if anchor=="w" else (x+width/2 if anchor=="center" else x+width-7)
                canvas.create_text(text_x,y+min(height,rh)/2,text=value,anchor=anchor,
                    fill=fg,font=(family,size,*style),width=max(5,width-14))
            col+=merge_cols
    # Range border then active-cell border. They remain readable over fills.
    x1=rowhead+(c1-1)*cw; y1=colhead+(r1-1)*rh
    x2=rowhead+c2*cw; y2=colhead+r2*rh
    canvas.create_rectangle(x1+1,y1+1,x2-1,y2-1,outline="#77aee0",width=2,dash=(3,2))
    x=rowhead+(sel_col-1)*cw; y=colhead+(sel_row-1)*rh
    canvas.create_rectangle(x+1,y+1,x+cw-1,y+rh-1,outline="#087bd2",width=2)
    canvas.create_rectangle(x+cw-5,y+rh-5,x+cw+1,y+rh+1,fill="#087bd2",outline="#087bd2")

def _lxc_grid_scroll_to_v048(self,row,col):
    cw,rh,rowhead,colhead=_lxc_grid_metrics_v048(self)
    x=rowhead+(col-1)*cw; y=colhead+(row-1)*rh
    total_w=rowhead+MAX_COLS*cw; total_h=colhead+MAX_ROWS*rh
    vx=max(0,min(1,(x-2*cw)/max(1,total_w)))
    vy=max(0,min(1,(y-2*rh)/max(1,total_h)))
    self.grid_canvas.xview_moveto(vx); self.grid_canvas.yview_moveto(vy)

def _lxc_grid_click_v048(self,event):
    canvas=self.grid_canvas
    x=canvas.canvasx(event.x); y=canvas.canvasy(event.y)
    cw,rh,rowhead,colhead=_lxc_grid_metrics_v048(self)
    if x<rowhead or y<colhead: return "break"
    col=int((x-rowhead)//cw)+1; row=int((y-colhead)//rh)+1
    if 1<=row<=MAX_ROWS and 1<=col<=MAX_COLS:
        self.selected_cell=f"{col_name(col)}{row}"
        self._lxc_selection_anchor_v048=(row,col)
        self._lxc_selection_range_v048=(row,col,row,col)
        self.cell_var.set(self.selected_cell)
        value=self._sheet()[self.selected_cell].value
        self.formula_var.set("" if value is None else str(value))
        self._lxc_grid_draw_v048()
        canvas.focus_set()
    return "break"

def _lxc_grid_drag_v048(self,event):
    anchor=getattr(self,"_lxc_selection_anchor_v048",None)
    if not anchor: return "break"
    cw,rh,rowhead,colhead=_lxc_grid_metrics_v048(self)
    x=self.grid_canvas.canvasx(event.x); y=self.grid_canvas.canvasy(event.y)
    row=max(1,min(MAX_ROWS,int(max(0,y-colhead)//rh)+1))
    col=max(1,min(MAX_COLS,int(max(0,x-rowhead)//cw)+1))
    self._lxc_selection_range_v048=(anchor[0],anchor[1],row,col)
    self.selected_cell=f"{col_name(col)}{row}"
    self.cell_var.set(self.selected_cell)
    value=self._sheet()[self.selected_cell].value
    self.formula_var.set("" if value is None else str(value))
    self._lxc_grid_draw_v048()
    return "break"

def _lxc_grid_refresh_v048(self):
    if not hasattr(self,"grid_canvas"):
        self.grid_canvas=tk.Canvas(self.grid_frame,bg="white",highlightthickness=0,
                                   xscrollincrement=16,yscrollincrement=16)
        self.grid_vscroll=ttk.Scrollbar(self.grid_frame,orient="vertical",command=self.grid_canvas.yview)
        self.grid_hscroll=ttk.Scrollbar(self.grid_frame,orient="horizontal",command=self.grid_canvas.xview)
        self.grid_canvas.configure(yscrollcommand=self.grid_vscroll.set,xscrollcommand=self.grid_hscroll.set)
        self.grid_canvas.grid(row=0,column=0,sticky="nsew")
        self.grid_vscroll.grid(row=0,column=1,sticky="ns")
        self.grid_hscroll.grid(row=1,column=0,sticky="ew")
        self.tree.grid_remove(); self.vscroll.grid_remove(); self.hscroll.grid_remove()
        self.grid_canvas.bind("<Button-1>",self._lxc_grid_click_v048)
        self.grid_canvas.bind("<B1-Motion>",self._lxc_grid_drag_v048)
        self.grid_canvas.bind("<Double-1>",self.begin_edit)
        self.grid_canvas.bind("<Configure>",lambda e:self._lxc_grid_draw_v048())
        self.grid_canvas.bind("<MouseWheel>",lambda e:self.grid_canvas.yview_scroll(int(-e.delta/120),"units"))
        self.grid_canvas.bind("<Shift-MouseWheel>",lambda e:self.grid_canvas.xview_scroll(int(-e.delta/120),"units"))
        self.grid_canvas.bind("<F2>",self.begin_edit)
        self.grid_canvas.bind("<Return>",self.begin_edit)
        self.grid_canvas.bind("<Delete>",self.clear_cell)
        self.grid_canvas.bind("<Control-c>",self.copy_cell)
        self.grid_canvas.bind("<Control-x>",self.cut_cell_v048)
        self.grid_canvas.bind("<Control-v>",self.paste_cell)
        for key,dr,dc in [("<Up>",-1,0),("<Down>",1,0),("<Left>",0,-1),("<Right>",0,1)]:
            self.grid_canvas.bind(key,lambda e,r=dr,d=dc:self.move_selection(r,d))
        self.grid_canvas.bind("<Tab>",lambda e:self.move_selection(0,1))
        self.grid_canvas.bind("<Shift-Tab>",lambda e:self.move_selection(0,-1))
    self._lxc_grid_draw_v048()

def _lxc_grid_render_sheet_v048(self):
    if self.wb is None: return
    if not hasattr(self,"_lxc_selection_range_v048"):
        cell=self._sheet()[self.selected_cell]
        self._lxc_selection_range_v048=(cell.row,cell.column,cell.row,cell.column)
    self._lxc_grid_refresh_v048()
    for child in self.tabs.winfo_children(): child.destroy()
    for name in self.wb.sheetnames:
        selected=name==self.current_sheet
        tab_color="#ffffff" if selected else "#e8f1f8"
        try:
            color=self.wb[name].sheet_properties.tabColor
            if color and color.type=="rgb" and color.rgb:
                tab_color="#"+str(color.rgb)[-6:]
        except Exception: pass
        button=tk.Button(self.tabs,text="▤  "+name,command=lambda n=name:self.switch_sheet(n),
            bg=tab_color,fg="#154c7a",relief="flat",bd=0,
            font=("Segoe UI",9,"bold" if selected else "normal"),
            padx=14,pady=7,cursor="hand2")
        button.pack(side="left",padx=(3,1),pady=3)
        button.bind("<Button-3>",lambda e,n=name:self._lxc_sheet_context_v048(n,e))
    tk.Button(self.tabs,text="＋",width=3,command=self.add_sheet,bg="#e8f1f8",
              fg="#174a78",relief="flat",bd=0,cursor="hand2").pack(side="left",padx=4)
    value=self._sheet()[self.selected_cell].value
    self.cell_var.set(self.selected_cell)
    self.formula_var.set("" if value is None else str(value))
    zoom=getattr(self,"_zoom_percent",100)
    self.status.config(text=f"Sẵn sàng  |  {self.current_sheet}  |  {self.selected_cell}  |  Zoom {zoom}%")
    self._lxc_grid_draw_v048()

def _lxc_sheet_context_v048(self,name,event):
    self.current_sheet=name
    menu=tk.Menu(self.root,tearoff=0)
    menu.add_command(label="Đổi tên trang tính",command=self.rename_sheet)
    menu.add_command(label="Xóa trang tính",command=self.delete_sheet)
    menu.add_separator()
    menu.add_command(label="Đặt màu tab",command=self._lxc_sheet_color_v048)
    menu.tk_popup(event.x_root,event.y_root)

def _lxc_sheet_color_v048(self):
    from tkinter import colorchooser
    selected=colorchooser.askcolor(title="Màu trang tính",parent=self.root)[1]
    if selected:
        from openpyxl.styles import Color
        self._lxc_history_push()
        self._sheet().sheet_properties.tabColor=Color(rgb=selected.replace("#",""))
        self._lxc_grid_render_sheet_v048()

def _lxc_grid_navigate_v048(self,event=None):
    address=self.cell_var.get().strip().upper()
    match=re.fullmatch(r"([A-Z]+)([1-9][0-9]*)",address)
    if not match:
        messagebox.showwarning("Địa chỉ ô","Nhập địa chỉ hợp lệ, ví dụ A1 hoặc XFD1048576.",parent=self.root)
        return "break"
    col=0
    for char in match.group(1):
        col=col*26+ord(char)-64
    row=int(match.group(2))
    if not (1<=row<=MAX_ROWS and 1<=col<=MAX_COLS):
        messagebox.showwarning("Ngoài phạm vi","Địa chỉ vượt giới hạn trang tính Excel.",parent=self.root)
        return "break"
    self.selected_cell=f"{col_name(col)}{row}"
    self._lxc_selection_anchor_v048=(row,col)
    self._lxc_selection_range_v048=(row,col,row,col)
    value=self._sheet()[self.selected_cell].value
    self.formula_var.set("" if value is None else str(value))
    _lxc_grid_scroll_to_v048(self,row,col)
    self._lxc_grid_draw_v048()
    self.grid_canvas.focus_set()
    return "break"

def _lxc_grid_move_v048(self,dr,dc):
    cell=self._sheet()[self.selected_cell]
    row=max(1,min(MAX_ROWS,cell.row+dr))
    col=max(1,min(MAX_COLS,cell.column+dc))
    self.selected_cell=f"{col_name(col)}{row}"
    self.cell_var.set(self.selected_cell)
    self.formula_var.set("" if self._sheet()[self.selected_cell].value is None else str(self._sheet()[self.selected_cell].value))
    self._lxc_selection_anchor_v048=(row,col)
    self._lxc_selection_range_v048=(row,col,row,col)
    _lxc_grid_scroll_to_v048(self,row,col)
    self._lxc_grid_draw_v048()
    return "break"

def _lxc_grid_begin_edit_v048(self,event=None):
    if hasattr(self,"_grid_editor") and self._grid_editor.winfo_exists():
        self._lxc_grid_finish_edit_v048(True)
    cw,rh,rowhead,colhead=_lxc_grid_metrics_v048(self)
    cell=self._sheet()[self.selected_cell]
    x=rowhead+(cell.column-1)*cw-self.grid_canvas.canvasx(0)
    y=colhead+(cell.row-1)*rh-self.grid_canvas.canvasy(0)
    self._grid_editor=tk.Entry(self.grid_canvas,font=("Segoe UI",10),bd=1,relief="solid")
    self._grid_editor.insert(0,"" if cell.value is None else str(cell.value))
    self.grid_canvas.create_window(x+cw/2,y+rh/2,window=self._grid_editor,width=max(40,cw-2),height=max(18,rh-2))
    self._grid_editor.focus_set()
    self._grid_editor.selection_range(0,"end")
    self._grid_editor.bind("<Return>",lambda e:self._lxc_grid_finish_edit_v048(True))
    self._grid_editor.bind("<FocusOut>",lambda e:self._lxc_grid_finish_edit_v048(True))
    self._grid_editor.bind("<Escape>",lambda e:self._lxc_grid_finish_edit_v048(False))
    return "break"

def _lxc_grid_finish_edit_v048(self,save=True):
    editor=getattr(self,"_grid_editor",None)
    if editor is None or not editor.winfo_exists(): return "break"
    if save:
        text=editor.get()
        self._lxc_history_push()
        self._sheet()[self.selected_cell].value=parse_cell_value(text)
        self.formula_var.set(text)
        self._dirty=True
    editor.destroy()
    self._lxc_grid_draw_v048()
    return "break"

def _lxc_grid_commit_formula_v048(self,event=None):
    self._lxc_history_push()
    self._sheet()[self.selected_cell].value=parse_cell_value(self.formula_var.get())
    self._dirty=True
    self._lxc_grid_draw_v048()
    self.status.config(text=f"Đã cập nhật {self.selected_cell}")
    return "break"

def _lxc_grid_copy_v048(self,event=None):
    r1,c1,r2,c2=getattr(self,"_lxc_selection_range_v048",(
        self._sheet()[self.selected_cell].row,self._sheet()[self.selected_cell].column,
        self._sheet()[self.selected_cell].row,self._sheet()[self.selected_cell].column))
    top,bottom=sorted((r1,r2)); left,right=sorted((c1,c2))
    rows=[]
    for row in range(top,bottom+1):
        values=[]
        for col in range(left,right+1):
            value=self._sheet().cell(row,col).value
            values.append("" if value is None else str(value))
        rows.append("\t".join(values))
    self.root.clipboard_clear()
    self.root.clipboard_append("\n".join(rows))
    return "break"

def _lxc_grid_cut_v048(self,event=None):
    _lxc_grid_copy_v048(self,event)
    return _lxc_grid_clear_v048(self,event)

def _lxc_grid_clear_v048(self,event=None):
    r1,c1,r2,c2=getattr(self,"_lxc_selection_range_v048",(
        self._sheet()[self.selected_cell].row,self._sheet()[self.selected_cell].column,
        self._sheet()[self.selected_cell].row,self._sheet()[self.selected_cell].column))
    top,bottom=sorted((r1,r2)); left,right=sorted((c1,c2))
    self._lxc_history_push()
    for row in range(top,bottom+1):
        for col in range(left,right+1):
            self._sheet().cell(row,col).value=None
    self._dirty=True
    self._lxc_grid_draw_v048()
    return "break"

def _lxc_grid_paste_v048(self,event=None):
    try: text=self.root.clipboard_get()
    except Exception: return "break"
    start=self._sheet()[self.selected_cell]
    rows=list(csv.reader(text.splitlines(),delimiter="\t")) or [[""]]
    self._lxc_history_push()
    for ro,row in enumerate(rows):
        for co,item in enumerate(row):
            r=start.row+ro; c=start.column+co
            if r<=MAX_ROWS and c<=MAX_COLS:
                self._sheet().cell(r,c).value=parse_cell_value(item)
    self._dirty=True
    self._lxc_selection_anchor_v048=(start.row,start.column)
    self._lxc_selection_range_v048=(start.row,start.column,
                                    min(MAX_ROWS,start.row+len(rows)-1),
                                    min(MAX_COLS,start.column+max((len(r) for r in rows),default=1)-1))
    if hasattr(self,"grid_canvas"):
        self._lxc_grid_render_sheet_v048()
    else:
        self.render_sheet()
    return "break"

def _lxc_zoom_changed_v048(self,value):
    self._zoom_percent=max(70,min(160,int(float(value))))
    if hasattr(self,"zoom_label"): self.zoom_label.config(text=f"{self._zoom_percent}%")
    if hasattr(self,"zoom_var") and self.zoom_var.get()!=self._zoom_percent:
        self.zoom_var.set(self._zoom_percent)
    if hasattr(self,"grid_canvas"): self._lxc_grid_draw_v048()

def _lxc_zoom_v048(self,delta):
    current=getattr(self,"_zoom_percent",100)
    target=100 if delta==0 else max(70,min(160,current+delta*10))
    self._zoom_percent=target
    if hasattr(self,"zoom_slider"): self.zoom_slider.set(target)
    _lxc_zoom_changed_v048(self,target)

def _lxc_autosum_v048(self):
    cell=self._sheet()[self.selected_cell]
    if cell.row<=1:
        formula=f"=SUM({col_name(cell.column)}1:{col_name(cell.column)}1)"
    else:
        start=cell.row-1
        while start>1 and self._sheet().cell(start-1,cell.column).value not in (None,""):
            start-=1
        formula=f"=SUM({col_name(cell.column)}{start}:{col_name(cell.column)}{cell.row-1})"
    self.formula_var.set(formula)
    return self.commit_formula()

def _lxc_format_cell_v048(self,kind):
    try:
        from copy import copy
        from openpyxl.styles import PatternFill, Border, Side
        from tkinter import colorchooser, simpledialog, messagebox
        cell=self._sheet()[self.selected_cell]
        self._lxc_history_push()
        if kind in ("bold","italic","underline","font_color","font_size"):
            font=copy(cell.font)
            if kind=="bold": font.bold=not bool(font.bold)
            elif kind=="italic": font.italic=not bool(font.italic)
            elif kind=="underline": font.underline=None if font.underline else "single"
            elif kind=="font_color":
                color=colorchooser.askcolor(parent=self.root)[1]
                if color: font.color=color.replace("#","")
            elif kind=="font_size":
                size=simpledialog.askinteger(APP_NAME,"Cỡ chữ (6–72):",minvalue=6,maxvalue=72,parent=self.root)
                if size: font.sz=size
            cell.font=font
        elif kind=="fill_color":
            color=colorchooser.askcolor(parent=self.root)[1]
            if color: cell.fill=PatternFill("solid",fgColor=color.replace("#",""))
        elif kind in ("align_left","align_center","align_right","wrap"):
            alignment=copy(cell.alignment)
            if kind=="wrap": alignment.wrap_text=not bool(alignment.wrap_text)
            else: alignment.horizontal={"align_left":"left","align_center":"center","align_right":"right"}[kind]
            cell.alignment=alignment
        elif kind=="all_borders":
            side=Side(style="thin",color="A6B6C6")
            cell.border=Border(left=side,right=side,top=side,bottom=side)
        elif kind=="number_integer": cell.number_format="#,##0"
        elif kind=="number_decimal": cell.number_format="#,##0.00"
        elif kind=="number_currency": cell.number_format='#,##0" ₫"'
        elif kind=="number_percent": cell.number_format="0.00%"
        elif kind=="number_date": cell.number_format="dd/mm/yyyy"
        self._dirty=True
        self._lxc_grid_draw_v048()
    except Exception as exc:
        messagebox.showerror(APP_NAME,str(exc),parent=self.root)

def _lxc_history_push_v048(self):
    result=self._lxc_history_push_v045()
    self._dirty=True
    return result

def _lxc_confirm_unsaved_v048(self):
    if not getattr(self,"_dirty",False): return True
    answer=messagebox.askyesnocancel(APP_NAME,"Bảng tính đã thay đổi. Bạn có muốn lưu trước khi tiếp tục?")
    if answer is None: return False
    if answer is True:
        return bool(self.save())
    return True

def _lxc_wrap_new_workbook_v048(self):
    if not _lxc_confirm_unsaved_v048(self): return
    self._dirty=False
    return self._lxc_original_new_workbook_v048()

def _lxc_wrap_open_file_v048(self,path):
    if not _lxc_confirm_unsaved_v048(self): return
    self._dirty=False
    return self._lxc_original_open_file_v048(path)

def _lxc_wrap_save_to_v048(self,path):
    try:
        calc=getattr(self.wb,"calculation",None)
        if calc is not None:
            calc.fullCalcOnLoad=True
            calc.forceFullCalc=True
            calc.calcMode="auto"
    except Exception: pass
    result=self._lxc_original_save_to_v048(path)
    if result:
        self._dirty=False
    return result

def _lxc_wrap_on_exit_v048(self):
    if not _lxc_confirm_unsaved_v048(self): return
    if getattr(self,"_calc_poll_id",None):
        try: self.root.after_cancel(self._calc_poll_id)
        except Exception: pass
    try: self.detach_calc()
    except Exception: pass
    self.root.destroy()
'''
# Append methods and assignments before app start.
tree=ast.parse(s)
cls=next((n for n in tree.body if isinstance(n,ast.ClassDef) and n.name=="SpreadsheetApp"),None)
if cls is None: raise SystemExit("SpreadsheetApp class not found")
assignments = r'''
SpreadsheetApp._lxc_draw_flag_v048=staticmethod(_lxc_draw_flag_v048)
SpreadsheetApp._lxc_language_hover_v049=_lxc_language_hover_v049
SpreadsheetApp._lxc_refresh_language_controls_v048=_lxc_refresh_language_controls_v048
SpreadsheetApp._lxc_localize_tree_v048=_lxc_localize_tree_v048
SpreadsheetApp.set_language=_lxc_set_language_v048
SpreadsheetApp._lxc_grid_metrics_v048=_lxc_grid_metrics_v048
SpreadsheetApp._lxc_grid_draw_v048=_lxc_grid_draw_v048
SpreadsheetApp._lxc_grid_scroll_to_v048=_lxc_grid_scroll_to_v048
SpreadsheetApp._lxc_grid_click_v048=_lxc_grid_click_v048
SpreadsheetApp._lxc_grid_drag_v048=_lxc_grid_drag_v048
SpreadsheetApp._lxc_grid_refresh_v048=_lxc_grid_refresh_v048
SpreadsheetApp._lxc_grid_render_sheet_v048=_lxc_grid_render_sheet_v048
# Route the actual application lifecycle through the v048 grid. Without these
# aliases, SpreadsheetApp.render_sheet and the collapsible ribbon still called
# the older v045 renderer, so the new drag-selection handlers never reached UI.
SpreadsheetApp.render_sheet=_lxc_grid_render_sheet_v048
SpreadsheetApp._lxc_grid_draw=_lxc_grid_draw_v048
SpreadsheetApp._lxc_grid_refresh=_lxc_grid_refresh_v048
SpreadsheetApp._lxc_sheet_context_v048=_lxc_sheet_context_v048
SpreadsheetApp._lxc_sheet_color_v048=_lxc_sheet_color_v048
SpreadsheetApp._navigate_to_cell=_lxc_grid_navigate_v048
SpreadsheetApp.move_selection=_lxc_grid_move_v048
SpreadsheetApp.begin_edit=_lxc_grid_begin_edit_v048
SpreadsheetApp._lxc_grid_finish_edit_v048=_lxc_grid_finish_edit_v048
SpreadsheetApp.commit_formula=_lxc_grid_commit_formula_v048
SpreadsheetApp.copy_cell=_lxc_grid_copy_v048
SpreadsheetApp.cut_cell_v048=_lxc_grid_cut_v048
SpreadsheetApp.clear_cell=_lxc_grid_clear_v048
SpreadsheetApp.paste_cell=_lxc_grid_paste_v048
SpreadsheetApp._lxc_zoom_changed_v048=_lxc_zoom_changed_v048
SpreadsheetApp._zoom=_lxc_zoom_v048
SpreadsheetApp._lxc_autosum_v048=_lxc_autosum_v048
SpreadsheetApp.format_cell=_lxc_format_cell_v048
# Keep the original core methods for save/open/new wrappers.
SpreadsheetApp._lxc_original_new_workbook_v048=SpreadsheetApp.new_workbook
SpreadsheetApp._lxc_original_open_file_v048=SpreadsheetApp.open_file
SpreadsheetApp._lxc_original_save_to_v048=SpreadsheetApp.save_to
SpreadsheetApp._lxc_history_push_v045=SpreadsheetApp._lxc_history_push
SpreadsheetApp.new_workbook=_lxc_wrap_new_workbook_v048
SpreadsheetApp.open_file=_lxc_wrap_open_file_v048
SpreadsheetApp.save_to=_lxc_wrap_save_to_v048
SpreadsheetApp.on_exit=_lxc_wrap_on_exit_v048
SpreadsheetApp._lxc_history_push=_lxc_history_push_v048
'''
runtime = helpers + "\n" + assignments
entry=re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:",s)
if not entry: raise SystemExit("Cannot locate main startup guard")
s=s[:entry.start()]+runtime+"\n\n"+s[entry.start():]
p.write_text(s,encoding="utf-8")
print("LXC VIET EXCEL 0.4.8 colorful language flags, command strip, styled grid, ranges, zoom, history and safety prompts installed")
