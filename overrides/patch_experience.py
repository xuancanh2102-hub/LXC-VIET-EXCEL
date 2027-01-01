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

status_block = '''        self.status_frame=tk.Frame(main,bg="#f3f7fb",highlightbackground="#d6e1eb",highlightthickness=1)
        self.status=ttk.Label(self.status_frame,text="Sẵn sàng",anchor="w",padding=(9,5))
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
        # Pack the status bar as a real bottom sibling before the expanding grid.
        # Do not use pack(before=grid_frame): Tk rejects an existing but unpacked sibling.
        self.status_frame.pack(side="bottom",fill="x")
        self.grid_frame.pack(fill="both",expand=True)'''
# Replace the previous status block when present. Some source revisions do not
# contain that block yet; in that case insert it immediately before the single
# expanding grid pack call generated by the canvas-grid patch.
start=s.find('        # Keep the status bar in a fixed bottom overlay')
if start < 0:
    start=s.find('        # Pack the status bar as a real bottom sibling')
if start >= 0:
    end=s.find("'''",start)
    if end < 0:
        raise SystemExit("Cannot locate end of _build_ui replacement string")
    s=s[:start]+status_block+s[end:]
else:
    grid_anchor='        self.grid_frame.pack(fill="both",expand=True)'
    if grid_anchor not in s:
        raise SystemExit("Experience patch anchor missing: worksheet grid pack")
    if "self.status_frame=tk.Frame(main" in s:
        raise SystemExit("Status frame exists but its layout anchor is unknown")
    s=s.replace(grid_anchor,status_block,1)

p.write_text(s, encoding="utf-8")
