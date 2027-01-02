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
            ("A","Màu chữ",lambda:self.format_cell("font_color")),("Σ","Tự tính tổng",lambda:self._lxc_autosum_v048()),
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
# Replace the status/grid packing line emitted by patch_canvas_grid.py.
# That patch intentionally places the grid before the original status label;
# replace the whole generated line so the new status frame owns its label and
# the grid is packed afterwards as the expanding sibling.
lines=s.splitlines(keepends=True)
matches=[i for i,line in enumerate(lines)
    if 'self.grid_frame.pack(fill="both",expand=True,before=self.status)' in line]
if len(matches)!=1:
    raise SystemExit(f"Experience patch anchor missing: generated status/grid pack line (found {len(matches)})")
idx=matches[0]
indent=lines[idx][:len(lines[idx])-len(lines[idx].lstrip())]
lines[idx]=status_block+"\n"
s="".join(lines)

# Vector flag and active/hover helpers required by the compact language selector.
runtime = r'''
def _lxc_draw_flag_v048(canvas, code):
    canvas.delete("all")
    w,h=26,18
    if code == "vi":
        canvas.create_rectangle(0,0,w,h,fill="#da251d",outline="#da251d")
        import math as _math
        pts=[]
        for i in range(10):
            radius=6.2 if i%2==0 else 2.7
            angle=-_math.pi/2+i*_math.pi/5
            pts.extend((13+radius*_math.cos(angle),9+radius*_math.sin(angle)))
        canvas.create_polygon(*pts,fill="#ffdf00",outline="#ffdf00")
    elif code == "zh":
        canvas.create_rectangle(0,0,w,h,fill="#de2910",outline="#de2910")
        canvas.create_text(6,5,text="★",fill="#ffde00",font=("Arial",8,"bold"))
        for x,y in ((13,3),(16,6),(16,10),(13,14)):
            canvas.create_text(x,y,text="★",fill="#ffde00",font=("Arial",4,"bold"))
    else:
        canvas.create_rectangle(0,0,w,h,fill="#21468b",outline="#21468b")
        canvas.create_rectangle(0,7,26,11,fill="#fff",outline="")
        canvas.create_rectangle(11,0,15,18,fill="#fff",outline="")
        canvas.create_rectangle(0,8,26,10,fill="#c8102e",outline="")
        canvas.create_rectangle(12,0,14,18,fill="#c8102e",outline="")

def _lxc_language_hover_v049(self, widget, hovered):
    try:
        code=next(k for k,v in self._lang_controls.items() if v.get("frame") is widget)
        active=str(self.lang_var.get()).lower()
        selected=(code==active)
        widget.itemconfigure(self._lang_controls[code]["shape"],
            fill="#fff0bf" if hovered or selected else "#f3f8ff",
            outline="#e4a900" if hovered or selected else "#c5dced",
            width=1.5 if hovered else 1.2)
    except Exception:
        return

def _lxc_refresh_language_controls_v048(self):
    try:
        width=max(700,int(self.banner.winfo_width()))
        controls=(("vi",104),("en",84),("zh",76))
        gap=8
        x=width-18-sum(w for _,w in controls)-gap*(len(controls)-1)
        active=str(self.lang_var.get()).lower()
        for code,card_width in controls:
            item=self._lang_controls[code]
            self.banner.coords(item["window"],x+card_width/2,58)
            chosen=(code==active)
            self.banner.itemconfigure(item["shape"],fill="#fff0bf" if chosen else "#f3f8ff",
                                      outline="#e4a900" if chosen else "#c5dced")
            x+=card_width+gap
    except Exception:
        return

SpreadsheetApp._lxc_language_hover_v049 = _lxc_language_hover_v049
SpreadsheetApp._lxc_refresh_language_controls_v048 = _lxc_refresh_language_controls_v048

def _lxc_zoom_changed_v048(self, value):
    """Apply one zoom value consistently to cell geometry and rendered text."""
    try:
        zoom=max(70,min(160,int(round(float(value)/5)*5)))
        self._zoom_percent=zoom
        label=getattr(self,"zoom_label",None)
        if label is not None and label.winfo_exists():
            label.configure(text=f"{zoom}%")
        draw=getattr(self,"_lxc_grid_draw_v048",None)
        if callable(draw):
            draw()
        canvas=getattr(self,"grid_canvas",None)
        if canvas is not None and canvas.winfo_exists():
            canvas.update_idletasks()
    except (TypeError,ValueError):
        return

def _lxc_zoom_step_v048(self, direction=0):
    current=max(70,min(160,int(getattr(self,"_zoom_percent",100))))
    if direction==0:
        target=100
    else:
        target=max(70,min(160,current+(10 if direction>0 else -10)))
    slider=getattr(self,"zoom_slider",None)
    if slider is not None and slider.winfo_exists():
        slider.set(target)
    else:
        _lxc_zoom_changed_v048(self,target)
    return target

SpreadsheetApp._lxc_zoom_changed_v048=_lxc_zoom_changed_v048
SpreadsheetApp._zoom=_lxc_zoom_step_v048

def _lxc_autosum_v048(self):
    """Insert an Excel-style SUM formula for the contiguous values above the active cell."""
    import re as _re
    address=str(getattr(self,"selected_cell","A1")).upper()
    match=_re.fullmatch(r"([A-Z]+)([1-9][0-9]*)",address)
    if not match:
        return
    col,row=match.group(1),int(match.group(2))
    if row <= 1:
        self.formula_var.set("=SUM()")
    else:
        self.formula_var.set(f"=SUM({col}1:{col}{row-1})")
    self.formula_entry.focus_set()
    self.formula_entry.icursor("end")

SpreadsheetApp._lxc_autosum_v048 = _lxc_autosum_v048
'''

main_guard = s.rfind('if __name__ == "__main__":')
if main_guard < 0:
    main_guard = s.rfind("if __name__ == '__main__':")
if main_guard < 0:
    raise SystemExit("Main guard anchor missing; refusing to append runtime after application startup")
s = s[:main_guard] + runtime + "\n\n" + s[main_guard:]
p.write_text(s, encoding="utf-8")