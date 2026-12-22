from pathlib import Path\nimport re

p = Path("app.py")
s = p.read_text(encoding="utf-8")

def once(old, new, label):
    global s
    if old not in s:
        raise SystemExit(f"Patch anchor missing: {label}")
    s = s.replace(old, new, 1)

def replace_method(name, next_name, body):
    global s
    start = s.index(f"    def {name}(")
    end = s.index(f"    def {next_name}(", start)
    s = s[:start] + body.rstrip() + "\n\n" + s[end:]

version_match = re.subn(r'^APP_VERSION\\s*=\\s*["\\'][^"\\']+["\\']', 'APP_VERSION = "0.3.5"', s, count=1, flags=re.M)
if version_match[1] != 1:
    raise SystemExit("Could not update APP_VERSION")
s = version_match[0]
once('MAX_COLS = 26', 'MAX_COLS = 40', "visible columns")
once('''        self.top=ttk.Frame(self.root,padding=(6,5)); self.top.pack(fill="x")''',
'''        # Match the supplied demo: classic grey desktop chrome and a white sheet.
        style = ttk.Style(self.root)
        try: style.theme_use("clam")
        except tk.TclError: pass
        self.root.configure(bg="#d9d9d9")
        style.configure("TFrame", background="#d9d9d9")
        style.configure("Toolbar.TFrame", background="#d9d9d9")
        style.configure("TLabel", background="#d9d9d9", foreground="#111111", font=("Segoe UI", 9))
        style.configure("TButton", font=("Segoe UI", 9), padding=(9, 5),
                        background="#e5e5e5", foreground="#111111", borderwidth=1)
        style.map("TButton", background=[("active", "#eeeeee"), ("pressed", "#d0d0d0")])
        style.configure("Treeview", background="#ffffff", fieldbackground="#ffffff",
                        foreground="#111111", rowheight=23, font=("Segoe UI", 9),
                        bordercolor="#a8a8a8", borderwidth=1)
        style.configure("Treeview.Heading", background="#d6d6d6", foreground="#111111",
                        font=("Segoe UI", 9, "bold"), padding=(4, 4), relief="raised")
        style.map("Treeview", background=[("selected", "#c8dcf2")],
                  foreground=[("selected", "#111111")])
        style.configure("Horizontal.TScrollbar", background="#d6d6d6")
        style.configure("Vertical.TScrollbar", background="#d6d6d6")
        self.top=ttk.Frame(self.root,style="Toolbar.TFrame",padding=(8,4)); self.top.pack(fill="x")
        # Official LXC logo shared with the Windows executable and installer.
        try:
            logo_root = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
            logo_path = logo_root / "assets" / "lxc-icon.png"
            self._brand_logo = tk.PhotoImage(file=str(logo_path))
            factor = max(1, (self._brand_logo.width() + 47) // 48)
            if factor > 1:
                self._brand_logo = self._brand_logo.subsample(factor, factor)
            ttk.Label(self.top, image=self._brand_logo, background="#d9d9d9").pack(side="left", padx=(0,7))
            ttk.Label(self.top, text="LXC VIET EXCEL", background="#d9d9d9",
                      font=("Segoe UI", 10, "bold")).pack(side="left", padx=(0,10))
        except Exception:
            self._brand_logo = None''',
"demo appearance")

once('''        for key,cmd in [("new",self.new_workbook),("open",self.open_dialog),("save",self.save),
                        ("backup",self.backup),("calc_engine",self.open_in_calc),("calc_open_file",self.open_file_directly_in_calc),("add_sheet",self.add_sheet)]:''',
'''        for key,cmd in [("new",self.new_workbook),("open",self.open_dialog),("save",self.save),
                        ("backup",self.backup),("add_sheet",self.add_sheet),
                        ("rename_sheet",self.rename_sheet),("delete_sheet",self.delete_sheet)]:''',
"demo toolbar")
once('''        self.tree.bind("<<TreeviewSelect>>",self.on_select)
        self.tree.bind("<Double-1>",self.begin_edit)
        self.tree.bind("<Control-c>",self.copy_cell); self.tree.bind("<Control-v>",self.paste_cell)
        self.tree.bind("<Delete>",self.clear_cell)''',
'''        self.tree.bind("<ButtonRelease-1>", self.on_select)
        self.tree.bind("<Double-1>", self.begin_edit)
        self.tree.bind("<F2>", self.begin_edit)
        self.tree.bind("<Return>", self.begin_edit)
        self.tree.bind("<Control-c>", self.copy_cell)
        self.tree.bind("<Control-v>", self.paste_cell)
        self.tree.bind("<Delete>", self.clear_cell)
        self.tree.bind("<BackSpace>", self.clear_cell)
        self.tree.bind("<Up>", lambda e: self.move_selection(-1, 0))
        self.tree.bind("<Down>", lambda e: self.move_selection(1, 0))
        self.tree.bind("<Left>", lambda e: self.move_selection(0, -1))
        self.tree.bind("<Right>", lambda e: self.move_selection(0, 1))''',
"keyboard bindings")

replace_method("on_select", "commit_formula", '''    def on_select(self, event=None):
        if event is not None and getattr(event, "type", None) in (tk.EventType.ButtonPress, tk.EventType.ButtonRelease):
            rowid = self.tree.identify_row(event.y)
            colid = self.tree.identify_column(event.x)
        else:
            sel = self.tree.selection()
            rowid = sel[0] if sel else None
            colid = "#2"
        if not rowid or not colid:
            return
        row = int(rowid)
        col = max(1, min(MAX_COLS, int(colid.replace("#", "")) - 1))
        self.selected_cell = f"{col_name(col)}{row}"
        self.cell_var.set(self.selected_cell)
        self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))

    def begin_edit(self, event=None):
        if self._editor is not None:
            try: self._editor.destroy()
            except tk.TclError: pass
            self._editor = None
        if event is not None and getattr(event, "type", None) in (tk.EventType.ButtonPress, tk.EventType.ButtonRelease):
            rowid = self.tree.identify_row(event.y)
            colid = self.tree.identify_column(event.x)
            if not rowid or not colid or colid == "#1":
                return "break"
            self.selected_cell = f"{col_name(int(colid[1:])-1)}{rowid}"
        cell = self._sheet()[self.selected_cell]
        row, col = cell.row, cell.column
        self.tree.selection_set(str(row))
        self.tree.see(str(row))
        bbox = self.tree.bbox(str(row), f"#{col+1}")
        if not bbox:
            return "break"
        x, y, width, height = bbox
        editor = ttk.Entry(self.tree)
        editor.insert(0, str(cell.value or ""))
        editor.place(x=x, y=y, width=width, height=height)
        editor.select_range(0, "end")
        editor.focus_set()
        self._editor = editor
        editor.bind("<Return>", lambda e: self._finish_cell_edit("down"))
        editor.bind("<Tab>", lambda e: self._finish_cell_edit("right"))
        editor.bind("<Shift-Tab>", lambda e: self._finish_cell_edit("left"))
        editor.bind("<Escape>", lambda e: self._cancel_cell_edit())
        editor.bind("<FocusOut>", lambda e: self._finish_cell_edit(None))
        self.cell_var.set(self.selected_cell)
        self.formula_var.set(str(cell.value or ""))
        return "break"

    def _finish_cell_edit(self, direction=None):
        editor = self._editor
        if editor is None:
            return "break"
        value = editor.get()
        self._editor = None
        try: editor.destroy()
        except tk.TclError: pass
        cell = self._sheet()[self.selected_cell]
        cell.value = value if value != "" else None
        row, col = cell.row, cell.column
        if direction == "down": row = min(MAX_ROWS, row + 1)
        elif direction == "right": col = min(MAX_COLS, col + 1)
        elif direction == "left": col = max(1, col - 1)
        self.selected_cell = f"{col_name(col)}{row}"
        self.render_sheet()
        self._focus_selected_cell()
        return "break"

    def _cancel_cell_edit(self):
        if self._editor is not None:
            try: self._editor.destroy()
            except tk.TclError: pass
            self._editor = None
        self._focus_selected_cell()
        return "break"

    def _focus_selected_cell(self):
        cell = self._sheet()[self.selected_cell]
        row = str(cell.row)
        self.tree.selection_set(row)
        self.tree.see(row)
        self.cell_var.set(self.selected_cell)
        self.formula_var.set(str(cell.value or ""))
        self.tree.focus_set()

    def move_selection(self, row_delta, col_delta):
        cell = self._sheet()[self.selected_cell]
        row = max(1, min(MAX_ROWS, cell.row + row_delta))
        col = max(1, min(MAX_COLS, cell.column + col_delta))
        self.selected_cell = f"{col_name(col)}{row}"
        self._focus_selected_cell()
        return "break"
''')

once('''    def commit_formula(self,event=None):
        if self.wb is None: return
        self._sheet()[self.selected_cell]=self.formula_var.get()
        self.render_sheet()
        self.status.config(text=f"{self.selected_cell}  |  {self.tr('done')}")
        return "break"''',
'''    def commit_formula(self,event=None):
        if self.wb is None: return
        self._sheet()[self.selected_cell].value = self.formula_var.get() or None
        self.render_sheet()
        self._focus_selected_cell()
        self.status.config(text=f"{self.selected_cell}  |  {self.tr('done')}")
        return "break"''',
"formula entry write")

once('''    def clear_cell(self,event=None):
        self._sheet()[self.selected_cell]=None; self.render_sheet()''',
'''    def clear_cell(self,event=None):
        self._sheet()[self.selected_cell].value = None
        self.render_sheet()
        self._focus_selected_cell()
        return "break"''',
"clear cell write")

once('''    def paste_cell(self,event=None):
        try: value=self.root.clipboard_get()
        except Exception: return "break"
        self._sheet()[self.selected_cell]=value; self.render_sheet(); return "break"''',
'''    def paste_cell(self,event=None):
        try:
            value = self.root.clipboard_get()
        except Exception:
            return "break"
        start = self._sheet()[self.selected_cell]
        rows = list(csv.reader(value.splitlines(), delimiter="\t"))
        for r_offset, values in enumerate(rows):
            for c_offset, item in enumerate(values):
                r, c = start.row + r_offset, start.column + c_offset
                if r <= MAX_ROWS and c <= MAX_COLS:
                    self._sheet().cell(r, c).value = item if item != "" else None
        self.render_sheet()
        self._focus_selected_cell()
        return "break"''',
"paste tabular data")


once('''        path=filedialog.asksaveasfilename(defaultextension=".xlsx",
            filetypes=[("Excel Workbook","*.xlsx"),("LXC Viet Excel","*.lxcve"),("CSV","*.csv")])''',
'''        path=filedialog.asksaveasfilename(defaultextension=".xlsx",
            filetypes=[("Excel Workbook","*.xlsx"),("Excel 97-2003 Workbook","*.xls"),
                       ("LXC Viet Excel","*.lxcve"),("CSV","*.csv")])''',
"include XLS in Save As")

p.write_text(s, encoding="utf-8")
print("LXC VIET EXCEL UI/editor patch applied")
