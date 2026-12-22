from pathlib import Path
p = Path("app.py")
s = p.read_text(encoding="utf-8")
s = s.replace("MAX_ROWS = 300\nMAX_COLS = 26", "MAX_ROWS = 300\nMAX_COLS = 40")
old = '''    def _build_ui(self):
        self.top=ttk.Frame(self.root,padding=(6,5)); self.top.pack(fill="x")'''
new = '''    def _build_ui(self):
        # Refined native desktop theme; remains fully offline and compatible with Tk.
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        self.root.configure(bg="#eef2f7")
        style.configure("TFrame", background="#eef2f7")
        style.configure("Toolbar.TFrame", background="#ffffff")
        style.configure("TLabel", background="#eef2f7", foreground="#243247", font=("Segoe UI", 9))
        style.configure("TButton", font=("Segoe UI", 9), padding=(10, 6),
                        background="#ffffff", foreground="#243247", borderwidth=1)
        style.map("TButton", background=[("active", "#e7f4ec"), ("pressed", "#d6ecdf")],
                  foreground=[("active", "#126b3a")])
        style.configure("Treeview", background="#ffffff", fieldbackground="#ffffff",
                        foreground="#1f2937", rowheight=27, font=("Segoe UI", 9),
                        bordercolor="#d8e0e9", borderwidth=1)
        style.configure("Treeview.Heading", background="#e8eef5", foreground="#26364a",
                        font=("Segoe UI", 9, "bold"), padding=(5, 7), relief="flat")
        style.map("Treeview", background=[("selected", "#d9f0e2")],
                  foreground=[("selected", "#14532d")])
        self.top=ttk.Frame(self.root,style="Toolbar.TFrame",padding=(10,8)); self.top.pack(fill="x")'''
if old not in s:
    raise SystemExit("Expected UI function anchor was not found; refusing unsafe patch.")
s = s.replace(old, new, 1)
s = s.replace('self.formula_frame=ttk.Frame(self.root,padding=(6,3))',
              'self.formula_frame=ttk.Frame(self.root,padding=(10,7))', 1)
s = s.replace('self.grid_frame=ttk.Frame(self.root,padding=(6,0))',
              'self.grid_frame=ttk.Frame(self.root,padding=(10,2,10,6))', 1)
s = s.replace('self.status=ttk.Label(self.root,text=self.tr("ready"),anchor="w",relief="sunken")',
              'self.status=ttk.Label(self.root,text=self.tr("ready"),anchor="w",padding=(10,5),relief="flat")', 1)
p.write_text(s, encoding="utf-8")
print("UI theme patch applied")
