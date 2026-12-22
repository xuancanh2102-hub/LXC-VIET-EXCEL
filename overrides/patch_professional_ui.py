from pathlib import Path
import re

p = Path("app.py")
s = p.read_text(encoding="utf-8")
s, n = re.subn(r'^APP_VERSION\s*=\s*["\'][^"\']+["\']', 'APP_VERSION = "0.3.15"', s, count=1, flags=re.M)
if n != 1:
    raise SystemExit("Cannot bump app version to 0.3.15")

anchor = '        self.banner.bind("<Configure>",self._paint_banner)\n'
insert = '''        self.banner.bind("<Configure>",self._paint_banner)

        # Excel-style Quick Access Toolbar, kept separate from the LXC brand banner.
        self.quick_access = tk.Frame(self.root, bg="#f4f7fb", height=34,
                                     highlightbackground="#d5e0eb", highlightthickness=1)
        self.quick_access.pack(fill="x", before=self.root.winfo_children()[-1] if self.root.winfo_children() else None)
        tk.Label(self.quick_access, text="Tệp", bg="#f4f7fb", fg="#174a78",
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(12, 7))
        for symbol, label, callback in [
            ("💾", "Lưu", self.save),
            ("↶", "Hoàn tác", lambda: self.root.event_generate("<Control-z>")),
            ("↷", "Làm lại", lambda: self.root.event_generate("<Control-y>")),
        ]:
            tk.Button(self.quick_access, text=f"{symbol} {label}", command=callback,
                      bg="#f4f7fb", fg="#34495e", activebackground="#dceeff",
                      relief="flat", bd=0, font=("Segoe UI", 9), padx=9,
                      pady=3, cursor="hand2").pack(side="left")
        tk.Frame(self.quick_access, bg="#cbd8e5", width=1, height=20).pack(side="left", padx=6)
        tk.Label(self.quick_access, text="LXC VIET EXCEL  |  Workbook",
                 bg="#f4f7fb", fg="#718096", font=("Segoe UI", 9)).pack(side="left", padx=5)
'''
if anchor not in s:
    raise SystemExit("Quick Access insertion anchor missing")
s = s.replace(anchor, insert, 1)

old = 'for name in ["Tệp","Chỉnh sửa","Xem","Chèn","Định dạng","Dữ liệu","Công cụ","Cửa sổ","Trợ giúp"]:'
new = 'for name in ["Tệp","Trang đầu","Chèn","Bố trí trang","Công thức","Dữ liệu","Xem","Trợ giúp"]:'
if old not in s:
    raise SystemExit("Ribbon tab anchor missing")
s = s.replace(old, new, 1)

# Keep existing command callbacks, but expose them under Excel-like tab names.
replacements = [
    ('"Chỉnh sửa":[', '"Trang đầu":['),
    ('"Định dạng":[', '"Bố trí trang":['),
    ('"Xem":[', '"Xem":['),
    ('"Công cụ":[', '"Công thức":['),
    ('"Cửa sổ":[', '"Trợ giúp":['),
    ('"Trợ giúp":[("ⓘ","Giới thiệu",self.about),("⚙","Cài đặt",self.settings_dialog)]', '"Trợ giúp":[("ⓘ","Giới thiệu",self.about),("⚙","Cài đặt",self.settings_dialog)]'),
]
for a, b in replacements:
    if a not in s:
        raise SystemExit("Ribbon group anchor missing: " + a)
    s = s.replace(a, b, 1)

# Add the Excel Name Box caption and make its role explicit.
old = '        self.name_entry=ttk.Entry(self.formula_frame,textvariable=self.cell_var,width=10,font=("Segoe UI",10,"bold"))'
new = '        ttk.Label(self.formula_frame,text="Name Box",font=("Segoe UI",8,"bold")).pack(side="left",padx=(0,5))\n        self.name_entry=ttk.Entry(self.formula_frame,textvariable=self.cell_var,width=11,font=("Segoe UI",10,"bold"))'
if old not in s:
    raise SystemExit("Name Box anchor missing")
s = s.replace(old, new, 1)

# Formula bar caption.
old = '        ttk.Label(self.formula_frame,text="fx",font=("Segoe UI",11,"italic")).pack(side="left",padx=7)'
new = '        ttk.Label(self.formula_frame,text="fx",font=("Segoe UI",11,"italic")).pack(side="left",padx=7)\n        ttk.Label(self.formula_frame,text="Formula",font=("Segoe UI",8,"bold")).pack(side="left",padx=(0,5))'
if old not in s:
    raise SystemExit("Formula caption anchor missing")
s = s.replace(old, new, 1)

p.write_text(s, encoding="utf-8")
print("LXC 0.3.15 Excel-style title/QAT/ribbon/formula-bar patch applied")
