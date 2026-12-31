from pathlib import Path

path = Path("app.py")
source = path.read_text(encoding="utf-8")


def replace_once(old: str, new: str, label: str) -> None:
    global source
    if old not in source:
        raise SystemExit(f"Calc entry-point patch anchor missing: {label}")
    source = source.replace(old, new, 1)


# The full Calc engine already exists in app.py, but no visible menu or Ribbon
# command calls it. Expose both the embedded and direct-open paths.
replace_once(
    '        self.help_menu.delete(0,"end")\n',
    '''        self.file_menu.add_separator()
        self.file_menu.add_command(label=self.tr("calc_engine"), command=self.open_in_calc)
        self.file_menu.add_command(label=self.tr("calc_open_file"), command=self.open_file_directly_in_calc)
        self.help_menu.delete(0,"end")
''',
    "file menu Calc actions",
)

replace_once(
    '''        groups["Tệp"].extend([
            ("↗","Lưu thành",self.save_as),("▣","Sao lưu",self.backup),("↧","Khôi phục",self.restore_dialog)])
''',
    '''        groups["Tệp"].extend([
            ("↗","Lưu thành",self.save_as),("▣","Sao lưu",self.backup),("↧","Khôi phục",self.restore_dialog)])
        groups["Tệp"].extend([
            ("▦","Calc tích hợp trong LXC",self.open_in_calc),
            ("↗","Mở tệp trực tiếp bằng Calc",self.open_file_directly_in_calc)])
''',
    "File Ribbon Calc actions",
)

replace_once(
    '''            "CAD AI":"CAD AI","AutoCAD 2007":"AutoCAD 2007","Trợ lý AI":"AI assistant"},
''',
    '''            "CAD AI":"CAD AI","AutoCAD 2007":"AutoCAD 2007","Trợ lý AI":"AI assistant",
            "Calc tích hợp trong LXC":"Embed Calc in LXC",
            "Mở tệp trực tiếp bằng Calc":"Open file directly in Calc"},
''',
    "English Ribbon translations",
)

replace_once(
    '''            "AutoCAD 2007":"AutoCAD 2007","Trợ lý AI":"AI 助手"}
''',
    '''            "AutoCAD 2007":"AutoCAD 2007","Trợ lý AI":"AI 助手",
            "Calc tích hợp trong LXC":"在 LXC 中嵌入 Calc",
            "Mở tệp trực tiếp bằng Calc":"直接用 Calc 打开文件"}
''',
    "Chinese Ribbon translations",
)


# Restore the native LXC grid using sibling widgets as pack anchors.
# self.status is a Label child of status_frame, not a sibling of the
# formula/grid/tabs widgets; using it as before= raises TclError on return
# from embedded Calc and can leave the workbook UI hidden.
for old, new, label in [
    ('self.formula_frame.pack(fill="x", before=self.status)',
     'self.formula_frame.pack(fill="x", before=self.status_frame)', "formula frame"),
    ('self.grid_frame.pack(fill="both", expand=True, before=self.status)',
     'self.grid_frame.pack(fill="both", expand=True, before=self.status_frame)', "grid frame"),
    ('self.tabs.pack(fill="x", side="bottom", before=self.status)',
     'self.tabs.pack(fill="x", side="bottom", before=self.status_frame)', "sheet tabs"),
]:
    if old not in source:
        raise SystemExit(f"Calc restore layout anchor missing: {label}")
    source = source.replace(old, new, 1)

# The Calc host is also a child of main. Anchor it to the sibling status_frame,
# not to the nested status Label, to avoid TclError when opening Calc.
replace_once(
    'self.calc_host.pack(fill="both", expand=True, before=self.status)',
    'self.calc_host.pack(fill="both", expand=True, before=self.status_frame)',
    "Calc host sibling pack anchor",
)

path.write_text(source, encoding="utf-8")
print("Calc engine entry points exposed in File menu and Ribbon.")
