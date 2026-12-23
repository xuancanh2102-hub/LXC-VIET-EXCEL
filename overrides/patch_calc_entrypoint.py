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

path.write_text(source, encoding="utf-8")
print("Calc engine entry points exposed in File menu and Ribbon.")
