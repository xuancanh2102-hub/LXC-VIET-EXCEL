from pathlib import Path
import re

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_MODERN_VISUAL_REFRESH_052" in s:
    raise SystemExit("Modern visual refresh already applied")

anchor = re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", s)
if not anchor:
    raise SystemExit("Cannot locate app startup guard")
if "class SpreadsheetApp" not in s:
    raise SystemExit("SpreadsheetApp class not found")

runtime = r'''
# LXC_MODERN_VISUAL_REFRESH_052
def _lxc_modern_hover_052(widget, base, hover, fg, active_fg=None):
    def enter(_event=None):
        try: widget.configure(bg=hover, fg=active_fg or fg)
        except Exception: pass
    def leave(_event=None):
        try: widget.configure(bg=base, fg=fg)
        except Exception: pass
    try:
        widget.bind("<Enter>", enter, add="+")
        widget.bind("<Leave>", leave, add="+")
    except Exception: pass

def _lxc_modern_style_widget_052(self, widget):
    import tkinter as tk
    from tkinter import ttk
    try:
        if widget is self.root:
            widget.configure(bg="#f3f6fb")
        elif widget is getattr(self, "quick_access", None):
            widget.configure(bg="#f8fafc", highlightbackground="#dbe4ef")
        elif widget is getattr(self, "banner", None):
            pass
        elif widget is getattr(self, "ribbon", None):
            pass
        elif widget is getattr(self, "formula_frame", None):
            widget.configure(style="LxcFormula.TFrame")
        elif widget is getattr(self, "grid_frame", None):
            widget.configure(style="LxcGrid.TFrame")
        elif widget is getattr(self, "tabs", None):
            widget.configure(bg="#eef3f9")
        elif isinstance(widget, tk.Button):
            text = str(widget.cget("text") or "").replace("\n", " ").strip()
            parent = widget.master
            is_banner = parent is getattr(self, "banner", None)
            is_sidebar = parent is not None and parent is not getattr(self, "root", None) and (
                "side" in str(parent).lower() or parent.cget("bg") in ("#e2effa", "#e2effa")
            )
            if is_banner:
                pass
            elif is_sidebar:
                base, hover, fg = "#f0f6fc", "#dcecff", "#174a78"
                widget.configure(bg=base, fg=fg, activebackground=hover,
                                 activeforeground="#0d3b66", relief="flat", bd=0,
                                 font=("Segoe UI", 9, "bold"), padx=12, pady=9,
                                 cursor="hand2", anchor="w")
                _lxc_modern_hover_052(widget, base, hover, fg)
            elif text in ("💾 Lưu", "＋ Mới", "＋", "Lưu", "Mở", "Tạo mới") or "Xuất" in text:
                base, hover, fg = "#1769aa", "#0e548d", "#ffffff"
                widget.configure(bg=base, fg=fg, activebackground=hover,
                                 activeforeground="#ffffff", relief="flat", bd=0,
                                 font=("Segoe UI", 9, "bold"), padx=12, pady=7,
                                 cursor="hand2")
                _lxc_modern_hover_052(widget, base, hover, fg)
            else:
                base, hover, fg = "#f1f5fa", "#e1edf9", "#244967"
                widget.configure(bg=base, fg=fg, activebackground=hover,
                                 activeforeground="#123d63", relief="flat", bd=0,
                                 font=("Segoe UI", 9), padx=10, pady=7,
                                 cursor="hand2")
                _lxc_modern_hover_052(widget, base, hover, fg)
        elif isinstance(widget, tk.Frame):
            old = str(widget.cget("bg")).lower()
            if old in ("#edf4fb", "#eaf3fb", "#f4f8fc", "#f4f7fb"):
                widget.configure(bg="#f3f6fb")
        elif isinstance(widget, tk.Label):
            old = str(widget.cget("bg")).lower()
            if old in ("#edf4fb", "#eaf3fb", "#f4f8fc", "#f4f7fb"):
                widget.configure(bg="#f3f6fb")
            try:
                widget.configure(font=("Segoe UI", 9))
            except Exception: pass
    except Exception:
        pass
    try:
        for child in widget.winfo_children():
            _lxc_modern_style_widget_052(self, child)
    except Exception:
        pass

def _lxc_modern_build_ui_052(self):
    result = _lxc_modern_original_build_ui_052(self)
    try:
        from tkinter import ttk
        style = ttk.Style(self.root)
        try: style.theme_use("clam")
        except Exception: pass
        style.configure("TNotebook", background="#f3f6fb", borderwidth=0, tabmargins=(5, 5, 5, 0))
        style.configure("TNotebook.Tab", background="#e8eef6", foreground="#35536f",
                        padding=(15, 8), font=("Segoe UI", 9, "bold"))
        style.map("TNotebook.Tab",
                  background=[("selected", "#ffffff"), ("active", "#dcecff")],
                  foreground=[("selected", "#1264a3"), ("active", "#164d78")])
        style.configure("LxcFormula.TFrame", background="#ffffff", relief="flat")
        style.configure("LxcGrid.TFrame", background="#ffffff", relief="flat")
        style.configure("TEntry", padding=(7, 6), fieldbackground="#ffffff",
                        foreground="#172b3d")
        style.configure("Treeview", background="#ffffff", fieldbackground="#ffffff",
                        foreground="#1e293b", rowheight=30, font=("Segoe UI", 10),
                        borderwidth=0)
        style.configure("Treeview.Heading", background="#e8f0f8", foreground="#204e73",
                        font=("Segoe UI", 9, "bold"), padding=(7, 8), relief="flat")
        style.map("Treeview", background=[("selected", "#cfe7ff")],
                  foreground=[("selected", "#103e68")])
        self._lxc_modern_style_widget_052(self, self.root)
        if hasattr(self, "status"):
            try: self.status.configure(background="#eaf0f7", foreground="#49657d",
                                        font=("Segoe UI", 9), padding=(10, 7))
            except Exception: pass
        if hasattr(self, "banner"):
            try: self.banner.configure(height=124)
            except Exception: pass
        if hasattr(self, "root"):
            self.root.title("LXC VIET EXCEL — Bảng tính thông minh")
    except Exception:
        pass
    return result

def _lxc_modern_paint_banner_052(self, event=None):
    _lxc_modern_original_paint_banner_052(self, event)
    try:
        width = max(900, int(event.width) if event is not None else 1440)
        self.banner.create_rectangle(0, 120, width, 124, fill="#35d0b0",
                                     outline="", tags=("lxc_modern_accent",))
        self.banner.tag_lower("lxc_modern_accent")
    except Exception:
        pass

SpreadsheetApp._lxc_modern_style_widget_052 = _lxc_modern_style_widget_052
SpreadsheetApp._lxc_modern_original_build_ui_052 = SpreadsheetApp._build_ui
SpreadsheetApp._build_ui = _lxc_modern_build_ui_052
if hasattr(SpreadsheetApp, "_paint_banner"):
    SpreadsheetApp._lxc_modern_original_paint_banner_052 = SpreadsheetApp._paint_banner
    SpreadsheetApp._paint_banner = _lxc_modern_paint_banner_052
'''
s = s[:anchor.start()] + runtime + "\n\n" + s[anchor.start():]
p.write_text(s, encoding="utf-8")
print("LXC 0.5.2 modern visual refresh installed")
