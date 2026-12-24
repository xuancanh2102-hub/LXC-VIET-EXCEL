from pathlib import Path
import re

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_COLLAPSIBLE_WORKSPACE_053" in s:
    raise SystemExit("Collapsible workspace patch already applied")

anchor = re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", s)
if not anchor:
    raise SystemExit("Cannot locate application startup guard")
if "class SpreadsheetApp" not in s:
    raise SystemExit("SpreadsheetApp class missing")

runtime = r'''
# LXC_COLLAPSIBLE_WORKSPACE_053
def _lxc_workspace_cancel_after_053(self, event=None):
    if event is not None and event.widget is not self.root:
        return
    pending = getattr(self, "_lxc_workspace_after_id_053", None)
    if pending is not None:
        try:
            self.root.after_cancel(pending)
        except Exception:
            pass
        self._lxc_workspace_after_id_053 = None
def _lxc_workspace_set_ribbon_053(self, visible=None):
    bar = getattr(self, "command_bar", None)
    if bar is None or not bar.winfo_exists():
        return
    current = bool(getattr(self, "_lxc_ribbon_expanded_053", False))
    expanded = (not current) if visible is None else bool(visible)
    self._lxc_ribbon_expanded_053 = expanded
    if expanded:
        bar.pack(fill="x", after=self.ribbon)
    else:
        bar.pack_forget()
    button = getattr(self, "_lxc_ribbon_toggle_053", None)
    if button is not None and button.winfo_exists():
        button.configure(text=("⌃ Thu gọn công cụ" if expanded else "⌄ Hiện công cụ"))
    try:
        self.root.update_idletasks()
        self._lxc_grid_draw()
    except Exception:
        pass

def _lxc_workspace_set_sidebar_053(self, visible=None):
    side = getattr(self, "_lxc_sidebar_053", None)
    if side is None or not side.winfo_exists():
        return
    current = bool(getattr(self, "_lxc_sidebar_visible_053", False))
    shown = (not current) if visible is None else bool(visible)
    self._lxc_sidebar_visible_053 = shown
    if shown:
        side.pack(side="left", fill="y", before=self.ribbon.master)
    else:
        side.pack_forget()
    button = getattr(self, "_lxc_sidebar_toggle_053", None)
    if button is not None and button.winfo_exists():
        button.configure(text=("☰ Ẩn danh mục" if shown else "☰ Danh mục"))
    try:
        self.root.update_idletasks()
        self._lxc_grid_draw()
    except Exception:
        pass

def _lxc_workspace_set_quick_access_053(self, visible=None):
    bar = getattr(self, "quick_access", None)
    if bar is None or not bar.winfo_exists():
        return
    current = bool(getattr(self, "_lxc_quick_access_visible_053", False))
    shown = (not current) if visible is None else bool(visible)
    self._lxc_quick_access_visible_053 = shown
    if shown:
        bar.pack(fill="x", after=self.banner)
    else:
        bar.pack_forget()
    button = getattr(self, "_lxc_quick_toggle_053", None)
    if button is not None and button.winfo_exists():
        button.configure(text=("⚡ Ẩn tác vụ nhanh" if shown else "⚡ Tác vụ nhanh"))

def _lxc_workspace_build_ui_053(self):
    result = self._lxc_workspace_original_build_ui_053()
    import tkinter as tk
    try:
        # Locate the left navigation rail created by the base UI.
        body = self.ribbon.master.master
        children = list(body.winfo_children())
        side = next((w for w in children if w is not self.ribbon.master), None)
        self._lxc_sidebar_053 = side
        self._lxc_sidebar_visible_053 = False
        if side is not None:
            side.pack_forget()

        # Compact controls remain visible while the large command strip is hidden.
        controls = tk.Frame(self.ribbon.master, bg="#f4f7fb",
                            highlightbackground="#dbe4ed", highlightthickness=1)
        controls.pack(fill="x", before=self.ribbon, pady=(0, 2))
        self._lxc_view_controls_053 = controls

        self._lxc_sidebar_toggle_053 = tk.Button(
            controls, text="☰ Danh mục", command=self._lxc_workspace_toggle_sidebar_053,
            bg="#edf4fb", fg="#244967", activebackground="#dcecff",
            relief="flat", bd=0, font=("Segoe UI", 9, "bold"),
            padx=10, pady=5, cursor="hand2")
        self._lxc_sidebar_toggle_053.pack(side="left", padx=3, pady=2)

        self._lxc_ribbon_toggle_053 = tk.Button(
            controls, text="⌄ Hiện công cụ", command=self._lxc_workspace_toggle_ribbon_053,
            bg="#edf4fb", fg="#244967", activebackground="#dcecff",
            relief="flat", bd=0, font=("Segoe UI", 9, "bold"),
            padx=10, pady=5, cursor="hand2")
        self._lxc_ribbon_toggle_053.pack(side="left", padx=3, pady=2)

        if getattr(self, "quick_access", None) is not None:
            self._lxc_quick_toggle_053 = tk.Button(
                controls, text="⚡ Ẩn tác vụ nhanh",
                command=self._lxc_workspace_toggle_quick_access_053,
                bg="#edf4fb", fg="#244967", activebackground="#dcecff",
                relief="flat", bd=0, font=("Segoe UI", 9),
                padx=10, pady=5, cursor="hand2")
            self._lxc_quick_toggle_053.pack(side="left", padx=3, pady=2)
            # Keep Quick Access visible by default, matching the supplied Excel layout.
            # The toggle remains available; hiding it is always reversible.
            self.quick_access.pack(fill="x", after=self.banner)
            self._lxc_quick_access_visible_053 = True

        # Start with the full command strip visible, like a spreadsheet app.
        # The user can collapse it explicitly; do not hide formatting tools at startup.
        self._lxc_ribbon_pinned_053 = True
        self._lxc_workspace_set_ribbon_053(True)
        self.ribbon.bind("<<NotebookTabChanged>>",
                         lambda event: self._lxc_workspace_set_ribbon_053(True)
                         if not getattr(self, "_lxc_ribbon_pinned_053", False) else None,
                         add="+")
        self.root.bind("<F10>", lambda event: self._lxc_workspace_toggle_ribbon_053())
        self.root.bind("<Control-F1>", lambda event: self._lxc_workspace_set_ribbon_053(False))
        self.root.bind("<F11>", lambda event: self._lxc_workspace_toggle_sidebar_053())
        # Re-assert expanded mode after Tk has completed first layout.
        self._lxc_workspace_after_id_053 = self.root.after(
            250, lambda: self._lxc_workspace_set_ribbon_053(True))
        self.root.bind("<Destroy>",
            lambda event, owner=self: _lxc_workspace_cancel_after_053(owner, event),
            add="+")
        # Preserve the established LXC blue/green brand banner and logo proportions.
        # Gain worksheet space from the compact navigation rail, not by shrinking branding.
        try:
            self.banner.configure(height=116)
            self.banner.bind("<Configure>", self._paint_banner, add="+")
        except Exception:
            pass
        self.root.update_idletasks()
    except Exception as exc:
        # Do not prevent workbook startup if an optional layout adjustment fails.
        try:
            self.status.configure(text=f"Sẵn sàng | Bố cục mặc định ({exc})")
        except Exception:
            pass
    return result

SpreadsheetApp._lxc_workspace_original_build_ui_053 = SpreadsheetApp._build_ui
SpreadsheetApp._build_ui = _lxc_workspace_build_ui_053
SpreadsheetApp._lxc_workspace_set_ribbon_053 = _lxc_workspace_set_ribbon_053
SpreadsheetApp._lxc_workspace_set_sidebar_053 = _lxc_workspace_set_sidebar_053
SpreadsheetApp._lxc_workspace_set_quick_access_053 = _lxc_workspace_set_quick_access_053
SpreadsheetApp._lxc_workspace_toggle_ribbon_053 = lambda self: self._lxc_workspace_set_ribbon_053()
SpreadsheetApp._lxc_workspace_toggle_sidebar_053 = lambda self: self._lxc_workspace_set_sidebar_053()
SpreadsheetApp._lxc_workspace_toggle_quick_access_053 = lambda self: self._lxc_workspace_set_quick_access_053()
'''
s = s[:anchor.start()] + runtime + "\n\n" + s[anchor.start():]
p.write_text(s, encoding="utf-8")
print("LXC compact worksheet-first workspace installed")
