from pathlib import Path
import re
path = Path("app.py")
source = path.read_text(encoding="utf-8")
if "import lxc_updater" not in source:
    future_anchor = "from __future__ import annotations\n"
    if future_anchor in source:
        source = source.replace(future_anchor, future_anchor + "import lxc_updater\n", 1)
    else:
        source = "import lxc_updater\n" + source
if "def check_for_updates(self, silent=False):" in source:
    print("In-app updater already integrated.")
    raise SystemExit(0)
anchor = "    def on_exit(self"
if anchor not in source:
    raise SystemExit("Updater integration anchor missing: on_exit method.")
methods = r'''
    def check_for_updates(self, silent=False):
        """Check stable releases without blocking the Tk event loop."""
        if getattr(self, "_lxc_update_check_running", False): return
        self._lxc_update_check_running = True
        if not silent:
            try: self.status.config(text="Đang kiểm tra bản cập nhật…")
            except Exception: pass
        def worker():
            try:
                import lxc_updater
                release, error = lxc_updater.get_latest_release(APP_VERSION), None
            except Exception as exc: release, error = None, str(exc)
            try: self.root.after(0, lambda: self._lxc_update_check_finished(release, error, silent))
            except Exception: pass
        import threading
        threading.Thread(target=worker, name="LXCUpdateCheck", daemon=True).start()

    def _lxc_update_check_finished(self, release, error, silent=False):
        self._lxc_update_check_running = False
        if error:
            if not silent: messagebox.showwarning("Cập nhật LXC", f"Không thể kiểm tra cập nhật.\n{error}", parent=self.root)
            return
        if not release:
            if not silent: messagebox.showinfo("Cập nhật LXC", "Hiện chưa có bản cập nhật ổn định nào được phát hành. Bạn vẫn có thể sử dụng phiên bản hiện tại.", parent=self.root)
            return
        notes = (release.get("body") or "").strip()
        preview = notes[:1400] + ("…" if len(notes) > 1400 else "")
        if messagebox.askyesno("Có phiên bản mới",
            f"Đã có LXC VIET EXCEL {release['version']}.\n\n{preview}\n\nTải bộ cài và cập nhật ngay?", parent=self.root):
            self._lxc_download_update(release)

    def _lxc_download_update(self, release):
        import os, threading
        from pathlib import Path
        window = tk.Toplevel(self.root); window.title("Cập nhật LXC VIET EXCEL")
        window.transient(self.root); window.resizable(False, False); window.geometry("430x130")
        ttk.Label(window, text=f"Đang tải phiên bản {release['version']}…", padding=(16,14)).pack(fill="x")
        bar = ttk.Progressbar(window, mode="determinate", maximum=100, length=380)
        bar.pack(padx=18, pady=4)
        detail = ttk.Label(window, text="Đang kết nối GitHub Releases…"); detail.pack(pady=(4,10))
        def progress(received, total):
            percent = min(100, int(received * 100 / total)) if total else 0
            def update_ui():
                if window.winfo_exists():
                    bar["value"] = percent
                    detail.config(text=f"Đã tải {received/1048576:.1f} MB" +
                        (f" / {total/1048576:.1f} MB" if total else ""))
            try: self.root.after(0, update_ui)
            except Exception: pass
        def worker():
            try:
                import lxc_updater
                folder = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "LXC VIET EXCEL" / "Updates"
                installer = lxc_updater.download_release(release, folder, progress=progress)
                import sys
                backup = lxc_updater.backup_installation(
                    Path(sys.executable).resolve().parent, folder / "Backups", keep=2)
                error = None
            except Exception as exc: installer, backup, error = None, None, str(exc)
            def finish():
                if window.winfo_exists(): window.destroy()
                if error:
                    messagebox.showerror("Cập nhật thất bại", error, parent=self.root); return
                if messagebox.askyesno("Sẵn sàng cài đặt",
                    "Bộ cài đã tải xuống và SHA-256 đã được xác minh.\n"
                    f"Đã sao lưu chương trình tại:\n{backup}\n\n"
                    "Các workbook ở thư mục riêng được giữ nguyên. Lưu công việc đang mở; "
                    "LXC sẽ đóng để cài bản mới.\n\nMở trình cài đặt ngay?",
                    parent=self.root):
                    try:
                        os.startfile(str(installer))
                        self.on_exit()
                    except Exception as exc:
                        messagebox.showerror("Không thể chạy bộ cài", str(exc), parent=self.root)
            try: self.root.after(0, finish)
            except Exception: pass
        threading.Thread(target=worker, name="LXCUpdateDownload", daemon=True).start()

'''
source = source.replace(anchor, methods + anchor, 1)
menu_anchor = '        self.help_menu.delete(0,"end")'
if menu_anchor not in source: menu_anchor = '        self.help_menu.delete(0, "end")'
if menu_anchor not in source: raise SystemExit("Updater menu anchor missing: help_menu.delete.")
source = source.replace(menu_anchor, menu_anchor + '\n        self.help_menu.add_command(label="Kiểm tra cập nhật…", command=self.check_for_updates)', 1)
source, version_count = re.subn(r'(?m)^APP_VERSION\s*=.*$', 'APP_VERSION = "0.5.8"', source, count=1)
if version_count != 1:
    raise SystemExit("Could not set APP_VERSION to 0.5.8.")

startup_runtime = r"""
# LXC updater: check stable releases quietly after the main window settles.
_lxc_updater_original_init_071 = SpreadsheetApp.__init__
def _lxc_updater_init_071(self, *args, **kwargs):
    _lxc_updater_original_init_071(self, *args, **kwargs)
    try:
        self.root.after(12000, lambda: self.check_for_updates(silent=True))
    except Exception:
        pass
SpreadsheetApp.__init__ = _lxc_updater_init_071
"""
main_guard = re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", source)
if main_guard and "LXC updater: check stable releases quietly" not in source:
    source = source[:main_guard.start()] + startup_runtime + "\n" + source[main_guard.start():]

path.write_text(source, encoding="utf-8")
print("LXC in-app updater integrated: Help menu, background check/download, SHA-256 verification; APP_VERSION 0.5.8.")
