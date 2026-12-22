from pathlib import Path

p = Path("app.py")
s = p.read_text(encoding="utf-8")

def once(old, new, label):
    global s
    if old not in s:
        raise SystemExit(f"AI patch anchor missing: {label}")
    s = s.replace(old, new, 1)

once(
    "import csv, json, os, re, shutil, tempfile, zipfile, datetime, subprocess, sys, time\nfrom decimal import Decimal, InvalidOperation",
    "import csv, json, os, re, shutil, tempfile, zipfile, datetime, subprocess, sys, time, threading, urllib.request, urllib.error\nfrom decimal import Decimal, InvalidOperation",
    "network and threading imports",
)
once(
    "        self._calc_poll_id=None\n        self._build_menu()",
    """        self._calc_poll_id=None
        self.ai_api_key=None
        self.ai_data_consent=False
        self._ai_window=None
        self._ai_log=None
        self._ai_prompt=None
        self._ai_send_button=None
        self._build_menu()""",
    "AI state",
)
once(
    '        self.lang_var=tk.StringVar(value="VI")',
    '        ttk.Button(self.top, text="AI trợ lý", command=self.open_ai_assistant).pack(side="right", padx=(8, 4))\n        self.lang_var=tk.StringVar(value="VI")',
    "AI toolbar button",
)
methods = r'''    def open_ai_assistant(self):
        if self._ai_window is not None and self._ai_window.winfo_exists():
            self._ai_window.deiconify()
            self._ai_window.lift()
            return
        win = tk.Toplevel(self.root)
        self._ai_window = win
        win.title("LXC AI Assistant")
        win.geometry("540x580")
        win.transient(self.root)
        head = ttk.Frame(win, padding=8)
        head.pack(fill="x")
        ttk.Label(head, text="Trợ lý AI — hỏi về ô đang chọn, công thức và dữ liệu",
                  wraplength=500).pack(anchor="w")
        self._ai_log = tk.Text(win, wrap="word", height=20, state="disabled",
                               font=("Segoe UI", 10))
        self._ai_log.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        entry_frame = ttk.Frame(win, padding=8)
        entry_frame.pack(fill="x")
        self._ai_prompt = tk.Text(entry_frame, height=4, wrap="word",
                                  font=("Segoe UI", 10))
        self._ai_prompt.pack(fill="x", expand=True)
        controls = ttk.Frame(win, padding=(8, 0, 8, 8))
        controls.pack(fill="x")
        ttk.Button(controls, text="Thiết lập API key",
                   command=self._ai_set_key).pack(side="left")
        self._ai_send_button = ttk.Button(controls, text="Gửi câu hỏi",
                                          command=self._ai_send)
        self._ai_send_button.pack(side="right")
        win.protocol("WM_DELETE_WINDOW", win.withdraw)
        self._ai_append("LXC AI",
            "Tôi có thể phân tích công thức và dữ liệu của trang tính hiện tại. "
            "Cần Internet và OpenAI API key; bảng tính vẫn hoạt động offline khi không kết nối.")

    def _ai_append(self, speaker, message):
        if self._ai_log is None:
            return
        self._ai_log.configure(state="normal")
        self._ai_log.insert("end", f"\n{speaker}:\n{message}\n")
        self._ai_log.see("end")
        self._ai_log.configure(state="disabled")

    def _ai_set_key(self):
        key = simpledialog.askstring(
            "Thiết lập AI",
            "Nhập OpenAI API key (chỉ lưu trong phiên chạy này):",
            show="*", parent=self._ai_window)
        if key and key.strip():
            self.ai_api_key = key.strip()
            self._ai_append("LXC AI",
                "Đã nhận API key cho phiên hiện tại. Key không được ghi vào tệp bảng tính hay lưu xuống đĩa.")

    def _ai_context(self):
        ws = self._sheet()
        cell = self.selected_cell
        selected = ws[cell]
        rows = []
        max_row = min(max(ws.max_row, 1), 40)
        max_col = min(max(ws.max_column, 1), 12)
        for row in ws.iter_rows(min_row=1, max_row=max_row,
                                min_col=1, max_col=max_col):
            values = [c.value for c in row]
            if any(v is not None for v in values):
                rows.append(values)
        return {
            "file": Path(self.path).name if self.path else "Chưa lưu",
            "sheet": self.current_sheet,
            "selected_cell": cell,
            "selected_value": selected.value,
            "selected_display": self._display_value(selected.value),
            "sample_data_max_40_rows_12_columns": rows,
        }

    def _ai_send(self):
        if not self.ai_api_key:
            self._ai_set_key()
        if not self.ai_api_key:
            return
        prompt = self._ai_prompt.get("1.0", "end").strip() if self._ai_prompt else ""
        if not prompt:
            return
        if not self.ai_data_consent:
            approved = messagebox.askyesno(
                "Chia sẻ dữ liệu với AI",
                "Khi gửi câu hỏi, LXC sẽ gửi nội dung tối đa 40 dòng × 12 cột "
                "của trang tính hiện tại cùng ô đang chọn đến OpenAI để phân tích. "
                "Không gửi nếu bảng có dữ liệu mật. Bạn đồng ý chứ?",
                parent=self._ai_window)
            if not approved:
                return
            self.ai_data_consent = True
        context = self._ai_context()
        self._ai_prompt.delete("1.0", "end")
        self._ai_append("Bạn", prompt)
        self._ai_append("LXC AI", "Đang phân tích…")
        if self._ai_send_button:
            self._ai_send_button.configure(state="disabled")

        def worker():
            try:
                system = (
                    "Bạn là trợ lý chuyên gia bảng tính trong LXC VIET EXCEL. "
                    "Trả lời bằng tiếng Việt, ngắn gọn, chỉ rõ ô/công thức gây lỗi nếu có. "
                    "Phân biệt điều đã xác minh và điều suy đoán. Đề xuất từng bước sửa, "
                    "không tuyên bố đã sửa dữ liệu. Nếu thiếu dữ liệu, hỏi lại đúng một câu."
                )
                payload = {
                    "model": "gpt-4o-mini",
                    "messages": [
                        {"role": "system", "content": system},
                        {"role": "user", "content":
                         "Ngữ cảnh bảng tính (JSON):\n" +
                         json.dumps(context, ensure_ascii=False, default=str) +
                         "\n\nCâu hỏi: " + prompt},
                    ],
                    "temperature": 0.2,
                }
                data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
                req = urllib.request.Request(
                    "https://api.openai.com/v1/chat/completions",
                    data=data,
                    headers={"Authorization": "Bearer " + self.ai_api_key,
                             "Content-Type": "application/json"},
                    method="POST")
                with urllib.request.urlopen(req, timeout=45) as response:
                    result = json.loads(response.read().decode("utf-8"))
                answer = result["choices"][0]["message"]["content"]
                self.root.after(0, lambda a=answer: self._ai_result(a, None))
            except urllib.error.HTTPError as e:
                detail = e.read().decode("utf-8", errors="replace")[:1200]
                code = e.code
                self.root.after(0, lambda d=detail, c=code:
                    self._ai_result(None, "Lỗi API (HTTP " + str(c) + "): " + d))
            except Exception as e:
                message = str(e)
                self.root.after(0, lambda m=message:
                    self._ai_result(None, "Không kết nối được AI: " + m))

        threading.Thread(target=worker, daemon=True).start()

    def _ai_result(self, answer, error):
        if self._ai_window is None or not self._ai_window.winfo_exists():
            return
        if error:
            self._ai_append("LXC AI", error)
        else:
            self._ai_append("LXC AI", answer)
        if self._ai_send_button:
            self._ai_send_button.configure(state="normal")

'''
once(
    "    def tr(self,k): return LANG[self.lang].get(k,k)",
    methods + "    def tr(self,k): return LANG[self.lang].get(k,k)",
    "AI assistant methods",
)
p.write_text(s, encoding="utf-8")
print("LXC AI assistant patch applied")
