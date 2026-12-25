from pathlib import Path
import ast

p=Path("app.py")
s=p.read_text(encoding="utf-8")
if "LXC_AI_CONVERSATION_077" in s:
    raise SystemExit("AI conversation patch already applied")

anchor='        request_mode = mode\n'
if anchor not in s:
    raise SystemExit("AI request mode anchor missing")
s=s.replace(anchor,anchor+'''        if not hasattr(self, "_ai_conversations_077"):
            self._ai_conversations_077 = {"spreadsheet": [], "cad": []}
        request_history = list(self._ai_conversations_077.get(request_mode, []))[-20:]
''',1)

worker=s.find("        def worker():")
start=s.find("                payload = {",worker)
end=s.find("                data = json.dumps(payload",start)
if worker<0 or start<0 or end<0:
    raise SystemExit("Could not locate Gemini request payload boundaries")
payload='''                payload = {
                    "systemInstruction": {"parts": [{"text": system}]},
                    "contents": request_history + [{"role": "user", "parts": [
                        {"text": user_text}
                    ]}],
                    "generationConfig": {"temperature": 0.2},
                }
'''
s=s[:start]+payload+s[end:]

old='''                self.root.after(0, lambda a=answer: self._ai_result(a, None))
'''
new='''                self.root.after(0, lambda a=answer, m=request_mode, q=prompt:
                    self._ai_result(a, None, m, q))
'''
if old not in s:
    raise SystemExit("AI success callback anchor missing")
s=s.replace(old,new,1)

old='    def _ai_result(self, answer, error):\n'
new='    def _ai_result(self, answer, error, history_mode=None, history_prompt=None):\n'
if old not in s:
    raise SystemExit("AI result method signature missing")
s=s.replace(old,new,1)

old='''            self._ai_append("LXC AI", answer)
'''
new='''            self._ai_append("LXC AI", answer)
            if history_mode and history_prompt is not None:
                history = self._ai_conversations_077.setdefault(history_mode, [])
                history.extend([
                    {"role": "user", "parts": [{"text": history_prompt}]},
                    {"role": "model", "parts": [{"text": answer}]},
                ])
                self._ai_conversations_077[history_mode] = history[-20:]
'''
if old not in s:
    raise SystemExit("AI result success append anchor missing")
s=s.replace(old,new,1)

anchor='        self._ai_send_button.pack(side="right")\n'
if anchor not in s:
    raise SystemExit("AI send button anchor missing")
s=s.replace(anchor,anchor+'''        ttk.Button(controls, text="Chat mới",
                   command=self._ai_new_chat).pack(side="left", padx=(6, 0))
''',1)

anchor='    def _ai_append(self, speaker, message):\n'
method='''    def _ai_new_chat(self):
        mode = getattr(self, "_ai_mode", "spreadsheet")
        if hasattr(self, "_ai_conversations_077"):
            self._ai_conversations_077[mode] = []
        if self._ai_log is not None and self._ai_log.winfo_exists():
            self._ai_log.configure(state="normal")
            self._ai_log.delete("1.0", "end")
            self._ai_log.configure(state="disabled")
        self._ai_append("LXC AI", "Đã tạo cuộc trò chuyện mới. Nội dung cũ không được gửi trong lượt tiếp theo.")

'''
if anchor not in s:
    raise SystemExit("AI append method anchor missing")
s=s.replace(anchor,method+anchor,1)

s += "\n# LXC_AI_CONVERSATION_077\n"
ast.parse(s)
p.write_text(s,encoding="utf-8")
print("AI chat now preserves up to 10 user/assistant turns per mode and supports New Chat.")
