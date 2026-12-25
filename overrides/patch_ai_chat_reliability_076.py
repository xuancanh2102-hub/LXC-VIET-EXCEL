from pathlib import Path
import ast
import re

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_AI_CHAT_RELIABILITY_076" in s:
    raise SystemExit("AI chat reliability patch already applied")

old = '''                payload = {
                    "model": "gemini-3.5-flash-lite",
                    "input": system + "\\n\\n" + user_text,
                    "store": False,
                }
                data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
                req = urllib.request.Request(
                    "https://generativelanguage.googleapis.com/v1beta/interactions",
                    data=data,
                    headers={"x-goog-api-key": request_api_key,
                             "Content-Type": "application/json"},
                    method="POST")
                with urllib.request.urlopen(req, timeout=60) as response:
                    result = json.loads(response.read().decode("utf-8"))
                answer = result.get("output_text")
                if not answer:
                    parts = []
                    for step in result.get("steps", []):
                        if step.get("type") == "model_output":
                            parts.extend(x.get("text", "") for x in step.get("content", [])
                                         if x.get("type") == "text")
                    answer = "\\n".join(parts) or "AI không trả về nội dung văn bản."
'''
new = '''                # Use the stable Gemini generateContent REST contract. The
                # previous Interactions endpoint/model pair was not available
                # consistently for ordinary API keys, leaving the chat unusable.
                model = os.environ.get("LXC_GEMINI_MODEL", "gemini-2.5-flash").strip()
                endpoint = ("https://generativelanguage.googleapis.com/v1beta/models/"
                            + model + ":generateContent")
                payload = {
                    "contents": [{"role": "user", "parts": [
                        {"text": system + "\\n\\n" + user_text}
                    ]}],
                    "generationConfig": {"temperature": 0.2},
                }
                data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
                req = urllib.request.Request(
                    endpoint, data=data,
                    headers={"x-goog-api-key": request_api_key,
                             "Content-Type": "application/json"},
                    method="POST")
                with urllib.request.urlopen(req, timeout=90) as response:
                    result = json.loads(response.read().decode("utf-8"))
                parts = []
                for candidate in result.get("candidates", []):
                    for part in candidate.get("content", {}).get("parts", []):
                        if isinstance(part.get("text"), str):
                            parts.append(part["text"])
                answer = "\\n".join(parts).strip()
                if not answer:
                    feedback = result.get("promptFeedback", {})
                    reason = feedback.get("blockReason")
                    answer = ("Yêu cầu bị bộ lọc AI chặn: " + str(reason)
                              if reason else "AI không trả về nội dung văn bản.")
'''
if old not in s:
    raise SystemExit("AI request block not found; refusing unsafe partial edit")
s = s.replace(old, new, 1)

# Add keyboard send shortcut without stealing Enter (Enter remains a newline).
anchor = '''        self._ai_send_button.pack(side="right")
'''
if anchor in s:
    s = s.replace(anchor, anchor + '''        self._ai_prompt.bind("<Control-Return>", lambda event: (self._ai_send(), "break")[1])
''', 1)

# Guard Tk callbacks when the window is closing; a late network response must
# not crash the UI thread after the user exits the app.
s = s.replace(
    '''                self.root.after(0, lambda a=answer: self._ai_result(a, None))
''',
    '''                try:
                    self.root.after(0, lambda a=answer: self._ai_result(a, None))
                except Exception:
                    pass
''', 1)
s = s.replace(
    '''                self.root.after(0, lambda d=detail, c=code:
                    self._ai_result(None, "Lỗi Gemini API (HTTP " + str(c) + "): " + d))
''',
    '''                try:
                    self.root.after(0, lambda d=detail, c=code:
                        self._ai_result(None, "Lỗi Gemini API (HTTP " + str(c) + "): " + d))
                except Exception:
                    pass
''', 1)
s = s.replace(
    '''                self.root.after(0, lambda m=message:
                    self._ai_result(None, "Không kết nối được AI: " + m))
''',
    '''                try:
                    self.root.after(0, lambda m=message:
                        self._ai_result(None, "Không kết nối được AI: " + m))
                except Exception:
                    pass
''', 1)

# A disabled Send button must be restored for every completion path. The existing
# _ai_result owns this transition; make its widget access defensive.
s = s.replace(
    '''        if self._ai_send_button:
            self._ai_send_button.configure(state="normal")
''',
    '''        if self._ai_send_button:
            try:
                if self._ai_send_button.winfo_exists():
                    self._ai_send_button.configure(state="normal")
            except Exception:
                pass
''', 1)

s += "\\n# LXC_AI_CHAT_RELIABILITY_076\\n"
ast.parse(s)
p.write_text(s, encoding="utf-8")
print("AI chat now uses Gemini generateContent, Ctrl+Enter, and safe async UI callbacks.")
