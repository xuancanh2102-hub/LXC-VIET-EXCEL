from pathlib import Path
import ast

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
new = '''                # Stable Gemini generateContent REST contract; default to the current Flash-Lite model for new projects.
                model = os.environ.get("LXC_GEMINI_MODEL", "gemini-3.5-flash-lite").strip()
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
                    reason = result.get("promptFeedback", {}).get("blockReason")
                    answer = ("Yêu cầu bị bộ lọc AI chặn: " + str(reason)
                              if reason else "AI không trả về nội dung văn bản.")
'''
if old not in s:
    raise SystemExit("AI request block not found; refusing unsafe partial edit")
s = s.replace(old, new, 1)

anchor = '        self._ai_send_button.pack(side="right")\n'
if anchor in s:
    s = s.replace(anchor, anchor + '        self._ai_prompt.bind("<Control-Return>", lambda event: (self._ai_send(), "break")[1])\n', 1)

s += "\n# LXC_AI_CHAT_RELIABILITY_076\n"
ast.parse(s)
p.write_text(s, encoding="utf-8")
print("AI chat switched to Gemini generateContent with Ctrl+Enter.")
