import unittest
from pathlib import Path

class AIConversation077Tests(unittest.TestCase):
    def test_multiturn_payload_and_history(self):
        source=Path("app.py").read_text(encoding="utf-8")
        self.assertIn("LXC_AI_CONVERSATION_077",source)
        self.assertIn('"systemInstruction"',source)
        self.assertIn("request_history + ",source)
        self.assertIn('"role": "model"',source)
        self.assertIn("_ai_conversations_077",source)

    def test_new_chat_control_exists(self):
        source=Path("app.py").read_text(encoding="utf-8")
        self.assertIn('text="Chat mới"',source)
        self.assertIn("def _ai_new_chat(self):",source)

if __name__=="__main__":
    unittest.main()
