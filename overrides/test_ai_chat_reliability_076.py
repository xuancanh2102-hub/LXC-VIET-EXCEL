import unittest
from pathlib import Path

class AIChatReliabilityTests(unittest.TestCase):
    def test_runtime_uses_generate_content_not_interactions(self):
        source=Path("app.py").read_text(encoding="utf-8")
        self.assertIn("LXC_AI_CHAT_RELIABILITY_076",source)
        self.assertIn(":generateContent",source)
        self.assertIn('"candidates"',source)
        self.assertNotIn("v1beta/interactions",source)

    def test_chat_has_keyboard_send_shortcut(self):
        source=Path("app.py").read_text(encoding="utf-8")
        self.assertIn('<Control-Return>',source)

if __name__=="__main__":
    unittest.main()
