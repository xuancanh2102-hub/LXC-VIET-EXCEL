import unittest
from pathlib import Path

class GridlineClarity076Tests(unittest.TestCase):
    def test_gridline_color_is_not_low_contrast(self):
        source=Path("app.py").read_text(encoding="utf-8")
        self.assertIn("LXC_GRIDLINE_CLARITY_076",source)
        self.assertIn('outline="#c6d1dc"',source)
        self.assertNotIn('outline="#dce3ea"',source)

if __name__=="__main__":
    unittest.main()
