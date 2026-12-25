import unittest
from pathlib import Path

class ImageInteraction076Tests(unittest.TestCase):
    def test_canvas_fallback_is_installed(self):
        source=Path("app.py").read_text(encoding="utf-8")
        self.assertIn("LXC_IMAGE_INTERACTION_076",source)
        self.assertIn("_lxc_image_canvas_press_076",source)
        self.assertIn("_lxc_image_canvas_motion_076",source)
        self.assertIn("_lxc_install_image_canvas_interaction_076",source)

if __name__=="__main__":
    unittest.main()
