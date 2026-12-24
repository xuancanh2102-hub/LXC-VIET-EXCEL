import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from PIL import Image
import app

class ImageLocalizationPerformance072Tests(unittest.TestCase):
    def test_bmp_is_normalized_to_png(self):
        with TemporaryDirectory() as td:
            path=Path(td)/"sample.bmp"
            Image.new("RGB",(90,45),(20,80,140)).save(path)
            data,width,height=app._lxc_prepare_image_bytes_072(path)
            self.assertEqual((width,height),(90,45))
            self.assertTrue(data.startswith(b"\x89PNG\r\n\x1a\n"))

    def test_tiff_is_normalized_and_downscaled(self):
        with TemporaryDirectory() as td:
            path=Path(td)/"large.tiff"
            Image.new("RGB",(2400,1200),(30,90,150)).save(path)
            data,width,height=app._lxc_prepare_image_bytes_072(path,1200,900)
            self.assertEqual((width,height),(1200,600))
            self.assertTrue(data.startswith(b"\x89PNG\r\n\x1a\n"))

    def test_language_table_has_vietnamese_english_chinese(self):
        self.assertEqual(app._LXC_UI_TEXT_072["Mở tệp"],("Open File","打开文件"))
        self.assertEqual(app._LXC_UI_TEXT_072["Bố trí trang"],("Page Layout","页面布局"))

    def test_translate_switches_back_to_vietnamese(self):
        app._LXC_UI_LANGUAGE_072="en"
        self.assertEqual(app._lxc_text_triplet_072("Open File"),"Open File")
        app._LXC_UI_LANGUAGE_072="vi"
        self.assertEqual(app._lxc_text_triplet_072("Open File"),"Mở tệp")

    def test_image_renderer_is_single_cached_editor_layer(self):
        self.assertEqual(app.SpreadsheetApp._lxc_grid_draw_v048.__name__,"_lxc_image_draw_059")
        self.assertFalse(hasattr(app.SpreadsheetApp,"_lxc_grid_draw_with_images_v050"))

if __name__=="__main__":
    unittest.main(verbosity=2)
