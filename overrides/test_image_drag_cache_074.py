import unittest
from io import BytesIO
from PIL import Image
from openpyxl.drawing.image import Image as XLImage
import app

class ImageDragCache074Tests(unittest.TestCase):
    def test_embedded_bitmap_is_decoded_once_and_reused(self):
        buffer = BytesIO()
        Image.new("RGBA", (64, 32), (10, 80, 150, 255)).save(buffer, format="PNG")
        image = XLImage(BytesIO(buffer.getvalue()))
        first = app._lxc_image_source_074(image)
        second = app._lxc_image_source_074(image)
        self.assertIs(first, second)
        self.assertEqual(first.size, (64, 32))
        self.assertEqual(first.mode, "RGBA")

    def test_resizing_cached_source_does_not_mutate_original(self):
        buffer = BytesIO()
        Image.new("RGB", (100, 50), (90, 30, 10)).save(buffer, format="PNG")
        image = XLImage(BytesIO(buffer.getvalue()))
        source = app._lxc_image_source_074(image)
        preview = source.resize((50, 25))
        self.assertEqual(preview.size, (50, 25))
        self.assertEqual(source.size, (100, 50))

if __name__ == "__main__":
    unittest.main(verbosity=2)