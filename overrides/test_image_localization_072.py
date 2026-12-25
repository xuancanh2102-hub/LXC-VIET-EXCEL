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
        # Conditional formatting decorates the image renderer in the final patch order.
        self.assertEqual(app.SpreadsheetApp._lxc_original_cf_grid_draw_062.__name__,"_lxc_image_draw_076")
        self.assertEqual(app.SpreadsheetApp._lxc_grid_draw_v048.__name__,"_lxc_cf_grid_draw_062")
        self.assertFalse(hasattr(app.SpreadsheetApp,"_lxc_grid_draw_with_images_v050"))


class FakeWidget:
    def __init__(self, text="", children=None, kind="Button"):
        self.text=text
        self.children=children or []
        self.kind=kind
        self._title=""
    def winfo_children(self):
        return self.children
    def winfo_class(self):
        return self.kind
    def cget(self,key):
        if key=="text":
            return self.text
        raise KeyError(key)
    def configure(self,**kwargs):
        if "text" in kwargs:
            self.text=kwargs["text"]
    def title(self,value):
        self._title=value

class WidgetTreeLocalizationTests(unittest.TestCase):
    def test_nested_controls_switch_vi_en_zh_and_back(self):
        button=FakeWidget("Mở tệp")
        ribbon=FakeWidget("Tệp",children=[button],kind="Frame")
        root=FakeWidget(children=[ribbon],kind="Tk")
        app._lxc_translate_widget_tree_072(root,"en")
        self.assertEqual(button.text,"Open File")
        app._lxc_translate_widget_tree_072(root,"zh")
        self.assertEqual(button.text,"打开文件")
        app._lxc_translate_widget_tree_072(root,"vi")
        self.assertEqual(button.text,"Mở tệp")

class FakeTreeview(FakeWidget):
    def __init__(self, columns, headings):
        super().__init__(kind="Treeview")
        self._columns=columns
        self._headings=dict(headings)
    def __getitem__(self,key):
        if key=="columns": return self._columns
        raise KeyError(key)
    def heading(self,column,option=None,**kwargs):
        if kwargs:
            self._headings[column]=kwargs.get("text",self._headings.get(column,""))
        return self._headings.get(column,"")

class TreeviewHeadingLocalizationTests(unittest.TestCase):
    def test_column_headings_switch_vi_en_zh_and_back(self):
        tree=FakeTreeview(("name",),{"name":"Tệp"})
        app._lxc_translate_widget_tree_072(tree,"en")
        self.assertEqual(tree.heading("name","text"),"File")
        app._lxc_translate_widget_tree_072(tree,"zh")
        self.assertEqual(tree.heading("name","text"),"文件")
        app._lxc_translate_widget_tree_072(tree,"vi")
        self.assertEqual(tree.heading("name","text"),"Tệp")
if __name__=="__main__":
    unittest.main(verbosity=2)
