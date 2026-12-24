import unittest
from types import SimpleNamespace
from unittest.mock import Mock
from tempfile import TemporaryDirectory
from pathlib import Path
from PIL import Image
from openpyxl import Workbook,load_workbook
import app

class ImageEditorTests(unittest.TestCase):
    def setUp(self):
        self.tmp=TemporaryDirectory(); self.addCleanup(self.tmp.cleanup)
        self.img=Path(self.tmp.name)/"test.png"; Image.new("RGB",(120,60),(200,30,30)).save(self.img)
        self.o=SimpleNamespace(wb=Workbook(),current_sheet="Sheet",selected_cell="B2",_dirty=False,
          _lxc_selected_image_059=None,_lxc_image_keep_ratio_059=True,_lxc_history_push=Mock(),
          _lxc_grid_draw_v048=Mock(),status=SimpleNamespace(config=Mock()),root=None)
        self.o._sheet=lambda:self.o.wb.active
    def insert(self):
        self.assertTrue(app._lxc_add_image_v050(self.o,str(self.img)))
        self.o._lxc_selected_image_059=0
    def test_insert_and_anchor(self):
        self.insert(); self.assertEqual(app._lxc_image_anchor_059(self.o._sheet()._images[0]),(1,1))
    def test_resize_keep_ratio(self):
        self.insert(); self.assertTrue(app._lxc_image_resize_059(self.o,240,900,True))
        self.assertEqual((self.o._sheet()._images[0].width,self.o._sheet()._images[0].height),(240,120))
    def test_resize_free_ratio(self):
        self.insert(); self.assertTrue(app._lxc_image_resize_059(self.o,200,100,False))
        self.assertEqual((self.o._sheet()._images[0].width,self.o._sheet()._images[0].height),(200,100))
    def test_move_anchor(self):
        self.insert(); app._lxc_image_set_anchor_059(self.o._sheet()._images[0],4,3)
        self.assertEqual(app._lxc_image_anchor_059(self.o._sheet()._images[0]),(4,3))
    def test_delete_selected(self):
        self.insert(); self.assertTrue(app._lxc_image_delete_059(self.o))
        self.assertEqual(len(self.o._sheet()._images),0)
    def test_xlsx_roundtrip_keeps_size_and_anchor(self):
        self.insert(); app._lxc_image_resize_059(self.o,240,120,False)
        app._lxc_image_set_anchor_059(self.o._sheet()._images[0],5,4)
        path=Path(self.tmp.name)/"roundtrip.xlsx"; self.o.wb.save(path)
        loaded=load_workbook(path); im=loaded.active._images[0]
        self.assertEqual((im.width,im.height),(240,120))
        self.assertEqual(app._lxc_image_anchor_059(im),(5,4))

if __name__=="__main__":unittest.main()
