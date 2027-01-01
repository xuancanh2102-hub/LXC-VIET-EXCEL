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

    def test_drag_resize_handle_changes_dimensions(self):
        self.insert()
        self.o.grid_canvas=SimpleNamespace(canvasx=lambda x:x,canvasy=lambda y:y)
        self.o._lxc_grid_metrics_v048=lambda:(80,24,44,28)
        event=SimpleNamespace(x=0,y=0)
        app._lxc_image_press_059(self.o,event,0,"resize","se")
        app._lxc_image_drag_059(self.o,SimpleNamespace(x=60,y=30))
        im=self.o._sheet()._images[0]
        self.assertEqual((im.width,im.height),(180,90))
        app._lxc_image_release_059(self.o,event)
        self.assertTrue(self.o._dirty)

    def test_resize_west_handle_moves_left_anchor(self):
        self.insert()
        self.o.grid_canvas=SimpleNamespace(canvasx=lambda x:x,canvasy=lambda y:y)
        self.o._lxc_grid_metrics_v048=lambda:(80,24,44,28)
        app._lxc_image_press_059(self.o,SimpleNamespace(x=0,y=0),0,"resize","w")
        app._lxc_image_drag_059(self.o,SimpleNamespace(x=-80,y=0))
        im=self.o._sheet()._images[0]
        self.assertEqual((im.width,im.height),(200,100))
        self.assertEqual(app._lxc_image_anchor_059(im),(1,0))
        app._lxc_image_release_059(self.o,SimpleNamespace(x=-80,y=0))

    def test_resize_north_handle_moves_top_anchor(self):
        self.insert()
        self.o.grid_canvas=SimpleNamespace(canvasx=lambda x:x,canvasy=lambda y:y)
        self.o._lxc_grid_metrics_v048=lambda:(80,24,44,28)
        app._lxc_image_press_059(self.o,SimpleNamespace(x=0,y=0),0,"resize","n")
        app._lxc_image_drag_059(self.o,SimpleNamespace(x=0,y=-24))
        im=self.o._sheet()._images[0]
        self.assertEqual((im.width,im.height),(168,84))
        self.assertEqual(app._lxc_image_anchor_059(im),(0,1))
        app._lxc_image_release_059(self.o,SimpleNamespace(x=0,y=-24))

    def test_resize_east_handle_keeps_left_anchor(self):
        self.insert()
        self.o.grid_canvas=SimpleNamespace(canvasx=lambda x:x,canvasy=lambda y:y)
        self.o._lxc_grid_metrics_v048=lambda:(80,24,44,28)
        app._lxc_image_press_059(self.o,SimpleNamespace(x=0,y=0),0,"resize","e")
        app._lxc_image_drag_059(self.o,SimpleNamespace(x=80,y=0))
        self.assertEqual(app._lxc_image_anchor_059(self.o._sheet()._images[0]),(1,1))
        app._lxc_image_release_059(self.o,SimpleNamespace(x=80,y=0))

    def test_resize_south_handle_keeps_top_anchor(self):
        self.insert()
        self.o.grid_canvas=SimpleNamespace(canvasx=lambda x:x,canvasy=lambda y:y)
        self.o._lxc_grid_metrics_v048=lambda:(80,24,44,28)
        app._lxc_image_press_059(self.o,SimpleNamespace(x=0,y=0),0,"resize","s")
        app._lxc_image_drag_059(self.o,SimpleNamespace(x=0,y=24))
        self.assertEqual(app._lxc_image_anchor_059(self.o._sheet()._images[0]),(1,1))
        app._lxc_image_release_059(self.o,SimpleNamespace(x=0,y=24))

    def test_drag_moves_image_by_grid_cells(self):
        self.insert()
        self.o.grid_canvas=SimpleNamespace(canvasx=lambda x:x,canvasy=lambda y:y)
        self.o._lxc_grid_metrics_v048=lambda:(80,24,44,28)
        app._lxc_image_press_059(self.o,SimpleNamespace(x=0,y=0),0,"move")
        app._lxc_image_drag_059(self.o,SimpleNamespace(x=80,y=48))
        self.assertEqual(app._lxc_image_anchor_059(self.o._sheet()._images[0]),(3,2))
        app._lxc_image_release_059(self.o,SimpleNamespace(x=80,y=48))
        self.assertTrue(self.o._dirty)

    def test_drag_moves_exact_cells_at_200_percent_zoom(self):
        self.insert()
        self.o._zoom_percent=200
        self.o.grid_canvas=SimpleNamespace(canvasx=lambda x:x,canvasy=lambda y:y)
        # Grid metrics are already zoom-scaled: 160x48 at 200%.
        self.o._lxc_grid_metrics_v048=lambda:(160,48,44,28)
        app._lxc_image_press_059(self.o,SimpleNamespace(x=0,y=0),0,"move")
        # One column and two rows at the current canvas zoom.
        app._lxc_image_drag_059(self.o,SimpleNamespace(x=160,y=96))
        self.assertEqual(app._lxc_image_anchor_059(self.o._sheet()._images[0]),(3,2))
        app._lxc_image_release_059(self.o,SimpleNamespace(x=160,y=96))
        self.assertTrue(self.o._dirty)

    def test_drag_moves_exact_cells_at_75_percent_zoom(self):
        self.insert()
        self.o._zoom_percent=75
        self.o.grid_canvas=SimpleNamespace(canvasx=lambda x:x,canvasy=lambda y:y)
        # Grid metrics are already zoom-scaled: 60x18 at 75%.
        self.o._lxc_grid_metrics_v048=lambda:(60,18,44,28)
        app._lxc_image_press_059(self.o,SimpleNamespace(x=0,y=0),0,"move")
        # One column and two rows at the current canvas zoom.
        app._lxc_image_drag_059(self.o,SimpleNamespace(x=60,y=36))
        self.assertEqual(app._lxc_image_anchor_059(self.o._sheet()._images[0]),(3,2))
        app._lxc_image_release_059(self.o,SimpleNamespace(x=60,y=36))
        self.assertTrue(self.o._dirty)

    def test_drag_uses_variable_row_and_column_boundaries(self):
        self.insert()
        self.o.grid_canvas=SimpleNamespace(canvasx=lambda x:x,canvasy=lambda y:y)
        self.o._lxc_grid_metrics_v048=lambda:(80,24,44,28)
        # Custom column widths: column 1=80px, column 2=140px, column 3=60px.
        col_left={1:44,2:124,3:264,4:324}
        row_top={1:28,2:52,3:100,4:124}
        self.o._lxc_grid_col_x_v050=lambda _self,col:col_left.get(col,324+(col-4)*80)
        self.o._lxc_grid_row_y_v050=lambda _self,row:row_top.get(row,124+(row-4)*24)
        self.o._lxc_grid_find_col_v050=lambda _self,x: next(
            (col for col in range(1,5) if self.o._lxc_grid_col_x_v050(self.o,col)<=x<self.o._lxc_grid_col_x_v050(self.o,col+1)),4)
        self.o._lxc_grid_find_row_v050=lambda _self,y: next(
            (row for row in range(1,5) if self.o._lxc_grid_row_y_v050(self.o,row)<=y<self.o._lxc_grid_row_y_v050(self.o,row+1)),4)
        app._lxc_image_press_059(self.o,SimpleNamespace(x=0,y=0),0,"move")
        # Move from B2 to C3 using actual custom widths/heights, not default 80x24.
        app._lxc_image_drag_059(self.o,SimpleNamespace(x=140,y=48))
        self.assertEqual(app._lxc_image_anchor_059(self.o._sheet()._images[0]),(2,2))
        app._lxc_image_release_059(self.o,SimpleNamespace(x=140,y=48))

    def test_xlsx_roundtrip_keeps_size_and_anchor(self):
        self.insert(); app._lxc_image_resize_059(self.o,240,120,False)
        app._lxc_image_set_anchor_059(self.o._sheet()._images[0],5,4)
        path=Path(self.tmp.name)/"roundtrip.xlsx"; self.o.wb.save(path)
        loaded=load_workbook(path); im=loaded.active._images[0]
        self.assertEqual(app._lxc_image_size_059(im),(240,120))
        self.assertEqual(app._lxc_image_anchor_059(im),(5,4))

    def test_reopen_uses_displayed_size_not_embedded_bitmap_size(self):
        self.insert(); app._lxc_image_resize_059(self.o,240,120,False)
        path=Path(self.tmp.name)/"display_size.xlsx"; self.o.wb.save(path)
        loaded=load_workbook(path); im=loaded.active._images[0]
        self.assertEqual(app._lxc_image_size_059(im),(240,120))
        self.assertEqual((im.width,im.height),(120,60))

if __name__=="__main__":unittest.main()
