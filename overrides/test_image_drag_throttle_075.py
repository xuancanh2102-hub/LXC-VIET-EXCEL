import unittest
from types import SimpleNamespace
from unittest.mock import Mock
import app

class FakeAfterRoot:
    def __init__(self):
        self.calls=[]
        self.cancelled=[]
    def after(self,delay,callback):
        token=f"after-{len(self.calls)+1}"
        self.calls.append((token,delay,callback))
        return token
    def after_cancel(self,token):
        self.cancelled.append(token)

class ImageDragThrottle075Tests(unittest.TestCase):
    def make_app(self):
        return SimpleNamespace(root=FakeAfterRoot(),_lxc_grid_draw_v048=Mock(),
            _lxc_image_drag_redraw_pending_075=False,_lxc_image_drag_redraw_after_075=None)

    def test_many_motion_events_are_coalesced(self):
        obj=self.make_app()
        for _ in range(25):
            app._lxc_schedule_image_drag_redraw_075(obj)
        self.assertEqual(len(obj.root.calls),1)
        self.assertEqual(obj.root.calls[0][1],40)
        self.assertEqual(obj._lxc_grid_draw_v048.call_count,0)
        obj.root.calls[0][2]()
        self.assertEqual(obj._lxc_grid_draw_v048.call_count,1)
        self.assertFalse(obj._lxc_image_drag_redraw_pending_075)

    def test_release_flushes_final_frame_and_cancels_timer(self):
        obj=self.make_app()
        app._lxc_schedule_image_drag_redraw_075(obj)
        token=obj._lxc_image_drag_redraw_after_075
        app._lxc_flush_image_drag_redraw_075(obj)
        self.assertEqual(obj.root.cancelled,[token])
        self.assertEqual(obj._lxc_grid_draw_v048.call_count,1)
        self.assertFalse(obj._lxc_image_drag_redraw_pending_075)

    def test_flush_without_pending_frame_does_not_redraw(self):
        obj=self.make_app()
        app._lxc_flush_image_drag_redraw_075(obj)
        self.assertEqual(obj._lxc_grid_draw_v048.call_count,0)

if __name__=="__main__":
    unittest.main(verbosity=2)
