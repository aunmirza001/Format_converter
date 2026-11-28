import queue
import math
import unittest

from format_converter.ui.drag_gesture import (
    CtrlDragHook,
    _rounded_wedge_points,
    _WM_LBUTTONDOWN,
    _WM_LBUTTONUP,
    _WM_MOUSEMOVE,
)


class CtrlDragGestureTests(unittest.TestCase):
    def test_wheel_segments_have_rounded_annular_geometry(self) -> None:
        points = _rounded_wedge_points(130, 130, 48, 118, -87, -33, 6)
        radii = [math.hypot(x - 130, y - 130) for x, y in points]

        self.assertGreater(len(points), 20)
        self.assertGreaterEqual(min(radii), 47)
        self.assertLessEqual(max(radii), 119)

    def test_ctrl_can_be_pressed_before_or_during_the_drag(self) -> None:
        hook = CtrlDragHook()

        hook._process_mouse_event(_WM_LBUTTONDOWN, 10, 10, False)
        hook._process_mouse_event(_WM_MOUSEMOVE, 20, 10, False)
        hook._process_mouse_event(_WM_MOUSEMOVE, 20, 10, True)
        hook._process_mouse_event(_WM_MOUSEMOVE, 30, 10, True)
        hook._process_mouse_event(_WM_LBUTTONUP, 30, 10, True)

        events = []
        while True:
            try:
                events.append(hook.events.get_nowait()[0])
            except queue.Empty:
                break
        self.assertEqual(events, ["press", "cancel", "start", "move", "release"])

    def test_drag_without_ctrl_does_not_open_wheel(self) -> None:
        hook = CtrlDragHook()

        hook._process_mouse_event(_WM_LBUTTONDOWN, 10, 10, False)
        hook._process_mouse_event(_WM_MOUSEMOVE, 30, 10, False)
        hook._process_mouse_event(_WM_LBUTTONUP, 30, 10, False)

        events = []
        while True:
            try:
                events.append(hook.events.get_nowait()[0])
            except queue.Empty:
                break
        self.assertEqual(events, ["press", "cancel", "click_release"])

    def test_hold_opens_wheel_and_releases_with_selected_position(self) -> None:
        hook = CtrlDragHook()

        hook._process_mouse_event(_WM_LBUTTONDOWN, 10, 10, False)
        self.assertTrue(hook.activate_hold())
        hook._process_mouse_event(_WM_MOUSEMOVE, 80, 80, False)
        hook._process_mouse_event(_WM_LBUTTONUP, 80, 80, False)

        events = []
        while True:
            try:
                events.append(hook.events.get_nowait()[0])
            except queue.Empty:
                break
        self.assertEqual(events, ["press", "move", "hold_release"])


if __name__ == "__main__":
    unittest.main()
