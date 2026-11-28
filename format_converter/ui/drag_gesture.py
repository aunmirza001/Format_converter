import ctypes
import logging
import math
import queue
import sys
import time
from ctypes import wintypes
from typing import Callable

import tkinter as tk
from tkinter import messagebox
from tkinterdnd2 import DND_FILES

from ..formats import FORMATS
from .format_wheel import format_at


if sys.platform != "win32":
    raise RuntimeError("The Ctrl+drag feature currently requires Windows.")


_LRESULT = ctypes.c_ssize_t
_ULONG_PTR = ctypes.c_ulonglong if ctypes.sizeof(ctypes.c_void_p) == 8 else ctypes.c_ulong
_WH_MOUSE_LL = 14
_HC_ACTION = 0
_WM_MOUSEMOVE = 0x0200
_WM_LBUTTONDOWN = 0x0201
_WM_LBUTTONUP = 0x0202
_VK_CONTROL = 0x11
_SM_XVIRTUALSCREEN = 76
_SM_YVIRTUALSCREEN = 77
_SM_CXVIRTUALSCREEN = 78
_SM_CYVIRTUALSCREEN = 79
_TRANSPARENT = "#ff00ff"


def _blend_color(start: str, end: str, amount: float) -> str:
    start_rgb = tuple(int(start[index:index + 2], 16) for index in (1, 3, 5))
    end_rgb = tuple(int(end[index:index + 2], 16) for index in (1, 3, 5))
    channels = (
        round(first + (last - first) * amount)
        for first, last in zip(start_rgb, end_rgb)
    )
    return "#" + "".join(f"{channel:02x}" for channel in channels)


def _rounded_wedge_points(
    cx: float,
    cy: float,
    inner_radius: float,
    outer_radius: float,
    start_angle: float,
    end_angle: float,
    corner_radius: float,
) -> list[tuple[float, float]]:
    def point(radius: float, angle: float) -> tuple[float, float]:
        radians = math.radians(angle)
        return cx + math.cos(radians) * radius, cy - math.sin(radians) * radius

    def curve(
        start: tuple[float, float],
        control: tuple[float, float],
        end: tuple[float, float],
    ) -> list[tuple[float, float]]:
        return [
            (
                (1 - t) ** 2 * start[0] + 2 * (1 - t) * t * control[0] + t**2 * end[0],
                (1 - t) ** 2 * start[1] + 2 * (1 - t) * t * control[1] + t**2 * end[1],
            )
            for t in (0.25, 0.5, 0.75, 1.0)
        ]

    def arc(radius: float, first: float, last: float) -> list[tuple[float, float]]:
        steps = max(2, math.ceil(abs(last - first) / 8))
        return [point(radius, first + (last - first) * step / steps)
                for step in range(1, steps + 1)]

    rounding = min(corner_radius, (outer_radius - inner_radius) / 3)
    outer_offset = math.degrees(rounding / outer_radius)
    inner_offset = math.degrees(rounding / inner_radius)
    points = [point(outer_radius, start_angle + outer_offset)]
    points.extend(arc(outer_radius, start_angle + outer_offset, end_angle - outer_offset))
    points.extend(
        curve(
            point(outer_radius, end_angle - outer_offset),
            point(outer_radius, end_angle),
            point(outer_radius - rounding, end_angle),
        )
    )
    points.append(point(inner_radius + rounding, end_angle))
    points.extend(
        curve(
            point(inner_radius + rounding, end_angle),
            point(inner_radius, end_angle),
            point(inner_radius, end_angle - inner_offset),
        )
    )
    points.extend(
        arc(inner_radius, end_angle - inner_offset, start_angle + inner_offset)
    )
    points.extend(
        curve(
            point(inner_radius, start_angle + inner_offset),
            point(inner_radius, start_angle),
            point(inner_radius + rounding, start_angle),
        )
    )
    points.append(point(outer_radius - rounding, start_angle))
    points.extend(
        curve(
            point(outer_radius - rounding, start_angle),
            point(outer_radius, start_angle),
            point(outer_radius, start_angle + outer_offset),
        )
    )
    return points


class _Point(ctypes.Structure):
    _fields_ = [("x", wintypes.LONG), ("y", wintypes.LONG)]


class _MouseHookData(ctypes.Structure):
    _fields_ = [
        ("pt", _Point),
        ("mouseData", wintypes.DWORD),
        ("flags", wintypes.DWORD),
        ("time", wintypes.DWORD),
        ("dwExtraInfo", _ULONG_PTR),
    ]


_HOOK_PROC = ctypes.WINFUNCTYPE(
    _LRESULT, ctypes.c_int, wintypes.WPARAM, wintypes.LPARAM
)


class CtrlDragHook:
    def __init__(self) -> None:
        self.events: queue.SimpleQueue[tuple[str, int, int]] = queue.SimpleQueue()
        self._hook = None
        self._down_point: tuple[int, int] | None = None
        self._started = False
        self._hold_active = False
        self._moved_without_ctrl = False
        self._callback = _HOOK_PROC(self._handle_event)

    def activate_hold(self) -> bool:
        if self._down_point is None or self._started or self._moved_without_ctrl:
            return False
        self._hold_active = True
        return True

    def start(self) -> None:
        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32
        kernel32.GetModuleHandleW.argtypes = [wintypes.LPCWSTR]
        kernel32.GetModuleHandleW.restype = wintypes.HMODULE
        user32.SetWindowsHookExW.argtypes = [
            ctypes.c_int,
            _HOOK_PROC,
            wintypes.HINSTANCE,
            wintypes.DWORD,
        ]
        user32.SetWindowsHookExW.restype = wintypes.HANDLE
        user32.CallNextHookEx.argtypes = [
            wintypes.HANDLE,
            ctypes.c_int,
            wintypes.WPARAM,
            wintypes.LPARAM,
        ]
        user32.CallNextHookEx.restype = _LRESULT
        user32.UnhookWindowsHookEx.argtypes = [wintypes.HANDLE]
        user32.UnhookWindowsHookEx.restype = wintypes.BOOL
        self._hook = user32.SetWindowsHookExW(
            _WH_MOUSE_LL,
            self._callback,
            kernel32.GetModuleHandleW(None),
            0,
        )
        if not self._hook:
            raise ctypes.WinError()

    def stop(self) -> None:
        if self._hook:
            ctypes.windll.user32.UnhookWindowsHookEx(self._hook)
            self._hook = None

    def _handle_event(self, code: int, message: int, data: int) -> int:
        if code == _HC_ACTION:
            mouse = ctypes.cast(data, ctypes.POINTER(_MouseHookData)).contents
            x, y = mouse.pt.x, mouse.pt.y
            ctrl_down = bool(
                ctypes.windll.user32.GetAsyncKeyState(_VK_CONTROL) & 0x8000
            )
            self._process_mouse_event(message, x, y, ctrl_down)

        return ctypes.windll.user32.CallNextHookEx(self._hook, code, message, data)

    def _process_mouse_event(
        self, message: int, x: int, y: int, ctrl_down: bool
    ) -> None:
        if message == _WM_LBUTTONDOWN:
            self._down_point = (x, y)
            self._started = False
            self._hold_active = False
            self._moved_without_ctrl = False
            self.events.put(("press", x, y))
            logging.info("Left-button press detected; Ctrl down: %s.", ctrl_down)
        elif message == _WM_MOUSEMOVE and self._down_point is not None:
            dx = x - self._down_point[0]
            dy = y - self._down_point[1]
            if self._hold_active:
                self.events.put(("move", x, y))
            elif not self._started and dx * dx + dy * dy >= 64 and ctrl_down:
                self._started = True
                logging.info("Ctrl+drag threshold crossed.")
                self.events.put(("start", x, y))
            elif self._started and ctrl_down:
                self.events.put(("move", x, y))
            elif self._started:
                self.events.put(("cancel", x, y))
                self._down_point = None
                self._started = False
            elif dx * dx + dy * dy >= 64 and not self._moved_without_ctrl:
                self.events.put(("cancel", x, y))
                self._moved_without_ctrl = True
        elif message == _WM_LBUTTONUP and self._down_point is not None:
            if self._started:
                self.events.put(("release", x, y))
            elif self._hold_active:
                self.events.put(("hold_release", x, y))
            else:
                self.events.put(("click_release", x, y))
            self._down_point = None
            self._started = False
            self._hold_active = False
            self._moved_without_ctrl = False

class DragFormatOverlay:
    def __init__(
        self,
        root: tk.Tk,
        on_drop: Callable[[list[str], str | None], None],
    ) -> None:
        self.root = root
        self.on_drop = on_drop
        self.window = tk.Toplevel(root)
        self.window.withdraw()
        self.window.overrideredirect(True)
        self.window.attributes("-topmost", True)
        self.window.attributes("-transparentcolor", _TRANSPARENT)
        self.window.attributes("-alpha", 0.9)
        self.canvas = tk.Canvas(
            self.window,
            background=_TRANSPARENT,
            highlightthickness=0,
            bd=0,
        )
        self.canvas.pack(fill=tk.BOTH, expand=True)
        self.window.drop_target_register(DND_FILES)
        self.window.dnd_bind("<<Drop>>", self._handle_drop)
        self.window.bind("<Escape>", lambda _event: self.hide())
        self.window.bind("<Map>", lambda _event: self.window.attributes("-topmost", True))

        user32 = ctypes.windll.user32
        self.screen_x = user32.GetSystemMetrics(_SM_XVIRTUALSCREEN)
        self.screen_y = user32.GetSystemMetrics(_SM_YVIRTUALSCREEN)
        self.screen_width = user32.GetSystemMetrics(_SM_CXVIRTUALSCREEN)
        self.screen_height = user32.GetSystemMetrics(_SM_CYVIRTUALSCREEN)
        self.radius = 180
        self.inner_radius = 60
        self.size = self.radius * 2 + 32
        self.center = (self.radius + 16, self.radius + 16)
        self.wheel_center = (0, 0)
        self.formats = list(FORMATS)
        self.file_count = 1
        self.selected_format: str | None = None
        self._hide_after_id: str | None = None
        self._animation_id: str | None = None
        self._animation_started_at = 0.0
        self._animation_duration = 0.16
        self._animation_progress = 1.0
        self._hover_animation_id: str | None = None
        self._hover_started_at = 0.0
        self._hover_duration = 0.24
        self._hover_from: dict[str, float] = {}
        self._hover_to: dict[str, float] = {}
        self._hover_levels = {name: 0.0 for name in self.formats}

    def show(self, x: int, y: int) -> None:
        if self._hide_after_id:
            self.root.after_cancel(self._hide_after_id)
            self._hide_after_id = None
        if self._animation_id:
            self.root.after_cancel(self._animation_id)

        left = min(max(x - self.size // 2, self.screen_x),
                   self.screen_x + self.screen_width - self.size)
        top = min(max(y - self.size // 2, self.screen_y),
                  self.screen_y + self.screen_height - self.size)
        self.wheel_center = (left + self.center[0], top + self.center[1])
        self.window.geometry(f"{self.size}x{self.size}{left:+d}{top:+d}")
        self._animation_started_at = time.perf_counter()
        self._animation_progress = 0.0
        self.window.deiconify()
        self.window.lift()
        self._draw()
        self._animation_id = self.root.after(16, self._animate_open)

    def update_pointer(self, x: int, y: int) -> None:
        selected_format = self._format_at(x, y)
        if selected_format == self.selected_format:
            return
        if self._hover_animation_id:
            self.root.after_cancel(self._hover_animation_id)
            self._hover_animation_id = None
        self._hover_from = self._current_hover_levels()
        self.selected_format = selected_format
        self._hover_to = {
            name: 1.0 if name == selected_format else 0.0
            for name in self.formats
        }
        self._hover_started_at = time.perf_counter()
        self._hover_levels = dict(self._hover_from)
        self._draw()
        if self._hover_from != self._hover_to:
            self._hover_animation_id = self.root.after(16, self._animate_hover)

    def set_formats(self, formats: list[str], file_count: int = 1) -> None:
        self.formats = list(formats)
        self.file_count = file_count
        if self.selected_format not in self.formats:
            self.selected_format = None
        if self._hover_animation_id:
            self.root.after_cancel(self._hover_animation_id)
            self._hover_animation_id = None
        self._hover_levels = {name: 0.0 for name in self.formats}
        self._hover_from = dict(self._hover_levels)
        self._hover_to = dict(self._hover_levels)
        self._draw()

    def hide_after_release(self) -> None:
        if self._hide_after_id:
            self.root.after_cancel(self._hide_after_id)
        self._hide_after_id = self.root.after(900, self.hide)

    def hide(self) -> None:
        if self._hide_after_id:
            self.root.after_cancel(self._hide_after_id)
            self._hide_after_id = None
        if self._animation_id:
            self.root.after_cancel(self._animation_id)
            self._animation_id = None
        if self._hover_animation_id:
            self.root.after_cancel(self._hover_animation_id)
            self._hover_animation_id = None
        self.window.withdraw()
        self.selected_format = None
        self._animation_progress = 1.0
        self._hover_levels = {name: 0.0 for name in self.formats}
        self._hover_from = dict(self._hover_levels)
        self._hover_to = dict(self._hover_levels)

    def _format_at(self, x: int, y: int) -> str | None:
        dx = x - self.wheel_center[0]
        dy = y - self.wheel_center[1]
        return format_at(dx, dy, self.inner_radius, self.radius, self.formats)

    def _animate_open(self) -> None:
        progress = min(
            (time.perf_counter() - self._animation_started_at)
            / self._animation_duration,
            1.0,
        )
        self._animation_progress = 1 - (1 - progress) ** 3
        self._draw()
        if progress < 1:
            self._animation_id = self.root.after(16, self._animate_open)
        else:
            self._animation_id = None

    def _current_hover_levels(self) -> dict[str, float]:
        if not self._hover_from or not self._hover_to:
            return dict(self._hover_levels)
        progress = min(
            (time.perf_counter() - self._hover_started_at) / self._hover_duration,
            1.0,
        )
        eased = 1 - (1 - progress) ** 3
        return {
            name: self._hover_from.get(name, 0.0)
            + (self._hover_to.get(name, 0.0) - self._hover_from.get(name, 0.0))
            * eased
            for name in self.formats
        }

    def _animate_hover(self) -> None:
        progress = min(
            (time.perf_counter() - self._hover_started_at) / self._hover_duration,
            1.0,
        )
        if progress >= 1:
            self._hover_levels = dict(self._hover_to)
            self._hover_animation_id = None
        else:
            self._hover_levels = self._current_hover_levels()
        self._draw()
        if progress < 1:
            self._hover_animation_id = self.root.after(16, self._animate_hover)

    def _draw(self) -> None:
        self.canvas.delete("all")
        cx, cy = self.center
        scale = 0.76 + 0.24 * self._animation_progress
        radius = self.radius * scale
        inner_radius = self.inner_radius * scale
        slice_size = 360 / len(self.formats)
        separator_gap = 5.0
        self.canvas.create_oval(
            cx - radius + 2,
            cy - radius + 3,
            cx + radius + 2,
            cy + radius + 3,
            fill="#15171a",
            outline="",
        )
        self.canvas.create_oval(
            cx - radius,
            cy - radius,
            cx + radius,
            cy + radius,
            fill="#282b30",
            outline="#15171a",
            width=max(1, round(2 * scale)),
        )
        for index, name in enumerate(self.formats):
            hover = self._hover_levels.get(name, 0.0)
            arc_radius = radius + 8 * hover
            segment_inner_radius = inner_radius + 7 * scale
            base_color = "#f7f8f9" if index % 2 == 0 else "#eceef0"
            segment_color = _blend_color(base_color, "#b8e3d3", hover)
            segment_outline = _blend_color("#d3d6da", "#6f9c8b", hover)
            line_width = max(1, round(1.5 * scale))
            start_angle = -90 + index * slice_size + separator_gap / 2
            end_angle = start_angle + slice_size - separator_gap
            wedge_points = _rounded_wedge_points(
                cx,
                cy,
                segment_inner_radius,
                arc_radius,
                start_angle,
                end_angle,
                6 * scale,
            )
            self.canvas.create_polygon(
                wedge_points,
                fill=segment_color,
                outline=segment_outline,
                width=line_width,
            )
            angle = math.radians(-90 + (index + 0.5) * slice_size)
            label_radius = (arc_radius + segment_inner_radius) / 2
            label_x = cx + math.cos(angle) * label_radius
            label_y = cy - math.sin(angle) * label_radius
            self.canvas.create_text(
                label_x,
                label_y - 5,
                text=name,
                fill="#24272b",
                width=0,
                font=(
                    "Segoe UI",
                    max(
                        9,
                        round((10 if name == "COMPRESS" else 12) * scale + hover),
                    ),
                    "bold",
                ),
            )
            self.canvas.create_text(
                label_x,
                label_y + 11,
                text=self._format_subtitle(name),
                fill="#555b60",
                width=0,
                font=("Segoe UI", max(7, round(8 * scale)), "normal"),
            )
        self.canvas.create_oval(
            cx - inner_radius - 5 * scale,
            cy - inner_radius - 5 * scale,
            cx + inner_radius + 5 * scale,
            cy + inner_radius + 5 * scale,
            fill="#34383e",
            outline="#1c1e22",
            width=max(1, round(scale)),
        )
        self.canvas.create_oval(
            cx - inner_radius,
            cy - inner_radius,
            cx + inner_radius,
            cy + inner_radius,
            fill="#f6f7f8",
            outline="#f6f7f8",
        )
        self.canvas.create_text(
            cx,
            cy - 15,
            text=f"{self.file_count} × FILE{'S' if self.file_count != 1 else ''}",
            fill="#555b60",
            font=("Segoe UI", 8 if self.file_count > 9 else 9, "bold"),
        )
        self.canvas.create_text(
            cx,
            cy,
            text=self.selected_format or "Choose format",
            fill="#202327",
            font=("Segoe UI", 9 if self.selected_format else 10, "bold"),
        )
        self.canvas.create_text(
            cx,
            cy + 15,
            text="RELEASE TO CONVERT" if self.selected_format else "MOVE TO SELECT",
            fill="#555b60",
            font=("Segoe UI", 6, "bold"),
        )

    @staticmethod
    def _format_subtitle(name: str) -> str:
        return {
            "PDF": "DOCUMENT",
            "PDFs": "SEPARATE",
            "DOCX": "WORD",
            "PPTX": "SLIDES",
            "HTML": "WEB",
            "TXT": "TEXT",
            "CSV": "TABLE",
            "XLSX": "EXCEL",
            "PNG": "IMAGE",
            "JPEG": "IMAGE",
            "WEBP": "IMAGE",
            "BMP": "IMAGE",
            "TIFF": "IMAGE",
            "COMPRESS": "SMALLER",
            "ZIP": "ARCHIVE",
        }.get(name, "")

    def _handle_drop(self, event: object) -> str:
        if self._hide_after_id:
            self.root.after_cancel(self._hide_after_id)
            self._hide_after_id = None
        paths = list(self.root.tk.splitlist(event.data))
        target_format = self._format_at(*self._cursor_position())
        logging.info("Overlay received a file drop: %s item(s).", len(paths))
        self.hide()
        self.on_drop(paths, target_format)
        return "copy"

    @staticmethod
    def _cursor_position() -> tuple[int, int]:
        point = _Point()
        if not ctypes.windll.user32.GetCursorPos(ctypes.byref(point)):
            raise ctypes.WinError()
        return point.x, point.y
