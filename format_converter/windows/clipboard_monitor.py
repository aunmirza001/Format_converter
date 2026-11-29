from __future__ import annotations

import ctypes
import hashlib
import logging
import queue
import struct
import threading
import time
from io import BytesIO
from pathlib import Path
from typing import TypeAlias

from PIL import Image, ImageGrab

from .clipboard_history import ClipboardEntry


ClipboardEvent: TypeAlias = tuple[str, int, int]
CF_UNICODETEXT = 13
CF_DIB = 8
CF_DIBV5 = 17
CF_HDROP = 15
WM_CLIPBOARDUPDATE = 0x031D
WM_HOTKEY = 0x0312
WM_CLOSE = 0x0010
WM_DESTROY = 0x0002
HOTKEY_ID = 0x4656
MOD_CONTROL = 0x0002
MOD_SHIFT = 0x0004


def encode_file_drop(paths: tuple[str, ...]) -> bytes:
    if not paths or any("\0" in path for path in paths):
        raise ValueError("File-drop clipboard data requires valid file paths.")
    header = struct.pack("<IiiII", 20, 0, 0, 0, 1)
    names = ("\0".join(paths) + "\0\0").encode("utf-16-le")
    return header + names


def _clipboard_formats(win32clipboard) -> tuple[tuple[int, bytes | str], ...]:
    formats: list[tuple[int, bytes | str]] = []
    current_format = 0
    while True:
        try:
            current_format = win32clipboard.EnumClipboardFormats(current_format)
        except win32clipboard.error:
            break
        if not current_format:
            break
        try:
            value = win32clipboard.GetClipboardData(current_format)
        except win32clipboard.error:
            continue
        if current_format == CF_HDROP and isinstance(value, (tuple, list)):
            paths = tuple(str(path) for path in value)
            if paths:
                formats.append((current_format, encode_file_drop(paths)))
        elif isinstance(value, (bytes, str)):
            formats.append((current_format, value))
    return tuple(formats)


def _image_identity(image: Image.Image) -> str:
    output = BytesIO()
    image.save(output, format="PNG")
    return hashlib.sha256(output.getvalue()).hexdigest()


def _image_to_dib(image: Image.Image) -> bytes:
    bmp = BytesIO()
    image.convert("RGB").save(bmp, format="BMP")
    return bmp.getvalue()[14:]


def _format_name(win32clipboard, format_id: int) -> str:
    known = {
        1: "Text",
        2: "Bitmap",
        7: "OEM text",
        CF_DIB: "Image data",
        CF_UNICODETEXT: "Unicode text",
        CF_HDROP: "Files",
        CF_DIBV5: "Image data",
    }
    if format_id in known:
        return known[format_id]
    try:
        return win32clipboard.GetClipboardFormatName(format_id)
    except win32clipboard.error:
        return f"Clipboard format {format_id}"


def read_clipboard_entry() -> ClipboardEntry | None:
    import win32clipboard

    clipboard_open = False
    for attempt in range(5):
        try:
            win32clipboard.OpenClipboard()
            clipboard_open = True
            break
        except win32clipboard.error:
            if attempt == 4:
                logging.debug("Clipboard remained busy; skipping this update.")
                return None
            time.sleep(0.02)

    native_formats: tuple[tuple[int, bytes | str], ...] = ()
    has_image = False
    text: str | None = None
    try:
        native_formats = _clipboard_formats(win32clipboard)
        if win32clipboard.IsClipboardFormatAvailable(CF_HDROP):
            paths = tuple(win32clipboard.GetClipboardData(CF_HDROP))
            if paths:
                identity = "files:" + "\0".join(path.casefold() for path in paths)
                labels = [Path(path).name or path for path in paths]
                label = labels[0] if len(labels) == 1 else f"{labels[0]} + {len(labels) - 1} more"
                return ClipboardEntry("Files", label, paths, identity, native_formats)
        has_image = any(
            win32clipboard.IsClipboardFormatAvailable(format_id)
            for format_id in (2, CF_DIB, CF_DIBV5)
        )
        if win32clipboard.IsClipboardFormatAvailable(CF_UNICODETEXT):
            clipboard_text = win32clipboard.GetClipboardData(CF_UNICODETEXT)
            if isinstance(clipboard_text, str) and clipboard_text:
                text = clipboard_text
    except win32clipboard.error:
        logging.debug("Could not read the current clipboard contents.", exc_info=True)
        return None
    finally:
        if clipboard_open:
            win32clipboard.CloseClipboard()

    if has_image:
        try:
            image = ImageGrab.grabclipboard()
        except OSError:
            logging.debug("Could not capture clipboard image.", exc_info=True)
            image = None
        if isinstance(image, Image.Image):
            image.load()
            image = image.copy()
            if not any(format_id in {CF_DIB, CF_DIBV5} for format_id, _ in native_formats):
                native_formats = (*native_formats, (CF_DIB, _image_to_dib(image)))
            return ClipboardEntry(
                "Image",
                "Copied image",
                image,
                "image:" + _image_identity(image),
                native_formats,
            )

    if text is not None:
        identity = "text:" + hashlib.sha256(text.encode("utf-8")).hexdigest()
        return ClipboardEntry("Text", text, text, identity, native_formats)

    if native_formats:
        names = [_format_name(win32clipboard, format_id) for format_id, _ in native_formats]
        label = " · ".join(dict.fromkeys(names)) or "Copied clipboard data"
        digest = hashlib.sha256()
        for format_id, value in native_formats:
            digest.update(format_id.to_bytes(4, "little"))
            digest.update(
                value.encode("utf-8", "surrogatepass")
                if isinstance(value, str)
                else value
            )
        return ClipboardEntry(
            "Data",
            label,
            label,
            "data:" + digest.hexdigest(),
            native_formats,
        )
    return None


def _set_clipboard_formats(formats: tuple[tuple[int, bytes | str], ...]) -> None:
    import win32clipboard

    try:
        win32clipboard.OpenClipboard()
        try:
            win32clipboard.EmptyClipboard()
            for format_id, value in formats:
                win32clipboard.SetClipboardData(format_id, value)
        finally:
            win32clipboard.CloseClipboard()
    except win32clipboard.error as error:
        raise OSError("Windows could not restore this clipboard item.") from error


def restore_clipboard_entry(entry: ClipboardEntry) -> None:
    if entry.clipboard_formats:
        _set_clipboard_formats(entry.clipboard_formats)
    elif entry.kind == "Text" and isinstance(entry.value, str):
        _set_clipboard_formats(((CF_UNICODETEXT, entry.value),))
    elif entry.kind == "Files" and isinstance(entry.value, tuple):
        _set_clipboard_formats(((CF_HDROP, encode_file_drop(entry.value)),))
    elif entry.kind == "Image" and isinstance(entry.value, Image.Image):
        _set_clipboard_formats(((CF_DIB, _image_to_dib(entry.value)),))
    else:
        raise ValueError(f"Unsupported clipboard item: {entry.kind}")


class ClipboardMonitor:
    def __init__(self, events: queue.SimpleQueue[ClipboardEvent]) -> None:
        self.events = events
        self._thread: threading.Thread | None = None
        self._ready = threading.Event()
        self._startup_error: BaseException | None = None
        self._hwnd: int | None = None

    def start(self) -> None:
        self._thread = threading.Thread(
            target=self._run,
            name="clipboard-monitor",
            daemon=True,
        )
        self._thread.start()
        if not self._ready.wait(timeout=10):
            raise TimeoutError("Clipboard monitor did not start in time.")
        if self._startup_error is not None:
            raise RuntimeError("Clipboard monitor failed to start.") from self._startup_error

    def stop(self) -> None:
        if self._hwnd is not None:
            import win32gui

            win32gui.PostMessage(self._hwnd, WM_CLOSE, 0, 0)
        if self._thread is not None:
            self._thread.join(timeout=5)
            if self._thread.is_alive():
                logging.error("Clipboard monitor thread did not stop.")

    def _run(self) -> None:
        try:
            import win32api
            import win32gui

            user32 = ctypes.windll.user32
            add_listener = user32.AddClipboardFormatListener
            add_listener.argtypes = [ctypes.c_void_p]
            add_listener.restype = ctypes.c_int
            user32.RemoveClipboardFormatListener.argtypes = [ctypes.c_void_p]
            user32.RemoveClipboardFormatListener.restype = ctypes.c_int
            user32.RegisterHotKey.argtypes = [
                ctypes.c_void_p,
                ctypes.c_int,
                ctypes.c_uint,
                ctypes.c_uint,
            ]
            user32.RegisterHotKey.restype = ctypes.c_int
            user32.UnregisterHotKey.argtypes = [ctypes.c_void_p, ctypes.c_int]
            user32.UnregisterHotKey.restype = ctypes.c_int

            class_name = f"FormatConverterClipboard{win32api.GetCurrentThreadId()}"
            window_class = win32gui.WNDCLASS()
            window_class.lpfnWndProc = self._window_proc
            window_class.hInstance = win32api.GetModuleHandle(None)
            window_class.lpszClassName = class_name
            win32gui.RegisterClass(window_class)
            self._hwnd = win32gui.CreateWindow(
                class_name,
                class_name,
                0,
                0,
                0,
                0,
                0,
                0,
                0,
                window_class.hInstance,
                None,
            )
            if not add_listener(self._hwnd):
                raise ctypes.WinError()
            if not user32.RegisterHotKey(
                self._hwnd,
                HOTKEY_ID,
                MOD_CONTROL | MOD_SHIFT,
                ord("V"),
            ):
                raise ctypes.WinError()
            self._ready.set()
            win32gui.PumpMessages()
        except Exception as error:
            self._startup_error = error
            if self._hwnd is not None:
                try:
                    ctypes.windll.user32.RemoveClipboardFormatListener(self._hwnd)
                    ctypes.windll.user32.UnregisterHotKey(self._hwnd, HOTKEY_ID)
                    import win32gui

                    win32gui.DestroyWindow(self._hwnd)
                except Exception:
                    logging.debug("Clipboard monitor cleanup failed.", exc_info=True)
            self._ready.set()
            logging.exception("Clipboard monitor failed.")

    def _window_proc(self, hwnd, message, wparam, lparam):
        import win32gui

        if message == WM_CLIPBOARDUPDATE:
            self.events.put(("clipboard", 0, 0))
            return 0
        if message == WM_HOTKEY and wparam == HOTKEY_ID:
            self.events.put(("toggle", 0, 0))
            return 0
        if message == WM_CLOSE:
            user32 = ctypes.windll.user32
            user32.RemoveClipboardFormatListener(hwnd)
            user32.UnregisterHotKey(hwnd, HOTKEY_ID)
            win32gui.DestroyWindow(hwnd)
            return 0
        if message == WM_DESTROY:
            win32gui.PostQuitMessage(0)
            return 0
        return win32gui.DefWindowProc(hwnd, message, wparam, lparam)
