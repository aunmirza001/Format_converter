from __future__ import annotations

import ctypes
import base64
import hashlib
import logging
import tempfile
import tkinter as tk
from collections.abc import Callable
from pathlib import Path

from PIL import Image, ImageTk
from tkinterdnd2 import COPY, DND_FILES, DND_TEXT

from ..app_data import app_data_directory
from ..windows.clipboard_history import ClipboardEntry


DND_HTML = "DND_HTML"
PANEL_BACKGROUND = "#e0e3e7"


def _load_image(entry: ClipboardEntry) -> Image.Image | None:
    if entry.kind == "Image" and isinstance(entry.value, Image.Image):
        return entry.value.copy()
    if entry.kind == "Files" and isinstance(entry.value, tuple):
        for path in entry.value:
            try:
                with Image.open(path) as source:
                    return source.copy()
            except OSError:
                continue
    return None


def image_preview(entry: ClipboardEntry) -> Image.Image | None:
    image = _load_image(entry)
    if image is not None:
        image.thumbnail((150, 88))
    return image


def _image_drag_data(
    entry: ClipboardEntry,
    image_directory: Path,
) -> tuple[str, str] | None:
    image = _load_image(entry)
    if image is None:
        return None
    image_directory.mkdir(parents=True, exist_ok=True)
    digest = hashlib.sha256()
    digest.update(str(image.size).encode("ascii"))
    digest.update(image.mode.encode("ascii"))
    digest.update(image.tobytes())
    path = image_directory / f"{digest.hexdigest()}.png"
    if not path.exists():
        image.convert("RGBA").save(path, format="PNG")

    encoded = base64.b64encode(path.read_bytes()).decode("ascii")
    fragment = f'<img src="data:image/png;base64,{encoded}" alt="Clipboard image">'
    html_content = (
        "<html><body><!--StartFragment-->\r\n"
        + fragment
        + "\r\n<!--EndFragment--></body></html>"
    )
    html_bytes = html_content.encode("utf-8")
    header = ""
    for _ in range(3):
        start_html = len(header.encode("ascii"))
        start_fragment = start_html + len("<html><body><!--StartFragment-->\r\n")
        end_fragment = start_fragment + len(fragment.encode("utf-8"))
        end_html = start_html + len(html_bytes)
        header = (
            f"Version:0.9\r\nStartHTML:{start_html:010d}\r\n"
            f"EndHTML:{end_html:010d}\r\n"
            f"StartFragment:{start_fragment:010d}\r\n"
            f"EndFragment:{end_fragment:010d}\r\n"
        )
    return str(path), header + html_content


def drag_payload(
    entry: ClipboardEntry,
    image_directory: Path,
) -> tuple[str, tuple[str | tuple[str, ...], ...]]:
    if entry.kind == "Text" and isinstance(entry.value, str):
        image_directory.mkdir(parents=True, exist_ok=True)
        path = image_directory / (
            hashlib.sha256(entry.value.encode("utf-8")).hexdigest() + ".txt"
        )
        if not path.exists():
            path.write_text(entry.value, encoding="utf-8")
        return COPY, (DND_FILES, (str(path),), DND_TEXT, entry.value)
    if entry.kind == "Files" and isinstance(entry.value, tuple):
        image_data = _image_drag_data(entry, image_directory)
        if image_data:
            _, html = image_data
            return COPY, (
                DND_HTML,
                html,
                DND_FILES,
                entry.value,
                DND_TEXT,
                "\n".join(entry.value),
            )
        return COPY, (
            DND_FILES,
            entry.value,
            DND_TEXT,
            "\n".join(entry.value),
        )
    if entry.kind == "Image" and isinstance(entry.value, Image.Image):
        image_data = _image_drag_data(entry, image_directory)
        if image_data:
            path, html = image_data
            return COPY, (DND_HTML, html, DND_FILES, (path,), DND_TEXT, path)
    if entry.kind == "Data" and entry.clipboard_formats:
        for format_id, value in entry.clipboard_formats:
            if format_id == 13 and isinstance(value, str):
                return COPY, (DND_TEXT, value)
        image_directory.mkdir(parents=True, exist_ok=True)
        paths = []
        for format_id, value in entry.clipboard_formats:
            extension = "txt" if isinstance(value, str) else "bin"
            path = image_directory / f"clipboard-format-{format_id}.{extension}"
            if isinstance(value, str):
                path.write_text(value, encoding="utf-8")
            else:
                path.write_bytes(value)
            paths.append(str(path))
        return COPY, (DND_FILES, tuple(paths), DND_TEXT, entry.label)
    raise ValueError(f"This clipboard item cannot be dragged: {entry.kind}")


class ClipboardPanel:
    def __init__(
        self,
        root: tk.Tk,
        on_select: Callable[[ClipboardEntry], None],
        on_clear: Callable[[], None],
    ) -> None:
        self.root = root
        self.on_select = on_select
        self.on_clear = on_clear
        self.window = tk.Toplevel(root)
        self.window.withdraw()
        self.window.overrideredirect(True)
        self.window.attributes("-topmost", True)
        self.window.attributes("-alpha", 0.94)
        self.window.configure(background=PANEL_BACKGROUND)

        header = tk.Frame(self.window, background=PANEL_BACKGROUND)
        header.pack(fill=tk.X, padx=18, pady=(9, 0))
        tk.Label(
            header,
            text="Clipboard history",
            background=PANEL_BACKGROUND,
            foreground="#252a2e",
            font=("Segoe UI", 10, "bold"),
        ).pack(side=tk.LEFT)
        tk.Button(
            header,
            text="×",
            command=self.hide,
            background=PANEL_BACKGROUND,
            foreground="#31373c",
            activebackground="#b7bdc3",
            relief=tk.FLAT,
            borderwidth=0,
            font=("Segoe UI", 13, "bold"),
            padx=8,
        ).pack(side=tk.RIGHT)

        footer = tk.Frame(self.window, background=PANEL_BACKGROUND)
        footer.pack(side=tk.BOTTOM, fill=tk.X, padx=18, pady=(0, 8))
        tk.Button(
            footer,
            text="× Clear",
            command=self.on_clear,
            background=PANEL_BACKGROUND,
            foreground="#c0392b",
            activeforeground="#a93226",
            activebackground="#b7bdc3",
            relief=tk.FLAT,
            borderwidth=0,
            font=("Segoe UI", 9),
            padx=7,
        ).pack(side=tk.RIGHT)
        tk.Label(
            footer,
            text="Drag a card to drop · Right-click to copy · Ctrl+Shift+V to toggle",
            background=PANEL_BACKGROUND,
            foreground="#59636b",
            font=("Segoe UI", 8),
        ).pack(side=tk.LEFT)
        self.cards = tk.Frame(self.window, background=PANEL_BACKGROUND)
        self.cards.pack(fill=tk.BOTH, expand=True, padx=12, pady=(5, 4))
        self._images: list[ImageTk.PhotoImage] = []
        clipboard_temp_directory = app_data_directory() / "Temp"
        clipboard_temp_directory.mkdir(parents=True, exist_ok=True)
        self._drag_temp_directory = tempfile.TemporaryDirectory(
            prefix="clipboard-", dir=clipboard_temp_directory
        )
        self._drag_directory = Path(self._drag_temp_directory.name)
        self.window.title("Clipboard history")
        self.window.bind("<Escape>", lambda _event: self.hide())
        self.window.bind("<Map>", self._apply_rounded_corners, add="+")

    def _apply_rounded_corners(self, _event=None) -> None:
        dwmapi = ctypes.WinDLL("dwmapi")
        set_attribute = dwmapi.DwmSetWindowAttribute
        set_attribute.argtypes = [
            ctypes.c_void_p,
            ctypes.c_uint,
            ctypes.c_void_p,
            ctypes.c_uint,
        ]
        set_attribute.restype = ctypes.c_long
        preference = ctypes.c_int(2)
        result = set_attribute(
            self.window.winfo_id(),
            33,
            ctypes.byref(preference),
            ctypes.sizeof(preference),
        )
        if result != 0:
            logging.debug("Windows could not apply rounded clipboard-panel corners.")

    def show(self, entries: tuple[ClipboardEntry, ...]) -> None:
        self.refresh(entries)
        self.window.update_idletasks()
        width = min(1100, self.window.winfo_screenwidth() - 24)
        left = (self.window.winfo_screenwidth() - width) // 2
        self.window.geometry(f"{width}x210+{left}+12")
        self.window.deiconify()
        self.window.lift()
        self.window.focus_force()

    def refresh(self, entries: tuple[ClipboardEntry, ...]) -> None:
        for child in self.cards.winfo_children():
            child.destroy()
        self._images.clear()
        for index in range(5):
            self.cards.columnconfigure(index, weight=1, uniform="clipboard")
        if not entries:
            tk.Label(
                self.cards,
                text="Copy text, files, or images to build clipboard history.",
                background=PANEL_BACKGROUND,
                foreground="#59636b",
                font=("Segoe UI", 10),
            ).grid(row=0, column=0, columnspan=5, sticky="nsew", pady=40)
            return
        for index, entry in enumerate(entries):
            card = tk.Frame(
                self.cards,
                background="#f1f2f4",
                highlightbackground="#aeb4bb",
                highlightthickness=1,
                cursor="hand2",
            )
            card.grid(row=0, column=index, sticky="nsew", padx=5)
            self._bind_card(card, entry)
            self._add_preview(card, entry)
            for widget in card.winfo_children():
                self._bind_card(widget, entry)
            card.bind(
                "<Enter>",
                lambda _event, item=card: item.configure(
                    highlightbackground="#589b82"
                ),
            )
            card.bind(
                "<Leave>",
                lambda _event, item=card: item.configure(
                    highlightbackground="#aeb4bb"
                ),
            )

    def _bind_card(self, widget: tk.Widget, entry: ClipboardEntry) -> None:
        widget.bind("<Button-3>", lambda _event, item=entry: self.on_select(item))
        widget.drag_source_register(1, DND_FILES, DND_TEXT, DND_HTML)
        widget.dnd_bind(
            "<<DragInitCmd>>",
            lambda _event, item=entry: drag_payload(item, self._drag_directory),
        )

    def _add_preview(self, card: tk.Frame, entry: ClipboardEntry) -> None:
        tk.Label(
            card,
            text=entry.kind.upper(),
            background="#e2e5e8",
            foreground="#52606b",
            font=("Segoe UI", 8, "bold"),
            anchor="w",
            padx=8,
            pady=5,
        ).pack(fill=tk.X)
        preview = image_preview(entry)
        if preview is not None:
            photo = ImageTk.PhotoImage(preview)
            self._images.append(photo)
            tk.Label(card, image=photo, background="#f1f2f4").pack(
                fill=tk.BOTH, expand=True, padx=8, pady=8
            )
            if entry.kind == "Files" and isinstance(entry.value, tuple):
                tk.Label(
                    card,
                    text="\n".join(Path(path).name for path in entry.value[:3]),
                    background="#f1f2f4",
                    foreground="#22272b",
                    font=("Segoe UI", 8),
                    wraplength=170,
                ).pack(fill=tk.X, padx=8)
        else:
            if entry.kind == "Text" and isinstance(entry.value, str):
                text = " ".join(entry.value.split())
            elif entry.kind == "Files" and isinstance(entry.value, tuple):
                text = "\n".join(Path(path).name or path for path in entry.value[:3])
                if len(entry.value) > 3:
                    text += f"\n+ {len(entry.value) - 3} more"
            else:
                text = entry.label
            tk.Label(
                card,
                text=text[:180],
                background="#f1f2f4",
                foreground="#22272b",
                font=("Segoe UI", 9),
                justify=tk.LEFT,
                anchor="nw",
                wraplength=170,
            ).pack(fill=tk.BOTH, expand=True, padx=8, pady=8)
        tk.Label(
            card,
            text="Drag to drop · right-click to copy",
            background="#f1f2f4",
            foreground="#65717a",
            font=("Segoe UI", 8),
            anchor="e",
        ).pack(fill=tk.X, padx=8, pady=(0, 6))

    def hide(self) -> None:
        self.window.withdraw()

    def close(self) -> None:
        self.window.destroy()
        self._drag_temp_directory.cleanup()
