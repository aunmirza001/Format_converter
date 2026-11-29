import logging
import os
import queue
import sys
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from PIL import Image, ImageDraw
from tkinterdnd2 import TkinterDnD

from ..conversion import available_formats, convert_files
from ..formats import FORMATS
from ..windows.clipboard_history import ClipboardEntry, ClipboardHistory
from ..windows.clipboard_monitor import (
    ClipboardEvent,
    ClipboardMonitor,
    read_clipboard_entry,
    restore_clipboard_entry,
)
from ..windows.explorer_selection import selected_files_in_foreground_explorer
from .clipboard_panel import ClipboardPanel
from .drag_gesture import CtrlDragHook, DragFormatOverlay


class ConverterApp:
    def __init__(self, root: tk.Tk, initial_files: list[str]) -> None:
        self.root = root
        self.root.title("Format Converter")
        self.root.minsize(480, 340)
        self.root.geometry("560x420")

        self.files = tk.Listbox(root, selectmode=tk.EXTENDED, height=10)
        self.files.pack(fill=tk.BOTH, expand=True, padx=16, pady=(16, 8))
        for file_path in initial_files:
            self._add_file(file_path)

        file_buttons = ttk.Frame(root)
        file_buttons.pack(fill=tk.X, padx=16, pady=4)
        ttk.Button(file_buttons, text="Add files...", command=self._browse).pack(side=tk.LEFT)
        ttk.Button(file_buttons, text="Remove selected", command=self._remove_selected).pack(
            side=tk.LEFT, padx=(8, 0)
        )

        options = ttk.Frame(root)
        options.pack(fill=tk.X, padx=16, pady=12)
        ttk.Label(options, text="Convert to:").pack(side=tk.LEFT)
        self.format_choice = tk.StringVar(value="PNG")
        self.format_menu = ttk.Combobox(
            options,
            textvariable=self.format_choice,
            values=list(FORMATS),
            state="readonly",
            width=12,
        )
        self.format_menu.pack(side=tk.LEFT, padx=8)
        ttk.Button(options, text="Convert", command=self._convert).pack(side=tk.RIGHT)
        self._refresh_formats()

        ttk.Label(
            root,
            text="Options depend on the selected file type. Converted files are saved beside the originals.",
            wraplength=520,
        ).pack(anchor=tk.W, padx=16, pady=(0, 12))

    def _add_file(self, file_path: str) -> None:
        path = Path(file_path).expanduser()
        if path.is_file() and str(path) not in self.files.get(0, tk.END):
            self.files.insert(tk.END, str(path))
            if hasattr(self, "format_menu"):
                self._refresh_formats()

    def _browse(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Choose files",
            filetypes=[
                (
                    "Common supported files",
                    "*.png *.jpg *.jpeg *.webp *.bmp *.tif *.tiff *.gif "
                    "*.doc *.docx *.docm *.dotx *.rtf *.ppt *.pptx *.pptm *.ppsx *.pdf",
                ),
                (
                    "Spreadsheets, text, audio, and video",
                    "*.xls *.xlsx *.xlsm *.ods *.ots *.csv *.tsv *.txt *.md "
                    "*.html *.htm *.json *.xml *.yaml *.yml *.mp3 *.wav *.flac "
                    "*.aac *.ogg *.opus *.m4a *.aiff *.wma *.mp4 *.mkv *.mov "
                    "*.avi *.webm *.wmv *.flv *.mpeg *.mpg *.3gp",
                ),
                ("Image files", "*.png *.jpg *.jpeg *.webp *.bmp *.tif *.tiff *.gif"),
                ("Word documents", "*.doc *.docx *.docm *.dotx *.rtf"),
                ("PowerPoint presentations", "*.ppt *.pptx *.pptm *.ppsx"),
                ("PDF files", "*.pdf"),
                ("All files", "*.*"),
            ],
        )
        for path in paths:
            self._add_file(path)

    def _remove_selected(self) -> None:
        for index in reversed(self.files.curselection()):
            self.files.delete(index)
        self._refresh_formats()

    def _refresh_formats(self) -> None:
        options = available_formats(list(self.files.get(0, tk.END)))
        self.format_menu.configure(values=options)
        if self.format_choice.get() not in options:
            self.format_choice.set(options[0])

    def _convert(self) -> None:
        paths = list(self.files.get(0, tk.END))
        if not paths:
            messagebox.showwarning("No files selected", "Add at least one file to convert.")
            return
        _convert_files(self.root, paths, self.format_choice.get())


class BackgroundConverter:
    def __init__(self) -> None:
        self.root = TkinterDnD.Tk()
        self.root.withdraw()
        self.root.title("Format Converter")
        self.root.protocol("WM_DELETE_WINDOW", self.hide_window)
        self.root.report_callback_exception = self._report_callback_exception
        self.overlay = DragFormatOverlay(self.root, self._convert_dropped)
        self.clipboard_history = ClipboardHistory(limit=5)
        self.clipboard_events: queue.SimpleQueue[ClipboardEvent] = queue.SimpleQueue()
        self.clipboard_panel = ClipboardPanel(
            self.root,
            self._restore_clipboard_item,
            self._clear_clipboard_history,
        )
        self.clipboard_monitor = ClipboardMonitor(self.clipboard_events)
        self.clipboard_monitor.start()
        logging.info("Clipboard listener started; Ctrl+Shift+V registered.")
        initial_clipboard = read_clipboard_entry()
        if initial_clipboard is not None:
            self.clipboard_history.add(initial_clipboard)
        self.hook = CtrlDragHook()
        self.hook.start()
        logging.info("Background listener started; low-level mouse hook installed.")
        self.converter_created = False
        self._hold_after_id: str | None = None
        self._hold_files: list[str] = []
        self._gesture_mode: str | None = None
        self._hold_completed = False
        self.tray = self._create_tray()
        self.tray.run_detached()
        self.root.after(15, self._process_hook_events)

    def run(self) -> None:
        self.root.mainloop()

    def _create_tray(self):
        import pystray

        icon_image = Image.new("RGB", (64, 64), "#292538")
        draw = ImageDraw.Draw(icon_image)
        draw.rounded_rectangle((5, 5, 59, 59), radius=13, fill="#8b5cf6")
        draw.text((21, 17), "F", fill="white", stroke_width=1)
        menu = pystray.Menu(
            pystray.MenuItem(
                "Open Format Converter",
                lambda _icon, _item: self.root.after(0, self.open_window),
            ),
            pystray.MenuItem(
                "Quit",
                lambda _icon, _item: self.root.after(0, self.quit),
            ),
        )
        return pystray.Icon("format_converter", icon_image, "Format Converter", menu)

    def _process_hook_events(self) -> None:
        self._process_clipboard_events()
        while True:
            try:
                action, x, y = self.hook.events.get_nowait()
            except queue.Empty:
                break

            if action == "press":
                self._cancel_hold_timer()
                self._hold_completed = False
                self._hold_after_id = self.root.after(450, self._show_hold_wheel)
            elif action == "click_release":
                self._cancel_hold_timer()
            elif action == "start":
                self._cancel_hold_timer()
                self._gesture_mode = "drag"
                files = selected_files_in_foreground_explorer()
                self.overlay.set_formats(available_formats(files), len(files))
                logging.info("Ctrl+drag detected at screen position %s,%s.", x, y)
                self.overlay.show(x, y)
            elif action == "move":
                self.overlay.update_pointer(x, y)
            elif action == "release":
                self.overlay.hide_after_release()
            elif action == "hold_release":
                if self._gesture_mode == "hold" and not self._hold_completed:
                    target_format = self.overlay._format_at(x, y)
                    files = self._hold_files
                    self._hold_files = []
                    self._gesture_mode = None
                    self._hold_completed = True
                    self.overlay.hide()
                    self._run_conversion(files, target_format)
            elif action == "cancel":
                self._cancel_hold_timer()
                self._hold_files = []
                self._gesture_mode = None
                self.overlay.hide()

        if self._gesture_mode is not None and self.overlay.window.winfo_viewable():
            self.overlay.update_pointer(*self.overlay._cursor_position())

        self.root.after(15, self._process_hook_events)

    def _process_clipboard_events(self) -> None:
        while True:
            try:
                action, _, _ = self.clipboard_events.get_nowait()
            except queue.Empty:
                return
            if action == "clipboard":
                entry = read_clipboard_entry()
                if entry is not None and self.clipboard_history.add(entry):
                    if self.clipboard_panel.window.winfo_viewable():
                        self.clipboard_panel.refresh(self.clipboard_history.entries)
            elif action == "toggle":
                if self.clipboard_panel.window.winfo_viewable():
                    self.clipboard_panel.hide()
                else:
                    self.clipboard_panel.show(self.clipboard_history.entries)

    def _clear_clipboard_history(self) -> None:
        self.clipboard_history.clear()
        self.clipboard_panel.refresh(self.clipboard_history.entries)
        logging.info("Clipboard history cleared; current Windows clipboard unchanged.")

    def _restore_clipboard_item(self, entry: ClipboardEntry) -> None:
        try:
            restore_clipboard_entry(entry)
        except (OSError, ValueError) as error:
            logging.exception("Could not restore a clipboard item.")
            messagebox.showerror(
                "Clipboard error",
                f"Could not restore this item:\n{error}",
                parent=self.root,
            )

    def _show_hold_wheel(self) -> None:
        self._hold_after_id = None
        files = selected_files_in_foreground_explorer()
        if not files:
            logging.info("Hold gesture had no selected files in the foreground Explorer window.")
            return
        if not self.hook.activate_hold():
            return

        self._hold_files = files
        self._gesture_mode = "hold"
        self.overlay.set_formats(available_formats(files), len(files))
        x, y = self.overlay._cursor_position()
        logging.info("Hold wheel opened for %s selected file(s).", len(files))
        self.overlay.show(x, y)

    def _cancel_hold_timer(self) -> None:
        if self._hold_after_id:
            self.root.after_cancel(self._hold_after_id)
            self._hold_after_id = None

    def _convert_dropped(self, paths: list[str], target_format: str | None) -> None:
        if self._hold_completed:
            logging.info("Ignoring duplicate drop event for a completed hold gesture.")
            return
        if self._gesture_mode == "hold":
            self._hold_completed = True
            self._hold_files = []
        self._gesture_mode = None
        self._run_conversion(paths, target_format)

    def _run_conversion(self, paths: list[str], target_format: str | None) -> None:
        if target_format is None:
            logging.info("Gesture ended without selecting a format; no files converted.")
            return
        logging.info(
            "Drop received: %s file(s), target format %s.",
            len(paths),
            target_format,
        )
        _convert_files(self.root, paths, target_format, show_success=False)

    def open_window(self) -> None:
        if not self.converter_created:
            ConverterApp(self.root, [])
            self.converter_created = True
        self.root.deiconify()
        self.root.lift()

    def hide_window(self) -> None:
        self.root.withdraw()

    def quit(self) -> None:
        logging.info("Background listener stopped from the tray.")
        self.clipboard_monitor.stop()
        self.clipboard_panel.close()
        self.hook.stop()
        self.tray.stop()
        self.root.destroy()

    @staticmethod
    def _report_callback_exception(exc_type, exc_value, traceback) -> None:
        logging.error(
            "Unhandled Tk callback error.",
            exc_info=(exc_type, exc_value, traceback),
        )
        messagebox.showerror(
            "Format Converter error",
            f"{exc_value}\n\nDetails are in the Format Converter log.",
        )


def _convert_files(
    root: tk.Misc,
    paths: list[str],
    target_format: str,
    show_success: bool = True,
) -> None:
    converted, failures = convert_files(paths, target_format)
    for failure in failures:
        logging.warning("Conversion failed: %s", failure)

    logging.info(
        "Conversion finished: %s/%s succeeded as %s.",
        len(converted),
        len(paths),
        target_format,
    )
    message = [f"Converted {len(converted)} of {len(paths)} file(s)."]
    if converted:
        message.extend(["", *[str(path) for path in converted]])
    if failures:
        message.extend(["", "Could not convert:", *failures])
        messagebox.showwarning(
            "Conversion finished with errors", "\n".join(message), parent=root
        )
    elif show_success:
        messagebox.showinfo("Conversion complete", "\n".join(message), parent=root)


def main() -> None:
    log_directory = Path(
        os.environ.get("LOCALAPPDATA", str(Path.home() / "AppData" / "Local"))
    ) / "FormatConverter"
    log_directory.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        filename=log_directory / "app.log",
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        encoding="utf-8",
    )
    if "--background" in sys.argv:
        BackgroundConverter().run()
        return

    files = [argument for argument in sys.argv[1:] if argument != "--background"]
    root = TkinterDnD.Tk()
    ConverterApp(root, files)
    root.mainloop()


if __name__ == "__main__":
    main()
