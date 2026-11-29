import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from PIL import Image
from tkinterdnd2 import COPY, DND_FILES, DND_TEXT

from format_converter.ui.clipboard_panel import DND_HTML, drag_payload, image_preview
from format_converter.windows.clipboard_history import ClipboardEntry, ClipboardHistory
from format_converter.windows.clipboard_monitor import encode_file_drop


class ClipboardHistoryTests(unittest.TestCase):
    def test_keeps_only_the_five_most_recent_items(self) -> None:
        history = ClipboardHistory()
        for index in range(7):
            history.add(ClipboardEntry("Text", str(index), str(index), str(index)))

        self.assertEqual(
            [entry.label for entry in history.entries],
            ["6", "5", "4", "3", "2"],
        )

    def test_recopying_an_existing_item_moves_it_to_the_front(self) -> None:
        history = ClipboardHistory()
        first = ClipboardEntry("Text", "first", "first", "first")
        second = ClipboardEntry("Text", "second", "second", "second")
        history.add(first)
        history.add(second)

        self.assertTrue(history.add(first))

        self.assertEqual(history.entries, (first, second))

    def test_rejects_non_positive_history_limit(self) -> None:
        with self.assertRaises(ValueError):
            ClipboardHistory(limit=0)

    def test_clear_removes_all_history_entries(self) -> None:
        history = ClipboardHistory()
        history.add(ClipboardEntry("Text", "one", "one", "one"))
        history.add(ClipboardEntry("Text", "two", "two", "two"))

        history.clear()

        self.assertEqual(history.entries, ())

    def test_encodes_file_paths_as_unicode_dropfiles_data(self) -> None:
        paths = (r"C:\clips\video.mp4", r"C:\images\photo.png")

        encoded = encode_file_drop(paths)

        self.assertEqual(int.from_bytes(encoded[:4], "little"), 20)
        self.assertEqual(encoded[16:20], (1).to_bytes(4, "little"))
        self.assertEqual(encoded[20:].decode("utf-16-le"), paths[0] + "\0" + paths[1] + "\0\0")

    def test_text_drag_offers_text_and_file_payloads(self) -> None:
        entry = ClipboardEntry("Text", "hello", "hello", "text")
        with TemporaryDirectory() as temp_dir:
            action, payload = drag_payload(entry, Path(temp_dir))

            self.assertEqual(action, COPY)
            self.assertEqual(len(payload), 4)
            self.assertEqual(payload[0], DND_FILES)
            self.assertEqual(payload[2], DND_TEXT)
            path = Path(payload[1][0])
            self.assertEqual(path.read_text(encoding="utf-8"), "hello")
            self.assertEqual(payload[3], "hello")

    def test_image_drag_offers_embedded_image_and_png_file(self) -> None:
        with TemporaryDirectory() as temp_dir:
            entry = ClipboardEntry(
                "Image",
                "Copied image",
                Image.new("RGB", (4, 4), "red"),
                "image:red",
            )

            action, payload = drag_payload(entry, Path(temp_dir))

            self.assertEqual(action, COPY)
            self.assertEqual(
                (payload[0], payload[2], payload[4]),
                (DND_HTML, DND_FILES, DND_TEXT),
            )
            html = payload[1]
            image_paths = payload[3]
            with Image.open(image_paths[0]) as image:
                self.assertEqual(image.getpixel((0, 0)), (255, 0, 0, 255))
            self.assertEqual(payload[5], image_paths[0])
            start_html = int(html[html.index("StartHTML:") + 10 :][:10])
            end_html = int(html[html.index("EndHTML:") + 8 :][:10])
            start_fragment = int(html[html.index("StartFragment:") + 14 :][:10])
            end_fragment = int(html[html.index("EndFragment:") + 12 :][:10])
            self.assertEqual(start_html, len(html[:start_html].encode("ascii")))
            self.assertEqual(end_html, len(html.encode("utf-8")))
            self.assertIn(b"data:image/png;base64,", html[start_fragment:end_fragment].encode())

    def test_image_file_clipboard_item_previews_the_copied_image(self) -> None:
        with TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "photo.png"
            Image.new("RGB", (4, 4), "blue").save(path)
            entry = ClipboardEntry("Files", "photo.png", (str(path),), "files")

            preview = image_preview(entry)

            self.assertIsNotNone(preview)
            self.assertEqual(preview.getpixel((0, 0)), (0, 0, 255))

    def test_file_item_drag_preserves_file_paths(self) -> None:
        paths = (r"C:\clips\video.mp4", r"C:\images\photo.png")
        entry = ClipboardEntry("Files", "video.mp4 + 1 more", paths, "files")

        _, payload = drag_payload(entry, Path("unused"))

        self.assertEqual(
            payload,
            (DND_FILES, paths, DND_TEXT, "\n".join(paths)),
        )

    def test_generic_clipboard_data_is_dragged_as_raw_files(self) -> None:
        entry = ClipboardEntry(
            "Data",
            "Custom data",
            "Custom data",
            "data:custom",
            ((49152, b"\x00\x01\x02"),),
        )
        with TemporaryDirectory() as temp_dir:
            _, payload = drag_payload(entry, Path(temp_dir))

            self.assertEqual(payload[0], DND_FILES)
            self.assertEqual(payload[2], DND_TEXT)
            file_paths = payload[1]
            self.assertEqual(Path(file_paths[0]).read_bytes(), b"\x00\x01\x02")
            self.assertEqual(payload[3], "Custom data")


if __name__ == "__main__":
    unittest.main()
