import math
import unittest

from format_converter.conversion import FORMATS, available_formats
from format_converter.ui.format_wheel import format_at


class FormatWheelTests(unittest.TestCase):
    def test_selects_each_format_from_its_wedge(self) -> None:
        slice_size = 360 / len(FORMATS)

        for index, name in enumerate(FORMATS):
            with self.subTest(format=name):
                angle = math.radians(-90 + (index + 0.5) * slice_size)
                dx = 80 * math.cos(angle)
                dy = -80 * math.sin(angle)
                self.assertEqual(format_at(dx, dy), name)

    def test_center_and_outside_wheel_do_not_select_a_format(self) -> None:
        self.assertIsNone(format_at(0, 0))
        self.assertIsNone(format_at(190, 0))

    def test_slice_boundary_selects_a_valid_format(self) -> None:
        self.assertIn(format_at(80, 0), FORMATS)

    def test_separate_pdf_option_only_appears_for_multiple_files(self) -> None:
        self.assertNotIn("PDFs", available_formats(["one.png"]))
        self.assertIn("PDFs", available_formats(["one.png", "two.jpg"]))

    def test_file_options_match_word_and_powerpoint_inputs(self) -> None:
        self.assertEqual(
            available_formats(["report.docx"]),
            ["PDF", "HTML", "TXT", "RTF", "ODT", "MD", "JPG", "PNG", "ZIP"],
        )
        self.assertEqual(
            available_formats(["one.docx", "two.docx"]),
            [
                "PDF", "PDFs", "HTML", "TXT", "RTF", "ODT",
                "MD", "JPG", "PNG", "ZIP",
            ],
        )
        self.assertEqual(
            available_formats(["slides.pptx", "second.pptx"]),
            ["PDF", "TXT", "JPG", "PNG", "ZIP"],
        )

    def test_file_options_for_pdf(self) -> None:
        self.assertEqual(
            available_formats(["scan.pdf"]),
            [
                "DOCX", "PPTX", "HTML", "TXT", "RTF", "ODT",
                "JPG", "PNG", "WEBP", "TIFF", "SVG", "ZIP",
            ],
        )

    def test_file_options_for_spreadsheets_and_text(self) -> None:
        spreadsheet_formats = available_formats(["budget.xlsx"])
        excel_formats = ["XLS", "ODS"] if "XLS" in spreadsheet_formats else []
        self.assertEqual(
            spreadsheet_formats,
            [
                "TXT", "CSV", "TSV", "HTML", "PDF", "JSON",
                "XML", *excel_formats, "ZIP",
            ],
        )
        self.assertEqual(
            available_formats(["data.csv"]),
            [
                "TXT", "XLSX", "HTML", "PDF", "JSON",
                "XML", "TSV", *excel_formats, "ZIP",
            ],
        )
        self.assertEqual(
            available_formats(["notes.txt"]),
            [
                "PDF", "HTML", "DOCX", "RTF", "ODT", "CSV",
                "TSV", "XLSX", "JSON", "XML", "MD", "ZIP",
            ],
        )

    def test_audio_and_video_options_are_source_specific(self) -> None:
        audio_formats = available_formats(["track.mp3"])
        video_formats = available_formats(["clip.mp4"])

        self.assertIn("FLAC", audio_formats)
        self.assertNotIn("PNG", audio_formats)
        self.assertIn("MP4", video_formats)
        self.assertIn("MP3", video_formats)
        self.assertNotIn("FLAC", video_formats)

    def test_unknown_file_only_offers_zip(self) -> None:
        self.assertEqual(available_formats(["data.bin"]), ["ZIP"])


if __name__ == "__main__":
    unittest.main()
