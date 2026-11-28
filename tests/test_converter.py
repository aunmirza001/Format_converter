import csv
import json
import random
import re
import subprocess
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

import openpyxl
import pymupdf
from PIL import Image
from docx import Document

from format_converter.conversion import (
    IMAGE_FORMATS,
    available_formats,
    convert_files,
    convert_image,
)
from format_converter.converters.media import ffmpeg_path


class ConvertImageTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp_dir = tempfile.TemporaryDirectory()
        self.directory = Path(self.temp_dir.name)

    def tearDown(self) -> None:
        self.temp_dir.cleanup()

    def _make_image(self, name: str = "sample.png", mode: str = "RGB") -> Path:
        path = self.directory / name
        Image.new(mode, (2, 2), "red").save(path)
        return path

    def test_converts_to_requested_format(self) -> None:
        source = self._make_image()

        output = convert_image(source, "JPEG")

        self.assertEqual(output.suffix, ".jpg")
        with Image.open(output) as converted:
            self.assertEqual(converted.format, "JPEG")

    def test_supports_each_listed_output_format(self) -> None:
        source = self.directory / "large.png"
        Image.new("RGB", (64, 64), "red").save(source)

        for format_name, (pillow_format, _) in IMAGE_FORMATS.items():
            with self.subTest(format=format_name):
                if format_name == "PDF":
                    output = convert_image(source, format_name)
                    self.assertTrue(output.read_bytes().startswith(b"%PDF-"))
                elif format_name == "EPS":
                    output = convert_image(source, format_name)
                    self.assertTrue(output.read_bytes().startswith(b"%!PS"))
                else:
                    output = convert_image(source, format_name)
                    with Image.open(output) as converted:
                        self.assertEqual(converted.format, pillow_format)

    def test_converts_transparent_image_to_pdf(self) -> None:
        source = self._make_image(mode="RGBA")
        with Image.open(source) as image:
            image.putpixel((0, 0), (255, 0, 0, 0))
            image.save(source)

        output = convert_image(source, "PDF")

        self.assertEqual(output.suffix, ".pdf")
        self.assertTrue(output.read_bytes().startswith(b"%PDF-"))

    def test_merges_multiple_images_into_one_multipage_pdf(self) -> None:
        first = self._make_image("first.png")
        second = self._make_image("second.png")

        outputs, failures = convert_files([first, second], "PDF")

        self.assertEqual(failures, [])
        self.assertEqual(len(outputs), 1)
        self.assertEqual(outputs[0].name, "images.pdf")
        pdf = outputs[0].read_bytes()
        self.assertTrue(pdf.startswith(b"%PDF-"))
        self.assertEqual(len(re.findall(rb"/Type\s*/Page\b", pdf)), 2)

    def test_compresses_multiple_images_into_one_zip(self) -> None:
        first = self._make_image("first.png")
        second = self._make_image("second.png")

        outputs, failures = convert_files([first, second], "ZIP")

        self.assertEqual(failures, [])
        self.assertEqual(len(outputs), 1)
        with ZipFile(outputs[0]) as archive:
            self.assertEqual(archive.namelist(), ["first.png", "second.png"])
            self.assertEqual(archive.read("first.png"), first.read_bytes())

    def test_compress_option_creates_smaller_webp_copy_without_overwriting(self) -> None:
        source = self.directory / "large.jpg"
        image = Image.new("RGB", (256, 256))
        rng = random.Random(7)
        image.putdata(
            [(rng.randrange(256), rng.randrange(256), rng.randrange(256))
             for _ in range(256 * 256)]
        )
        image.save(source, quality=100)

        output = convert_image(source, "COMPRESS")

        self.assertEqual(output.name, "large (compressed).webp")
        self.assertLess(output.stat().st_size, source.stat().st_size)
        with Image.open(output) as compressed:
            self.assertEqual(compressed.format, "WEBP")
            self.assertEqual(compressed.size, (256, 256))

    def test_converts_each_selected_image_to_separate_pdfs(self) -> None:
        first = self._make_image("first.png")
        second = self._make_image("second.png")

        outputs, failures = convert_files([first, second], "PDFs")

        self.assertEqual(failures, [])
        self.assertEqual([path.name for path in outputs], ["first.pdf", "second.pdf"])
        for output in outputs:
            self.assertTrue(output.read_bytes().startswith(b"%PDF-"))

    def test_converts_pdf_pages_to_pngs(self) -> None:
        pdf = self.directory / "pages.pdf"
        pages = [Image.new("RGB", (4, 3), color) for color in ("red", "blue")]
        pages[0].save(pdf, format="PDF", save_all=True, append_images=pages[1:])

        outputs, failures = convert_files([pdf], "PNG")

        self.assertEqual(failures, [])
        self.assertEqual([path.name for path in outputs], [
            "pages-page-001.png",
            "pages-page-002.png",
        ])
        for output in outputs:
            with Image.open(output) as page:
                self.assertEqual(page.format, "PNG")

    def test_converts_pdf_pages_to_multiple_image_formats_and_svg(self) -> None:
        pdf = self.directory / "page.pdf"
        with pymupdf.open() as document:
            page = document.new_page()
            page.insert_text((72, 72), "Page output")
            document.save(pdf)

        for target_format, expected_format in (
            ("JPG", "JPEG"),
            ("WEBP", "WEBP"),
            ("TIFF", "TIFF"),
        ):
            with self.subTest(format=target_format):
                outputs, failures = convert_files([pdf], target_format)
                self.assertEqual(failures, [])
                with Image.open(outputs[0]) as converted:
                    self.assertEqual(converted.format, expected_format)

        svg_outputs, svg_failures = convert_files([pdf], "SVG")
        self.assertEqual(svg_failures, [])
        self.assertIn("<svg", svg_outputs[0].read_text(encoding="utf-8"))

    def test_converts_pdf_to_self_contained_html(self) -> None:
        pdf = self.directory / "page.pdf"
        Image.new("RGB", (4, 3), "red").save(pdf, format="PDF")

        outputs, failures = convert_files([pdf], "HTML")

        self.assertEqual(failures, [])
        html = outputs[0].read_text(encoding="utf-8")
        self.assertIn("<html", html)
        self.assertIn("data:image/", html)

    def test_converts_text_to_html_docx_pdf_csv_and_xlsx(self) -> None:
        source = self.directory / "scores.txt"
        source.write_text("Name,Score\nAda,10\nLin,12\n", encoding="utf-8")

        html_outputs, html_failures = convert_files([source], "HTML")
        docx_outputs, docx_failures = convert_files([source], "DOCX")
        pdf_outputs, pdf_failures = convert_files([source], "PDF")
        csv_outputs, csv_failures = convert_files([source], "CSV")
        xlsx_outputs, xlsx_failures = convert_files([source], "XLSX")

        self.assertEqual(
            html_failures + docx_failures + pdf_failures + csv_failures + xlsx_failures,
            [],
        )
        self.assertIn("<pre>", html_outputs[0].read_text(encoding="utf-8"))
        self.assertIn("Ada", "\n".join(
            paragraph.text for paragraph in Document(docx_outputs[0]).paragraphs
        ))
        with pymupdf.open(pdf_outputs[0]) as pdf:
            self.assertIn("Ada", pdf[0].get_text())
        with csv_outputs[0].open(encoding="utf-8-sig", newline="") as file:
            self.assertEqual(list(csv.reader(file))[1], ["Ada", "10"])
        workbook = openpyxl.load_workbook(xlsx_outputs[0], read_only=True, data_only=True)
        try:
            self.assertEqual(workbook.active["A2"].value, "Ada")
            self.assertEqual(workbook.active["B3"].value, "12")
        finally:
            workbook.close()

    def test_converts_workbook_to_text_and_separate_csvs(self) -> None:
        source = self.directory / "report.xlsx"
        workbook = openpyxl.Workbook()
        workbook.active.title = "Summary"
        workbook.active.append(["Name", "Value"])
        workbook.active.append(["Total", 9])
        details = workbook.create_sheet("Details")
        details.append(["Item", "Count"])
        details.append(["Books", 4])
        workbook.save(source)
        workbook.close()

        text_outputs, text_failures = convert_files([source], "TXT")
        csv_outputs, csv_failures = convert_files([source], "CSV")

        self.assertEqual(text_failures + csv_failures, [])
        text = text_outputs[0].read_text(encoding="utf-8")
        self.assertIn("[Summary]", text)
        self.assertIn("[Details]", text)
        self.assertEqual(
            [path.name for path in csv_outputs],
            ["report-Summary.csv", "report-Details.csv"],
        )

    def test_converts_csv_to_xlsx_and_workbook_to_html_and_pdf(self) -> None:
        source = self.directory / "rows.csv"
        source.write_text("Name,Value\nAda,10\n", encoding="utf-8")

        xlsx_outputs, xlsx_failures = convert_files([source], "XLSX")
        workbook = openpyxl.load_workbook(xlsx_outputs[0], read_only=True, data_only=True)
        try:
            self.assertEqual(workbook.active["A2"].value, "Ada")
            self.assertEqual(workbook.active["B2"].value, "10")
        finally:
            workbook.close()

        html_outputs, html_failures = convert_files([xlsx_outputs[0]], "HTML")
        pdf_outputs, pdf_failures = convert_files([xlsx_outputs[0]], "PDF")

        self.assertEqual(xlsx_failures + html_failures + pdf_failures, [])
        self.assertIn("<table>", html_outputs[0].read_text(encoding="utf-8"))
        with pymupdf.open(pdf_outputs[0]) as pdf:
            self.assertIn("Ada", pdf[0].get_text())

    def test_converts_spreadsheets_to_json_xml_and_tsv(self) -> None:
        source = self.directory / "table.csv"
        source.write_text("Name,Value\nAda,10\n", encoding="utf-8")

        json_outputs, json_failures = convert_files([source], "JSON")
        xml_outputs, xml_failures = convert_files([source], "XML")
        tsv_outputs, tsv_failures = convert_files([source], "TSV")

        self.assertEqual(json_failures + xml_failures + tsv_failures, [])
        self.assertIn('"Ada"', json_outputs[0].read_text(encoding="utf-8"))
        self.assertIn("<sheet", xml_outputs[0].read_text(encoding="utf-8"))
        self.assertIn("Name\tValue", tsv_outputs[0].read_text(encoding="utf-8-sig"))

    def test_round_trips_converter_workbook_xml_to_csv(self) -> None:
        source = self.directory / "table.csv"
        source.write_text("Name,Value\nAda,10\nLin,12\n", encoding="utf-8")

        xml_outputs, xml_failures = convert_files([source], "XML")
        csv_outputs, csv_failures = convert_files(xml_outputs, "CSV")

        self.assertEqual(xml_failures + csv_failures, [])
        with csv_outputs[0].open(encoding="utf-8-sig", newline="") as file:
            self.assertEqual(
                list(csv.reader(file)),
                [["Name", "Value"], ["Ada", "10"], ["Lin", "12"]],
            )

    def test_converts_json_and_markdown_to_other_data_formats(self) -> None:
        source = self.directory / "records.json"
        source.write_text('{"rows":[{"Name":"Ada","Value":10}]}', encoding="utf-8")

        csv_outputs, csv_failures = convert_files([source], "CSV")
        xml_outputs, xml_failures = convert_files([source], "XML")
        markdown = self.directory / "guide.md"
        markdown.write_text("# A title\n\n**Bold** text.", encoding="utf-8")
        html_outputs, html_failures = convert_files([markdown], "HTML")

        self.assertEqual(csv_failures + xml_failures + html_failures, [])
        with csv_outputs[0].open(encoding="utf-8-sig", newline="") as file:
            self.assertEqual(list(csv.reader(file)), [["Name", "Value"], ["Ada", "10"]])
        self.assertIn("<data>", xml_outputs[0].read_text(encoding="utf-8"))
        html = html_outputs[0].read_text(encoding="utf-8")
        self.assertIn("<h1>A title</h1>", html)
        self.assertIn("<strong>Bold</strong>", html)

    def test_json_and_csv_preserve_nested_records_and_duplicate_headers(self) -> None:
        json_source = self.directory / "nested.json"
        json_source.write_text(
            '{"rows":[{"Name":"Ada","Value":10}]}',
            encoding="utf-8",
        )
        csv_outputs, csv_failures = convert_files([json_source], "CSV")

        duplicate_source = self.directory / "duplicate.csv"
        duplicate_source.write_text("Name,Name\nAda,Grace\n", encoding="utf-8")
        json_outputs, json_failures = convert_files([duplicate_source], "JSON")

        self.assertEqual(csv_failures + json_failures, [])
        with csv_outputs[0].open(encoding="utf-8-sig", newline="") as file:
            self.assertEqual(list(csv.reader(file)), [["Name", "Value"], ["Ada", "10"]])
        data = json.loads(json_outputs[0].read_text(encoding="utf-8"))
        self.assertEqual(data["duplicate"][0], {"Name": "Ada", "Name_2": "Grace"})

    def test_extracts_selectable_pdf_text_to_txt(self) -> None:
        source = self.directory / "readable.pdf"
        with pymupdf.open() as pdf:
            page = pdf.new_page()
            page.insert_text((72, 72), "Readable PDF text")
            pdf.save(source)

        outputs, failures = convert_files([source], "TXT")

        self.assertEqual(failures, [])
        self.assertIn("Readable PDF text", outputs[0].read_text(encoding="utf-8"))

    def test_extracts_word_and_powerpoint_text(self) -> None:
        word_source = self.directory / "notes.docx"
        word = Document()
        word.add_paragraph("Word extract")
        word.save(word_source)
        word_outputs, word_failures = convert_files([word_source], "TXT")

        pptx_source = self.directory / "slides.pptx"
        presentation_xml = (
            '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<p:sldIdLst><p:sldId id="1" r:id="rId1"/></p:sldIdLst></p:presentation>'
        )
        relationships_xml = (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Target="slides/slide1.xml" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"/>'
            "</Relationships>"
        )
        slide_xml = (
            '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            "<p:cSld><p:spTree><a:p><a:r><a:t>Slide extract</a:t></a:r></a:p></p:spTree>"
            "</p:cSld></p:sld>"
        )
        with ZipFile(pptx_source, "w") as archive:
            archive.writestr("ppt/presentation.xml", presentation_xml)
            archive.writestr("ppt/_rels/presentation.xml.rels", relationships_xml)
            archive.writestr("ppt/slides/slide1.xml", slide_xml)
        pptx_outputs, pptx_failures = convert_files([pptx_source], "TXT")

        self.assertEqual(word_failures + pptx_failures, [])
        self.assertIn("Word extract", word_outputs[0].read_text(encoding="utf-8"))
        self.assertIn("Slide extract", pptx_outputs[0].read_text(encoding="utf-8"))

    def test_does_not_overwrite_existing_output(self) -> None:
        source = self._make_image()
        existing = self.directory / "sample.jpg"
        existing.write_bytes(b"keep")

        output = convert_image(source, "JPEG")

        self.assertEqual(output.name, "sample (converted).jpg")
        self.assertEqual(existing.read_bytes(), b"keep")

    def test_flattens_transparency_for_jpeg(self) -> None:
        source = self._make_image(mode="RGBA")
        with Image.open(source) as image:
            image.putpixel((0, 0), (255, 0, 0, 0))
            image.save(source)

        output = convert_image(source, "JPEG")

        with Image.open(output) as converted:
            self.assertEqual(converted.mode, "RGB")
            self.assertGreater(converted.getpixel((0, 0))[0], 240)

    def test_rejects_unsupported_output_format(self) -> None:
        source = self._make_image()

        with self.assertRaises(ValueError):
            convert_image(source, "SVG")

    def test_static_conversion_uses_first_frame_of_animated_image(self) -> None:
        source = self.directory / "animated.gif"
        frames = [Image.new("RGB", (2, 2), color) for color in ("red", "blue")]
        frames[0].save(source, save_all=True, append_images=frames[1:], duration=100, loop=0)

        output = convert_image(source, "PNG")

        with Image.open(output) as converted:
            self.assertEqual(converted.convert("RGB").getpixel((0, 0)), (255, 0, 0))

    def test_animated_gif_gets_animation_targets(self) -> None:
        source = self.directory / "animated.gif"
        frames = [Image.new("RGB", (32, 32), color) for color in ("red", "blue")]
        frames[0].save(
            source,
            save_all=True,
            append_images=frames[1:],
            duration=100,
            loop=0,
        )

        formats = available_formats([source])

        self.assertIn("MP4", formats)
        self.assertIn("WEBM", formats)
        self.assertIn("APNG", formats)

    def test_animated_tiff_does_not_offer_unsupported_video_targets(self) -> None:
        source = self.directory / "animated.tiff"
        frames = [Image.new("RGB", (8, 8), color) for color in ("red", "blue")]
        frames[0].save(source, save_all=True, append_images=frames[1:])

        self.assertNotIn("MP4", available_formats([source]))

    @unittest.skipUnless(ffmpeg_path(), "FFmpeg is not installed")
    def test_converts_audio_with_ffmpeg(self) -> None:
        source = self.directory / "tone.wav"
        subprocess.run(
            [
                ffmpeg_path(),
                "-hide_banner",
                "-loglevel",
                "error",
                "-f",
                "lavfi",
                "-i",
                "sine=frequency=440:duration=0.25",
                "-y",
                str(source),
            ],
            check=True,
            capture_output=True,
            text=True,
        )

        outputs, failures = convert_files([source], "FLAC")

        self.assertEqual(failures, [])
        self.assertEqual(outputs[0].suffix, ".flac")
        self.assertGreater(outputs[0].stat().st_size, 0)

    @unittest.skipUnless(ffmpeg_path(), "FFmpeg is not installed")
    def test_converts_animated_gif_to_animated_webp(self) -> None:
        source = self.directory / "animated.gif"
        frames = [Image.new("RGB", (32, 32), color) for color in ("red", "blue")]
        frames[0].save(
            source,
            save_all=True,
            append_images=frames[1:],
            duration=100,
            loop=0,
        )

        outputs, failures = convert_files([source], "WEBP")

        self.assertEqual(failures, [])
        with Image.open(outputs[0]) as converted:
            self.assertEqual(converted.format, "WEBP")
            self.assertGreater(converted.n_frames, 1)


if __name__ == "__main__":
    unittest.main()
