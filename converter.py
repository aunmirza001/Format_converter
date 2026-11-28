from io import BytesIO
import zipfile
from pathlib import Path

from PIL import Image
Image.init()

from office_converter import (
    POWERPOINT_EXTENSIONS,
    WORD_EXTENSIONS,
    has_excel,
)
from document_converter import (
    CSV_EXTENSIONS,
    PPTX_TEXT_EXTENSIONS,
    SPREADSHEET_EXTENSIONS,
    TEXT_EXTENSIONS,
    convert_document,
)
from media_converter import (
    AUDIO_EXTENSIONS,
    VIDEO_EXTENSIONS,
    available_animation_formats,
    available_media_formats,
    convert_media,
    is_audio_extension,
    is_video_extension,
)


IMAGE_FORMATS = {
    "PNG": ("PNG", ".png"),
    "JPEG": ("JPEG", ".jpg"),
    "AVIF": ("AVIF", ".avif"),
    "GIF": ("GIF", ".gif"),
    "ICO": ("ICO", ".ico"),
    "ICNS": ("ICNS", ".icns"),
    "EPS": ("EPS", ".eps"),
    "PDF": ("PDF", ".pdf"),
    "WEBP": ("WEBP", ".webp"),
    "BMP": ("BMP", ".bmp"),
    "TIFF": ("TIFF", ".tiff"),
}
FORMATS = {
    **IMAGE_FORMATS,
    "JPG": ("JPEG", ".jpg"),
    "SVG": ("SVG", ".svg"),
    "PDFs": ("PDF", ".pdf"),
    "DOCX": ("DOCX", ".docx"),
    "PPTX": ("PPTX", ".pptx"),
    "HTML": ("HTML", ".html"),
    "TXT": ("TXT", ".txt"),
    "RTF": ("RTF", ".rtf"),
    "ODT": ("ODT", ".odt"),
    "CSV": ("CSV", ".csv"),
    "TSV": ("TSV", ".tsv"),
    "XLSX": ("XLSX", ".xlsx"),
    "XLS": ("XLS", ".xls"),
    "ODS": ("ODS", ".ods"),
    "JSON": ("JSON", ".json"),
    "XML": ("XML", ".xml"),
    "MD": ("MD", ".md"),
    "COMPRESS": ("WEBP", ".webp"),
    "ZIP": ("ZIP", ".zip"),
    "MP3": ("MP3", ".mp3"),
    "WAV": ("WAV", ".wav"),
    "FLAC": ("FLAC", ".flac"),
    "AAC": ("AAC", ".aac"),
    "OGG": ("OGG", ".ogg"),
    "M4A": ("M4A", ".m4a"),
    "AIFF": ("AIFF", ".aiff"),
    "WMA": ("WMA", ".wma"),
    "MP4": ("MP4", ".mp4"),
    "MKV": ("MKV", ".mkv"),
    "MOV": ("MOV", ".mov"),
    "AVI": ("AVI", ".avi"),
    "WEBM": ("WEBM", ".webm"),
    "WMV": ("WMV", ".wmv"),
    "FLV": ("FLV", ".flv"),
    "APNG": ("APNG", ".png"),
}
_IMAGE_EXTENSION_FORMATS = {
    extension.casefold(): format_name
    for extension, format_name in Image.registered_extensions().items()
    if format_name in Image.OPEN
}
IMAGE_INPUT_EXTENSIONS = set(_IMAGE_EXTENSION_FORMATS) - {
    *AUDIO_EXTENSIONS,
    *VIDEO_EXTENSIONS,
}
PDF_INPUT_EXTENSIONS = {".pdf"}
IMAGE_OUTPUT_FORMATS = (
    "PNG",
    "JPEG",
    "AVIF",
    "GIF",
    "ICO",
    "ICNS",
    "EPS",
    "PDF",
    "PDFs",
    "WEBP",
    "BMP",
    "TIFF",
    "COMPRESS",
    "ZIP",
)


def _is_animated_image(source: Path) -> bool:
    if source.suffix.casefold() not in IMAGE_INPUT_EXTENSIONS or not source.is_file():
        return False
    try:
        with Image.open(source) as image:
            return getattr(image, "n_frames", 1) > 1
    except (OSError, ValueError):
        return False


def _formats_for_source(source: Path, file_count: int) -> list[str]:
    extension = source.suffix.casefold()
    if extension in IMAGE_INPUT_EXTENSIONS:
        input_format = _IMAGE_EXTENSION_FORMATS[extension]
        formats = [
            name for name in IMAGE_OUTPUT_FORMATS
            if name in {"PDF", "PDFs", "COMPRESS", "ZIP"}
            or IMAGE_FORMATS[name][0] in Image.SAVE
        ]
        formats = [
            name for name in formats
            if name == "ZIP"
            or IMAGE_FORMATS.get(name, (None, None))[0] != input_format
            or name in {"PDF", "PDFs", "COMPRESS"}
        ]
        if "COMPRESS" in formats and "WEBP" not in Image.SAVE:
            formats.remove("COMPRESS")
        if file_count < 2 and "PDFs" in formats:
            formats.remove("PDFs")
        if _is_animated_image(source):
            formats.extend(
                name for name in available_animation_formats() if name not in formats
            )
        return formats
    if extension in WORD_EXTENSIONS:
        formats = [
            "PDF", "PDFs", "HTML", "TXT", "RTF", "ODT", "MD", "JPG", "PNG", "ZIP"
        ]
        if file_count > 1:
            return [name for name in formats if extension != ".odt" or name != "ODT"]
        formats = [
            name for name in formats
            if name != "PDFs" and (extension != ".odt" or name != "ODT")
        ]
        return formats
    if extension in POWERPOINT_EXTENSIONS:
        formats = ["PDF", "JPG", "PNG", "ZIP"]
        if extension in PPTX_TEXT_EXTENSIONS:
            formats.insert(1, "TXT")
        return formats
    if extension in PDF_INPUT_EXTENSIONS:
        return [
            "DOCX", "PPTX", "HTML", "TXT", "RTF", "ODT", "JPG", "PNG",
            "WEBP", "TIFF", "SVG", "ZIP",
        ]
    if extension in SPREADSHEET_EXTENSIONS:
        if extension in {".ods", ".ots"} and not has_excel():
            return ["ZIP"]
        formats = ["TXT", "CSV", "TSV", "HTML", "PDF", "JSON", "XML"]
        if extension in {".xls", ".xlt", ".ods", ".ots"}:
            formats.append("XLSX")
        if has_excel():
            if extension not in {".xls", ".xlt"}:
                formats.append("XLS")
            if extension not in {".ods", ".ots"}:
                formats.append("ODS")
        formats.append("ZIP")
        return formats
    if extension in CSV_EXTENSIONS:
        formats = ["TXT", "XLSX", "HTML", "PDF", "JSON", "XML"]
        formats.append("TSV" if extension == ".csv" else "CSV")
        if has_excel():
            formats.extend(["XLS", "ODS"])
        formats.append("ZIP")
        return formats
    if extension in TEXT_EXTENSIONS:
        formats = [
            "PDF", "HTML", "DOCX", "RTF", "ODT", "CSV", "TSV", "XLSX",
            "JSON", "XML", "MD", "ZIP",
        ]
        if extension in {".htm", ".html"}:
            formats.remove("HTML")
        if extension == ".md":
            formats.remove("MD")
        if extension == ".json":
            formats.remove("JSON")
        if extension == ".xml":
            formats.remove("XML")
        return formats
    if is_audio_extension(extension):
        return [*available_media_formats(extension, source), "ZIP"]
    if is_video_extension(extension):
        return [*available_media_formats(extension, source), "ZIP"]
    return ["ZIP"]


def _category_for_extension(extension: str) -> str:
    if extension in IMAGE_INPUT_EXTENSIONS:
        return "image"
    if extension in WORD_EXTENSIONS:
        return "word"
    if extension in POWERPOINT_EXTENSIONS:
        return "powerpoint"
    if extension in PDF_INPUT_EXTENSIONS:
        return "pdf"
    if extension in SPREADSHEET_EXTENSIONS and (
        extension not in {".ods", ".ots"} or has_excel()
    ):
        return "spreadsheet"
    if extension in CSV_EXTENSIONS:
        return "csv"
    if extension in TEXT_EXTENSIONS:
        return "text"
    if is_audio_extension(extension):
        return "audio"
    if is_video_extension(extension):
        return "video"
    return "other"


def available_formats(sources: list[str | Path]) -> list[str]:
    source_paths = [Path(source) for source in sources]
    if not source_paths:
        return [name for name in IMAGE_OUTPUT_FORMATS if name != "PDFs"]

    capabilities = [
        _formats_for_source(source, len(source_paths))
        for source in source_paths
    ]
    common = [
        name
        for name in capabilities[0]
        if all(name in options for options in capabilities[1:])
    ]
    categories = {
        _category_for_extension(source.suffix.casefold())
        for source in source_paths
    }
    if len(categories) > 1:
        if "PDFs" in common:
            common.remove("PDFs")
    return common


def _available_path(directory: Path, stem: str, extension: str) -> Path:
    candidate = directory / f"{stem}{extension}"
    if not candidate.exists():
        return candidate

    index = 1
    while True:
        suffix = " (converted)" if index == 1 else f" (converted {index - 1})"
        candidate = directory / f"{stem}{suffix}{extension}"
        if not candidate.exists():
            return candidate
        index += 1


def _output_path(source: Path, extension: str) -> Path:
    candidate = source.with_suffix(extension)
    if candidate.resolve() == source.resolve() or candidate.exists():
        return _available_path(source.parent, source.stem, extension)
    return candidate


def _open_static_image(source: Path) -> Image.Image:
    with Image.open(source) as opened_image:
        if getattr(opened_image, "is_animated", False):
            opened_image.seek(0)
        return opened_image.copy()


def _prepare_pdf_image(image: Image.Image) -> Image.Image:
    has_transparency = "A" in image.getbands() or "transparency" in image.info
    if has_transparency:
        rgba = image.convert("RGBA")
        background = Image.new("RGB", rgba.size, "white")
        background.paste(rgba, mask=rgba.getchannel("A"))
        return background
    if image.mode not in ("RGB", "L"):
        return image.convert("RGB")
    return image


def _convert_to_pdf(sources: list[Path], destination: Path) -> Path:
    pages = [_prepare_pdf_image(_open_static_image(source)) for source in sources]
    pages[0].save(
        destination,
        format="PDF",
        save_all=len(pages) > 1,
        append_images=pages[1:],
        resolution=100.0,
    )
    return destination


def _zip_sources(sources: list[Path]) -> Path:
    first_source = sources[0]
    stem = first_source.stem if len(sources) == 1 else "files"
    destination = _available_path(first_source.parent, stem, ".zip")

    used_names: set[str] = set()
    with zipfile.ZipFile(destination, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for source in sources:
            name = source.name
            if name.casefold() in used_names:
                number = 2
                while True:
                    name = f"{source.stem} ({number}){source.suffix}"
                    if name.casefold() not in used_names:
                        break
                    number += 1
            used_names.add(name.casefold())
            archive.write(source, arcname=name)
    return destination


def _compress_image(source: Path) -> Path:
    image = _open_static_image(source)
    has_transparency = "A" in image.getbands() or "transparency" in image.info
    if image.mode not in ("RGB", "RGBA"):
        image = image.convert("RGBA" if has_transparency else "RGB")

    destination = _available_path(
        source.parent,
        f"{source.stem} (compressed)",
        ".webp",
    )
    original_size = source.stat().st_size
    for quality in (75, 60, 45, 30, 20):
        compressed = BytesIO()
        image.save(compressed, format="WEBP", quality=quality, method=6)
        data = compressed.getvalue()
        if len(data) < original_size:
            destination.write_bytes(data)
            return destination
    raise ValueError(f"{source.name}: compression could not reduce the file size.")


def convert_image(source: str | Path, target_format: str) -> Path:
    source_path = Path(source)
    format_name = target_format.upper()
    if format_name == "JPG":
        format_name = "JPEG"
    if format_name not in FORMATS:
        raise ValueError(f"Unsupported output format: {target_format}")
    if not source_path.is_file():
        raise FileNotFoundError(f"File not found: {source_path}")

    if format_name in (
        "ZIP", "PDFS", "DOCX", "PPTX", "HTML", "TXT", "CSV", "XLSX",
        "MP3", "WAV", "FLAC", "AAC", "OGG", "M4A", "AIFF", "WMA",
        "MP4", "MKV", "MOV", "AVI", "WEBM", "WMV", "FLV", "APNG",
    ):
        raise ValueError(f"{format_name} conversion requires the file converter.")
    if format_name == "COMPRESS":
        return _compress_image(source_path)
    if format_name == "PDF":
        return _convert_to_pdf(
            [source_path], _output_path(source_path, IMAGE_FORMATS[format_name][1])
        )
    if format_name not in IMAGE_FORMATS:
        raise ValueError(f"{format_name} conversion requires the file converter.")

    image_format, extension = IMAGE_FORMATS[format_name]
    image = _open_static_image(source_path)

    has_transparency = "A" in image.getbands() or "transparency" in image.info
    if format_name == "JPEG":
        if has_transparency:
            rgba = image.convert("RGBA")
            background = Image.new("RGB", rgba.size, "white")
            background.paste(rgba, mask=rgba.getchannel("A"))
            image = background
        elif image.mode not in ("RGB", "L"):
            image = image.convert("RGB")
    elif format_name in ("WEBP", "AVIF") and image.mode not in ("RGB", "RGBA", "L"):
        image = image.convert("RGBA" if has_transparency else "RGB")
    elif format_name == "BMP" and image.mode not in ("1", "L", "P", "RGB"):
        if has_transparency:
            rgba = image.convert("RGBA")
            background = Image.new("RGB", rgba.size, "white")
            background.paste(rgba, mask=rgba.getchannel("A"))
            image = background
        else:
            image = image.convert("RGB")
    elif format_name == "PNG" and image.mode not in (
        "1", "L", "LA", "P", "RGB", "RGBA", "I", "I;16"
    ):
        image = image.convert("RGB")
    elif format_name == "GIF" and image.mode not in ("1", "L", "P"):
        image = image.convert("P", palette=Image.Palette.ADAPTIVE)
    elif format_name == "ICO" and image.mode not in ("RGBA", "RGB"):
        image = image.convert("RGBA")
    elif format_name == "ICNS" and image.mode not in ("RGBA", "RGB"):
        image = image.convert("RGBA")
    elif format_name == "EPS" and image.mode not in ("RGB", "L"):
        image = image.convert("RGB")

    destination = _output_path(source_path, extension)
    if format_name in ("JPEG", "WEBP", "AVIF"):
        save_options = {"quality": 90}
    else:
        save_options = {}
    image.save(destination, format=image_format, **save_options)
    return destination


def convert_files(
    sources: list[str | Path], target_format: str
) -> tuple[list[Path], list[str]]:
    source_paths = [Path(source) for source in sources]
    format_name = target_format.upper()
    if not source_paths:
        return [], []

    if format_name == "ZIP":
        try:
            return [_zip_sources(source_paths)], []
        except OSError as error:
            return [], [str(error)]

    if format_name == "COMPRESS":
        converted: list[Path] = []
        failures: list[str] = []
        for source in source_paths:
            try:
                converted.append(_compress_image(source))
            except (OSError, ValueError) as error:
                failures.append(f"{source.name}: {error}")
        return converted, failures

    if format_name == "PDFS":
        converted: list[Path] = []
        failures: list[str] = []
        for source in source_paths:
            try:
                converted.append(_convert_file_to_pdf(source))
            except (OSError, ValueError) as error:
                failures.append(f"{source.name}: {error}")
        return converted, failures

    if format_name == "PDF" and len(source_paths) > 1:
        if all(
            source.suffix.casefold() in IMAGE_INPUT_EXTENSIONS
            for source in source_paths
        ):
            destination = _available_path(source_paths[0].parent, "images", ".pdf")
            try:
                return [_convert_to_pdf(source_paths, destination)], []
            except (OSError, ValueError) as error:
                return [], [str(error)]
        if all(
            source.suffix.casefold() in WORD_EXTENSIONS
            for source in source_paths
        ):
            try:
                return [_combine_word_files_to_pdf(source_paths)], []
            except (OSError, ValueError) as error:
                return [], [str(error)]

    converted: list[Path] = []
    failures: list[str] = []
    for source in source_paths:
        try:
            extension = source.suffix.casefold()
            media_formats = set(available_media_formats(extension, source))
            if _is_animated_image(source):
                media_formats.update(available_animation_formats())
            if format_name in media_formats:
                output_extension = FORMATS[format_name][1]
                converted.append(
                    convert_media(
                        source,
                        format_name,
                        _output_path(source, output_extension),
                    )
                )
            elif format_name == "PDF":
                converted.append(_convert_file_to_pdf(source))
            elif format_name == "TXT" and (
                extension in TEXT_EXTENSIONS
                | CSV_EXTENSIONS
                | SPREADSHEET_EXTENSIONS
                | PDF_INPUT_EXTENSIONS
                | WORD_EXTENSIONS
                | PPTX_TEXT_EXTENSIONS
            ):
                converted.extend(
                    convert_document(source, format_name, _output_path(source, ".txt"))
                )
            elif format_name == "HTML" and extension in WORD_EXTENSIONS:
                from office_converter import convert_word_to_html

                converted.append(
                    convert_word_to_html(source, _output_path(source, ".html"))
                )
            elif format_name == "HTML" and extension in PDF_INPUT_EXTENSIONS:
                from pdf_converter import convert_pdf_to_html

                converted.append(
                    convert_pdf_to_html(source, _output_path(source, ".html"))
                )
            elif format_name == "RTF" and extension in WORD_EXTENSIONS:
                from office_converter import convert_word_to_rtf

                converted.append(
                    convert_word_to_rtf(source, _output_path(source, ".rtf"))
                )
            elif format_name == "ODT" and extension in WORD_EXTENSIONS:
                from office_converter import convert_word_to_odt

                converted.append(
                    convert_word_to_odt(source, _output_path(source, ".odt"))
                )
            elif format_name == "ODT" and extension in PDF_INPUT_EXTENSIONS:
                from office_converter import convert_pdf_to_odt

                converted.append(
                    convert_pdf_to_odt(source, _output_path(source, ".odt"))
                )
            elif format_name == "ODT" and extension in TEXT_EXTENSIONS:
                converted.extend(
                    convert_document(source, format_name, _output_path(source, ".odt"))
                )
            elif format_name == "MD" and extension in WORD_EXTENSIONS:
                from office_converter import extract_word_text

                markdown_text = extract_word_text(source)
                destination = _output_path(source, ".md")
                destination.write_text(markdown_text, encoding="utf-8")
                converted.append(destination)
            elif format_name == "RTF" and extension in PDF_INPUT_EXTENSIONS:
                from office_converter import convert_pdf_to_rtf

                converted.append(
                    convert_pdf_to_rtf(source, _output_path(source, ".rtf"))
                )
            elif format_name == "RTF" and extension in TEXT_EXTENSIONS:
                converted.extend(
                    convert_document(source, format_name, _output_path(source, ".rtf"))
                )
            elif format_name == "MD" and extension in TEXT_EXTENSIONS:
                converted.extend(
                    convert_document(source, format_name, _output_path(source, ".md"))
                )
            elif format_name == "HTML" and (
                extension in TEXT_EXTENSIONS
                | CSV_EXTENSIONS
                | SPREADSHEET_EXTENSIONS
            ):
                converted.extend(
                    convert_document(source, format_name, _output_path(source, ".html"))
                )
            elif format_name == "DOCX" and extension in PDF_INPUT_EXTENSIONS:
                from office_converter import convert_pdf_to_word

                converted.append(
                    convert_pdf_to_word(source, _output_path(source, ".docx"))
                )
            elif format_name in {"JPG", "PNG"} and extension in (
                WORD_EXTENSIONS | POWERPOINT_EXTENSIONS
            ):
                converted.extend(_convert_office_to_images(source, format_name))
            elif format_name in {"JPG", "PNG", "WEBP", "TIFF", "SVG"} and (
                extension in PDF_INPUT_EXTENSIONS
            ):
                from pdf_converter import convert_pdf_to_images

                converted.extend(convert_pdf_to_images(source, format_name))
            elif format_name == "DOCX" and extension in TEXT_EXTENSIONS:
                converted.extend(
                    convert_document(source, format_name, _output_path(source, ".docx"))
                )
            elif format_name == "PPTX" and extension in PDF_INPUT_EXTENSIONS:
                from pdf_converter import convert_pdf_to_pptx

                converted.append(
                    convert_pdf_to_pptx(source, _output_path(source, ".pptx"))
                )
            elif format_name in (
                "CSV", "TSV", "XLSX", "XLS", "ODS", "JSON", "XML"
            ) and (
                extension in TEXT_EXTENSIONS
                | CSV_EXTENSIONS
                | SPREADSHEET_EXTENSIONS
            ):
                output_extension = {
                    "CSV": ".csv",
                    "TSV": ".tsv",
                    "XLSX": ".xlsx",
                    "XLS": ".xls",
                    "ODS": ".ods",
                    "JSON": ".json",
                    "XML": ".xml",
                }[format_name]
                converted.extend(
                    convert_document(
                        source,
                        format_name,
                        _output_path(source, output_extension),
                    )
                )
            else:
                converted.append(convert_image(source, format_name))
        except (OSError, ValueError) as error:
            failures.append(f"{source.name}: {error}")
    return converted, failures


def _convert_file_to_pdf(source: Path) -> Path:
    extension = source.suffix.casefold()
    if extension in IMAGE_INPUT_EXTENSIONS:
        return convert_image(source, "PDF")
    if extension in WORD_EXTENSIONS | POWERPOINT_EXTENSIONS:
        from office_converter import convert_office_to_pdf

        return convert_office_to_pdf(source, _output_path(source, ".pdf"))
    if extension in SPREADSHEET_EXTENSIONS | CSV_EXTENSIONS | TEXT_EXTENSIONS:
        return convert_document(source, "PDF", _output_path(source, ".pdf"))[0]
    raise ValueError(f"{source.name}: PDF conversion isn't supported for this file type.")


def _convert_office_to_images(source: Path, target_format: str) -> list[Path]:
    import tempfile
    from office_converter import convert_office_to_pdf
    from pdf_converter import convert_pdf_to_images

    with tempfile.TemporaryDirectory(prefix="format-converter-") as temp_dir:
        pdf_path = convert_office_to_pdf(source, Path(temp_dir) / "document.pdf")
        return convert_pdf_to_images(
            pdf_path,
            target_format,
            output_directory=source.parent,
            output_stem=source.stem,
        )


def _combine_word_files_to_pdf(sources: list[Path]) -> Path:
    import tempfile
    import pymupdf
    from office_converter import convert_office_to_pdf

    destination = _available_path(sources[0].parent, "documents", ".pdf")
    with tempfile.TemporaryDirectory(prefix="format-converter-") as temp_dir:
        temporary_pdfs = []
        for index, source in enumerate(sources):
            temporary_pdf = Path(temp_dir) / f"document-{index + 1}.pdf"
            temporary_pdfs.append(convert_office_to_pdf(source, temporary_pdf))

        with pymupdf.open() as merged:
            for temporary_pdf in temporary_pdfs:
                with pymupdf.open(temporary_pdf) as document:
                    merged.insert_pdf(document)
            merged.save(destination)
    return destination
