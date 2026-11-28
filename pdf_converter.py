import tempfile
from io import BytesIO
from pathlib import Path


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


def convert_pdf_to_html(source: Path, destination: Path) -> Path:
    import pymupdf

    with pymupdf.open(source) as document:
        if document.page_count == 0:
            raise ValueError(f"{source.name}: PDF has no pages.")
        pages = [page.get_text("html") for page in document]

    html = (
        "<!doctype html>\n"
        '<html lang="en"><head><meta charset="utf-8">'
        f"<title>{source.stem}</title>"
        "<style>body{background:#eee;margin:0;padding:1rem}"
        ".page{background:white;box-shadow:0 1px 5px #999;margin:1rem auto;"
        "width:max-content;max-width:100%;page-break-after:always}</style>"
        "</head><body>"
        + "".join(f'<section class="page">{page}</section>' for page in pages)
        + "</body></html>"
    )
    destination.write_text(html, encoding="utf-8")
    return destination


def convert_pdf_to_pngs(source: Path) -> list[Path]:
    import pymupdf

    outputs = []
    with pymupdf.open(source) as document:
        if document.page_count == 0:
            raise ValueError(f"{source.name}: PDF has no pages.")
        for index, page in enumerate(document, start=1):
            output = _available_path(
                source.parent,
                f"{source.stem}-page-{index:03d}",
                ".png",
            )
            pixmap = page.get_pixmap(matrix=pymupdf.Matrix(2, 2), alpha=False)
            pixmap.save(output)
            outputs.append(output)
    return outputs


def convert_pdf_to_images(
    source: Path,
    target_format: str,
    output_directory: Path | None = None,
    output_stem: str | None = None,
) -> list[Path]:
    import pymupdf
    from PIL import Image

    image_formats = {
        "JPG": ("JPEG", ".jpg"),
        "JPEG": ("JPEG", ".jpg"),
        "PNG": ("PNG", ".png"),
        "WEBP": ("WEBP", ".webp"),
        "TIFF": ("TIFF", ".tiff"),
        "BMP": ("BMP", ".bmp"),
    }
    format_name = target_format.upper()
    directory = output_directory or source.parent
    stem = output_stem or source.stem
    outputs = []
    with pymupdf.open(source) as document:
        if document.page_count == 0:
            raise ValueError(f"{source.name}: PDF has no pages.")
        for index, page in enumerate(document, start=1):
            page_stem = f"{stem}-page-{index:03d}"
            if format_name == "SVG":
                output = _available_path(directory, page_stem, ".svg")
                output.write_text(page.get_svg_image(), encoding="utf-8")
            elif format_name in image_formats:
                image_format, extension = image_formats[format_name]
                output = _available_path(directory, page_stem, extension)
                pixmap = page.get_pixmap(matrix=pymupdf.Matrix(2, 2), alpha=False)
                with Image.open(BytesIO(pixmap.tobytes("png"))) as rendered:
                    image = rendered
                    if format_name in {"JPG", "JPEG", "BMP"} and image.mode not in {
                        "RGB",
                        "L",
                    }:
                        image = image.convert("RGB")
                    image.save(output, format=image_format)
            else:
                raise ValueError(f"PDF page output {format_name} isn't supported.")
            outputs.append(output)
    return outputs


def convert_pdf_to_pptx(source: Path, destination: Path) -> Path:
    import pythoncom
    import pymupdf
    import win32com.client

    with tempfile.TemporaryDirectory(prefix="format-converter-") as temp_dir:
        rendered_pages = []
        with pymupdf.open(source) as document:
            if document.page_count == 0:
                raise ValueError(f"{source.name}: PDF has no pages.")
            first_page = document[0]
            slide_width = float(first_page.rect.width)
            slide_height = float(first_page.rect.height)
            for index, page in enumerate(document):
                pixmap = page.get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5), alpha=False)
                page_image = Path(temp_dir) / f"page-{index + 1}.png"
                pixmap.save(page_image)
                rendered_pages.append(
                    (page_image, float(page.rect.width), float(page.rect.height))
                )

        pythoncom.CoInitialize()
        application = None
        presentation = None
        try:
            try:
                application = win32com.client.DispatchEx("PowerPoint.Application")
                application.DisplayAlerts = 1
                application.AutomationSecurity = 3
                application.WindowState = 2
                presentation = application.Presentations.Add(WithWindow=False)
                presentation.PageSetup.SlideWidth = slide_width
                presentation.PageSetup.SlideHeight = slide_height

                for index, (page_image, page_width, page_height) in enumerate(
                    rendered_pages, start=1
                ):
                    slide = presentation.Slides.Add(index, 12)
                    scale = min(
                        slide_width / page_width,
                        slide_height / page_height,
                    )
                    width = page_width * scale
                    height = page_height * scale
                    left = (slide_width - width) / 2
                    top = (slide_height - height) / 2
                    slide.Shapes.AddPicture(
                        str(page_image),
                        False,
                        True,
                        left,
                        top,
                        width,
                        height,
                    )
                presentation.SaveAs(str(destination), 24)
            except pythoncom.com_error as error:
                if destination.exists():
                    destination.unlink()
                details = error.excepinfo[2] if error.excepinfo else str(error)
                raise ValueError(
                    f"{source.name}: PowerPoint could not convert this PDF: {details}"
                ) from error
            finally:
                if presentation is not None:
                    try:
                        presentation.Close()
                    finally:
                        if application is not None:
                            application.Quit()
                elif application is not None:
                    application.Quit()
        finally:
            pythoncom.CoUninitialize()

    if not destination.is_file():
        raise OSError(f"{source.name}: PowerPoint did not create the presentation.")
    return destination
