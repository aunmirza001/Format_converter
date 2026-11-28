from contextlib import contextmanager
from functools import lru_cache
from pathlib import Path
from typing import Any, Iterator


WORD_EXTENSIONS = {
    ".doc",
    ".docm",
    ".docx",
    ".dot",
    ".dotm",
    ".dotx",
    ".odt",
    ".ott",
    ".rtf",
}
POWERPOINT_EXTENSIONS = {
    ".pot",
    ".potm",
    ".potx",
    ".pps",
    ".ppsm",
    ".ppsx",
    ".ppt",
    ".pptm",
    ".pptx",
}


@contextmanager
def _office_application(
    program_id: str, **settings: bool | int
) -> Iterator[Any]:
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    application = None
    try:
        application = win32com.client.DispatchEx(program_id)
        for name, value in settings.items():
            setattr(application, name, value)
        application.AutomationSecurity = 3
        yield application
    finally:
        try:
            if application is not None:
                application.Quit()
        finally:
            pythoncom.CoUninitialize()


@contextmanager
def _word_document(application: Any, source: Path) -> Iterator[Any]:
    document = application.Documents.Open(
        str(source.resolve()),
        ConfirmConversions=False,
        ReadOnly=True,
        AddToRecentFiles=False,
    )
    try:
        yield document
    finally:
        document.Close(False)


@lru_cache(maxsize=1)
def has_excel() -> bool:
    import winreg

    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Excel.Application\CLSID"):
            return True
    except OSError:
        return False


def read_spreadsheet_with_excel(source: Path) -> list[tuple[str, list[list[str]]]]:
    import pythoncom

    try:
        with _office_application(
            "Excel.Application",
            Visible=False,
            DisplayAlerts=False,
        ) as application:
            workbook = application.Workbooks.Open(
                str(source.resolve()),
                UpdateLinks=0,
                ReadOnly=True,
                AddToMru=False,
            )
            try:
                tables = []
                for sheet in workbook.Worksheets:
                    values = sheet.UsedRange.Value
                    if values is None:
                        rows = []
                    elif not isinstance(values, tuple):
                        rows = [[str(values)]]
                    elif values and isinstance(values[0], tuple):
                        rows = [
                            ["" if value is None else str(value) for value in row]
                            for row in values
                        ]
                    else:
                        rows = [["" if value is None else str(value) for value in values]]
                    tables.append((str(sheet.Name), rows))
                return tables
            finally:
                workbook.Close(False)
    except pythoncom.com_error as error:
        details = error.excepinfo[2] if error.excepinfo else str(error)
        raise ValueError(
            f"{source.name}: Excel could not read this spreadsheet: {details}"
        ) from error


def convert_spreadsheet_with_excel(
    source: Path, destination: Path, target_format: str
) -> Path:
    import pythoncom

    file_formats = {"XLSX": 51, "XLS": 56, "ODS": 60}
    format_name = target_format.upper()
    if format_name not in file_formats:
        raise ValueError(f"Unsupported Excel output format: {target_format}")

    try:
        with _office_application(
            "Excel.Application",
            Visible=False,
            DisplayAlerts=False,
        ) as application:
            workbook = application.Workbooks.Open(
                str(source.resolve()),
                UpdateLinks=0,
                ReadOnly=True,
                AddToMru=False,
            )
            try:
                workbook.SaveAs(
                    str(destination),
                    FileFormat=file_formats[format_name],
                )
            finally:
                workbook.Close(False)
    except pythoncom.com_error as error:
        if destination.exists():
            destination.unlink()
        details = error.excepinfo[2] if error.excepinfo else str(error)
        raise ValueError(
            f"{source.name}: Excel could not convert this spreadsheet to "
            f"{format_name}: {details}"
        ) from error

    if not destination.is_file():
        raise OSError(f"{source.name}: Excel did not create the {format_name} file.")
    return destination


def extract_word_text(source: Path) -> str:
    if source.suffix.casefold() in {".docx", ".docm", ".dotx", ".dotm"}:
        from docx import Document

        document = Document(source)
        parts = [paragraph.text for paragraph in document.paragraphs]
        for table in document.tables:
            parts.extend(
                "\t".join(cell.text for cell in row.cells)
                for row in table.rows
            )
        return "\n".join(part for part in parts if part)

    import pythoncom

    try:
        with _office_application(
            "Word.Application",
            Visible=False,
            DisplayAlerts=0,
        ) as application:
            with _word_document(application, source) as document:
                text = str(document.Content.Text)
    except pythoncom.com_error as error:
        details = error.excepinfo[2] if error.excepinfo else str(error)
        raise ValueError(
            f"{source.name}: Word could not extract document text: {details}"
        ) from error
    return text


def convert_office_to_pdf(source: Path, destination: Path) -> Path:
    import pythoncom

    extension = source.suffix.casefold()
    if extension in WORD_EXTENSIONS:
        return _convert_with_word_to_format(source, destination, 17, "PDF")
    if extension not in POWERPOINT_EXTENSIONS:
        raise ValueError(f"Unsupported Office file: {source.suffix}")

    try:
        with _office_application(
            "PowerPoint.Application",
            DisplayAlerts=1,
            WindowState=2,
        ) as application:
            document = application.Presentations.Open(
                str(source.resolve()),
                ReadOnly=True,
                Untitled=False,
                WithWindow=False,
            )
            try:
                document.SaveAs(str(destination), 32)
            finally:
                document.Close()
    except pythoncom.com_error as error:
        if destination.exists():
            destination.unlink()
        details = error.excepinfo[2] if error.excepinfo else str(error)
        raise ValueError(
            f"{source.name}: Office could not convert this file to PDF: {details}"
        ) from error

    if not destination.is_file():
        raise OSError(f"{source.name}: Office did not create the PDF.")
    return destination


def convert_word_to_html(source: Path, destination: Path) -> Path:
    if source.suffix.casefold() not in WORD_EXTENSIONS:
        raise ValueError(f"Unsupported Word file: {source.suffix}")
    return _convert_with_word_to_format(source, destination, 10, "HTML")


def convert_pdf_to_word(source: Path, destination: Path) -> Path:
    return _convert_with_word_to_format(source, destination, 16, "DOCX")


def _convert_with_word_to_format(
    source: Path,
    destination: Path,
    file_format: int,
    output_name: str,
) -> Path:
    import pythoncom

    try:
        with _office_application(
            "Word.Application",
            Visible=False,
            DisplayAlerts=0,
        ) as application:
            with _word_document(application, source) as document:
                document.SaveAs2(str(destination), file_format)
    except pythoncom.com_error as error:
        if destination.exists():
            destination.unlink()
        details = error.excepinfo[2] if error.excepinfo else str(error)
        raise ValueError(
            f"{source.name}: Word could not convert this file to {output_name}: {details}"
        ) from error

    if not destination.is_file():
        raise OSError(f"{source.name}: Word did not create the {output_name} file.")
    return destination


def convert_word_to_rtf(source: Path, destination: Path) -> Path:
    if source.suffix.casefold() not in WORD_EXTENSIONS:
        raise ValueError(f"Unsupported Word file: {source.suffix}")
    return _convert_with_word_to_format(source, destination, 6, "RTF")


def convert_pdf_to_rtf(source: Path, destination: Path) -> Path:
    return _convert_with_word_to_format(source, destination, 6, "RTF")


def convert_word_to_odt(source: Path, destination: Path) -> Path:
    if source.suffix.casefold() not in WORD_EXTENSIONS:
        raise ValueError(f"Unsupported Word file: {source.suffix}")
    return _convert_with_word_to_format(source, destination, 23, "ODT")


def convert_pdf_to_odt(source: Path, destination: Path) -> Path:
    return _convert_with_word_to_format(source, destination, 23, "ODT")


def convert_text_to_odt(text: str, destination: Path) -> Path:
    import pythoncom

    try:
        with _office_application(
            "Word.Application",
            Visible=False,
            DisplayAlerts=0,
        ) as application:
            document = application.Documents.Add()
            try:
                document.Content.Text = text
                document.SaveAs2(str(destination), 23)
            finally:
                document.Close(False)
    except pythoncom.com_error as error:
        if destination.exists():
            destination.unlink()
        details = error.excepinfo[2] if error.excepinfo else str(error)
        raise ValueError(
            f"Word could not convert the text to ODT: {details}"
        ) from error

    if not destination.is_file():
        raise OSError("Word did not create the ODT file.")
    return destination
