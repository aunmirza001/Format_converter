from pathlib import Path
from functools import lru_cache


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


def is_office_document(source: str | Path) -> bool:
    return Path(source).suffix.casefold() in WORD_EXTENSIONS | POWERPOINT_EXTENSIONS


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
    import win32com.client

    pythoncom.CoInitialize()
    application = None
    workbook = None
    try:
        try:
            application = win32com.client.DispatchEx("Excel.Application")
            application.Visible = False
            application.DisplayAlerts = False
            application.AutomationSecurity = 3
            workbook = application.Workbooks.Open(
                str(source.resolve()),
                UpdateLinks=0,
                ReadOnly=True,
                AddToMru=False,
            )
            tables = []
            for sheet in workbook.Worksheets:
                used_range = sheet.UsedRange
                values = used_range.Value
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
        except pythoncom.com_error as error:
            details = error.excepinfo[2] if error.excepinfo else str(error)
            raise ValueError(
                f"{source.name}: Excel could not read this spreadsheet: {details}"
            ) from error
        finally:
            if workbook is not None:
                try:
                    workbook.Close(False)
                finally:
                    if application is not None:
                        application.Quit()
            elif application is not None:
                application.Quit()
    finally:
        pythoncom.CoUninitialize()


def convert_spreadsheet_with_excel(
    source: Path, destination: Path, target_format: str
) -> Path:
    import pythoncom
    import win32com.client

    file_formats = {"XLSX": 51, "XLS": 56, "ODS": 60}
    format_name = target_format.upper()
    if format_name not in file_formats:
        raise ValueError(f"Unsupported Excel output format: {target_format}")

    pythoncom.CoInitialize()
    application = None
    workbook = None
    try:
        try:
            application = win32com.client.DispatchEx("Excel.Application")
            application.Visible = False
            application.DisplayAlerts = False
            application.AutomationSecurity = 3
            workbook = application.Workbooks.Open(
                str(source.resolve()),
                UpdateLinks=0,
                ReadOnly=True,
                AddToMru=False,
            )
            workbook.SaveAs(str(destination), FileFormat=file_formats[format_name])
        except pythoncom.com_error as error:
            if destination.exists():
                destination.unlink()
            details = error.excepinfo[2] if error.excepinfo else str(error)
            raise ValueError(
                f"{source.name}: Excel could not convert this spreadsheet to "
                f"{format_name}: {details}"
            ) from error
        finally:
            if workbook is not None:
                try:
                    workbook.Close(False)
                finally:
                    if application is not None:
                        application.Quit()
            elif application is not None:
                application.Quit()
    finally:
        pythoncom.CoUninitialize()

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
    import win32com.client

    pythoncom.CoInitialize()
    application = None
    document = None
    try:
        try:
            application = win32com.client.DispatchEx("Word.Application")
            application.Visible = False
            application.DisplayAlerts = 0
            application.AutomationSecurity = 3
            document = application.Documents.Open(
                str(source.resolve()),
                ConfirmConversions=False,
                ReadOnly=True,
                AddToRecentFiles=False,
            )
            text = str(document.Content.Text)
        except pythoncom.com_error as error:
            details = error.excepinfo[2] if error.excepinfo else str(error)
            raise ValueError(
                f"{source.name}: Word could not extract document text: {details}"
            ) from error
        finally:
            if document is not None:
                try:
                    document.Close(False)
                finally:
                    if application is not None:
                        application.Quit()
            elif application is not None:
                application.Quit()
    finally:
        pythoncom.CoUninitialize()
    return text


def convert_office_to_pdf(source: Path, destination: Path) -> Path:
    import pythoncom
    import win32com.client

    extension = source.suffix.casefold()
    pythoncom.CoInitialize()
    application = None
    document = None
    try:
        try:
            if extension in WORD_EXTENSIONS:
                application = win32com.client.DispatchEx("Word.Application")
                application.Visible = False
                application.DisplayAlerts = 0
                application.AutomationSecurity = 3
                document = application.Documents.Open(
                    str(source.resolve()),
                    ConfirmConversions=False,
                    ReadOnly=True,
                    AddToRecentFiles=False,
                )
                document.ExportAsFixedFormat(str(destination), 17)
            elif extension in POWERPOINT_EXTENSIONS:
                application = win32com.client.DispatchEx("PowerPoint.Application")
                application.DisplayAlerts = 1
                application.AutomationSecurity = 3
                application.WindowState = 2
                document = application.Presentations.Open(
                    str(source.resolve()),
                    ReadOnly=True,
                    Untitled=False,
                    WithWindow=False,
                )
                document.SaveAs(str(destination), 32)
            else:
                raise ValueError(f"Unsupported Office file: {source.suffix}")
        except pythoncom.com_error as error:
            if destination.exists():
                destination.unlink()
            details = error.excepinfo[2] if error.excepinfo else str(error)
            raise ValueError(
                f"{source.name}: Office could not convert this file to PDF: {details}"
            ) from error
        finally:
            if document is not None:
                try:
                    if extension in WORD_EXTENSIONS:
                        document.Close(False)
                    else:
                        document.Close()
                finally:
                    if application is not None:
                        application.Quit()
            elif application is not None:
                application.Quit()
    finally:
        pythoncom.CoUninitialize()

    if not destination.is_file():
        raise OSError(f"{source.name}: Office did not create the PDF.")
    return destination


def convert_word_to_html(source: Path, destination: Path) -> Path:
    import pythoncom
    import win32com.client

    if source.suffix.casefold() not in WORD_EXTENSIONS:
        raise ValueError(f"Unsupported Word file: {source.suffix}")

    pythoncom.CoInitialize()
    application = None
    document = None
    try:
        try:
            application = win32com.client.DispatchEx("Word.Application")
            application.Visible = False
            application.DisplayAlerts = 0
            application.AutomationSecurity = 3
            document = application.Documents.Open(
                str(source.resolve()),
                ConfirmConversions=False,
                ReadOnly=True,
                AddToRecentFiles=False,
            )
            document.SaveAs2(str(destination), 10)
        except pythoncom.com_error as error:
            if destination.exists():
                destination.unlink()
            details = error.excepinfo[2] if error.excepinfo else str(error)
            raise ValueError(
                f"{source.name}: Word could not convert this file to HTML: {details}"
            ) from error
        finally:
            if document is not None:
                try:
                    document.Close(False)
                finally:
                    if application is not None:
                        application.Quit()
            elif application is not None:
                application.Quit()
    finally:
        pythoncom.CoUninitialize()

    if not destination.is_file():
        raise OSError(f"{source.name}: Word did not create the HTML file.")
    return destination


def convert_pdf_to_word(source: Path, destination: Path) -> Path:
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    application = None
    document = None
    try:
        try:
            application = win32com.client.DispatchEx("Word.Application")
            application.Visible = False
            application.DisplayAlerts = 0
            application.AutomationSecurity = 3
            document = application.Documents.Open(
                str(source.resolve()),
                ConfirmConversions=False,
                ReadOnly=True,
                AddToRecentFiles=False,
            )
            document.SaveAs2(str(destination), 16)
        except pythoncom.com_error as error:
            if destination.exists():
                destination.unlink()
            details = error.excepinfo[2] if error.excepinfo else str(error)
            raise ValueError(
                f"{source.name}: Word could not convert this PDF to DOCX: {details}"
            ) from error
        finally:
            if document is not None:
                try:
                    document.Close(False)
                finally:
                    if application is not None:
                        application.Quit()
            elif application is not None:
                application.Quit()
    finally:
        pythoncom.CoUninitialize()

    if not destination.is_file():
        raise OSError(f"{source.name}: Word did not create the DOCX file.")
    return destination


def _convert_with_word_to_format(
    source: Path,
    destination: Path,
    file_format: int,
    output_name: str,
) -> Path:
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    application = None
    document = None
    try:
        try:
            application = win32com.client.DispatchEx("Word.Application")
            application.Visible = False
            application.DisplayAlerts = 0
            application.AutomationSecurity = 3
            document = application.Documents.Open(
                str(source.resolve()),
                ConfirmConversions=False,
                ReadOnly=True,
                AddToRecentFiles=False,
            )
            document.SaveAs2(str(destination), file_format)
        except pythoncom.com_error as error:
            if destination.exists():
                destination.unlink()
            details = error.excepinfo[2] if error.excepinfo else str(error)
            raise ValueError(
                f"{source.name}: Word could not convert this file to {output_name}: {details}"
            ) from error
        finally:
            if document is not None:
                try:
                    document.Close(False)
                finally:
                    if application is not None:
                        application.Quit()
            elif application is not None:
                application.Quit()
    finally:
        pythoncom.CoUninitialize()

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
    import win32com.client

    pythoncom.CoInitialize()
    application = None
    document = None
    try:
        try:
            application = win32com.client.DispatchEx("Word.Application")
            application.Visible = False
            application.DisplayAlerts = 0
            application.AutomationSecurity = 3
            document = application.Documents.Add()
            document.Content.Text = text
            document.SaveAs2(str(destination), 23)
        except pythoncom.com_error as error:
            if destination.exists():
                destination.unlink()
            details = error.excepinfo[2] if error.excepinfo else str(error)
            raise ValueError(
                f"Word could not convert the text to ODT: {details}"
            ) from error
        finally:
            if document is not None:
                try:
                    document.Close(False)
                finally:
                    if application is not None:
                        application.Quit()
            elif application is not None:
                application.Quit()
    finally:
        pythoncom.CoUninitialize()

    if not destination.is_file():
        raise OSError("Word did not create the ODT file.")
    return destination
