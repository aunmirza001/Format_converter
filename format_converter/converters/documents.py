import csv
import html
import io
import json
import posixpath
import re
import textwrap
import zipfile
from html.parser import HTMLParser
from pathlib import Path
from xml.etree import ElementTree

from ..paths import available_path as _available_path


SPREADSHEET_EXTENSIONS = {
    ".xls",
    ".xlsx",
    ".xlsm",
    ".xlt",
    ".xltx",
    ".xltm",
    ".ods",
    ".ots",
}
CSV_EXTENSIONS = {".csv", ".tsv"}
PPTX_TEXT_EXTENSIONS = {".pptx", ".pptm", ".ppsx", ".ppsm", ".potx", ".potm"}
TEXT_EXTENSIONS = {
    ".bat",
    ".c",
    ".cfg",
    ".cmd",
    ".cpp",
    ".cs",
    ".css",
    ".go",
    ".h",
    ".htm",
    ".html",
    ".ini",
    ".java",
    ".js",
    ".json",
    ".log",
    ".md",
    ".ps1",
    ".py",
    ".rs",
    ".sh",
    ".sql",
    ".toml",
    ".ts",
    ".txt",
    ".xml",
    ".yaml",
    ".yml",
}

_PRESENTATION_NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}


class _HTMLTextParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.parts: list[str] = []
        self._ignored_tags: list[str] = []

    def handle_starttag(self, tag: str, _attrs: list[tuple[str, str | None]]) -> None:
        if tag in {"script", "style"}:
            self._ignored_tags.append(tag)
        elif tag in {"br", "p", "div", "li", "tr", "h1", "h2", "h3"}:
            self.parts.append("\n")

    def handle_endtag(self, tag: str) -> None:
        if self._ignored_tags and tag == self._ignored_tags[-1]:
            self._ignored_tags.pop()
        elif tag in {"p", "div", "li", "tr", "h1", "h2", "h3"}:
            self.parts.append("\n")

    def handle_data(self, data: str) -> None:
        if not self._ignored_tags:
            self.parts.append(data)


def _read_text_file(source: Path) -> str:
    data = source.read_bytes()
    for encoding in ("utf-8-sig", "utf-16"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    try:
        return data.decode("cp1252")
    except UnicodeDecodeError:
        return data.decode("latin-1")


def _read_delimited_rows(source: Path) -> list[list[str]]:
    text = _read_text_file(source)
    if not text:
        return []
    delimiter = "\t" if source.suffix.casefold() == ".tsv" else None
    if delimiter is None:
        try:
            dialect = csv.Sniffer().sniff(text[:8192], delimiters=",;\t|")
            delimiter = dialect.delimiter
        except csv.Error:
            delimiter = ","
    return [row for row in csv.reader(io.StringIO(text), delimiter=delimiter)]


def _spreadsheet_tables(source: Path) -> list[tuple[str, list[list[str]]]]:
    extension = source.suffix.casefold()
    if extension in CSV_EXTENSIONS:
        return [(source.stem, _read_delimited_rows(source))]

    tables: list[tuple[str, list[list[str]]]] = []
    if extension in {".xls", ".xlt"}:
        import xlrd

        workbook = xlrd.open_workbook(source)
        for sheet in workbook.sheets():
            rows = []
            for row_index in range(sheet.nrows):
                row = [str(value) if value is not None else "" for value in sheet.row_values(row_index)]
                while row and not row[-1]:
                    row.pop()
                if any(row):
                    rows.append(row)
            tables.append((sheet.name, rows))
        return tables
    if extension in {".ods", ".ots"}:
        from .office import read_spreadsheet_with_excel

        return read_spreadsheet_with_excel(source)

    import openpyxl

    workbook = openpyxl.load_workbook(source, read_only=True, data_only=True)
    try:
        for sheet in workbook.worksheets:
            rows = []
            for values in sheet.iter_rows(values_only=True):
                row = ["" if value is None else str(value) for value in values]
                while row and not row[-1]:
                    row.pop()
                if any(row):
                    rows.append(row)
            tables.append((sheet.title, rows))
    finally:
        workbook.close()
    return tables


def _tables_as_text(tables: list[tuple[str, list[list[str]]]]) -> str:
    sections = []
    for title, rows in tables:
        body = "\n".join("\t".join(row) for row in rows)
        sections.append(f"[{title}]\n{body}".rstrip())
    return "\n\n".join(sections)


def _tables_as_html(tables: list[tuple[str, list[list[str]]]]) -> str:
    sections = []
    for title, rows in tables:
        table_rows = "".join(
            "<tr>" + "".join(f"<td>{html.escape(value)}</td>" for value in row) + "</tr>"
            for row in rows
        )
        sections.append(
            f"<section><h2>{html.escape(title)}</h2><table>{table_rows}</table></section>"
        )
    return _html_document(
        "".join(sections),
        "<style>body{font:14px Segoe UI,sans-serif}table{border-collapse:collapse}"
        "td{border:1px solid #bbb;padding:.35rem}</style>",
    )


def _unique_headers(values: list[str]) -> list[str]:
    headers = []
    for index, value in enumerate(values, start=1):
        base = value.strip() or f"Column {index}"
        header = base
        suffix = 2
        while header in headers:
            header = f"{base}_{suffix}"
            suffix += 1
        headers.append(header)
    return headers


def _rows_as_records(rows: list[list[str]]) -> list[dict[str, str]]:
    if not rows:
        return []
    headers = _unique_headers(rows[0])
    return [
        {
            header: row[index] if index < len(row) else ""
            for index, header in enumerate(headers)
        }
        for row in rows[1:]
    ]


def _tables_as_json(tables: list[tuple[str, list[list[str]]]]) -> str:
    data = {title: _rows_as_records(rows) for title, rows in tables}
    return json.dumps(data, ensure_ascii=False, indent=2)


def _tables_as_xml(tables: list[tuple[str, list[list[str]]]]) -> str:
    root = ElementTree.Element("workbook")
    for title, rows in tables:
        sheet = ElementTree.SubElement(root, "sheet", {"name": title})
        if not rows:
            continue
        headers = rows[0]
        for row in rows[1:]:
            record = ElementTree.SubElement(sheet, "row")
            for index, value in enumerate(row):
                cell = ElementTree.SubElement(
                    record,
                    f"column{index + 1}",
                    {"name": headers[index] if index < len(headers) else ""},
                )
                cell.text = value
    return ElementTree.tostring(root, encoding="unicode", xml_declaration=True)


def _xml_safe_name(name: str) -> str:
    safe = re.sub(r"[^A-Za-z0-9_.-]", "_", name)
    if not safe or not safe[0].isalpha() and safe[0] != "_":
        safe = f"item_{safe}"
    return safe


def _append_xml_value(parent: ElementTree.Element, name: str, value: object) -> None:
    element = ElementTree.SubElement(parent, _xml_safe_name(name))
    if isinstance(value, dict):
        for key, nested in value.items():
            _append_xml_value(element, str(key), nested)
    elif isinstance(value, list):
        for nested in value:
            _append_xml_value(element, "item", nested)
    elif value is not None:
        element.text = str(value)


def _text_as_json(source: Path, text: str) -> str:
    if source.suffix.casefold() == ".json":
        value = json.loads(text)
    elif source.suffix.casefold() == ".xml":
        root = ElementTree.fromstring(text)

        def as_value(element: ElementTree.Element) -> object:
            children = list(element)
            if not children:
                return element.text or ""
            result: dict[str, object] = {}
            for child in children:
                value = as_value(child)
                if child.tag in result:
                    prior = result[child.tag]
                    result[child.tag] = prior + [value] if isinstance(prior, list) else [prior, value]
                else:
                    result[child.tag] = value
            return result

        value = {root.tag: as_value(root)}
    else:
        value = {"text": text}
    return json.dumps(value, ensure_ascii=False, indent=2)


def _text_as_xml(source: Path, text: str) -> str:
    if source.suffix.casefold() == ".xml":
        root = ElementTree.fromstring(text)
    else:
        root = ElementTree.Element("document")
        if source.suffix.casefold() == ".json":
            value = json.loads(text)
            _append_xml_value(root, "data", value)
        else:
            for line in text.splitlines():
                item = ElementTree.SubElement(root, "line")
                item.text = line
    return ElementTree.tostring(root, encoding="unicode", xml_declaration=True)


def _read_presentation_text(source: Path) -> str:
    with zipfile.ZipFile(source) as archive:
        presentation = ElementTree.fromstring(archive.read("ppt/presentation.xml"))
        relationships = ElementTree.fromstring(
            archive.read("ppt/_rels/presentation.xml.rels")
        )
        targets = {
            relation.attrib["Id"]: relation.attrib["Target"]
            for relation in relationships.findall("rel:Relationship", _PRESENTATION_NS)
        }
        slides = []
        for slide_id in presentation.findall(".//p:sldId", _PRESENTATION_NS):
            target = targets.get(slide_id.attrib.get(f"{{{_PRESENTATION_NS['r']}}}id"))
            if target is None:
                continue
            slide_path = posixpath.normpath(posixpath.join("ppt", target))
            slide = ElementTree.fromstring(archive.read(slide_path))
            paragraphs = []
            for paragraph in slide.findall(".//a:p", _PRESENTATION_NS):
                text = "".join(
                    node.text or ""
                    for node in paragraph.findall(".//a:t", _PRESENTATION_NS)
                )
                if text:
                    paragraphs.append(text)
            slides.append("\n".join(paragraphs))
    return "\n\n".join(slide for slide in slides if slide)


def _extract_text(source: Path) -> str:
    extension = source.suffix.casefold()
    if extension in TEXT_EXTENSIONS:
        text = _read_text_file(source)
        if extension in {".htm", ".html"}:
            parser = _HTMLTextParser()
            parser.feed(text)
            text = "".join(parser.parts)
        return text.strip()
    if extension in CSV_EXTENSIONS:
        return "\n".join("\t".join(row) for row in _read_delimited_rows(source))
    if extension == ".pdf":
        import pymupdf

        with pymupdf.open(source) as document:
            text = "\n\n".join(page.get_text() for page in document)
        if not text.strip():
            raise ValueError(
                f"{source.name}: no selectable text was found; scanned PDFs need OCR."
            )
        return text.strip()
    if extension in PPTX_TEXT_EXTENSIONS:
        text = _read_presentation_text(source)
        if not text.strip():
            raise ValueError(f"{source.name}: no slide text was found.")
        return text
    from .office import WORD_EXTENSIONS, extract_word_text

    if extension in WORD_EXTENSIONS:
        text = extract_word_text(source)
        if not text.strip():
            raise ValueError(f"{source.name}: no document text was found.")
        return text.strip()
    raise ValueError(f"{source.name}: text extraction isn't supported for this file type.")


def _html_document(body: str, head: str = "") -> str:
    return (
        "<!doctype html><html lang=\"en\"><head><meta charset=\"utf-8\">"
        + head
        + "</head><body>"
        + body
        + "</body></html>"
    )


def _text_as_html(source: Path, text: str) -> str:
    title = html.escape(source.stem)
    body = f"<h1>{title}</h1><pre>{html.escape(text)}</pre>"
    return _html_document(
        body,
        "<style>body{font:14px Segoe UI,sans-serif;margin:2rem}"
        "pre{white-space:pre-wrap;overflow-wrap:anywhere}</style>",
    )


def _text_as_rtf(text: str) -> str:
    escaped = []
    for character in text:
        if character == "\\":
            escaped.append(r"\\")
        elif character == "{":
            escaped.append(r"\{")
        elif character == "}":
            escaped.append(r"\}")
        elif character == "\n":
            escaped.append(r"\par ")
        elif ord(character) > 127:
            codepoint = ord(character)
            if codepoint <= 0xFFFF:
                escaped.append(f"\\u{codepoint if codepoint < 0x8000 else codepoint - 0x10000}?")
            else:
                codepoint -= 0x10000
                high = 0xD800 + (codepoint >> 10)
                low = 0xDC00 + (codepoint & 0x3FF)
                escaped.extend(
                    (f"\\u{high - 0x10000}?", f"\\u{low - 0x10000}?")
                )
        else:
            escaped.append(character)
    return r"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\f0\fs22 " + "".join(escaped) + "}"


def _json_text_to_rows(text: str) -> list[list[str]]:
    data = json.loads(text)
    if isinstance(data, list) and all(isinstance(item, dict) for item in data):
        record_groups = [("", data)]
        include_group = False
    elif isinstance(data, dict):
        record_groups = [
            (str(name), values)
            for name, values in data.items()
            if isinstance(values, list)
            and all(isinstance(item, dict) for item in values)
        ]
        if not record_groups or len(record_groups) != len(data):
            record_groups = []
        include_group = len(record_groups) > 1
    else:
        record_groups = []
        include_group = False

    if record_groups:
        record_keys = list(dict.fromkeys(
            key for _, group in record_groups for item in group for key in item
        ))
        headers = _unique_headers(
            (["Sheet"] if include_group else []) + record_keys
        )
        return [headers] + [
            ([name] if include_group else [])
            + [
                json.dumps(item[key], ensure_ascii=False)
                if isinstance(item.get(key), (dict, list))
                else "" if item.get(key) is None
                else str(item.get(key, ""))
                for key in record_keys
            ]
            for name, group in record_groups
            for item in group
        ]
    if isinstance(data, dict):
        return [["Key", "Value"]] + [
            [str(key), json.dumps(value, ensure_ascii=False) if isinstance(value, (dict, list)) else str(value)]
            for key, value in data.items()
        ]
    if isinstance(data, list):
        return [["Value"]] + [
            [json.dumps(value, ensure_ascii=False) if isinstance(value, (dict, list)) else str(value)]
            for value in data
        ]
    return [["Value"], [str(data)]]


def _xml_text_to_rows(text: str) -> list[list[str]]:
    root = ElementTree.fromstring(text)
    children = list(root)
    if root.tag == "workbook":
        sheets = root.findall("sheet")
        column_headers = list(dict.fromkeys(
            header
            for sheet in sheets
            for row in sheet.findall("row")[:1]
            for header in _unique_headers([
                cell.attrib.get("name", cell.tag) for cell in list(row)
            ])
        ))
        headers = _unique_headers(
            (["Sheet"] if len(sheets) > 1 else []) + column_headers
        )
        include_sheet = len(sheets) > 1
        rows = [headers] if column_headers else []
        for sheet in sheets:
            for row in sheet.findall("row"):
                cells = list(row)
                row_headers = _unique_headers([
                    cell.attrib.get("name", cell.tag) for cell in cells
                ])
                values = {
                    name: cell.text or ""
                    for name, cell in zip(row_headers, cells)
                }
                rows.append(
                    ([sheet.attrib.get("name", "")] if include_sheet else [])
                    + [values.get(name, "") for name in column_headers]
                )
        return rows
    if not children:
        return [["Value"], [root.text or ""]]
    child_rows = [list(item) for item in children]
    headers = list(dict.fromkeys(child.tag for row in child_rows for child in row))
    if not headers:
        return [["Value"]] + [[item.text or ""] for item in children]
    return [headers] + [
        [
            next((child.text or "" for child in row if child.tag == header), "")
            for header in headers
        ]
        for row in child_rows
    ]


def _text_as_rows(source: Path, text: str) -> list[list[str]]:
    if source.suffix.casefold() == ".json":
        return _json_text_to_rows(text)
    if source.suffix.casefold() == ".xml":
        return _xml_text_to_rows(text)
    lines = text.splitlines()
    if not lines:
        return []
    if source.suffix.casefold() in {".txt", ".log"}:
        sample = "\n".join(lines[:20])
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
            return list(csv.reader(io.StringIO(text), delimiter=dialect.delimiter))
        except csv.Error:
            pass
    return [[line] for line in lines]


def _html_to_markdown(source: Path) -> str:
    from markdownify import markdownify

    return markdownify(_read_text_file(source), heading_style="ATX").strip()


def _write_rows_as_delimited(
    rows: list[list[str]], destination: Path, delimiter: str
) -> Path:
    with destination.open("w", newline="", encoding="utf-8-sig") as output:
        writer = csv.writer(output, delimiter=delimiter)
        writer.writerows(rows)
    return destination


def _write_rows_as_xlsx(rows: list[list[str]], destination: Path) -> Path:
    import openpyxl

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    for row_index, row in enumerate(rows, start=1):
        for column_index, value in enumerate(row, start=1):
            cell = sheet.cell(row=row_index, column=column_index)
            cell.value = value
            cell.data_type = "s"
    workbook.save(destination)
    workbook.close()
    return destination


def _write_text_as_docx(text: str, destination: Path) -> Path:
    from docx import Document

    document = Document()
    for paragraph in text.splitlines() or [""]:
        document.add_paragraph(paragraph)
    document.save(destination)
    return destination


def _write_text_as_pdf(text: str, destination: Path) -> Path:
    import pymupdf

    lines = []
    for original_line in text.splitlines() or [""]:
        if not original_line:
            lines.append("")
        else:
            lines.extend(textwrap.wrap(original_line, width=88) or [""])
    font_path = Path(r"C:\Windows\Fonts\arial.ttf")
    font_options = (
        {"fontname": "Arial", "fontfile": str(font_path)}
        if font_path.is_file()
        else {"fontname": "helv"}
    )
    with pymupdf.open() as document:
        for start in range(0, len(lines), 48):
            page = document.new_page()
            for index, line in enumerate(lines[start:start + 48]):
                page.insert_text(
                    (48, 48 + index * 14),
                    line,
                    fontsize=10,
                    **font_options,
                )
        document.save(destination)
    return destination


def _safe_sheet_name(name: str) -> str:
    safe = re.sub(r'[<>:"/\\|?*]', "_", name).strip(" .")
    return safe or "sheet"


def convert_document(
    source: Path, target_format: str, destination: Path
) -> list[Path]:
    extension = source.suffix.casefold()
    format_name = target_format.upper()
    if extension in SPREADSHEET_EXTENSIONS | CSV_EXTENSIONS:
        if format_name in {"XLS", "ODS"} or (
            format_name == "XLSX" and extension in SPREADSHEET_EXTENSIONS
        ):
            from .office import convert_spreadsheet_with_excel

            return [
                convert_spreadsheet_with_excel(source, destination, format_name)
            ]
        tables = _spreadsheet_tables(source)
        if format_name == "TXT":
            destination.write_text(_tables_as_text(tables), encoding="utf-8")
            return [destination]
        if format_name == "HTML":
            destination.write_text(_tables_as_html(tables), encoding="utf-8")
            return [destination]
        if format_name in {"CSV", "TSV"}:
            outputs = []
            output_extension = ".csv" if format_name == "CSV" else ".tsv"
            delimiter = "," if format_name == "CSV" else "\t"
            for sheet_name, rows in tables:
                if len(tables) == 1:
                    output_path = destination
                else:
                    output_path = _available_path(
                        destination.parent,
                        f"{source.stem}-{_safe_sheet_name(sheet_name)}",
                        output_extension,
                    )
                outputs.append(_write_rows_as_delimited(rows, output_path, delimiter))
            return outputs
        if format_name == "PDF":
            return [_write_text_as_pdf(_tables_as_text(tables), destination)]
        if format_name == "JSON":
            destination.write_text(_tables_as_json(tables), encoding="utf-8")
            return [destination]
        if format_name == "XML":
            destination.write_text(_tables_as_xml(tables), encoding="utf-8")
            return [destination]
        if format_name == "XLSX" and extension in CSV_EXTENSIONS:
            rows = _read_delimited_rows(source)
            return [_write_rows_as_xlsx(rows, destination)]
        raise ValueError(f"{source.name}: {format_name} conversion isn't supported.")

    text = _extract_text(source)
    if format_name == "TXT":
        destination.write_text(text, encoding="utf-8")
    elif format_name == "HTML":
        if extension == ".md":
            import markdown

            body = markdown.markdown(text, extensions=["tables", "fenced_code"])
            destination.write_text(_html_document(body), encoding="utf-8")
        else:
            destination.write_text(_text_as_html(source, text), encoding="utf-8")
    elif format_name == "PDF":
        _write_text_as_pdf(text, destination)
    elif format_name == "DOCX":
        _write_text_as_docx(text, destination)
    elif format_name == "RTF":
        destination.write_text(_text_as_rtf(text), encoding="utf-8")
    elif format_name == "ODT":
        from .office import convert_text_to_odt

        convert_text_to_odt(text, destination)
    elif format_name == "MD":
        markdown_text = _html_to_markdown(source) if extension in {".htm", ".html"} else text
        destination.write_text(markdown_text, encoding="utf-8")
    elif format_name == "CSV":
        _write_rows_as_delimited(_text_as_rows(source, text), destination, ",")
    elif format_name == "TSV":
        _write_rows_as_delimited(_text_as_rows(source, text), destination, "\t")
    elif format_name == "XLSX":
        _write_rows_as_xlsx(_text_as_rows(source, text), destination)
    elif format_name == "JSON":
        destination.write_text(_text_as_json(source, text), encoding="utf-8")
    elif format_name == "XML":
        destination.write_text(_text_as_xml(source, text), encoding="utf-8")
    else:
        raise ValueError(f"{source.name}: {format_name} conversion isn't supported.")
    return [destination]
