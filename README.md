# Format Converter

A Windows desktop converter. Press and hold the left mouse button on a file in
File Explorer; after a short pause, move to an available format on the wheel
and release. The options shown depend on the selected file type.

Image options are selected from formats supported by the installed Pillow
codecs, including PNG, JPEG, WebP, AVIF, GIF, TIFF, BMP, ICO, and ICNS. Images
can also be converted to PDF or compressed to WebP. Multiple images can become
one multi-page PDF or separate PDFs. Animated image inputs can be converted to
other animations or videos when FFmpeg is installed; ordinary image outputs use
the first frame.

Word files support PDF, HTML, TXT, RTF, ODT, Markdown, JPG, and PNG. Multiple
Word files can become one merged PDF or separate PDFs. PowerPoint supports PDF
and page images; modern PowerPoint files can also export slide text to TXT.
PDFs support DOCX, PPTX, HTML, TXT, RTF, ODT, per-page JPG/PNG/WebP/TIFF/SVG,
and ZIP. PDF-to-PPTX creates one slide per page as an image, not editable slide
objects. Scanned PDFs need OCR for editable text; OCR is not included.

XLS, XLSX, ODS, CSV, and TSV conversions include TXT, CSV/TSV, HTML, PDF, JSON,
and XML. Excel-installed systems additionally offer XLS and ODS interchange
using local Excel automation. Workbooks export one CSV/TSV per sheet.
Text, Markdown, HTML, JSON, XML, YAML, and common source/configuration files
can be converted to PDF, HTML, DOCX, RTF, ODT, Markdown, CSV/TSV, XLSX, JSON,
or XML where applicable. Text has no styling unless it is present in the
source; spreadsheet outputs interpret delimited text as rows.

Audio and video options are based on the installed FFmpeg encoders and the
source streams. Audio can be converted among available MP3, WAV, FLAC, AAC,
OGG, M4A, AIFF, and WMA outputs. Video can be converted to available MP4, MKV,
MOV, AVI, WebM, WMV, FLV, GIF, MP3, or WAV outputs. These transcodes may change
quality or omit unsupported streams. EPUB, DRM-protected e-books, HEIC, RAR/7z
extraction, and image tracing to SVG are not currently supported.

Word and PowerPoint conversions use Microsoft Office installed on this
computer. XLS/ODS interchange also requires Excel. PDF and image conversions
use local libraries; audio and video conversions require FFmpeg. Files are not
uploaded.

## Run

Install Python 3.10+ with Tcl/Tk support. For interactive use, install the
dependencies and start the background listener:

```powershell
python -m pip install -r requirements.txt
python app.py --background
```

The background listener puts an icon in the system tray; choose **Quit** there
to stop it. To register the hold/drag listener to start at sign-in and add the
right-click menu, run `install_context_menu.ps1` once. The script installs the
Python dependencies, registers both Windows integrations, and starts the
listener. Keep this workspace folder in place. To remove the integrations, run
`uninstall_context_menu.ps1`.

## Build the app or installer

Install 64-bit Python 3.10+ and run this from PowerShell. Inno Setup 6 is
required only when building the installer.

```powershell
.\build.ps1
```

By default this creates the standalone app folder at
`dist\app\Format Converter`. To create the Inno Setup installer instead, run
`.\build.ps1 -Installer`. The installer is written to
`dist\installer\FormatConverterSetup-1.0.0.exe`. To set another version, pass
`-Version`, for example `.\build.ps1 -Installer -Version 1.1.0`.

The installer is per-user and does not require administrator privileges. It
adds a Start Menu shortcut and the image context-menu command; automatic
sign-in startup and a desktop shortcut are optional setup tasks. Microsoft
Office and FFmpeg remain external requirements for the conversions described
above.

You can open the regular converter window directly, optionally with a file:

```powershell
python app.py
python app.py "C:\path\to\file.docx"
```

The hold wheel shows options based on the selected file type. Common image,
document, spreadsheet, text, and source-code formats are supported; unrecognized
file types currently only offer ZIP.

## Tests

```powershell
python -m unittest discover -s tests
```

## Project layout

- `format_converter/conversion.py` coordinates format discovery and conversion.
- `format_converter/converters/` contains document, Office, PDF, and media backends.
- `format_converter/ui/` contains the desktop UI, drag gesture, and format wheel.
- `format_converter/windows/` contains Windows Explorer integration.
- `format_converter/formats.py` is the canonical format-name and extension registry.
- `format_converter/paths.py` owns output naming and collision handling.
- `app.py` remains the launch entry point used by the installer.
