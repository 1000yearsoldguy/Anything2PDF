# Anything2PDF

<p align="center">
  <img src="assets/banner.png" alt="Anything2PDF — Any file. One PDF." width="100%">
</p>

A dependency-light Python utility that converts a single file or an entire folder of documents, images, and text files to PDF.

[![Python](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](https://www.python.org/)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey.svg)](#dependencies)

## Overview

`Anything2PDF.py` is a standalone command-line and importable Python script that turns mixed folders of Word, Excel, PowerPoint, OpenDocument, image, and text files into PDFs. It uses LibreOffice in headless mode when available and falls back to installed Microsoft Office via PowerShell COM automation on Windows. Existing PDFs are copied, recursive folder structure is preserved, and each run ends with a conversion summary.

## Features

- **One command conversion** of files or whole directories to PDF.
- **Mixed format support**: Microsoft Office, OpenDocument, images, and plain text.
- **No bundled office engine**: uses LibreOffice in headless mode when available, and falls back to installed Microsoft Office via COM automation on Windows.
- **Preserves folder structure**: recursive conversions mirror the input tree under the output directory.
- **Printer-safe Office fallback**: when using Microsoft Office COM, temporarily switches the Windows default printer to a local virtual printer so Office does not block on a "Printer Setup" dialog, then restores the original default.
- **Minimal dependencies**: only Pillow and fpdf2 are required for image and text conversion.
- **Scriptable and interactive**: works via command line, interactive prompt, or Python import.

## Supported Formats

| Category | Extensions | Conversion method |
| --- | --- | --- |
| PDF | `.pdf` | Copied as-is |
| Images | `.png`, `.jpg`, `.jpeg`, `.webp`, `.bmp`, `.tif`, `.tiff` | Pillow → PDF (RGB, 150 DPI) |
| Text | `.txt`, `.md`, `.csv`, `.log` | fpdf2 (Courier, 10 pt) |
| Word | `.doc`, `.docx`, `.odt` | LibreOffice headless or Microsoft Word COM |
| Excel | `.xls`, `.xlsx`, `.ods` | LibreOffice headless or Microsoft Excel COM |
| PowerPoint | `.ppt`, `.pptx`, `.odp` | LibreOffice headless or Microsoft PowerPoint COM |

Unsupported extensions are skipped and reported in the summary.

## Dependencies

### Python requirements

- **Python 3.10 or newer** — required by the script's type hint syntax (`str | None`, `list[Path]`).

| Package | Version | Purpose | Required |
| --- | --- | --- | --- |
| [Pillow](https://python-pillow.org/) (`pillow`) | `>= 9.2` | Image decoding and image-to-PDF conversion | Only for image files |
| [fpdf2](https://py-pdf.github.io/fpdf2/) (`fpdf2`) | `>= 2.7` | Text-to-PDF rendering | Only for text files |

Both packages are imported lazily inside their conversion functions, so Office-only conversions do not import them. All other Python imports are from the standard library (`pathlib`, `os`, `shutil`, `subprocess`, `sys`, `tempfile`; plus `ctypes` and `winreg` on Windows). No `pywin32` package is required for Office COM automation.

### System requirements (optional, for Office documents)

Office files (`.doc`, `.docx`, `.xls`, `.xlsx`, `.ppt`, `.pptx`, `.odt`, `.ods`, `.odp`) require one of the following backends:

| Requirement | Platform | Notes |
| --- | --- | --- |
| [LibreOffice](https://www.libreoffice.org/) | Windows, macOS, Linux | Recommended. `soffice` or `libreoffice` must be on `PATH`, or installed at `%ProgramFiles%\LibreOffice\program\soffice.exe`, `%ProgramFiles(x86)%\LibreOffice\program\soffice.exe`, or `%LOCALAPPDATA%\Programs\LibreOffice\program\soffice.exe` on Windows. |
| Microsoft Office (Word, Excel, PowerPoint) + PowerShell | Windows | Fallback backend using COM automation when LibreOffice is unavailable or fails. |
| Microsoft Print to PDF or Microsoft XPS Document Writer | Windows | Recommended with the Microsoft Office COM fallback to prevent printer setup dialogs. If neither printer is installed, the default printer is left unchanged. |

### Installing dependencies

Use a virtual environment (recommended):

```bash
python -m venv .venv

# Windows (PowerShell)
.venv\Scripts\Activate.ps1

# macOS / Linux
source .venv/bin/activate

pip install "pillow>=9.2" "fpdf2>=2.7"
```

No `requirements.txt` is bundled. If you prefer one, create it with:

```text
pillow>=9.2
fpdf2>=2.7
```

and install with:

```bash
pip install -r requirements.txt
```

## Installation

```bash
git clone https://github.com/1000yearsoldguy/Anything2PDF.git
cd Anything2PDF
pip install "pillow>=9.2" "fpdf2>=2.7"
```

No build or packaging step is required; `Anything2PDF.py` is a standalone script.

## Usage

### Command Line

```bash
python Anything2PDF.py <input_path> [output_path]
```

- `<input_path>` — file or folder to convert. Surround paths containing spaces with quotes. Leading/trailing spaces, double quotes, and single quotes are stripped from the supplied path.
- `[output_path]` — optional output PDF file (when converting a single file) or output directory.
  - If omitted, output is written to `<input>/pdf_output` for folders, or `<file_dir>/pdf_output` for files.
  - If a single-file conversion specifies a path ending in `.pdf`, the result is written to that exact file.
  - Otherwise, results are written under the output directory, preserving relative folder structure.

### Interactive

Run without arguments to be prompted for an input path (output uses the default location):

```bash
python Anything2PDF.py
```

### Examples

```bash
# Convert an entire folder recursively (default output: MyDocs/pdf_output)
python Anything2PDF.py "C:\Users\me\Documents\MyDocs"

# Convert one file to a specific PDF path
python Anything2PDF.py "C:\Users\me\report.docx" "C:\Users\me\Desktop\report.pdf"

# Convert a folder into a custom output directory
python Anything2PDF.py "./incoming" "./converted"
```

### Python API

```python
from Anything2PDF import convert_target_to_pdf

convert_target_to_pdf("path/to/input", "path/to/output")
```

`convert` is provided as an alias for `convert_target_to_pdf`:

```python
from Anything2PDF import convert

convert("path/to/input")
```

Function signature:

```python
convert_target_to_pdf(target_path: str, output_root: str | None = None, recursive: bool = True) -> None
```

## How It Works

1. Collects all files from the target path (recursively by default), skipping anything already inside the output directory.
2. Existing `.pdf` files are copied to the output.
3. Images are converted to PDF with Pillow, converted to RGB when needed, at 150 DPI.
4. Text files are rendered with fpdf2 using Courier; characters outside Latin-1 are replaced with `?`.
5. Office files are converted with LibreOffice headless (`--convert-to pdf`) using a temporary user profile. If LibreOffice is unavailable or fails, the program falls back to Microsoft Office COM automation on Windows.
6. When using Office COM, the Windows default printer is temporarily pointed to a local virtual printer so Office does not block on printer setup dialogs, then restored in a `finally` block.
7. A summary reports the number of converted/copied and skipped/failed files along with the output location.

## Project Structure

```text
Anything2PDF/
├── Anything2PDF.py      # Converter script (CLI and importable API)
├── README.md            # Project documentation
└── assets/
    ├── banner.png       # Repository banner
    └── banner.html      # Banner source
```

## Output Notes

- Output PDFs are named after the source file stem (e.g., `report.docx` → `report.pdf`). Files in the same folder with the same stem but different extensions overwrite each other's output.
- Recursive conversion mirrors relative subdirectories under the output directory.
- Password-protected or corrupt Office documents, or files locked by another application, may fail and are counted as skipped.

## Troubleshooting

| Problem | Cause / Fix |
| --- | --- |
| Office conversion pops up a "Printer Setup" dialog | Ensure `Microsoft Print to PDF` or `Microsoft XPS Document Writer` is installed, or install LibreOffice to use headless conversion. |
| `[SKIP] ... install Microsoft Office or LibreOffice` | No supported Office converter was found for that file type. Install LibreOffice or Microsoft Office. |
| `ModuleNotFoundError: PIL` or `fpdf` | Install dependencies: `pip install "pillow>=9.2" "fpdf2>=2.7"`. |
| Office conversion takes a long time or times out | Each Office conversion subprocess has a 180-second timeout; close any Office instance locking the source file and retry. |
| Non-Latin text shows `?` | The text converter uses core Courier (Latin-1 only). Convert via a Unicode-capable backend or extend `convert_text_to_pdf` with a TTF font. |
| Multi-page TIFF only keeps the first frame | Pillow saves a single frame; convert pages individually if multi-page output is needed. |

## Limitations

- No OCR: scanned images and image-only PDFs are not made searchable.
- No PDF merging, splitting, encryption, or compression.
- Text-to-PDF formatting is fixed: Courier 10 pt, 5 mm line height, 15 mm auto page-break margin, and fpdf2's default 10 mm top/left/right margins. Markdown and CSV are treated as plain text.
- PowerPoint COM automation may briefly show the PowerPoint splash window on Windows.

## License

No license file is currently included in this repository. Contact the repository owner for reuse terms.
