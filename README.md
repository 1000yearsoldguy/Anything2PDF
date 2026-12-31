# PDF-Converter

A dependency-light Python utility that converts a single file or an entire folder of documents, images, and text files to PDF.

[![Python](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](https://www.python.org/)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey.svg)](#requirements)

## Features

- **One command conversion** of files or whole directories to PDF.
- **Mixed format support**: Microsoft Office, OpenDocument, images, and plain text.
- **No bundled office engine**: uses LibreOffice in headless mode when available, and falls back to installed Microsoft Office via COM automation on Windows.
- **Preserves folder structure**: recursive conversions mirror the input tree under the output directory.
- **Silent Office automation**: suppresses the Windows "Printer Setup" dialog caused by an offline default printer by temporarily switching to a local virtual printer and restoring the original default afterward.
- **Minimal dependencies**: only Pillow and fpdf2 are required for image and text conversion.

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

## Requirements

- **Python 3.10 or newer** (uses modern type hint syntax).
- **Python packages**:

  ```bash
  pip install pillow fpdf2
  ```

- **Office documents** (`.doc`, `.docx`, `.xls`, `.xlsx`, `.ppt`, `.pptx`, `.odt`, `.ods`, `.odp`):
  - **LibreOffice** (recommended, cross-platform): `soffice` or `libreoffice` must be on `PATH`, or installed in the standard program directory on Windows.
  - **Microsoft Office** (Windows fallback): Word, Excel, and PowerPoint with PowerShell available. No `pywin32` package is needed; automation uses PowerShell COM scripts.
- **Windows silent COM conversion**: the built-in `Microsoft Print to PDF` printer (or `Microsoft XPS Document Writer`) should be installed to avoid Office printer dialogs. The program restores the original default printer when finished.

## Installation

```bash
git clone https://github.com/1000yearsoldguy/PDF-Converter.git
cd PDF-Converter
pip install pillow fpdf2
```

No build or packaging step is required; `Program.py` is a standalone script.

## Usage

### Command Line

```bash
python Program.py <input_path> [output_path]
```

- `<input_path>` — file or folder to convert. Surround paths containing spaces with quotes.
- `[output_path]` — optional output PDF file (when converting a single file) or output directory.
  - If omitted, output is written to `<input>/pdf_output` for folders, or `<file_dir>/pdf_output` for files.
  - If a single-file conversion specifies a path ending in `.pdf`, the result is written to that exact file.
  - Otherwise, results are written under the output directory, preserving relative folder structure.

### Interactive

Run without arguments to be prompted for a path:

```bash
python Program.py
```

### Examples

```bash
# Convert an entire folder recursively (default output: MyDocs/pdf_output)
python Program.py "C:\Users\me\Documents\MyDocs"

# Convert one file to a specific PDF path
python Program.py "C:\Users\me\report.docx" "C:\Users\me\Desktop\report.pdf"

# Convert a folder into a custom output directory
python Program.py "./incoming" "./converted"
```

### Python API

```python
from Program import convert_target_to_pdf

convert_target_to_pdf("path/to/input", "path/to/output")
```

`convert` is provided as an alias for `convert_target_to_pdf`:

```python
from Program import convert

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

## Output Notes

- Output PDFs are named after the source file stem (e.g., `report.docx` → `report.pdf`). Files in the same folder with the same stem but different extensions overwrite each other's output.
- Recursive conversion mirrors relative subdirectories under the output directory.
- Password-protected or corrupt Office documents, or files locked by another application, may fail and are counted as skipped.

## Troubleshooting

| Problem | Cause / Fix |
| --- | --- |
| Office conversion pops up a "Printer Setup" dialog | Ensure `Microsoft Print to PDF` or `Microsoft XPS Document Writer` is installed, or install LibreOffice to use headless conversion. |
| `[SKIP] ... install Microsoft Office or LibreOffice` | No supported Office converter was found for that file type. Install LibreOffice or Microsoft Office. |
| `ModuleNotFoundError: PIL` or `fpdf` | Install dependencies: `pip install pillow fpdf2`. |
| Office conversion takes a long time or times out | Large documents have a 180-second timeout per file; close any Office instance locking the source file and retry. |
| Non-Latin text shows `?` | The text converter uses core Courier (Latin-1 only). Convert via a Unicode-capable backend or extend `convert_text_to_pdf` with a TTF font. |
| Multi-page TIFF only keeps the first frame | Pillow saves a single frame; convert pages individually if multi-page output is needed. |

## Limitations

- No OCR: scanned images and image-only PDFs are not made searchable.
- No PDF merging, splitting, encryption, or compression.
- Text-to-PDF formatting is fixed (Courier 10 pt, 5 mm line height, 15 mm page margin); Markdown and CSV are treated as plain text.
- PowerPoint COM automation may briefly show the PowerPoint splash window on Windows.

## License

No license file is currently included in this repository. Contact the repository owner for reuse terms.
