# Anything2PDF

<p align="center">
  <img src="assets/banner.png" alt="Anything2PDF — Any file. One PDF." width="100%">
</p>

A dependency-light Python utility that converts a single file or an entire folder of documents, images, and text files to PDF.

[![Python](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](https://www.python.org/)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey.svg)](#dependencies)

## Overview

`Anything2PDF.py` is a standalone command-line and importable Python script that turns mixed folders of Word, Excel, PowerPoint, OpenDocument, image, and text files into PDFs. On Windows it uses Microsoft Office (or WPS Office) via PowerShell COM automation first, batching all files of each app type into a single session; anything left over is converted with LibreOffice in headless mode. On macOS and Linux, LibreOffice is used. Existing PDFs are copied, recursive folder structure is preserved, images and text are converted in parallel with Office work, and each run ends with a conversion summary.

## Features

- **One command conversion** of files or whole directories to PDF.
- **Mixed format support**: Microsoft Office, OpenDocument, images, and plain text.
- **No bundled office engine**: uses installed Microsoft Office or WPS Office via COM (Windows) and LibreOffice headless as fallback.
- **Batched and parallel**: one Office/WPS session per app type handles many files, Word/Excel/PowerPoint run side by side, up to 4 LibreOffice instances run in parallel, and images/text convert on up to 8 worker processes concurrently with Office conversion.
- **Preserves folder structure**: recursive conversions mirror the input tree under the output directory.
- **No accidental overwrites**: same-stem files get extension-qualified names (e.g. `report.docx` → `report.pdf`, `report.xlsx` → `report_xlsx.pdf`).
- **Incremental runs**: `--skip` (or `skip_old=True`) skips files whose output PDF is already newer than the source.
- **Printer-safe Office COM**: temporarily switches the Windows default printer to a local virtual printer so Office does not block on a "Printer Setup" dialog, then restores the original default.
- **Timeout recovery**: if an engine stops producing finished PDFs for 180 seconds, its process tree is killed and the remaining files are retried in a fresh engine.
- **Minimal dependencies**: only Pillow and fpdf2 are required for image and text conversion.
- **Scriptable and interactive**: works via command line, interactive prompt, or Python import.

## Supported Formats

| Category | Extensions | Conversion method |
| --- | --- | --- |
| PDF | `.pdf` | Copied as-is |
| Images | `.png`, `.jpg`, `.jpeg`, `.webp`, `.bmp`, `.tif`, `.tiff` | Pillow → PDF (RGB, 150 DPI; EXIF rotation applied, transparency flattened onto white, all frames/pages saved) |
| Text | `.txt`, `.md`, `.csv`, `.log` | fpdf2 (Courier, 10 pt) |
| Word | `.doc`, `.docx`, `.odt` | Microsoft Word or WPS Writer COM (Windows) first, then LibreOffice headless |
| Excel | `.xls`, `.xlsx`, `.ods` | Microsoft Excel or WPS Spreadsheets COM (Windows) first, then LibreOffice headless |
| PowerPoint | `.ppt`, `.pptx`, `.odp` | Microsoft PowerPoint or WPS Presentation COM (Windows) first, then LibreOffice headless |

Office lock files (`~$*`) and unsupported extensions are skipped and reported.

## Dependencies

### Python requirements

- **Python 3.10 or newer** — required by the script's type hint syntax (`str | None`, `list[Path]`).

| Package | Version | Purpose | Required |
| --- | --- | --- | --- |
| [Pillow](https://python-pillow.org/) (`pillow`) | `>= 9.2` | Image decoding and image-to-PDF conversion | Only for image files |
| [fpdf2](https://py-pdf.github.io/fpdf2/) (`fpdf2`) | `>= 2.7` | Text-to-PDF rendering | Only for text files |

Both packages are imported lazily inside their conversion functions, so Office-only conversions do not import them. All other Python imports are from the standard library (`concurrent.futures`, `json`, `os`, `pathlib`, `shutil`, `signal`, `subprocess`, `sys`, `tempfile`, `threading`, `time`; plus `ctypes` and `winreg` on Windows). No `pywin32` package is required for Office COM automation.

### System requirements (optional, for Office documents)

Office files (`.doc`, `.docx`, `.xls`, `.xlsx`, `.ppt`, `.pptx`, `.odt`, `.ods`, `.odp`) require one of the following backends:

| Requirement | Platform | Notes |
| --- | --- | --- |
| Microsoft Office (Word, Excel, PowerPoint) or WPS Office + PowerShell | Windows | Preferred backend on Windows. Uses COM automation via one PowerShell process per app type (`powershell` or `pwsh` must be on `PATH`); any files it cannot convert fall through to LibreOffice. |
| [LibreOffice](https://www.libreoffice.org/) | Windows, macOS, Linux | Required on macOS/Linux and used as fallback on Windows. `soffice` or `libreoffice` must be on `PATH`, or installed at `%ProgramFiles%\LibreOffice\program\soffice.exe`, `%ProgramFiles(x86)%\LibreOffice\program\soffice.exe`, or `%LOCALAPPDATA%\Programs\LibreOffice\program\soffice.exe` on Windows. |
| Microsoft Print to PDF or Microsoft XPS Document Writer | Windows | Recommended with the Office COM backend to prevent printer setup dialogs. If neither printer is installed, the default printer is left unchanged. |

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
python Anything2PDF.py <input_path> [output_path] [--skip]
```

- `<input_path>` — file or folder to convert. Surround paths containing spaces with quotes. Leading/trailing spaces, double quotes, and single quotes are stripped from the supplied path.
- `[output_path]` — optional output PDF file (when converting a single file) or output directory.
  - If omitted, output is written to `<input>/pdf_output` for folders, or `<file_dir>/pdf_output` for files.
  - If a single-file conversion specifies a path ending in `.pdf`, the result is written to that exact file.
  - Otherwise, results are written under the output directory, preserving relative folder structure.
- `--skip` — skip files whose output PDF already exists and is at least as new as the source (logged as `[UP-TO-DATE]`).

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

# Re-run incrementally: only convert new or changed files
python Anything2PDF.py "./incoming" "./converted" --skip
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
convert_target_to_pdf(target_path: str, output_root: str | None = None,
                      recursive: bool = True, skip_old: bool = False) -> None
```

## How It Works

1. Collects all files from the target path (recursively by default, or set `recursive=False` via the API), skipping files inside the output directory and Office lock files (`~$*`).
2. Existing `.pdf` files are copied to the output; unsupported extensions are skipped.
3. File names are resolved before conversion; if two sources in the same folder would produce the same PDF name, later ones get an extension-qualified suffix (e.g. `report_xlsx.pdf`).
4. With `--skip` / `skip_old=True`, outputs that already exist and are at least as new as their source are skipped (`[UP-TO-DATE]`).
5. Images are converted to PDF with Pillow at 150 DPI: EXIF orientation is applied, transparency is flattened onto white, and multi-frame images such as multi-page TIFFs save every page.
6. Text files are rendered with fpdf2 using Courier; characters outside Latin-1 are replaced with `?`.
7. Images, text, and PDF copies run on a process pool (up to `min(cpu_count, 8)` workers) concurrently with Office conversion.
8. Office files on Windows are batched through PowerShell COM: one PowerShell process per app type (Word, Excel, PowerPoint run in parallel), trying Microsoft Office progIDs first and WPS Office progIDs second. Sources are opened read-only with a dummy password so password-protected or locked files fail silently instead of showing a dialog. PowerPoint only quits if no presentations remain open, so a user's open PowerPoint window is left alone. Any files not converted fall through to LibreOffice.
9. LibreOffice headless (`--convert-to pdf`) runs in up to 4 parallel instances using temporary user profiles, staging copies of up to 50 files per run (Windows command-line limit) so source names never clash.
10. Each engine run is watched: if no new complete PDF appears for 180 seconds, the engine process tree is killed and the remaining files are retried in a fresh engine/profile. Office output is only accepted once it is size-stable and ends with `%%EOF`.
11. When Office COM is used, the Windows default printer is temporarily pointed to a local virtual printer so Office does not block on printer setup dialogs, then restored in a `finally` block.
12. Results are copied out of the temp folder to the output, logged per file with tags (`[COPIED]`, `[IMG->PDF]`, `[TXT->PDF]`, `[DOC->PDF]`, `[SKIP]`, `[FAIL]`, `[ERROR]`, `[UP-TO-DATE]`), and a final line reports the counts: `Done. Converted/copied: N, Skipped/failed: M`.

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

- Output PDFs are named after the source file stem (e.g., `report.docx` → `report.pdf`). If files in the same folder share a stem with different extensions, later ones get an extension-qualified name instead of overwriting (e.g., `report.xlsx` → `report_xlsx.pdf`).
- Recursive conversion mirrors relative subdirectories under the output directory.
- `--skip` compares file modification times only; a changed source with an unchanged timestamp will not be reconverted.
- Password-protected or corrupt Office documents, Office lock files (`~$*`), or files locked by another application are skipped or counted as failed.
- The final summary does not print the output location; the per-file log lines show each destination.

## Troubleshooting

| Problem | Cause / Fix |
| --- | --- |
| Office conversion pops up a "Printer Setup" dialog | Ensure `Microsoft Print to PDF` or `Microsoft XPS Document Writer` is installed, or install LibreOffice (used as fallback on Windows, primary on macOS/Linux). |
| `[SKIP] ... install Microsoft Office or LibreOffice` | No supported Office converter was found for that file type. Install LibreOffice, or on Windows install Microsoft Office or WPS Office with PowerShell available. |
| `ModuleNotFoundError: PIL` or `fpdf` | Install dependencies: `pip install "pillow>=9.2" "fpdf2>=2.7"`. |
| Office conversion times out | An engine is killed if no new finished PDF appears for 180 seconds; the stuck file is abandoned and remaining files retry in a fresh engine. Close any Office instance locking the source file and retry. |
| Non-Latin text shows `?` | The text converter uses core Courier (Latin-1 only). Convert via a Unicode-capable backend or extend `convert_text_to_pdf` with a TTF font. |
| Windows Office files fail with no LibreOffice installed | COM conversion needs `powershell` or `pwsh` on `PATH` and a registered Word/Excel/PowerPoint (or WPS) COM server. |

## Limitations

- No OCR: scanned images and image-only PDFs are not made searchable.
- No PDF merging, splitting, encryption, or compression.
- Text-to-PDF formatting is fixed: Courier 10 pt, 5 mm line height, 15 mm auto page-break margin, and fpdf2's default 10 mm top/left/right margins. Markdown and CSV are treated as plain text.
- PowerPoint COM automation may briefly show the PowerPoint splash window on Windows.
- `recursive=False` is only available through the Python API; the CLI always converts folders recursively.

## License

No license file is currently included in this repository. Contact the repository owner for reuse terms.
