from pathlib import Path
import os
import shutil
import subprocess
import sys
import tempfile

OFFICE_EXTS = {".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".odt", ".ods", ".odp"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}
TEXT_EXTS = {".txt", ".md", ".csv", ".log"}

WORD_EXTS = {".doc", ".docx", ".odt"}
EXCEL_EXTS = {".xls", ".xlsx", ".ods"}
PPT_EXTS = {".ppt", ".pptx", ".odp"}

# Windows fallback: use installed Microsoft Office via PowerShell COM (no extra packages).
COM_SCRIPTS = {
    "word": r"""
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject Word.Application
$app.Visible = $false
$app.DisplayAlerts = 0
try {
    $doc = $app.Documents.Open($env:PDF_SRC, $false, $true, $false)
    try { $doc.ExportAsFixedFormat($env:PDF_DST, 17) }
    finally { try { $doc.Close($false) } catch {} }
}
finally {
    try { $app.Quit() } catch {}
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {}
}
""",
    "excel": r"""
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject Excel.Application
$app.Visible = $false
$app.DisplayAlerts = $false
try {
    $wb = $app.Workbooks.Open($env:PDF_SRC, 0, $true)
    try { $wb.ExportAsFixedFormat(0, $env:PDF_DST) }
    finally { try { $wb.Close($false) } catch {} }
}
finally {
    try { $app.Quit() } catch {}
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {}
}
""",
    "powerpoint": r"""
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject PowerPoint.Application
try {
    $pres = $app.Presentations.Open($env:PDF_SRC, $true, $false, $false)
    try { $pres.SaveAs($env:PDF_DST, 32) }
    finally { try { $pres.Close() } catch {} }
}
finally {
    try { $app.Quit() } catch {}
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {}
}
""",
}


def _get_default_printer() -> str | None:
    try:
        import ctypes
        size = ctypes.c_ulong(1024)
        buf = ctypes.create_unicode_buffer(size.value)
        return buf.value if ctypes.WinDLL("winspool.drv").GetDefaultPrinterW(buf, ctypes.byref(size)) else None
    except (AttributeError, OSError):
        return None


def _set_default_printer(name: str) -> bool:
    try:
        import ctypes
        return bool(ctypes.WinDLL("winspool.drv").SetDefaultPrinterW(name))
    except (AttributeError, OSError):
        return False


def _use_local_printer() -> str | None:
    """Point Office COM at a local virtual printer; return the old default to restore."""
    original = _get_default_printer()
    if not original:
        return None
    for candidate in ("Microsoft Print to PDF", "Microsoft XPS Document Writer"):
        if candidate != original and _set_default_printer(candidate):
            return original
    return None


def find_soffice() -> str | None:
    for candidate in ("soffice", "libreoffice"):
        found = shutil.which(candidate)
        if found:
            return found
    if os.name == "nt":
        roots = (
            os.environ.get("ProgramFiles"),
            os.environ.get("ProgramFiles(x86)"),
            os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs"),
        )
        for root in roots:
            if not root:
                continue
            exe = Path(root) / "LibreOffice" / "program" / "soffice.exe"
            if exe.is_file():
                return str(exe)
    return None


def office_com_app(ext: str) -> str | None:
    if ext in WORD_EXTS:
        return "word"
    if ext in EXCEL_EXTS:
        return "excel"
    if ext in PPT_EXTS:
        return "powerpoint"
    return None


def has_ms_office(ext: str) -> bool:
    app = office_com_app(ext)
    if os.name != "nt" or not app:
        return False
    exe = {"word": "WINWORD.EXE", "excel": "EXCEL.EXE", "powerpoint": "POWERPNT.EXE"}[app]
    try:
        import winreg
    except ImportError:
        return False
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(
                hive, rf"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{exe}"
            ) as key:
                value, _ = winreg.QueryValueEx(key, "")
            if value and Path(str(value).strip('"')).is_file():
                return True
        except OSError:
            continue
    return False


def convert_with_ms_office(src: Path, dst: Path) -> bool:
    app = office_com_app(src.suffix.lower())
    if not app or not has_ms_office(src.suffix.lower()):
        return False
    powershell = shutil.which("powershell") or shutil.which("pwsh")
    if not powershell:
        return False
    env = {**os.environ, "PDF_SRC": str(src), "PDF_DST": str(dst)}
    try:
        result = subprocess.run(
            [
                powershell, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                "-Command", COM_SCRIPTS[app],
            ],
            capture_output=True,
            text=True,
            env=env,
            timeout=180,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except (OSError, subprocess.TimeoutExpired):
        return False
    return result.returncode == 0 and dst.is_file() and dst.stat().st_size > 0


def convert_office_with_lo(src: Path, dst: Path, soffice: str, profile_uri: str) -> bool:
    try:
        result = subprocess.run(
            [
                soffice, f"-env:UserInstallation={profile_uri}", "--headless", "--norestore",
                "--convert-to", "pdf", "--outdir", str(dst.parent), str(src),
            ],
            capture_output=True,
            text=True,
            timeout=180,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except (OSError, subprocess.TimeoutExpired):
        return False
    out = dst.parent / f"{src.stem}.pdf"
    return result.returncode == 0 and out.is_file() and out.stat().st_size > 0


def convert_office_to_pdf(src: Path, dst: Path, soffice: str | None, profile_uri: str) -> bool:
    if soffice and convert_office_with_lo(src, dst, soffice, profile_uri):
        out = dst.parent / f"{src.stem}.pdf"
        if out != dst:
            out.replace(dst)
        return True
    return convert_with_ms_office(src, dst)


def convert_image_to_pdf(src: Path, dst: Path) -> bool:
    from PIL import Image

    with Image.open(src) as img:
        if img.mode != "RGB":
            img = img.convert("RGB")
        img.save(dst, "PDF", resolution=150.0)
    return True


def convert_text_to_pdf(src: Path, dst: Path) -> bool:
    from fpdf import FPDF

    text = src.read_text(encoding="utf-8", errors="replace")
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    pdf.set_font("Courier", size=10)
    for line in text.splitlines():
        # Core Courier only supports Latin-1; replace unsupported characters.
        safe_line = line.encode("latin-1", errors="replace").decode("latin-1")
        pdf.multi_cell(
            0, 5, safe_line if safe_line else " ",
            align="L", new_x="LMARGIN", new_y="NEXT",
        )
    pdf.output(str(dst))
    return True


def collect_files(target: Path, recursive: bool = True) -> list[Path]:
    if target.is_file():
        return [target]
    if recursive:
        return [p for p in target.rglob("*") if p.is_file()]
    return [p for p in target.iterdir() if p.is_file()]


def convert_target_to_pdf(target_path: str, output_root: str | None = None, recursive: bool = True) -> None:
    target = Path(target_path.strip().strip('"').strip("'")).expanduser().resolve()
    if not target.exists():
        print(f"Path not found: {target}")
        return

    base_input_dir = target.parent if target.is_file() else target
    out_root = Path(output_root).expanduser().resolve() if output_root else (base_input_dir / "pdf_output")
    explicit_pdf = target.is_file() and out_root.suffix.lower() == ".pdf"
    if explicit_pdf:
        out_root.parent.mkdir(parents=True, exist_ok=True)
    else:
        out_root.mkdir(parents=True, exist_ok=True)

    soffice = find_soffice()
    profile_dir = Path(tempfile.mkdtemp(prefix="pdf_office_")) if soffice else None
    profile_uri = profile_dir.as_uri() if profile_dir else ""
    files = collect_files(target, recursive=recursive)
    # Office COM shows a "Printer Setup" dialog when the default printer is offline/network.
    restore_printer = (
        _use_local_printer()
        if os.name == "nt" and not soffice and any(f.suffix.lower() in OFFICE_EXTS for f in files)
        else None
    )

    converted = 0
    skipped = 0

    try:
        for src in files:
            # Avoid re-converting files already inside the output folder
            if out_root in src.parents:
                continue

            if explicit_pdf:
                dst_dir = out_root.parent
                dst_pdf = out_root
            else:
                rel_parent = Path(".") if target.is_file() else src.parent.relative_to(base_input_dir)
                dst_dir = out_root / rel_parent
                dst_dir.mkdir(parents=True, exist_ok=True)
                dst_pdf = dst_dir / f"{src.stem}.pdf"

            ext = src.suffix.lower()
            try:
                if ext == ".pdf":
                    shutil.copy2(src, dst_pdf)
                    print(f"[COPIED]  {src.name} -> {dst_pdf}")
                    converted += 1
                elif ext in IMAGE_EXTS:
                    convert_image_to_pdf(src, dst_pdf)
                    print(f"[IMG->PDF] {src.name} -> {dst_pdf}")
                    converted += 1
                elif ext in TEXT_EXTS:
                    convert_text_to_pdf(src, dst_pdf)
                    print(f"[TXT->PDF] {src.name} -> {dst_pdf}")
                    converted += 1
                elif ext in OFFICE_EXTS:
                    if not soffice and not has_ms_office(ext):
                        print(f"[SKIP]    {src.name} (install Microsoft Office or LibreOffice to convert this type)")
                        skipped += 1
                        continue
                    if convert_office_to_pdf(src, dst_pdf, soffice, profile_uri):
                        print(f"[DOC->PDF] {src.name} -> {dst_pdf}")
                        converted += 1
                    else:
                        print(f"[FAIL]    {src.name} (Office conversion failed)")
                        skipped += 1
                else:
                    print(f"[SKIP]    {src.name} (unsupported type: {ext or 'none'})")
                    skipped += 1
            except Exception as exc:
                print(f"[ERROR]   {src.name}: {exc}")
                skipped += 1
    finally:
        if profile_dir:
            shutil.rmtree(profile_dir, ignore_errors=True)
        if restore_printer:
            _set_default_printer(restore_printer)

    print(f"\nDone. Converted/copied: {converted}, Skipped/failed: {skipped}")
    print(f"{'Output file' if explicit_pdf else 'Output directory'}: {out_root}")


convert = convert_target_to_pdf


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    if len(sys.argv) > 1:
        raw_path = sys.argv[1]
        output_path = sys.argv[2] if len(sys.argv) > 2 else None
    else:
        raw_path = input("Paste file or folder path: ").strip()
        output_path = None
    if not raw_path:
        sys.exit(0)
    convert_target_to_pdf(raw_path, output_path, recursive=True)
