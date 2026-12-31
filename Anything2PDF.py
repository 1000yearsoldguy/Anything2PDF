"""Anything2PDF.py - Convert any supported file to PDF on Windows, Linux, or macOS.
pip install pillow fpdf2
usage: python Anything2PDF.py INPUT [OUTPUT_DIR_or_FILE.pdf] [--skip]
"""
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor
from pathlib import Path
import json
import os
import shutil
import signal
import subprocess
import sys
import tempfile
import threading
import time

OFFICE_EXTS = {".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".odt", ".ods", ".odp"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}
TEXT_EXTS = {".txt", ".md", ".csv", ".log"}
WORD_EXTS = {".doc", ".docx", ".odt"}
EXCEL_EXTS = {".xls", ".xlsx", ".ods"}
PPT_EXTS = {".ppt", ".pptx", ".odp"}

# One app start per type, many files. WPS Office is the second choice.
PS_TEMPLATE = r"""
$ErrorActionPreference = 'Stop'
$app = $null
foreach ($id in @(__IDS__)) { try { $app = New-Object -ComObject $id; break } catch {} }
if (-not $app) { exit 2 }
$jobs = Get-Content -Raw -Encoding UTF8 $env:PDF_JOBS | ConvertFrom-Json
try {
    __SETUP__
    foreach ($j in $jobs) {
        $d = $null
        try { __CONVERT__ } catch {} finally { if ($d) { try { __CLOSE__ } catch {} } }
    }
}
finally { __QUIT__ }
"""

# ids, setup, convert, close, quit. Dummy password = locked file fails, no popup.
APPS = {
    "word": (
        "'Word.Application','KWps.Application'",
        "$app.Visible = $false; $app.DisplayAlerts = 0",
        "$d = $app.Documents.Open($j.src, $false, $true, $false, 'x'); $d.ExportAsFixedFormat($j.dst, 17)",
        "$d.Close($false)",
        "try { $app.Quit() } catch {}",
    ),
    "excel": (
        "'Excel.Application','KET.Application'",
        "$app.Visible = $false; $app.DisplayAlerts = $false",
        "$d = $app.Workbooks.Open($j.src, 0, $true, [Type]::Missing, 'x'); $d.ExportAsFixedFormat(0, $j.dst)",
        "$d.Close($false)",
        "try { $app.Quit() } catch {}",
    ),
    "powerpoint": (
        "'PowerPoint.Application','KWPP.Application'",
        "",
        "$d = $app.Presentations.Open($j.src, $true, $false, $false); $d.SaveAs($j.dst, 32)",
        "$d.Close()",
        # PowerPoint is shared with the user's window: quit only if nothing is open.
        "try { if ($app.Presentations.Count -eq 0) { $app.Quit() } } catch {}",
    ),
}

FILE_TIMEOUT = 180  # seconds per file, same as the original
NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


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
    progid = {"word": "Word.Application", "excel": "Excel.Application", "powerpoint": "PowerPoint.Application"}[app]
    try:
        import winreg
    except ImportError:
        return False
    # Click-to-Run often leaves App Paths entries without a default value, but the
    # COM ProgID is registered whenever the Office app is actually installed.
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, rf"{progid}\CLSID"):
            return True
    except OSError:
        pass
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
    for root in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)"),
                 r"C:\Program Files", r"C:\Program Files (x86)"):
        if not root:
            continue
        office = Path(root) / "Microsoft Office"
        for rel in ("root/Office16", "Office16", "root/Office15", "Office15"):
            if (office / rel / exe).is_file():
                return True
    return False


def convert_image_to_pdf(src: Path, dst: Path) -> bool:
    from PIL import Image, ImageOps, ImageSequence

    with Image.open(src) as img:
        pages = []
        for frame in ImageSequence.Iterator(img):
            rgba = ImageOps.exif_transpose(frame).convert("RGBA")
            page = Image.new("RGB", rgba.size, "white")
            page.paste(rgba, mask=rgba.getchannel("A"))
            pages.append(page)
    pages[0].save(dst, "PDF", resolution=150.0, save_all=True, append_images=pages[1:])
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


def ok(path: Path) -> bool:
    return path.is_file() and path.stat().st_size > 0


def kill_tree(proc: subprocess.Popen):
    if os.name == "nt":
        subprocess.run(["taskkill", "/T", "/F", "/PID", str(proc.pid)],
                       capture_output=True, creationflags=NO_WINDOW)
    else:
        os.killpg(proc.pid, signal.SIGKILL)
    proc.wait()


def run_watched(cmd: list, jobs: list, env: dict | None = None) -> list:
    """Run an engine. If no new PDF appears for FILE_TIMEOUT seconds, kill it,
    give up on the stuck file and return the jobs still waiting."""
    try:
        proc = subprocess.Popen(
            cmd, env=env, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=NO_WINDOW, start_new_session=os.name != "nt")
    except OSError:
        return []
    count, last = 0, time.monotonic()
    while proc.poll() is None:
        time.sleep(0.2)
        now = sum(complete(t) for _, t in jobs)
        if now != count:
            count, last = now, time.monotonic()
        elif time.monotonic() - last > FILE_TIMEOUT:
            kill_tree(proc)
            return [j for j in jobs if not complete(j[1])][1:]
    return []


def com_batch(app: str, jobs: list, work: Path):
    """jobs = [(src, tmp_pdf)]. Success is judged by the files that appear."""
    powershell = shutil.which("powershell") or shutil.which("pwsh")
    if not powershell:
        return
    script = PS_TEMPLATE
    for key, value in zip(("IDS", "SETUP", "CONVERT", "CLOSE", "QUIT"), APPS[app]):
        script = script.replace(f"__{key}__", value)
    job_file = work / f"{app}.json"
    while jobs:
        job_file.write_text(json.dumps([{"src": str(s), "dst": str(d)} for s, d in jobs]),
                            encoding="utf-8")
        jobs = run_watched(
            [powershell, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
             "-Command", script], jobs, {**os.environ, "PDF_JOBS": str(job_file)})


def lo_batch(soffice: str, jobs: list, work: Path):
    """jobs = [(src, tmp_pdf)]. tmp_pdf stems are unique, so no name clashes."""
    attempt = 0
    while jobs:
        folder = work / str(attempt)  # fresh profile after a kill
        folder.mkdir(parents=True)
        # 50 per run: Windows limits command line length.
        batch, rest, staged = jobs[:50], jobs[50:], []
        for src, tmp in batch:
            try:
                staged.append(shutil.copy(src, folder / f"{tmp.stem}{src.suffix}"))
            except OSError:
                pass  # reported as FAIL later
        left = run_watched(
            [soffice, f"-env:UserInstallation={(folder / 'profile').as_uri()}",
             "--headless", "--norestore", "--convert-to", "pdf",
             "--outdir", str(batch[0][1].parent), *map(str, staged)], batch) if staged else []
        jobs = left + rest
        attempt += 1


def convert_office(jobs: list, work: Path):
    """MS Office / WPS first (Windows), LibreOffice for whatever is left."""
    work.mkdir()
    if os.name == "nt":
        groups = {}
        for src, tmp in jobs:
            groups.setdefault(office_com_app(src.suffix.lower()), []).append((src, tmp))
        old_printer = _use_local_printer()
        try:
            with ThreadPoolExecutor(3) as pool:  # Word, Excel, PowerPoint side by side
                list(pool.map(lambda g: com_batch(g[0], g[1], work), groups.items()))
        finally:
            if old_printer:
                _set_default_printer(old_printer)

    left = [j for j in jobs if not complete(j[1])]
    soffice = find_soffice()
    if left and soffice:
        n = min(4, os.cpu_count() or 1, len(left))
        with ThreadPoolExecutor(n) as pool:
            list(pool.map(lambda i: lo_batch(soffice, left[i::n], work / f"lo{i}"), range(n)))


def complete(path: Path) -> bool:
    """A finished PDF ends with %%EOF."""
    try:
        with path.open("rb") as f:
            f.seek(max(0, path.stat().st_size - 32))
            return b"%%EOF" in f.read()
    except OSError:
        return False


def light(src: Path, tmp: Path):
    ext = src.suffix.lower()
    if ext == ".pdf":
        shutil.copy2(src, tmp)
    elif ext in IMAGE_EXTS:
        convert_image_to_pdf(src, tmp)
    else:
        convert_text_to_pdf(src, tmp)


def convert_target_to_pdf(target_path: str, output_root: str | None = None, recursive: bool = True,
                          skip_old: bool = False) -> None:
    target = Path(target_path.strip().strip("\"'")).expanduser().resolve()
    if not target.exists():
        print(f"Path not found: {target}")
        return
    root = target.parent if target.is_file() else target
    out = Path(output_root).expanduser().resolve() if output_root else root / "pdf_output"
    single = target.is_file() and out.suffix.lower() == ".pdf"
    supported = OFFICE_EXTS | IMAGE_EXTS | TEXT_EXTS | {".pdf"}

    jobs, used, skipped = [], set(), 0
    files = [target] if target.is_file() else sorted(collect_files(target, recursive=recursive))
    for src in files:
        if out in src.parents or src.name.startswith("~$"):  # output and Office lock files
            continue
        if src.suffix.lower() not in supported:
            print(f"[SKIP]    {src.name} (unsupported type: {src.suffix.lower() or 'none'})")
            skipped += 1
            continue
        dst = out if single else out / src.parent.relative_to(root) / f"{src.stem}.pdf"
        n = 0
        while not single and str(dst).lower() in used:  # same stem must not overwrite
            n += 1
            dst = dst.with_name(f"{src.stem}_{src.suffix[1:]}{n if n > 1 else ''}.pdf")
        used.add(str(dst).lower())
        if skip_old and ok(dst) and dst.stat().st_mtime >= src.stat().st_mtime:
            print(f"[UP-TO-DATE] {src.name}")
        else:
            jobs.append((src, dst))

    done = 0
    lock = threading.Lock()  # logs come from several threads

    def report(src: Path, tmp: Path, dst: Path, error=None):
        nonlocal done, skipped
        ext = src.suffix.lower()
        with lock:
            try:
                if error:
                    raise error
                if tmp.is_file() and (ext == ".pdf" or (complete(tmp) if ext in OFFICE_EXTS else ok(tmp))):
                    dst.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(tmp, dst)  # engine may still hold tmp, so copy
                    tag = ("[COPIED] " if ext == ".pdf" else "[IMG->PDF]" if ext in IMAGE_EXTS
                           else "[TXT->PDF]" if ext in TEXT_EXTS else "[DOC->PDF]")
                    print(f"{tag} {src.name} -> {dst}", flush=True)
                    done += 1
                    return
                if not find_soffice() and not has_ms_office(ext):
                    print(f"[SKIP]    {src.name} (install Microsoft Office or LibreOffice to convert this type)")
                else:
                    print(f"[FAIL]    {src.name} (Office conversion failed)", flush=True)
            except Exception as exc:
                print(f"[ERROR]   {src.name}: {exc}", flush=True)
            skipped += 1

    with tempfile.TemporaryDirectory(prefix="a2p_", ignore_cleanup_errors=True) as folder:
        work = Path(folder)
        pdfs = work / "pdf"
        pdfs.mkdir()
        tasks = [(src, pdfs / f"{i}.pdf", dst) for i, (src, dst) in enumerate(jobs)]
        office = [t for t in tasks if t[0].suffix.lower() in OFFICE_EXTS]

        # Images and text run on all cores while office engines work.
        with ProcessPoolExecutor(max_workers=min(os.cpu_count() or 1, 8)) as pool:
            for src, tmp, dst in tasks:
                if src.suffix.lower() not in OFFICE_EXTS:
                    pool.submit(light, src, tmp).add_done_callback(
                        lambda f, t=(src, tmp, dst): report(*t, error=f.exception()))
            # Watch the temp folder and log each Office file as soon as it is ready.
            if office:
                with ThreadPoolExecutor(1) as runner:
                    job = runner.submit(convert_office, [(s, t) for s, t, _ in office], work / "office")
                    pending, sizes = list(office), {}
                    while pending:
                        finished = job.done()
                        for t in pending[:]:
                            tmp = t[1]
                            if not finished:
                                size = tmp.stat().st_size if tmp.is_file() else 0
                                stable = size and sizes.get(tmp) == size
                                sizes[tmp] = size
                                if not (stable and complete(tmp)):
                                    continue
                            report(*t, error=job.exception() if finished and not complete(tmp) else None)
                            pending.remove(t)
                        if pending:
                            time.sleep(0.2)

    print(f"\nDone. Converted/copied: {done}, Skipped/failed: {skipped}")


convert = convert_target_to_pdf


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    args = [a for a in sys.argv[1:] if a != "--skip"]
    path = args[0] if args else input("Paste file or folder path: ").strip()
    if path:
        convert_target_to_pdf(path, args[1] if len(args) > 1 else None, skip_old="--skip" in sys.argv)