"""Render self-contained PPTX pages. Requires Pillow and pywin32 or LibreOffice + pypdfium2."""
import argparse
import io
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
from zipfile import ZipFile

from PIL import Image, ImageDraw

WIDTH = 1600


def check_package(source, nested=False):
    """Accept only static OOXML. Refuse linked media, VBA, OLE and active content before launch."""
    with ZipFile(source) as z:
        parts = z.infolist()
        if len(parts) > 25000 or sum(t.file_size for t in parts) > 1024**3:
            raise ValueError("package exceeds preview limits")
        if len({t.filename.casefold() for t in parts}) != len(parts):
            raise ValueError("duplicate package parts")
        for item in parts:
            name = item.filename.lower()
            if (name.endswith(".bin") and "/printersettings/" not in name) or any(t in name for t in
                    ("vbaproject", "vbadata", "/activex/", "/externallinks/",
                     "/webextensions/", "connections.xml", "/querytables/")):
                raise ValueError("macro or active content: " + name)
            if "/embeddings/" in name and not item.is_dir():
                if nested or not name.endswith(".xlsx") or item.file_size > 64 * 1024**2:
                    raise ValueError("unsupported embedded content: " + name)
                check_package(io.BytesIO(z.read(item)), nested=True)
            if not name.endswith((".xml", ".rels", ".svg", ".vml")):
                continue
            raw = z.read(item)
            probe = raw.replace(b"\x00", b"").lower()
            if any(v in probe for v in (b"macroenabled", b"vbaproject", b"ppaction://macro",
                                        b"ppaction://program", b"<!doctype", b"<!entity")):
                raise ValueError("macro, active action or DTD: " + name)
            if name == "[content_types].xml":
                expected = (b"spreadsheetml.sheet" if nested else b"presentationml.presentation")
                if expected + b".main+xml" not in probe:
                    raise ValueError("not an ordinary PPTX/XLSX package")
            if name.endswith(".rels"):
                for rel in ET.fromstring(raw):
                    target = rel.get("Target", "").strip().replace("\\", "/")
                    if (rel.get("TargetMode", "Internal").lower() != "internal"
                            or re.match(r"^(?:[A-Za-z][\w+.-]*:|//)", target)):
                        raise ValueError("external link in " + name)
            elif (re.search(rb"\br:link\s*=|<[\w.]+:(?:oleobj|control)\b", probe)
                  or re.search(rb"""(?:href|src)\s*=\s*['"](?:[a-z]+:|//|\\\\)""", probe)):
                raise ValueError("linked or active element in " + name)
        z.getinfo("[Content_Types].xml")
        if nested:
            z.getinfo("xl/workbook.xml")
            return
        root = ET.fromstring(z.read("ppt/presentation.xml"))
        count = len(root.findall("./{*}sldIdLst/{*}sldId"))
        if not count:
            raise ValueError("no slides in presentation")
        return count


def powerpoint(src, dest, count):
    """Run in a child process. Never attach to a pre-existing interactive instance."""
    import pythoncom
    import pywintypes
    import win32process
    from win32com.client.dynamic import Dispatch

    prior = set(win32process.EnumProcesses())
    app = Dispatch(pythoncom.CoCreateInstance(pywintypes.IID("PowerPoint.Application"),
                   None, pythoncom.CLSCTX_LOCAL_SERVER, pythoncom.IID_IDispatch))
    pid = win32process.GetWindowThreadProcessId(app.HWND)[1]
    if not pid or pid in prior or app.Visible or app.Presentations.Count or app.Windows.Count:
        raise RuntimeError("PowerPoint is in use or isolation could not be confirmed")
    security = app.AutomationSecurity
    deck = None
    try:
        app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable, private instance only
        if app.AutomationSecurity != 3:
            raise RuntimeError("cannot disable macros")
        deck = app.Presentations.Open(str(src), -1, 0, 0)  # read-only, untitled=false, no window
        if not deck.ReadOnly or deck.Windows.Count or deck.Slides.Count != count:
            raise RuntimeError("read-only, hidden presentation or slide count not confirmed")
        size = deck.PageSetup
        height = round(WIDTH * size.SlideHeight / size.SlideWidth)
        for i in range(1, count + 1):
            deck.Slides.Item(i).Export(str(dest / f"{i:03d}.png"), "PNG", WIDTH, height)
    finally:
        try:
            if deck is not None and Path(deck.FullName).resolve() == src:
                deck.Close()
        finally:
            app.AutomationSecurity = security
        # Releasing COM references lets Office decide when to exit. Do not call Quit.


def render_ppt(src, dest, count):
    if os.name != "nt":
        raise RuntimeError("Windows required")
    code = ("import runpy,sys;from pathlib import Path;"
            "runpy.run_path(sys.argv[1])['powerpoint'](Path(sys.argv[2]),Path(sys.argv[3]),int(sys.argv[4]))")
    r = subprocess.run([sys.executable, "-B", "-X", "utf8", "-c", code,
                        str(Path(__file__).resolve()), str(src), str(dest), str(count)],
                       capture_output=True, timeout=150, creationflags=subprocess.CREATE_NO_WINDOW)
    if r.returncode:
        err = (r.stderr or r.stdout).decode("utf-8", "replace").strip()
        raise RuntimeError(err.splitlines()[-1] if err else f"exit code {r.returncode}")


def pdf_pages(pdf, dest, count):
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(str(pdf))
    try:
        if len(doc) != count:
            raise ValueError(f"exported {len(doc)} of {count} slides; check hidden slides")
        for i in range(count):
            page = doc[i]
            bitmap = page.render(scale=WIDTH / page.get_width())
            try:
                bitmap.to_pil().convert("RGB").save(dest / f"{i+1:03d}.png")
            finally:
                bitmap.close()
                page.close()
    finally:
        doc.close()


def render_lo(src, dest, count):
    choices = [shutil.which("soffice"), shutil.which("libreoffice"),
               "/Applications/LibreOffice.app/Contents/MacOS/soffice"]
    for key in ("ProgramFiles", "ProgramFiles(x86)"):
        if key in os.environ:
            choices.append(Path(os.environ[key]) / "LibreOffice/program/soffice.exe")
    office = next((str(v) for v in choices if v and Path(v).is_file()), None)
    if not office:
        raise RuntimeError("LibreOffice executable not found")
    profile = (dest.parent / "lo-profile").as_uri()
    fmt = 'pdf:impress_pdf_Export:{"ExportHiddenSlides":{"type":"boolean","value":"true"}}'
    r = subprocess.run([office, "-env:UserInstallation=" + profile, "--headless", "--nologo",
                        "--norestore", "--nodefault", "--nofirststartwizard", "--convert-to",
                        fmt, "--outdir", str(dest.parent), str(src)], timeout=150,
                       capture_output=True, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    pdf = dest.parent / (src.stem + ".pdf")
    if r.returncode or not pdf.is_file():
        raise RuntimeError("PDF export failed " + (r.stderr or r.stdout).decode(errors="replace")[-250:])
    pdf_pages(pdf, dest, count)


def contact(dest, count):
    """Check every image and number the contact sheet in actual presentation order."""
    cols = min(3, count)
    sheet = Image.new("RGB", (cols * 420, ((count + cols - 1) // cols) * 270), "#eceff3")
    draw = ImageDraw.Draw(sheet)
    for idx in range(count):
        x, y = idx % cols * 420, idx // cols * 270
        label = f"{idx+1:03d}"
        with Image.open(dest / (label + ".png")) as pic:
            if pic.format != "PNG" or not min(pic.size):
                raise ValueError("invalid slide image " + label)
            pic.thumbnail((404, 238), Image.Resampling.LANCZOS)
            sheet.paste(pic, (x + (420 - pic.width) // 2, y + 8 + (238 - pic.height) // 2))
        draw.text((x + 10, y + 248), label, fill="#182433")
    sheet.save(dest / "contact.jpg", quality=92)


def preview(src, out, engine):
    if src.suffix.lower() != ".pptx" or not src.is_file():
        raise ValueError("expected an existing .pptx file")
    if out.exists() and (not out.is_dir() or any(out.iterdir())):
        raise ValueError("use a new or empty output directory")
    out.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".jc-", dir=out.parent) as tmp:
        work = Path(tmp)
        copy = work / "source.pptx"
        shutil.copyfile(src, copy)
        count = check_package(copy)
        engines = {"powerpoint": render_ppt, "libreoffice": render_lo}
        failures = []
        for name in (engines if engine == "auto" else [engine]):
            dest = work / name
            dest.mkdir()
            try:
                engines[name](copy, dest, count)
                contact(dest, count)
            except Exception as exc:
                failures.append(f"{name}: {exc}")
                continue
            if not out.exists():
                dest.rename(out)
            else:
                if any(out.iterdir()):
                    raise RuntimeError("output changed while rendering; skipped publication")
                for item in sorted(dest.iterdir()):
                    with item.open("rb") as source, (out / item.name).open("xb") as target:
                        shutil.copyfileobj(source, target)
            if failures:
                print("Fallback after " + " / ".join(failures), file=sys.stderr)
            print(f"Rendered {count} slide(s) with {name} in {out}; see contact.jpg")
            return
        raise RuntimeError(" / ".join(failures))


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("input", type=Path)
    p.add_argument("outdir", type=Path)
    p.add_argument("--engine", choices=("auto", "powerpoint", "libreoffice"), default="auto")
    args = p.parse_args()
    try:
        preview(args.input.resolve(), args.outdir.resolve(), args.engine)
    except Exception as exc:
        print(f"Preview unavailable: {exc}", file=sys.stderr)
        sys.exit(1)
