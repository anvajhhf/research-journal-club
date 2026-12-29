"""Inspect a paper, then extract calibrated page regions. No network or OCR."""
import argparse
import hashlib
import json
import math
import re
from contextlib import closing
from pathlib import Path

import pypdfium2 as pdf
from PIL import Image, ImageDraw

SKILL = Path(__file__).resolve().parents[1]
NOTICE = ("Verify reading order, units, panel labels and numeric symbols on the PDF. "
          "Embedded text may interleave columns. Little text may indicate a scan or a figure.")


def sha(path):
    with path.open("rb") as f:
        h = hashlib.sha256()
        for block in iter(lambda: f.read(1 << 20), b""):
            h.update(block)
        return h.hexdigest()


def target(out, name):
    path = out / name
    resolved = path.resolve()
    if not resolved.is_relative_to(out) or resolved.is_relative_to(SKILL) or path.is_symlink():
        raise ValueError(f"Unsafe output path: {path}")
    if path.exists() and (not path.is_file() or path.stat().st_nlink != 1):
        raise ValueError(f"Not an ordinary file: {path}")
    return path


def sheet(out, prefix, items, number):
    grid = Image.new("RGB", (min(4, len(items)) * 260, math.ceil(len(items) / 4) * 335), "white")
    draw = ImageDraw.Draw(grid)
    for i, (path, label) in enumerate(items):
        x, y = i % 4 * 260, i // 4 * 335
        with Image.open(path) as im:
            im.thumbnail((248, 307), Image.Resampling.LANCZOS)
            grid.paste(im, (x + (260 - im.width) // 2, y + 4))
        draw.text((x + 6, y + 312), label[:37], fill="black")
    name = f"{prefix}-{number:02d}.jpg"
    grid.save(target(out, name), quality=92)
    return name


def raster(page, scale, box=(0, 0, 1, 1)):
    w, h = page.get_size()
    l, t, r, b = box
    size = (math.ceil(w * (r - l) * scale), math.ceil(h * (b - t) * scale))
    if min(size) < 3 or max(size) > 30000 or math.prod(size) > 55_000_000:
        raise ValueError(f"Unsafe pixel dimensions {size}. Adjust box or DPI.")
    margins = (w * l, h * (1 - b), w * (1 - r), h * t)
    with closing(page.render(scale=scale, crop=margins)) as bmp:
        return bmp.to_pil().convert("RGB")


def scan(page, n, out, columns):
    base = f"pages/p{n:03d}"
    entry = {"page": n, "size_pt": page.get_size(), "text": base + ".txt", "thumbnail": base + ".jpg"}
    with closing(page.get_textpage()) as tp:
        text = tp.get_text_bounded().replace("\r\n", "\n")
        target(out, base + ".txt").write_text(text, encoding="utf-8")
        if n in columns:
            entry["columns_text"] = base + ".columns.txt"
            x, y, right, top = page.get_bbox()
            mid = (x + right) / 2
            parts = [tp.get_text_bounded(a, y, b, top) for a, b in [(x, mid), (mid, right)]]
            target(out, base + ".columns.txt").write_text(
                "\n\n--- RIGHT COLUMN ---\n\n".join(parts).replace("\r\n", "\n"), encoding="utf-8")
    im = raster(page, 960 / max(page.get_size()))
    path = target(out, base + ".jpg")
    im.save(path, quality=89)
    count = sum(c.isalnum() for c in text)
    entry.update(alnum=count, possible_scan=count < 100)
    return entry, (path, f"PDF p. {n}")


def validate(items, total):
    if not isinstance(items, list) or not items:
        raise ValueError("Expected a nonempty JSON list of crops.")
    seen = set()
    for item in items:
        name, n, box = item["id"], item["page"], item["box"]
        if (not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9_-]{0,63}", name)
                or re.fullmatch(r"CON|PRN|AUX|NUL|COM\d|LPT\d", name, re.I)
                or name.lower() in seen):
            raise ValueError(f"Unsafe or duplicate id: {name}")
        seen.add(name.lower())
        if type(n) is not int or not 1 <= n <= total:
            raise ValueError(f"{name}: page must be in 1..{total}")
        if not (isinstance(box, list) and len(box) == 4
                and all(type(v) in (float, int) and 0 <= v <= 1 for v in box)
                and box[0] < box[2] and box[1] < box[3]):
            raise ValueError(f"{name}: expected normalized [left, top, right, bottom].")


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    modes = cli.add_subparsers(dest="mode", required=True)
    for mode in ("scan", "crop"):
        p = modes.add_parser(mode)
        p.add_argument("pdf", type=Path)
        p.add_argument("outdir", type=Path)
        if mode == "scan":
            p.add_argument("--columns", type=int, nargs="+", default=[],
                           help="Also split these PDF pages at the center for manual comparison.")
        else:
            p.add_argument("crops", type=Path)
            p.add_argument("--dpi", type=int, default=300)
    a = cli.parse_args()
    scanning = a.mode == "scan"
    out = a.outdir.resolve()
    if out.is_relative_to(SKILL) or out == Path(out.anchor):
        cli.error("Choose a working output folder outside the skill.")
    record = target(out, "scan.json" if scanning else "assets.json")
    if not scanning and record.resolve() == a.crops.resolve():
        cli.error("Save the crop instructions separately from assets.json.")
    info = {"source": a.pdf.name, "sha256": sha(a.pdf), "notice": NOTICE}
    previous = json.loads(record.read_text(encoding="utf-8")) if record.exists() else None
    if previous is not None and previous.get("sha256") != info["sha256"]:
        cli.error("Output belongs to another document. Choose a separate folder.")
    with pdf.PdfDocument(str(a.pdf)) as doc:
        info["page_count"] = len(doc)
        if scanning:
            if any(n < 1 or n > len(doc) for n in a.columns):
                cli.error("Column pages must be valid 1-based PDF pages.")
            items = [{"page": n} for n in range(1, len(doc) + 1)]
            key = prefix = "pages"
        else:
            if not 72 <= a.dpi <= 600:
                cli.error("Use 72–600 dpi.")
            items = json.loads(a.crops.read_text(encoding="utf-8-sig"))
            validate(items, len(doc))
            key, prefix = "assets", "crops"
            known = {row["file"]: row["sha256"] for row in (previous or {}).get(key, [])}
            for row in items:
                image = target(out, row["id"] + ".png")
                if image.exists() and known.get(image.name) != sha(image):
                    cli.error(f"Refusing to replace untracked or edited image: {image.name}")
        if previous is None and (target(out, prefix + "-01.jpg").exists() or
                                 (scanning and (out / "pages").exists() and any((out / "pages").iterdir()))):
            cli.error("Existing output without a manifest. Choose an empty folder.")
        out.mkdir(parents=True, exist_ok=True)
        if scanning:
            (out / "pages").mkdir(exist_ok=True)
        info[key], info["sheets"] = [], []
        thumbs = []
        for i, item in enumerate(items, 1):
            n = item["page"]
            with closing(doc[n - 1]) as page:
                if scanning:
                    entry, thumb = scan(page, n, out, a.columns)
                else:
                    path = target(out, item["id"] + ".png")
                    im = raster(page, a.dpi / 72, item["box"])
                    im.save(path, dpi=(a.dpi, a.dpi))
                    entry = {**item, "file": path.name, "pixels": im.size, "dpi": a.dpi,
                             "sha256": sha(path), "method": "PDFium page crop, normalized top-left"}
                    thumb = path, f"p. {n}   {item['id']}"
            thumbs.append(thumb)
            info[key].append(entry)
            if len(thumbs) == 12 or i == len(items):
                info["sheets"].append(sheet(out, prefix, thumbs, len(info["sheets"]) + 1))
                thumbs.clear()
    if scanning:
        info["possible_scans"] = [p["page"] for p in info[key] if p["possible_scan"]]
        print("Low text / inspect:", info["possible_scans"])
    record.write_text(json.dumps(info, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"{len(items)} {key} -> {record}\n{NOTICE}")


if __name__ == "__main__":
    try:
        main()
    except (ValueError, TypeError, KeyError, OSError, pdf.PdfiumError) as exc:
        raise SystemExit(f"paper.py: {exc}") from exc
