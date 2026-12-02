"""Etsy listing images from REAL renders of the built workbooks.

Pipeline per template:
  1. recalculate a copy with LibreOffice (tests/formula_check.py),
  2. blank the intentional #N/A chart-helper cells in the sheet XML (Excel draws them
     as gaps; LibreOffice would draw zeros),
  3. export to PDF with LibreOffice, rasterize pages with PyMuPDF, trim margins,
  4. compose 2700x2025 images with Pillow: cover, captioned screenshots, what's included,
     compatibility, user guide.

No mockups or generated imagery: every screenshot is the actual file.
Fonts: Gelasio (metric-compatible with Georgia) and Liberation Sans (with Arial) must be
installed for faithful renders; see docs/etsy-assets.md.

    python src/listing_assets.py [slug ...]
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

import pymupdf
from PIL import Image, ImageDraw, ImageFilter, ImageFont, ImageOps

SRC = Path(__file__).resolve().parent
ROOT = SRC.parent
sys.path.insert(0, str(SRC))
sys.path.insert(0, str(ROOT / "tests"))

import style as S  # noqa: E402

W, H = 2700, 2025
PAPER = "#" + S.PAPER
INK = "#" + S.INK
ACCENT = "#" + S.ACCENT
ACCENT_DARK = "#" + S.ACCENT_DARK
ACCENT_LIGHT = "#" + S.ACCENT_LIGHT
MUTED = "#" + S.MUTED
SAND = "#" + S.SAND
RULE = "#" + S.RULE


# ---------------------------------------------------------------- fonts
def _font_path(names):
    for n in names:
        out = subprocess.run(["fc-match", "-f", "%{file}", n], capture_output=True, text=True).stdout
        if out and Path(out).exists():
            return out
    raise RuntimeError(f"none of the fonts {names} found")


SERIF = _font_path(["Gelasio", "Georgia", "DejaVu Serif"])
SERIF_B = _font_path(["Gelasio:bold", "Georgia:bold", "DejaVu Serif:bold"])
SANS = _font_path(["Liberation Sans", "Arial", "DejaVu Sans"])
SANS_B = _font_path(["Liberation Sans:bold", "Arial:bold", "DejaVu Sans:bold"])


def f(path, size):
    return ImageFont.truetype(path, size)


# ---------------------------------------------------------------- rendering
def blank_chart_na(xlsx: Path):
    """Remove the cached #N/A of cells inside chartna_* names (sheet XML edit, keeps charts)."""
    tmp = xlsx.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(xlsx) as zin:
        wb_xml = zin.read("xl/workbook.xml").decode()
        rels = zin.read("xl/_rels/workbook.xml.rels").decode()
        import html
        sheets = {html.unescape(m[0]): m[1]
                  for m in re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb_xml)}
        targets = {m[0]: m[1] for m in re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', rels)}
        targets.update({m[1]: m[0] for m in re.findall(r'Target="([^"]+)"[^>]*Id="([^"]+)"', rels)})
        ranges = {}
        for name, ref in re.findall(r'<definedName name="(chartna_[^"]+)"[^>]*>([^<]+)</definedName>', wb_xml):
            sheet, rng = ref.rsplit("!", 1)
            sheet = html.unescape(sheet).strip("'").replace("''", "'")
            ranges.setdefault(sheet, []).append(rng.replace("$", ""))
        from openpyxl.utils.cell import range_boundaries, coordinate_from_string, column_index_from_string
        edits = {}
        for sheet, rngs in ranges.items():
            path = "xl/" + targets[sheets[sheet]].lstrip("/").replace("xl/", "")
            boxes = [range_boundaries(r) for r in rngs]

            def inside(coord):
                col, row = coordinate_from_string(coord)
                c = column_index_from_string(col)
                return any(b[0] <= c <= b[2] and b[1] <= row <= b[3] for b in boxes)

            xml = zin.read(path).decode()
            xml = re.sub(r'<c r="([A-Z]+\d+)"([^>]*?) t="e"([^>]*)>.*?</c>',
                         lambda m: f'<c r="{m[1]}"{m[2]}{m[3]}/>' if inside(m[1]) else m[0], xml)
            edits[path] = xml
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = edits.get(item.filename)
                zout.writestr(item, data.encode() if data else zin.read(item.filename))
    shutil.move(tmp, xlsx)


def render_pages(xlsx: Path, out_dir: Path, dpi=200) -> list[tuple[str, Image.Image]]:
    """Recalculated, gap-fixed render. Returns (first text line, trimmed image) per page."""
    import formula_check
    r = formula_check.check(xlsx)
    copy = Path(r["_recalculated_copy"])
    blank_chart_na(copy)
    out_dir.mkdir(parents=True, exist_ok=True)
    env = dict(os.environ)
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(copy)],
                   capture_output=True, timeout=300, env=env)
    pdf = out_dir / (copy.stem + ".pdf")
    pages = []
    for page in pymupdf.open(pdf):
        txt = page.get_text().strip().split("\n")[0] if page.get_text().strip() else ""
        pix = page.get_pixmap(dpi=dpi)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        pages.append((txt, trim(img)))
    return pages


def trim(img: Image.Image, pad=40) -> Image.Image:
    bg = Image.new("RGB", img.size, (255, 255, 255))
    diff = ImageOps.invert(ImageOps.grayscale(Image.composite(img, bg, Image.new("L", img.size, 255))))
    bbox = diff.point(lambda p: 255 if p > 8 else 0).getbbox()
    if not bbox:
        return img
    l, t, r, b = bbox
    return img.crop((max(0, l - pad), max(0, t - pad), min(img.width, r + pad), min(img.height, b + pad)))


def page_for(pages, title_start: str):
    for txt, img in pages:
        if txt.startswith(title_start):
            return img
    return None


# ---------------------------------------------------------------- composition helpers
def canvas(color=PAPER):
    return Image.new("RGB", (W, H), color)


def paste_shot(base, shot: Image.Image, box, shadow=True, crop_top=None):
    """Fit `shot` inside box=(x, y, w, h), keep ratio, white card with soft shadow."""
    x, y, bw, bh = box
    if crop_top and shot.height / shot.width > 0.95 and shot.height / shot.width > bh / bw:
        shot = shot.crop((0, 0, shot.width, int(shot.width * bh / bw)))
    scale = min(bw / shot.width, bh / shot.height)
    s = shot.resize((int(shot.width * scale), int(shot.height * scale)), Image.LANCZOS)
    px, py = x + (bw - s.width) // 2, y + (bh - s.height) // 2
    if shadow:
        sh = Image.new("RGBA", (s.width + 120, s.height + 120), (0, 0, 0, 0))
        ImageDraw.Draw(sh).rounded_rectangle((60, 70, s.width + 60, s.height + 70), 18,
                                             fill=(35, 38, 43, 60))
        sh = sh.filter(ImageFilter.GaussianBlur(28))
        base.paste(sh, (px - 60, py - 60), sh)
    card = Image.new("RGB", (s.width + 2, s.height + 2), RULE)
    card.paste(s, (1, 1))
    base.paste(card, (px - 1, py - 1))
    return (px, py, s.width, s.height)


def text(d, xy, s, font, fill=INK, anchor="la"):
    d.text(xy, s, font=font, fill=fill, anchor=anchor)


def wrap(d, s, font, width):
    words, lines, cur = s.split(), [], ""
    for w in words:
        t = (cur + " " + w).strip()
        if d.textlength(t, font=font) <= width:
            cur = t
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines


def header(d, title, subtitle, y=120):
    text(d, (W // 2, y), title, f(SERIF, 96), anchor="mt")
    if subtitle:
        text(d, (W // 2, y + 140), subtitle, f(SANS, 46), MUTED, anchor="mt")
    d.line((W // 2 - 90, y + 118, W // 2 + 90, y + 118), fill=ACCENT, width=5)


def pill(d, xy, label, fill=ACCENT, color="#ffffff", size=40):
    fnt = f(SANS_B, size)
    w = d.textlength(label, font=fnt)
    x, y = xy
    d.rounded_rectangle((x, y, x + w + 70, y + size + 44), 40, fill=fill)
    text(d, (x + 35, y + 22), label, fnt, color)
    return x + w + 70


# ---------------------------------------------------------------- slides
def cover(spec, shot, benefits, badge="Excel template"):
    img = canvas()
    d = ImageDraw.Draw(img)
    d.rectangle((0, 0, 1060, H), fill="#ffffff")
    d.rectangle((1060, 0, 1068, H), fill=ACCENT)
    pill(d, (110, 150), badge.upper(), fill=ACCENT_LIGHT, color=ACCENT_DARK, size=34)
    y = 300
    for line in wrap(d, spec.name, f(SERIF, 118), 860):
        text(d, (110, y), line, f(SERIF, 118))
        y += 140
    y += 30
    for line in wrap(d, spec.tagline, f(SANS, 44), 860):
        text(d, (110, y), line, f(SANS, 44), MUTED)
        y += 62
    y += 70
    for b in benefits[:4]:
        d.ellipse((110, y + 8, 150, y + 48), fill=ACCENT)
        d.line((120, y + 29, 128, y + 38), fill="#ffffff", width=6)
        d.line((128, y + 38, 142, y + 18), fill="#ffffff", width=6)
        lines = wrap(d, b, f(SANS, 44), 760)
        for line in lines:
            text(d, (180, y + 2), line, f(SANS, 44))
            y += 60
        y += 34
    text(d, (110, H - 150), "Instant download  ·  .xlsm + .xlsx  ·  User Guide PDF", f(SANS_B, 36), ACCENT_DARK)
    paste_shot(img, shot, (1180, 140, 1420, H - 280), crop_top=True)
    return img


def screen(title, subtitle, shot):
    img = canvas()
    d = ImageDraw.Draw(img)
    header(d, title, subtitle)
    paste_shot(img, shot, (150, 400, W - 300, H - 520), crop_top=True)
    return img


def included(spec, sheets):
    img = canvas()
    d = ImageDraw.Draw(img)
    header(d, "What's included", "Instant digital download")
    files = [(f"{spec.name}.xlsm", "Full version with buttons (macros)", ACCENT),
             (f"{spec.name}.xlsx", "No-macro version for Mac & Excel for the web", SAND),
             ("User Guide.pdf", "Setup, step-by-step use and FAQ", INK),
             ("README.txt", "Quick start", MUTED)]
    y = 480
    for name, desc, color in files:
        d.rounded_rectangle((260, y, 1340, y + 220), 26, fill="#ffffff", outline=RULE, width=3)
        d.rounded_rectangle((300, y + 40, 420, y + 180), 14, fill=color)
        ext = name.rsplit(".", 1)[-1].upper()
        text(d, (360, y + 110), ext, f(SANS_B, 36), "#ffffff", anchor="mm")
        lines = wrap(d, name, f(SANS_B, 42), 860)
        text(d, (470, y + 50), lines[0], f(SANS_B, 42))
        text(d, (470, y + 120), desc, f(SANS, 36), MUTED)
        y += 260
    text(d, (1500, 500), "Sheets inside", f(SERIF, 64))
    y = 610
    for s_ in sheets:
        d.ellipse((1500, y + 14, 1524, y + 38), fill=ACCENT)
        text(d, (1560, y), s_, f(SANS, 46))
        y += 82
    text(d, (1500, y + 40), "Example data included, one click to clear.", f(SANS, 38), MUTED)
    return img


def compatibility(requires_365=False):
    img = canvas()
    d = ImageDraw.Draw(img)
    header(d, "Works with", "Use the version that fits your computer")
    rows = [("Excel for Windows 2016, 2019, 2021, Microsoft 365", "Yes", "Yes"),
            ("Excel for Mac", "-", "Yes"),
            ("Excel for the web (browser)", "-", "Yes"),
            ("Excel on iPad", "-", "Yes"),
            ("Google Sheets", "-", "Opens, some styling differs")]
    x0, x1, x2, y = 260, 1700, 2150, 520
    text(d, (x1, y), ".xlsm  (macros)", f(SANS_B, 40), ACCENT_DARK, anchor="mt")
    text(d, (x2, y), ".xlsx  (no macros)", f(SANS_B, 40), ACCENT_DARK, anchor="mt")
    y += 110
    for label, a, b in rows:
        d.line((x0, y - 30, W - 260, y - 30), fill=RULE, width=2)
        text(d, (x0, y + 10), label, f(SANS, 44))
        for x, v in ((x1, a), (x2, b)):
            if v == "Yes":
                d.ellipse((x - 32, y, x + 32, y + 64), fill=ACCENT)
                d.line((x - 15, y + 33, x - 4, y + 45), fill="#ffffff", width=8)
                d.line((x - 4, y + 45, x + 17, y + 20), fill="#ffffff", width=8)
            else:
                fnt = f(SANS, 34 if len(v) > 2 else 52)
                lines_ = wrap(d, v, fnt, 420)
                for i, line in enumerate(lines_):
                    text(d, (x, y + 32 + (i - (len(lines_) - 1) / 2) * 44), line, fnt, MUTED, anchor="mm")
        y += 170
    notes = ["Macros are optional: every formula, chart and dashboard works in both versions.",
             "Safe macros: no internet access, no other files touched, code unlocked and commented."]
    y += 30
    for n in notes:
        text(d, (x0, y), n, f(SANS, 38), MUTED)
        y += 62
    return img


def guide_slide(spec, guide_pdf: Path, start_shot):
    img = canvas()
    d = ImageDraw.Draw(img)
    header(d, "Easy to start", "Step-by-step guide and a Start Here sheet in every file")
    pg = pymupdf.open(guide_pdf)[0].get_pixmap(dpi=150)
    g = Image.frombytes("RGB", (pg.width, pg.height), pg.samples)
    paste_shot(img, g, (180, 400, 1100, H - 500))
    paste_shot(img, start_shot, (1420, 400, 1100, H - 500), crop_top=True)
    return img


def save(img: Image.Image, path: Path):
    path.parent.mkdir(parents=True, exist_ok=True)
    img.save(path, "JPEG", quality=88, optimize=True, progressive=True)


# ---------------------------------------------------------------- orchestration
def sheet_pages(xlsx: Path, work: Path) -> dict[str, Image.Image]:
    """{sheet name: image of its first printed page}, using real renders."""
    from openpyxl import load_workbook
    import formula_check
    pages = render_pages(xlsx, work)
    r = formula_check.check(xlsx)          # values for titles (read-only, never saved)
    wb = load_workbook(r["_recalculated_copy"], data_only=True, read_only=True)
    out, i = {}, 0
    for ws in wb.worksheets:
        title = ws["B2"].value
        title = str(title).strip() if title is not None else ""
        for j in range(i, len(pages)):
            if title and pages[j][0].strip() == title:
                out[ws.title] = pages[j][1]
                i = j + 1
                break
    return out


def build_template_images(slug: str) -> list[Path]:
    import importlib
    from build import TEMPLATES
    from listing_meta import L
    spec = importlib.import_module(TEMPLATES[slug]).SPEC
    meta = L[slug]
    xlsx = ROOT / "dist" / slug / f"{spec.name}.xlsx"
    work = Path(tempfile.mkdtemp())
    shots = sheet_pages(xlsx, work)
    out = ROOT / "listings" / slug / "images"
    if out.exists():
        shutil.rmtree(out)
    paths = []
    crops = meta.get("crops", {})
    for name, (x0, y0, x1, y1) in crops.items():
        if name in shots:
            im = shots[name]
            shots[name] = im.crop((int(im.width * x0), int(im.height * y0),
                                   int(im.width * x1), int(im.height * y1)))
    first = shots.get(meta["screens"][0][0])
    if first is None:
        raise RuntimeError(f"{slug}: no render for sheet {meta['screens'][0][0]}")
    slides = [cover(spec, first, meta["benefits"])]
    for sheet, t, sub in meta["screens"][:5]:
        if sheet in shots:
            slides.append(screen(t, sub, shots[sheet]))
    sheet_list = [s for s in shots if s != "Start Here"]
    slides.append(included(spec, sheet_list))
    slides.append(compatibility(spec.requires_365))
    slides.append(guide_slide(spec, ROOT / "dist" / slug / f"{spec.name} - User Guide.pdf",
                              shots["Start Here"]))
    for k, img in enumerate(slides[:9], 1):
        p = out / f"{k:02d}.jpg"
        save(img, p)
        paths.append(p)
    shutil.rmtree(work, ignore_errors=True)
    return paths


if __name__ == "__main__":
    from build import TEMPLATES
    for s in sys.argv[1:] or list(TEMPLATES):
        ps = build_template_images(s)
        print(f"{s}: {len(ps)} images")


# ---------------------------------------------------------------- bundles
def bundle_images(key: str) -> list[Path]:
    """Bundle slides built from the templates' own (real) screenshots."""
    import importlib
    from build import TEMPLATES
    from build_bundles import BUNDLES
    from listing_meta import BUNDLE_META, L
    title, tagline, groups = BUNDLES[key]
    slugs = [s for _, ss in groups for s in ss]
    specs = {s: importlib.import_module(TEMPLATES[s]).SPEC for s in slugs}
    # the second listing image of each template is its first captioned real screenshot
    shots = {s: Image.open(ROOT / "listings" / s / "images" / "02.jpg") for s in slugs}
    thumbs = {s: im.crop((150, 400, W - 150, H - 110)) for s, im in shots.items()}
    out = ROOT / "listings" / key / "images"
    if out.exists():
        shutil.rmtree(out)
    slides = []
    # cover: title + count + grid of up to 6 screenshots
    img = canvas()
    d = ImageDraw.Draw(img)
    pill(d, (150, 120), f"{len(slugs)} EXCEL TEMPLATES", fill=ACCENT_LIGHT, color=ACCENT_DARK, size=34)
    text(d, (150, 230), title, f(SERIF, 120))
    sub = wrap(d, tagline, f(SANS, 46), W - 300)
    for i, line in enumerate(sub):
        text(d, (150, 400 + i * 62), line, f(SANS, 46), MUTED)
    pick = slugs[:6] if len(slugs) <= 6 else [g[1][0] for g in groups] + [g[1][1] for g in groups][:2]
    cols, gw, gh, top = 3, 780, 560, 600
    for i, s in enumerate(pick[:6]):
        x = 150 + (i % cols) * (gw + 45)
        y = top + (i // cols) * (gh + 70)
        paste_shot(img, thumbs[s], (x, y, gw, gh))
    save_to = []
    slides.append(img)
    # one grid slide per group of up to 6 with names
    for group, ss in groups:
        for start in range(0, len(ss), 6):
            chunk = ss[start:start + 6]
            img = canvas()
            d = ImageDraw.Draw(img)
            header(d, f"{group}" + (" (continued)" if start else ""), f"{len(ss)} templates in this group",
                   y=90)
            for i, s in enumerate(chunk):
                x = 150 + (i % 3) * 825
                y = 420 + (i // 3) * 790
                paste_shot(img, thumbs[s], (x, y, 780, 560))
                text(d, (x + 390, y + 610), specs[s].name, f(SANS_B, 40), INK, anchor="mt")
            slides.append(img)
    # list of everything with value
    img = canvas()
    d = ImageDraw.Draw(img)
    total = sum(L[s]["price"] for s in slugs)
    price = BUNDLE_META[key]["price"]
    header(d, "Everything in this bundle",
           f"${total:,.2f} if bought separately  ·  you save {100 * (1 - price / total):.0f}%", y=90)
    n = len(slugs)
    per_col = (n + 1) // 2 if n > 6 else n
    for i, s in enumerate(slugs):
        col = i // per_col if n > 6 else 0
        x = 260 + col * 1150
        y = 430 + (i % per_col) * (130 if n > 6 else 200)
        d.ellipse((x, y + 10, x + 34, y + 44), fill=ACCENT)
        text(d, (x + 60, y), specs[s].name, f(SANS_B, 40 if n > 6 else 48))
        if n <= 6:
            text(d, (x + 60, y + 64), specs[s].tagline, f(SANS, 36), MUTED)
    slides.append(img)
    slides.append(compatibility())
    for k, im in enumerate(slides[:10], 1):
        p = out / f"{k:02d}.jpg"
        save(im, p)
        save_to.append(p)
    return save_to
