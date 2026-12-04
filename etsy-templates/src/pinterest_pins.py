"""Vertical Pinterest pins (1000x1500, 2:3) built from the real listing screenshots.

Reads listings/<slug>/images/02.jpg (a real captioned screenshot made by listing_assets.py),
crops the screenshot card and lays it out with the product name, benefits and price.
No mockups and no AI imagery: every pixel of the product comes from the real workbook render.

Output:
  listings/<slug>/pinterest/pin-1.jpg
  listings/pinterest_pins.csv   (title, description, board, link, image path) for the Pin builder

Run: python src/pinterest_pins.py [slug ...]
Works on Windows (Georgia/Arial) and Linux (Gelasio/Liberation) without fc-match.
"""
import csv
import json
import sys
from pathlib import Path

from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont

sys.path.insert(0, str(Path(__file__).parent))
from listing_meta import BUNDLE_META, L  # noqa: E402
from build_bundles import BUNDLES  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
PW, PH = 1000, 1500
SRC_W, SRC_H = 2700, 2025

INK, ACCENT, ACCENT_DARK = "#23262B", "#3E6B5A", "#2C4F42"
ACCENT_LIGHT, SAND, PAPER, RULE, MUTED = "#E8F0EC", "#C8A46B", "#FAF8F4", "#CFC8BB", "#7A7468"

STORE = "GridwiseWorkbooks"
# Payhip product codes (docs/payhip-setup.md). Link: https://payhip.com/b/<code>
PAYHIP = {
    "invoice-generator": "g8nOi", "bill-subscription-tracker": "DPHiC",
    "client-project-tracker": "7Eseb", "crm-pipeline": "rByAo", "debt-payoff-planner": "dMS5T",
    "evm-tracker": "g2lHo", "expense-tracker": "wP0cn", "freelance-rate-calculator": "sgZ9D",
    "freelance-tax-setaside": "BrvE6", "freelance-time-tracker": "nTre2",
    "gantt-chart-planner": "9gQRo", "income-expense-tracker": "z8Ljn",
    "inventory-tracker": "0hAMF", "mileage-log": "vcnO6", "milestone-tracker": "jqBni",
    "monthly-budget": "oiyzc", "net-worth-tracker": "3g20A", "project-budget-tracker": "iWNV9",
    "quote-builder": "IKXoO", "raid-log": "r60EM", "resource-capacity-planner": "UZKg4",
    "savings-goals-tracker": "zghle", "freelancer-kit": "51JxG", "personal-finance-kit": "Lh9Dl",
    "project-control-toolkit": "LWrZs", "small-business-toolkit": "wPXRt",
    "everything-bundle": "JFd9S",
}
BOARDS = {
    "Project Control": "Project Management Templates",
    "Small Business": "Small Business Spreadsheets",
    "Personal Finance": "Budget and Personal Finance Spreadsheets",
    "Freelancers": "Freelancer Tools and Templates",
    "Bundles": "Excel Template Bundles",
}

_FONTS = {
    "serif_bold": ["georgiab.ttf", "Gelasio-Bold.ttf", "DejaVuSerif-Bold.ttf"],
    "sans": ["arial.ttf", "LiberationSans-Regular.ttf", "DejaVuSans.ttf"],
    "sans_bold": ["arialbd.ttf", "LiberationSans-Bold.ttf", "DejaVuSans-Bold.ttf"],
}
_DIRS = [Path("C:/Windows/Fonts"), Path("/usr/share/fonts/truetype/liberation"),
         Path("/usr/share/fonts/truetype/dejavu"), Path("/usr/share/fonts/truetype/gelasio"),
         Path("/usr/share/fonts/truetype/crosextra")]


def font(kind, size):
    for name in _FONTS[kind]:
        for d in _DIRS:
            if (d / name).exists():
                return ImageFont.truetype(str(d / name), size)
    raise FileNotFoundError(f"No font for {kind}; install Georgia/Arial or Gelasio/Liberation")


def wrap(d, s, fnt, width):
    lines, cur = [], ""
    for word in s.split():
        test = f"{cur} {word}".strip()
        if d.textlength(test, font=fnt) <= width:
            cur = test
        else:
            lines.append(cur)
            cur = word
    if cur:
        lines.append(cur)
    return lines


def fit_title(d, s, width, max_lines=2, start=74, floor=48):
    size = start
    while size > floor:
        fnt = font("serif_bold", size)
        if len(wrap(d, s, fnt, width)) <= max_lines:
            return fnt
        size -= 2
    return font("serif_bold", floor)


# Wide sheets where the right side is the point (Gantt bars): show them whole.
FULL_WIDTH = {"gantt-chart-planner"}
# Products whose 02.jpg sheet is mostly empty rows: use another real screenshot.
SOURCE = {"resource-capacity-planner": "03.jpg"}


def content_box(im, top=380):
    """Bounding box of the screenshot card in 02.jpg, below its caption, without the paper margin."""
    area = im.crop((0, top, SRC_W, SRC_H))
    bg = Image.new("RGB", area.size, area.getpixel((5, 5)))
    mask = ImageChops.difference(area, bg).convert("L").point(lambda v: 255 if v > 18 else 0)
    x0, y0, x1, y1 = mask.getbbox()
    return x0, y0 + top, x1, y1 + top


def shot_crop(slug, bundle):
    """Real screenshot from 02.jpg. Wide sheets keep their left part so the text stays legible."""
    im = Image.open(ROOT / "listings" / slug / "images" / SOURCE.get(slug, "02.jpg")).convert("RGB")
    assert im.size == (SRC_W, SRC_H), f"{slug}: unexpected size {im.size}"
    x0, y0, x1, y1 = content_box(im)
    if bundle:                      # first two columns of the 3x2 thumbnail grid
        return im.crop((x0, y0, x0 + 1640, y1))
    if slug not in FULL_WIDTH and (x1 - x0) / (y1 - y0) > 1.3:
        x1 = x0 + round((y1 - y0) * 1.2)
    return im.crop((x0, y0, x1, y1))


def paste_card(base, shot, box):
    x0, y0, x1, y1 = box
    bw, bh = x1 - x0, y1 - y0
    scale = min(bw / shot.width, bh / shot.height)
    shot = shot.resize((round(shot.width * scale), round(shot.height * scale)), Image.LANCZOS)
    x = x0 + (bw - shot.width) // 2
    y = y0 + (bh - shot.height) // 2
    shadow = Image.new("RGBA", base.size, (0, 0, 0, 0))
    ImageDraw.Draw(shadow).rectangle((x + 6, y + 10, x + shot.width + 6, y + shot.height + 10),
                                     fill=(35, 38, 43, 60))
    base.alpha_composite(shadow.filter(ImageFilter.GaussianBlur(12)))
    base.paste(shot, (x, y))
    ImageDraw.Draw(base).rectangle((x, y, x + shot.width - 1, y + shot.height - 1), outline=RULE, width=2)
    return y + shot.height


def check(d, x, y, size=30):
    d.ellipse((x, y, x + size, y + size), fill=ACCENT)
    d.line((x + 8, y + 16, x + 13, y + 22, x + 23, y + 9), fill="#ffffff", width=4, joint="curve")


def product(slug):
    ph = json.loads((ROOT / "listings" / slug / "payhip.json").read_text(encoding="utf-8"))
    name = ph["title"].split(" - ")[0]
    if slug in BUNDLES:
        m = BUNDLE_META[slug]
        _, blurb, groups = BUNDLES[slug]
        count = sum(len(s) for _, s in groups)
        benefits = [f"{count} workbooks, each with a PDF guide",
                    "Every one in .xlsm and .xlsx",
                    "Costs less than buying them one by one"]
        niche = "Bundles"
    else:
        m = L[slug]
        blurb = m["screens"][0][1]
        benefits = m["benefits"][:3]
        niche = m["niche"]
    return dict(slug=slug, name=name, price=ph["price"], title=m["title"], tags=m["tags"],
                blurb=blurb, benefits=benefits, niche=niche, bundle=slug in BUNDLES)


def draw_pin(p):
    base = Image.new("RGBA", (PW, PH), PAPER)
    d = ImageDraw.Draw(base)
    margin = 60

    label = "EXCEL TEMPLATE BUNDLE" if p["bundle"] else "EXCEL TEMPLATE"
    d.text((margin, 58), label, font=font("sans_bold", 26), fill=ACCENT)
    d.line((margin, 100, margin + 70, 100), fill=SAND, width=4)

    tf = fit_title(d, p["name"], PW - 2 * margin)
    y = 122
    for line in wrap(d, p["name"], tf, PW - 2 * margin)[:2]:
        d.text((margin, y), line, font=tf, fill=INK)
        y += tf.size + 12
    sf = font("sans", 32)
    for line in wrap(d, p["blurb"], sf, PW - 2 * margin)[:2]:
        d.text((margin, y + 6), line, font=sf, fill=MUTED)
        y += 42
    y += 34

    benefits_top = PH - 150 - len(p["benefits"]) * 56 - 10
    paste_card(base, shot_crop(p["slug"], p["bundle"]), (margin - 20, y, PW - margin + 20, benefits_top - 40))
    d = ImageDraw.Draw(base)

    y = benefits_top
    for b in p["benefits"]:
        size = 31
        while d.textlength(b, font=font("sans", size)) > PW - 2 * margin - 50 and size > 22:
            size -= 1
        check(d, margin, y + 2)
        d.text((margin + 48, y + (31 - size) // 2), b, font=font("sans", size), fill=INK)
        y += 56

    # footer: price pill + formats + store
    fy = PH - 110
    d.line((margin, fy - 26, PW - margin, fy - 26), fill=RULE, width=2)
    price = f"${p['price']:.2f}"
    pf = font("sans_bold", 40)
    pw = d.textlength(price, font=pf) + 56
    d.rounded_rectangle((margin, fy, margin + pw, fy + 70), radius=35, fill=ACCENT)
    d.text((margin + pw / 2, fy + 35), price, font=pf, fill="#ffffff", anchor="mm")
    small = font("sans", 26)
    d.text((margin + pw + 28, fy + 6), "Instant download  .xlsm + .xlsx", font=small, fill=INK)
    d.text((margin + pw + 28, fy + 40), f"payhip.com/{STORE}", font=small, fill=MUTED)
    return base.convert("RGB")


def pin_title(p):
    t = p["title"]
    if len(t) <= 100:
        return t
    cut = t[:100].rsplit(",", 1)[0]
    return cut if len(cut) >= 40 else t[:97].rsplit(" ", 1)[0] + "..."


def pin_description(p):
    head = f"{p['name']} for Excel. {p['blurb'].rstrip('.')}" + ("" if p["blurb"].endswith("?") else ".")
    feats = " ".join(f"{b}." for b in p["benefits"])
    tail = (" Comes as .xlsm with one-click buttons and .xlsx without macros (Mac, Excel for the web)."
            " Opens with example data and a step-by-step PDF guide. Instant download.")
    keys = " ".join("#" + t.replace(" ", "") for t in p["tags"][:5])
    text = f"{head} {feats}{tail}"
    if len(text) + len(keys) + 1 <= 500:
        text = f"{text} {keys}"
    return text[:500]


def main(slugs):
    rows = []
    for slug in slugs:
        p = product(slug)
        out = ROOT / "listings" / slug / "pinterest"
        out.mkdir(exist_ok=True)
        path = out / "pin-1.jpg"
        draw_pin(p).save(path, quality=90, optimize=True)
        rows.append({"slug": slug, "title": pin_title(p), "description": pin_description(p),
                     "board": BOARDS[p["niche"]], "link": f"https://payhip.com/b/{PAYHIP[slug]}",
                     "image": path.relative_to(ROOT).as_posix()})
        print("ok", slug)
    if set(slugs) == set(PAYHIP):
        with open(ROOT / "listings" / "pinterest_pins.csv", "w", newline="", encoding="utf-8") as fh:
            w = csv.DictWriter(fh, fieldnames=list(rows[0]))
            w.writeheader()
            w.writerows(rows)
    return rows


if __name__ == "__main__":
    main(sys.argv[1:] or sorted(PAYHIP))
