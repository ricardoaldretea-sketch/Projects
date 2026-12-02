"""Write listings/<slug>/payhip.json for every product (run after listing_json.py).

    python src/payhip_listing.py

Payhip has no listing API, so products are added in the dashboard (by hand or with a
browser agent) from these files. Differences from the Etsy listing.json:
- short title (Payhip search is not keyword-driven like Etsy's)
- HTML description for Payhip's editor, without the Etsy-only lines
- no {{AI_DISCLOSURE}} line (Ricardo's decision for Payhip, Dec 2026)
- visibility starts as "invisible": Ricardo reviews each product before showing it
"""
from __future__ import annotations

import html
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]

ETSY_RECEIVE = ("After purchase, download the files from your Etsy account (Purchases and reviews).")
PAYHIP_RECEIVE = ("Right after checkout you get the download link on screen and by email.")
ETSY_RECEIVE_ZIP = ETSY_RECEIVE.replace("download the files", "download the .zip")
PAYHIP_RECEIVE_ZIP = PAYHIP_RECEIVE
ETSY_QUESTIONS = "Questions? Message the shop anytime. Thank you for supporting a small shop!"
PAYHIP_QUESTIONS = "Questions? Contact the shop anytime. Thank you for supporting a small shop!"


def payhip_text(etsy_description: str) -> str:
    text = (etsy_description
            .replace(ETSY_RECEIVE_ZIP, PAYHIP_RECEIVE_ZIP)
            .replace(ETSY_RECEIVE, PAYHIP_RECEIVE)
            .replace(ETSY_QUESTIONS, PAYHIP_QUESTIONS)
            .replace("{{AI_DISCLOSURE}}\n\n", "")
            .replace("{{AI_DISCLOSURE}}", ""))
    if "Etsy" in text or "{{" in text:
        raise ValueError("Etsy-only text left in the Payhip description:\n" + text)
    return text


def to_html(text: str) -> str:
    """Plain listing text -> simple HTML: CAPS lines are headings, '- ' lines are lists."""
    out, items = [], []

    def flush():
        if items:
            out.append("<ul>" + "".join(f"<li>{i}</li>" for i in items) + "</ul>")
            items.clear()

    for raw in text.splitlines():
        line = raw.strip()
        if line.startswith("- "):
            items.append(html.escape(line[2:]))
            continue
        flush()
        if not line:
            continue
        head = line.split("(")[0]          # "ONE-CLICK BUTTONS (.xlsm)" is a heading too
        letters = [c for c in head if c.isalpha()]
        if letters and all(c.isupper() for c in letters) and len(line) < 40:
            pretty = head.strip().capitalize() + line[len(head.rstrip()):]
            out.append(f"<h3>{html.escape(pretty)}</h3>")
        else:
            out.append(f"<p>{html.escape(line)}</p>")
    flush()
    return "\n".join(out)


def product_name(listing: dict) -> str:
    first = Path(listing["files"][0]).stem
    return first


def payhip_title(listing: dict) -> str:
    name = product_name(listing)
    if listing["files"][0].endswith(".zip"):
        return name
    return f"{name} - Excel Template"


def build(slug_dir: Path) -> dict:
    listing = json.loads((slug_dir / "listing.json").read_text(encoding="utf-8"))
    text = payhip_text(listing["description"])
    return {
        "sku": listing["sku"],
        "title": payhip_title(listing),
        "price": listing["price"],
        "currency": "USD",
        "visibility": "invisible",
        "description_text": text,
        "description_html": to_html(text),
        "images": listing["images"],
        "files": listing["files"],
    }


def main(argv: list[str]) -> int:
    dirs = sorted(p.parent for p in (ROOT / "listings").glob("*/listing.json"))
    if argv:
        dirs = [d for d in dirs if d.name in argv]
    for d in dirs:
        data = build(d)
        (d / "payhip.json").write_text(json.dumps(data, indent=2), encoding="utf-8")
    print(f"{len(dirs)} Payhip listings written")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
