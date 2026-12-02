"""Write listings/<slug>/listing.json for every product and listings/overview.csv.

    python src/listing_json.py

Values marked VERIFY are confirmed against the Etsy Open API v3 docs in Phase 5
(taxonomy_id comes from the seller taxonomy endpoint; when_made/who_made enums).
"""
from __future__ import annotations

import csv
import importlib
import json
import sys
from pathlib import Path

SRC = Path(__file__).resolve().parent
ROOT = SRC.parent
sys.path.insert(0, str(SRC))

from build import TEMPLATES  # noqa: E402
from build_bundles import BUNDLES  # noqa: E402
from listing_meta import BUNDLE_META, L, validate  # noqa: E402

COMMON_TAIL = """
HOW YOU RECEIVE IT
Instant digital download: no physical item is shipped. After purchase, download the files from your Etsy account (Purchases and reviews).
On Windows, right-click the downloaded file > Properties > check "Unblock" before opening, so the macro buttons can run. The User Guide walks you through it.

ABOUT THE MACROS
The buttons in the .xlsm version only work inside the workbook: no internet access, no other files touched. The VBA code is unlocked and commented so you can read it. Sheets are protected without a password, so you can customize everything.

{{AI_DISCLOSURE}}

LICENSE
For personal use or internal use in your business. Please do not resell or share the files.

Questions? Message the shop anytime. Thank you for supporting a small shop!
"""

COMPAT = """COMPATIBILITY
- .xlsm (with macros): Microsoft Excel for Windows 2016, 2019, 2021 and Microsoft 365.
- .xlsx (no macros): Excel for Mac, Excel for the web, Excel on iPad, and Windows. All formulas, charts and dashboards work; only the buttons are not included.
- Google Sheets can open the .xlsx, but some formatting and charts may look different.
- This is a digital Excel file, not a printed product. Excel is not included."""


def template_description(spec, meta) -> str:
    lines = [spec.tagline + ".", ""]
    lines += ["WHAT IT DOES"] + [f"- {x}" for x in spec.what_it_does] + [""]
    lines += ["ONE-CLICK BUTTONS (.xlsm)"] + [f"- {cap}: {what}" for cap, what in spec.macros] + [""]
    lines += ["WHAT'S INCLUDED",
              f"- {spec.name}.xlsm (with macros)",
              f"- {spec.name}.xlsx (no macros)",
              "- User Guide (PDF): setup, step-by-step use and FAQ",
              "- README.txt",
              "Every file opens with example data so you can see how it works; one click clears it.", ""]
    lines += ["CAPACITY"] + [f"- {c}" for c in spec.capacity] + [""]
    if spec.requires_365:
        lines += ["Requires Microsoft 365 or Excel 2021 or newer.", ""]
    lines += [COMPAT, COMMON_TAIL]
    return "\n".join(lines).strip() + "\n"


def bundle_description(key, title, tagline, groups) -> str:
    total = sum(L[s]["price"] for _, ss in groups for s in ss)
    price = BUNDLE_META[key]["price"]
    lines = [f"{tagline}. Save {100 * (1 - price / total):.0f}% compared with buying them separately "
             f"(${total:,.2f}).", ""]
    for group, ss in groups:
        lines.append(group.upper())
        for s in ss:
            sp = importlib.import_module(TEMPLATES[s]).SPEC
            lines.append(f"- {sp.name}: {sp.tagline}")
        lines.append("")
    lines += ["WHAT'S INCLUDED",
              f"- One .zip file with a Start Here guide and one folder per template",
              "- Every template in two versions: .xlsm (with macros) and .xlsx (no macros)",
              "- A User Guide (PDF) for every template", ""]
    lines += [COMPAT, COMMON_TAIL.replace("download the files", "download the .zip")
              .replace("right-click the downloaded file", "right-click the .zip")]
    return "\n".join(lines).strip() + "\n"


def base(meta, description, files, images, sku):
    return {
        "sku": sku,
        "title": meta["title"],
        "description": description,
        "price": meta["price"],
        "quantity": 999,
        "type": "download",
        "who_made": "i_did",              # Open API v3 enum: i_did, someone_else, collective
        "when_made": "2020_2026",         # Open API v3 enum (spec checked Dec 2026)
        "is_supply": False,
        "taxonomy_id": None,              # set by etsy/taxonomy.py (getSellerTaxonomyNodes)
        "tags": meta["tags"],
        "images": images,
        "files": files,
        "state": "draft",
    }


def main():
    problems = validate()
    if problems:
        sys.exit("\n".join(problems))
    rows = []
    for slug, mod in TEMPLATES.items():
        spec = importlib.import_module(mod).SPEC
        meta = L[slug]
        d = f"dist/{slug}"
        files = [f"{d}/{spec.name}.xlsm", f"{d}/{spec.name}.xlsx",
                 f"{d}/{spec.name} - User Guide.pdf", f"{d}/README.txt"]
        imgs = sorted(p.relative_to(ROOT).as_posix() for p in (ROOT / "listings" / slug / "images").glob("*.jpg"))
        data = base(meta, template_description(spec, meta), files, imgs, slug)
        out = ROOT / "listings" / slug / "listing.json"
        out.write_text(json.dumps(data, indent=2))
        rows.append([slug, "template", meta["niche"], spec.name, meta["price"], len(meta["title"]),
                     meta["title"], ", ".join(meta["tags"]), len(imgs), len(files)])
    for key, (title, tagline, groups) in BUNDLES.items():
        meta = BUNDLE_META[key]
        imgs = sorted(p.relative_to(ROOT).as_posix() for p in (ROOT / "listings" / key / "images").glob("*.jpg"))
        data = base(meta, bundle_description(key, title, tagline, groups),
                    [f"dist/bundles/{title}.zip"], imgs, key)
        (ROOT / "listings" / key).mkdir(parents=True, exist_ok=True)
        (ROOT / "listings" / key / "listing.json").write_text(json.dumps(data, indent=2))
        rows.append([key, "bundle", "Bundle", title, meta["price"], len(meta["title"]), meta["title"],
                     ", ".join(meta["tags"]), len(imgs), 1])
    with open(ROOT / "listings" / "overview.csv", "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["slug", "kind", "niche", "product", "price", "title_len", "title", "tags",
                    "images", "files"])
        w.writerows(rows)
    print(f"{len(rows)} listings written")


if __name__ == "__main__":
    main()
