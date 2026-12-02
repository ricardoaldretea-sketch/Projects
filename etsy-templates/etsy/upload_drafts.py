"""Upload listings/<slug>/listing.json to Etsy as DRAFT listings. Never publishes.

    python etsy/upload_drafts.py --dry-run                 # show what would happen, no network
    python etsy/upload_drafts.py --only invoice-generator  # one listing (repeat --only for more)
    python etsy/upload_drafts.py                           # all listings not uploaded yet

For each listing:
  1. createDraftListing (type=download)          -> listing_id saved to listings/<slug>/etsy.json
  2. uploadListingImage for every image (rank 1..n)
  3. uploadListingFile for every digital file (after the draft exists)
Progress is saved after every step, so a re-run resumes where it stopped and never creates
a duplicate. The listing state is never changed: Ricardo reviews each draft, writes the
AI-disclosure line and publishes it himself on Etsy.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(ROOT / "src"))

MAX_FILES, MAX_FILE_MB, MAX_IMAGES = 5, 20, 10
MARKER = "{{AI_DISCLOSURE}}"


def load_listings(only: list[str] | None):
    out = []
    for p in sorted((ROOT / "listings").glob("*/listing.json")):
        slug = p.parent.name
        if only and slug not in only:
            continue
        out.append((slug, json.loads(p.read_text())))
    if only:
        missing = set(only) - {s for s, _ in out}
        if missing:
            raise SystemExit(f"Unknown listing(s): {', '.join(sorted(missing))}")
    return out


def disclosure_text() -> str | None:
    p = HERE / "ai_disclosure.txt"
    if p.exists() and p.read_text().strip():
        return p.read_text().strip()
    return None


def problems(slug: str, d: dict, taxonomy_id) -> list[str]:
    errs = []
    if d.get("state") not in (None, "draft"):
        errs.append("state must be draft")
    if d.get("type") != "download":
        errs.append("type must be download")
    if not taxonomy_id:
        errs.append("no taxonomy_id (run python etsy/taxonomy.py, set ETSY_TAXONOMY_ID in .env)")
    if len(d["title"]) > 140:
        errs.append("title longer than 140 characters")
    if len(d["tags"]) > 13:
        errs.append("more than 13 tags")
    files = [ROOT / f for f in d["files"]]
    if len(files) > MAX_FILES:
        errs.append(f"more than {MAX_FILES} files")
    for f in files:
        if not f.exists():
            errs.append(f"missing file {f.relative_to(ROOT)} (build the .xlsm on Windows first)")
        elif f.stat().st_size > MAX_FILE_MB * 1e6:
            errs.append(f"{f.name} is larger than {MAX_FILE_MB} MB")
    imgs = [ROOT / i for i in d["images"]]
    if not imgs:
        errs.append("no images")
    if len(imgs) > MAX_IMAGES:
        errs.append(f"more than {MAX_IMAGES} images")
    for i in imgs:
        if not i.exists():
            errs.append(f"missing image {i.relative_to(ROOT)}")
    return errs


def draft_fields(d: dict, taxonomy_id) -> dict:
    desc = d["description"]
    text = disclosure_text()
    if text:
        desc = desc.replace(MARKER, text)
    fields = {
        "quantity": d["quantity"], "title": d["title"], "description": desc,
        "price": d["price"], "who_made": d["who_made"], "when_made": d["when_made"],
        "taxonomy_id": int(taxonomy_id), "type": "download", "is_supply": "false",
        "tags": ",".join(d["tags"]), "should_auto_renew": "false",
    }
    assert "state" not in fields          # drafts only: the state is never sent
    return fields


def state_path(slug: str) -> Path:
    return ROOT / "listings" / slug / "etsy.json"


def read_state(slug: str) -> dict:
    p = state_path(slug)
    return json.loads(p.read_text()) if p.exists() else {}


def write_state(slug: str, st: dict):
    state_path(slug).write_text(json.dumps(st, indent=2))


def run(client, shop_id, slug: str, d: dict, taxonomy_id, log=print):
    st = read_state(slug)
    if not st.get("listing_id"):
        res = client.create_draft_listing(shop_id, draft_fields(d, taxonomy_id))
        st = {"listing_id": res["listing_id"], "images_done": [], "files_done": []}
        write_state(slug, st)
        log(f"  created draft {st['listing_id']}")
    lid = st["listing_id"]
    title = d["title"].split(",")[0]
    for rank, img in enumerate(d["images"], 1):
        if img in st["images_done"]:
            continue
        client.upload_image(shop_id, lid, ROOT / img, rank, f"{title} - image {rank}")
        st["images_done"].append(img)
        write_state(slug, st)
        log(f"  image {rank}/{len(d['images'])}")
    for rank, f in enumerate(d["files"], 1):
        if f in st["files_done"]:
            continue
        client.upload_file(shop_id, lid, ROOT / f, rank)
        st["files_done"].append(f)
        write_state(slug, st)
        log(f"  file {Path(f).name}")
    st["complete"] = True
    write_state(slug, st)
    return st


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--dry-run", action="store_true", help="validate and print the plan only")
    ap.add_argument("--only", action="append", help="slug to upload (repeatable)")
    args = ap.parse_args(argv)

    from listing_meta import validate
    meta_problems = validate()
    if meta_problems:
        raise SystemExit("Fix listing metadata first:\n" + "\n".join(meta_problems))

    import os
    from etsy_api import load_env
    load_env()
    tax_default = os.environ.get("ETSY_TAXONOMY_ID", "").strip()
    listings = load_listings(args.only)
    text = disclosure_text()
    print(f"{len(listings)} listing(s). AI disclosure: "
          + ("from etsy/ai_disclosure.txt" if text else f"NOT SET (drafts keep {MARKER}; edit on Etsy)"))
    bad = 0
    for slug, d in listings:
        tax = d.get("taxonomy_id") or tax_default
        st = read_state(slug)
        errs = problems(slug, d, tax if not args.dry_run else (tax or "dry-run"))
        status = ("done" if st.get("complete") else "resume" if st.get("listing_id") else "new")
        print(f"- {slug}: {status}  ${d['price']}  {len(d['images'])} images, {len(d['files'])} files")
        for e in errs:
            print(f"    ! {e}")
        bad += bool(errs)
        if args.dry_run:
            if status != "done":
                f = draft_fields(d, tax or 0)
                print(f"    would POST createDraftListing: title={f['title'][:60]!r}... "
                      f"tags={len(d['tags'])} type={f['type']} who_made={f['who_made']} "
                      f"when_made={f['when_made']}")
    if args.dry_run:
        print("\nDry run: nothing was sent to Etsy.")
        return 0
    if bad:
        raise SystemExit("\nFix the problems above first (nothing was uploaded).")

    from etsy_api import Client, config
    cfg = config()
    client = Client(cfg)
    shop_id = cfg["ETSY_SHOP_ID"] or client.me()["shop_id"]
    for slug, d in listings:
        if read_state(slug).get("complete"):
            continue
        print(f"\n{slug}")
        st = run(client, shop_id, slug, d, d.get("taxonomy_id") or tax_default)
        print(f"  draft ready: listing {st['listing_id']} (Shop Manager > Listings > Drafts)")
    print("\nDone. Review each draft on Etsy, add your AI-disclosure line if needed, then publish.")


if __name__ == "__main__":
    main()
