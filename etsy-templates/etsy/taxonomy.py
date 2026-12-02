"""Find the seller taxonomy ID for the listings (getSellerTaxonomyNodes).

    python etsy/taxonomy.py                 # search for template / spreadsheet categories
    python etsy/taxonomy.py planner         # search any word

Copy the ID you choose into .env as ETSY_TAXONOMY_ID (used for every listing unless a
listing.json sets its own taxonomy_id).
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from etsy_api import Client, config  # noqa: E402


def walk(nodes, path=()):
    for n in nodes:
        p = path + (n["name"],)
        yield n["id"], " > ".join(p), n.get("children") or []
        yield from walk(n.get("children") or [], p)


def main():
    words = [w.lower() for w in sys.argv[1:]] or ["template", "spreadsheet", "planner", "digital"]
    data = Client(config()).taxonomy()
    hits = [(i, p) for i, p, ch in walk(data.get("results", [])) if any(w in p.lower() for w in words)]
    for i, p in hits[:60]:
        print(f"{i:>8}  {p}")
    print(f"\n{len(hits)} matching categories. Put the best one in .env as ETSY_TAXONOMY_ID=<id>.")


if __name__ == "__main__":
    main()
