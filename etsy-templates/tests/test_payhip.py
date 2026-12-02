"""Offline tests for the Payhip listing texts (src/payhip_listing.py)."""
from __future__ import annotations

import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

import payhip_listing  # noqa: E402

LISTING_DIRS = sorted(p.parent for p in (ROOT / "listings").glob("*/listing.json"))


@pytest.mark.parametrize("d", LISTING_DIRS, ids=lambda d: d.name)
def test_payhip_listing_is_clean(d):
    data = payhip_listing.build(d)
    for field in ("description_text", "description_html", "title"):
        assert "Etsy" not in data[field]
        assert "{{" not in data[field]
    assert data["visibility"] == "invisible"
    assert data["price"] > 0
    assert len(data["title"]) <= 100
    for rel in data["images"]:
        assert (ROOT / rel).exists(), rel


def test_html_headings_and_lists():
    out = payhip_listing.to_html("Intro line.\n\nONE-CLICK BUTTONS (.xlsm)\n- A: does a\n- B: does b\n")
    assert "<p>Intro line.</p>" in out
    assert "<h3>One-click buttons (.xlsm)</h3>" in out
    assert "<ul><li>A: does a</li><li>B: does b</li></ul>" in out


def test_ai_marker_removed():
    text = payhip_listing.payhip_text("Hello.\n\n{{AI_DISCLOSURE}}\n\nLICENSE\nx\n")
    assert "AI_DISCLOSURE" not in text and "LICENSE" in text


def test_etsy_text_left_is_an_error():
    with pytest.raises(ValueError):
        payhip_listing.payhip_text("Message me on Etsy.")
