"""Offline tests for the Etsy tools (no network, no credentials)."""
import base64
import hashlib
import json
import sys

import pytest

from conftest import ROOT

sys.path.insert(0, str(ROOT / "etsy"))

import auth  # noqa: E402
import etsy_api  # noqa: E402
import upload_drafts as up  # noqa: E402


def test_pkce_pair_follows_rfc7636():
    v, c = auth.pkce_pair()
    assert 43 <= len(v) <= 128
    assert all(ch.isalnum() or ch in "-._~" for ch in v)
    assert c == base64.urlsafe_b64encode(hashlib.sha256(v.encode()).digest()).rstrip(b"=").decode()


def test_auth_url_and_state_check():
    url = auth.auth_url("KEY", "https://localhost:3003/callback", "st8", "CH")
    assert url.startswith("https://www.etsy.com/oauth/connect?")
    assert "code_challenge_method=S256" in url and "scope=listings_w%20listings_r%20shops_r" in url
    assert auth.parse_redirect("https://localhost:3003/callback?code=abc&state=st8", "st8") == "abc"
    with pytest.raises(SystemExit):
        auth.parse_redirect("https://localhost:3003/callback?code=abc&state=evil", "st8")


def sample_listing():
    return json.loads((ROOT / "listings" / "raid-log" / "listing.json").read_text())


def test_draft_fields_never_publish():
    f = up.draft_fields(sample_listing(), 123)
    assert "state" not in f and f["type"] == "download" and f["taxonomy_id"] == 123
    assert f["who_made"] == "i_did" and f["when_made"] == "2020_2026"
    assert len(f["tags"].split(",")) == 13
    with pytest.raises(ValueError):
        etsy_api.Client({"ETSY_KEYSTRING": "k", "ETSY_SHARED_SECRET": "s"}).create_draft_listing(
            1, {"state": "active"})


class FakeClient:
    def __init__(self, fail_on_image=None):
        self.calls, self.fail_on_image = [], fail_on_image

    def create_draft_listing(self, shop_id, fields):
        self.calls.append(("create", fields["title"]))
        return {"listing_id": 999}

    def upload_image(self, shop_id, lid, path, rank, alt):
        if rank == self.fail_on_image:
            self.fail_on_image = None
            raise RuntimeError("network blip")
        assert path.exists()
        self.calls.append(("image", rank))

    def upload_file(self, shop_id, lid, path, rank):
        self.calls.append(("file", path.name))


def test_upload_is_idempotent_and_resumes(tmp_path, monkeypatch):
    d = sample_listing()
    d["files"] = [d["images"][0]]               # an existing file stands in for the xlsm
    monkeypatch.setattr(up, "state_path", lambda slug: tmp_path / f"{slug}.json")
    c = FakeClient(fail_on_image=3)
    with pytest.raises(RuntimeError):
        up.run(c, 1, "raid-log", d, 123, log=lambda *_: None)
    assert [x for x in c.calls if x[0] == "create"] == [("create", d["title"])]
    up.run(c, 1, "raid-log", d, 123, log=lambda *_: None)     # resume
    assert sum(1 for x in c.calls if x[0] == "create") == 1     # no duplicate draft
    assert sorted(r for k, r in c.calls if k == "image") == list(range(1, len(d["images"]) + 1))
    n = len(c.calls)
    st = up.run(c, 1, "raid-log", d, 123, log=lambda *_: None)  # third run: nothing to do
    assert len(c.calls) == n and st["complete"]


def test_client_retries_on_429(monkeypatch):
    class R:
        def __init__(self, code, body=b"{}", headers=None):
            self.status_code, self.content, self.headers, self.text = code, body, headers or {}, ""

        def json(self):
            return {"ok": True}

    class S:
        def __init__(self):
            self.n = 0

        def request(self, *a, **k):
            self.n += 1
            assert k["headers"]["x-api-key"] == "k:s"
            return R(429, headers={"retry-after": "1"}) if self.n < 3 else R(200)

    monkeypatch.setattr(etsy_api.time, "sleep", lambda s: None)
    c = etsy_api.Client({"ETSY_KEYSTRING": "k", "ETSY_SHARED_SECRET": "s"}, session=S())
    assert c.request("GET", "/x", auth=False) == {"ok": True}


def test_dry_run_sends_nothing(capsys):
    up.main(["--dry-run", "--only", "invoice-generator"])
    out = capsys.readouterr().out
    assert "Dry run: nothing was sent to Etsy." in out and "would POST createDraftListing" in out


def test_secrets_are_ignored_by_git():
    import subprocess
    for p in (".env", "etsy/.tokens.json"):
        r = subprocess.run(["git", "check-ignore", p], cwd=ROOT, capture_output=True, text=True)
        assert r.returncode == 0, f"{p} is not git-ignored"
