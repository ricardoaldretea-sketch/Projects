"""Minimal Etsy Open API v3 client: auth headers, token refresh, retries with backoff.

Checked against the official docs and OpenAPI spec (December 2026):
  - every request: header  x-api-key: <keystring>:<shared_secret>
  - user requests: header  Authorization: Bearer <access_token>   (1 hour; refresh token 90 days)
  - token endpoint: https://api.etsy.com/v3/public/oauth/token
  - rate limits: HTTP 429 with a retry-after header (seconds)
Secrets come from .env (never committed); tokens are kept in etsy/.tokens.json (git-ignored).
"""
from __future__ import annotations

import json
import os
import time
from pathlib import Path

import requests

ROOT = Path(__file__).resolve().parents[1]
API = "https://api.etsy.com/v3/application"
TOKEN_URL = "https://api.etsy.com/v3/public/oauth/token"
AUTH_URL = "https://www.etsy.com/oauth/connect"
TOKENS = ROOT / "etsy" / ".tokens.json"
SCOPES = ["listings_w", "listings_r", "shops_r"]


def load_env():
    try:
        from dotenv import load_dotenv
        load_dotenv(ROOT / ".env")
    except ImportError:
        env = ROOT / ".env"
        if env.exists():
            for line in env.read_text().splitlines():
                if "=" in line and not line.strip().startswith("#"):
                    k, v = line.split("=", 1)
                    os.environ.setdefault(k.strip(), v.strip())


def config() -> dict:
    load_env()
    cfg = {k: os.environ.get(k, "").strip() for k in
           ("ETSY_KEYSTRING", "ETSY_SHARED_SECRET", "ETSY_REDIRECT_URI", "ETSY_SHOP_ID",
            "ETSY_TAXONOMY_ID")}
    missing = [k for k in ("ETSY_KEYSTRING", "ETSY_SHARED_SECRET") if not cfg[k]]
    if missing:
        raise SystemExit(f"Missing in .env: {', '.join(missing)} (see docs/etsy-setup.md)")
    return cfg


class EtsyError(RuntimeError):
    def __init__(self, status, body):
        super().__init__(f"Etsy API error {status}: {body}")
        self.status, self.body = status, body


class Client:
    def __init__(self, cfg: dict, session: requests.Session | None = None, max_retries: int = 6):
        self.cfg = cfg
        self.s = session or requests.Session()
        self.max_retries = max_retries
        self.tokens = json.loads(TOKENS.read_text()) if TOKENS.exists() else {}

    # ------------------------------------------------------------ tokens
    @property
    def api_key(self) -> str:
        return f"{self.cfg['ETSY_KEYSTRING']}:{self.cfg['ETSY_SHARED_SECRET']}"

    def save_tokens(self, data: dict):
        self.tokens = {"access_token": data["access_token"],
                       "refresh_token": data.get("refresh_token", self.tokens.get("refresh_token")),
                       "expires_at": time.time() + int(data.get("expires_in", 3600)) - 120}
        TOKENS.write_text(json.dumps(self.tokens, indent=2))
        try:
            os.chmod(TOKENS, 0o600)
        except OSError:
            pass

    def refresh(self):
        if not self.tokens.get("refresh_token"):
            raise SystemExit("Not authorized yet: run  python etsy/auth.py")
        r = self.s.post(TOKEN_URL, data={"grant_type": "refresh_token",
                                         "client_id": self.cfg["ETSY_KEYSTRING"],
                                         "refresh_token": self.tokens["refresh_token"]}, timeout=60)
        if r.status_code != 200:
            raise SystemExit(f"Token refresh failed ({r.status_code}). Run python etsy/auth.py again.")
        self.save_tokens(r.json())

    def bearer(self) -> str:
        if not self.tokens.get("access_token") or time.time() >= self.tokens.get("expires_at", 0):
            self.refresh()
        return self.tokens["access_token"]

    # ------------------------------------------------------------ requests
    def request(self, method: str, path: str, auth=True, **kw):
        url = path if path.startswith("http") else f"{API}{path}"
        delay = 2.0
        for attempt in range(self.max_retries + 1):
            headers = {"x-api-key": self.api_key}
            if auth:
                headers["Authorization"] = f"Bearer {self.bearer()}"
            r = self.s.request(method, url, headers=headers, timeout=180, **kw)
            if r.status_code == 401 and auth and attempt == 0:
                self.refresh()
                continue
            if r.status_code == 429 or r.status_code >= 500:
                wait = float(r.headers.get("retry-after", delay))
                time.sleep(min(max(wait, delay), 120))
                delay *= 2
                continue
            if r.status_code >= 400:
                raise EtsyError(r.status_code, r.text[:500])
            remaining = r.headers.get("x-remaining-this-second")
            if remaining is not None and remaining.isdigit() and int(remaining) < 2:
                time.sleep(1)
            return r.json() if r.content else {}
        raise EtsyError(r.status_code, "gave up after retries: " + r.text[:300])

    # ------------------------------------------------------------ endpoints used
    def me(self):
        return self.request("GET", "/users/me")

    def create_draft_listing(self, shop_id, fields: dict):
        if fields.get("state") not in (None, "draft"):
            raise ValueError("This tool only creates drafts")
        return self.request("POST", f"/shops/{shop_id}/listings", data=fields)

    def upload_image(self, shop_id, listing_id, path: Path, rank: int, alt_text: str):
        with open(path, "rb") as fh:
            return self.request("POST", f"/shops/{shop_id}/listings/{listing_id}/images",
                                files={"image": (path.name, fh, "image/jpeg")},
                                data={"rank": rank, "alt_text": alt_text[:500]})

    def upload_file(self, shop_id, listing_id, path: Path, rank: int):
        with open(path, "rb") as fh:
            return self.request("POST", f"/shops/{shop_id}/listings/{listing_id}/files",
                                files={"file": (path.name, fh, "application/octet-stream")},
                                data={"name": path.name, "rank": rank})

    def get_listing(self, listing_id):
        return self.request("GET", f"/listings/{listing_id}")

    def taxonomy(self):
        return self.request("GET", "/seller-taxonomy/nodes", auth=False)
