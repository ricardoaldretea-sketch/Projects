"""One-time OAuth 2.0 authorization (Authorization Code + PKCE) for your own shop.

    python etsy/auth.py

1. Opens the Etsy consent page (scopes: listings_w, listings_r, shops_r).
2. After you click "Allow", Etsy redirects to your registered https redirect URI. The page
   may not load (nothing runs there): copy the WHOLE address from the browser and paste it.
3. The script checks the state, exchanges the code with the PKCE verifier and saves the
   tokens in etsy/.tokens.json (git-ignored), then reads your shop_id.
"""
from __future__ import annotations

import base64
import hashlib
import secrets
import sys
import webbrowser
from pathlib import Path
from urllib.parse import parse_qs, urlencode, urlparse

sys.path.insert(0, str(Path(__file__).resolve().parent))
from etsy_api import AUTH_URL, SCOPES, TOKEN_URL, Client, config  # noqa: E402


def pkce_pair() -> tuple[str, str]:
    """RFC 7636: verifier = 43-128 unreserved chars; challenge = b64url(sha256(verifier))."""
    verifier = base64.urlsafe_b64encode(secrets.token_bytes(32)).rstrip(b"=").decode()
    challenge = base64.urlsafe_b64encode(hashlib.sha256(verifier.encode()).digest()).rstrip(b"=").decode()
    return verifier, challenge


def auth_url(keystring: str, redirect_uri: str, state: str, challenge: str) -> str:
    q = {"response_type": "code", "client_id": keystring, "redirect_uri": redirect_uri,
         "scope": " ".join(SCOPES), "state": state, "code_challenge": challenge,
         "code_challenge_method": "S256"}
    return f"{AUTH_URL}?{urlencode(q)}".replace("+", "%20")


def parse_redirect(url: str, state: str) -> str:
    q = parse_qs(urlparse(url.strip()).query)
    if "error" in q:
        raise SystemExit(f"Etsy returned an error: {q.get('error_description', q['error'])[0]}")
    if q.get("state", [""])[0] != state:
        raise SystemExit("State does not match: authorization aborted (possible CSRF). Run again.")
    if "code" not in q:
        raise SystemExit("No 'code' in that URL. Paste the full address from the browser.")
    return q["code"][0]


def main():
    cfg = config()
    redirect = cfg["ETSY_REDIRECT_URI"]
    if not redirect.startswith("https://"):
        raise SystemExit("ETSY_REDIRECT_URI must start with https:// and match the app settings exactly.")
    verifier, challenge = pkce_pair()
    state = secrets.token_urlsafe(24)
    url = auth_url(cfg["ETSY_KEYSTRING"], redirect, state, challenge)
    print("\n1) Opening Etsy to authorize this tool for YOUR shop (drafts only).")
    print("   If the browser does not open, copy this address:\n\n   " + url + "\n")
    webbrowser.open(url)
    pasted = input("2) After 'Allow', paste the full address you were redirected to:\n> ")
    code = parse_redirect(pasted, state)
    client = Client(cfg)
    r = client.s.post(TOKEN_URL, data={"grant_type": "authorization_code",
                                       "client_id": cfg["ETSY_KEYSTRING"],
                                       "redirect_uri": redirect, "code": code,
                                       "code_verifier": verifier}, timeout=60)
    if r.status_code != 200:
        raise SystemExit(f"Token request failed ({r.status_code}): {r.text[:300]}")
    client.save_tokens(r.json())
    me = client.me()
    print(f"\nAuthorized. user_id={me.get('user_id')}  shop_id={me.get('shop_id')}")
    print("Add this line to .env if it is not there:\n   ETSY_SHOP_ID=" + str(me.get("shop_id")))


if __name__ == "__main__":
    main()
