"""Microsoft Graph device-code authentication for the graph backend.

Uses Microsoft's public Graph PowerShell client ID — no Azure registration.
Token cache is stored in the OS-standard data directory (chmod 0600).
"""
from __future__ import annotations

import os

import msal

from backends.common import TOKEN_CACHE_PATH

CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"
AUTHORITY = "https://login.microsoftonline.com/common"
SCOPES = ["Mail.Read", "User.Read"]

CACHE_PATH = TOKEN_CACHE_PATH


def _load_cache() -> msal.SerializableTokenCache:
    cache = msal.SerializableTokenCache()
    if os.path.exists(CACHE_PATH):
        with open(CACHE_PATH, "r") as fh:
            cache.deserialize(fh.read())
    return cache


def _save_cache(cache: msal.SerializableTokenCache) -> None:
    if cache.has_state_changed:
        with open(CACHE_PATH, "w") as fh:
            fh.write(cache.serialize())
        os.chmod(CACHE_PATH, 0o600)


def get_access_token() -> str:
    cache = _load_cache()
    app = msal.PublicClientApplication(
        CLIENT_ID, authority=AUTHORITY, token_cache=cache
    )
    result = None
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])
    if not result:
        flow = app.initiate_device_flow(scopes=SCOPES)
        if "user_code" not in flow:
            raise RuntimeError(f"Device flow init failed: {flow}")
        print(flow["message"], flush=True)
        result = app.acquire_token_by_device_flow(flow)
    _save_cache(cache)
    if "access_token" not in result:
        raise RuntimeError(f"Auth failed: {result}")
    return result["access_token"]


def signout() -> None:
    if os.path.exists(CACHE_PATH):
        os.remove(CACHE_PATH)
        print("Signed out.")


if __name__ == "__main__":
    import sys
    if len(sys.argv) > 1 and sys.argv[1] == "signout":
        signout()
    else:
        tok = get_access_token()
        print(f"OK — token length {len(tok)}")
