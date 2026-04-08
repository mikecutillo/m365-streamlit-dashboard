"""
Microsoft Graph API client using MSAL.
Handles device code flow auth with file-based token cache
and provides request helpers used throughout the dashboard.

Required env vars (set in .env):
  AZURE_CLIENT_ID  — your Azure AD app registration client ID
  AZURE_TENANT_ID  — your tenant ID, or "common" for multi-tenant
"""
import os
import requests
import msal

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
_TOKEN_CACHE = os.path.join(os.path.dirname(__file__), ".token_cache.json")

SCOPES = [
    "Mail.ReadWrite",
    "Mail.Send",
    "Files.ReadWrite",
    "User.Read",
    "Calendars.ReadWrite",
]

CLIENT_ID = os.environ.get("AZURE_CLIENT_ID")
TENANT_ID = os.environ.get("AZURE_TENANT_ID", "common")


# ── Auth ──────────────────────────────────────────────────────────────────────

def _load_cache() -> msal.SerializableTokenCache:
    cache = msal.SerializableTokenCache()
    if os.path.exists(_TOKEN_CACHE):
        with open(_TOKEN_CACHE) as f:
            cache.deserialize(f.read())
    return cache


def _save_cache(cache: msal.SerializableTokenCache):
    if cache.has_state_changed:
        with open(_TOKEN_CACHE, "w") as f:
            f.write(cache.serialize())


def _pca():
    cache = _load_cache()
    app = msal.PublicClientApplication(
        CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        token_cache=cache,
    )
    return app, cache


def get_token() -> str | None:
    """Return a valid cached access token, or None if login is required."""
    if not CLIENT_ID:
        raise RuntimeError("AZURE_CLIENT_ID is not set in environment.")
    app, cache = _pca()
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])
        _save_cache(cache)
        if result and "access_token" in result:
            return result["access_token"]
    return None


def start_device_flow():
    """Start device code flow. Returns (app, flow) tuple."""
    if not CLIENT_ID:
        raise RuntimeError("AZURE_CLIENT_ID is not set in environment.")
    app, _ = _pca()
    return app, app.initiate_device_flow(scopes=SCOPES)


def complete_device_flow(app, flow: dict) -> str:
    """Block until the user completes login, then return the access token."""
    result = app.acquire_token_by_device_flow(flow)
    cache = _load_cache()
    _save_cache(cache)
    if "access_token" in result:
        return result["access_token"]
    raise RuntimeError(result.get("error_description", "Login failed"))


def logout():
    if os.path.exists(_TOKEN_CACHE):
        os.remove(_TOKEN_CACHE)


# ── Request helpers ───────────────────────────────────────────────────────────

def _headers(token: str) -> dict:
    return {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}


def get(path: str, token: str, params: dict = None) -> tuple[bool, any]:
    try:
        r = requests.get(
            f"{GRAPH_BASE}{path}", headers=_headers(token), params=params, timeout=30
        )
        if r.ok:
            return True, (r.json() if r.content else None)
        return False, r.json().get("error", {}).get("message", r.text)
    except Exception as e:
        return False, str(e)


def get_all(path: str, token: str, params: dict = None) -> tuple[bool, list]:
    """GET with automatic @odata.nextLink pagination."""
    items, url, first = [], f"{GRAPH_BASE}{path}", True
    while url:
        try:
            r = requests.get(
                url,
                headers=_headers(token),
                params=params if first else None,
                timeout=30,
            )
            first = False
            if not r.ok:
                return False, r.json().get("error", {}).get("message", r.text)
            data = r.json()
            items.extend(data.get("value", []))
            url = data.get("@odata.nextLink")
        except Exception as e:
            return False, str(e)
    return True, items


def post(path: str, token: str, body: dict = None) -> tuple[bool, any]:
    try:
        r = requests.post(
            f"{GRAPH_BASE}{path}", headers=_headers(token), json=body, timeout=30
        )
        if r.ok:
            return True, (r.json() if r.content else None)
        return False, r.json().get("error", {}).get("message", r.text)
    except Exception as e:
        return False, str(e)


def delete(path: str, token: str) -> tuple[bool, any]:
    try:
        r = requests.delete(f"{GRAPH_BASE}{path}", headers=_headers(token), timeout=30)
        if r.ok:
            return True, None
        return False, r.json().get("error", {}).get("message", r.text)
    except Exception as e:
        return False, str(e)
