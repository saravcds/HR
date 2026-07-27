"""
Shared Microsoft Graph sign-in helper.
----------------------------------------
Wraps MSAL's device-code flow with a persisted token cache so employees
running this app don't have to repeat the interactive Microsoft sign-in on
every click. Once signed in, the cached refresh token silently renews the
access token in the background (Entra's default refresh token lifetime is a
rolling ~90 days of activity) until it's revoked, expires from inactivity,
or the user explicitly signs out.

The cache is shared across every Graph feature in this app (SharePoint sync,
sign-in tracker, ...) since they all authenticate against the same app
registration/tenant -- one interactive sign-in covers all of them, as long
as the app registration has been granted (and admin-consented) the
permissions each feature needs.

On Windows the cache is encrypted at rest via DPAPI (tied to the signed-in
Windows account) through `msal_extensions`. If that's unavailable (e.g. a
non-Windows host, or the optional dependency isn't installed), it falls back
to a plain file -- still gitignored, but not OS-encrypted in that case.
"""

import os

import msal

try:
    from msal_extensions import build_encrypted_persistence, PersistedTokenCache

    _HAS_EXTENSIONS = True
except ImportError:
    _HAS_EXTENSIONS = False

CACHE_DIR = ".streamlit"
CACHE_PATH = os.path.join(CACHE_DIR, "msal_token_cache.bin")


def _load_cache():
    os.makedirs(CACHE_DIR, exist_ok=True)
    if _HAS_EXTENSIONS:
        try:
            return PersistedTokenCache(build_encrypted_persistence(CACHE_PATH))
        except Exception:
            pass  # fall through to the plain-file cache below

    cache = msal.SerializableTokenCache()
    if os.path.exists(CACHE_PATH):
        try:
            with open(CACHE_PATH, "r") as f:
                cache.deserialize(f.read())
        except Exception:
            pass
    return cache


def _save_cache(cache) -> None:
    """PersistedTokenCache (the encrypted path) writes through on every mutation
    automatically; only the plain SerializableTokenCache fallback needs an explicit save."""
    if isinstance(cache, msal.SerializableTokenCache) and cache.has_state_changed:
        with open(CACHE_PATH, "w") as f:
            f.write(cache.serialize())


def get_app(client_id: str, tenant_id: str):
    """Returns (msal_app, cache) -- pass both into the functions below."""
    cache = _load_cache()
    authority = f"https://login.microsoftonline.com/{tenant_id}"
    app = msal.PublicClientApplication(client_id, authority=authority, token_cache=cache)
    return app, cache


def _get_accounts_safe(app: msal.PublicClientApplication) -> list:
    """app.get_accounts() lazily decrypts the cache on first touch, which can fail if the
    file was encrypted under a different Windows identity/session (DPAPI is tied to the
    account that wrote it) or the file is otherwise corrupt. Self-heal by dropping the
    unreadable cache rather than crashing every page load -- the next sign-in just starts
    a fresh session and writes a good file."""
    try:
        return app.get_accounts()
    except Exception:
        sign_out()
        return []


def has_saved_session(app: msal.PublicClientApplication) -> bool:
    return bool(_get_accounts_safe(app))


def try_silent(app: msal.PublicClientApplication, cache, scopes: list[str]) -> str | None:
    """Attempt to reuse the saved session. Returns an access token, or None if
    there's no saved account or the refresh token is no longer valid."""
    accounts = _get_accounts_safe(app)
    if not accounts:
        return None
    result = app.acquire_token_silent(scopes, account=accounts[0])
    _save_cache(cache)
    return result["access_token"] if result and "access_token" in result else None


def start_device_flow(app: msal.PublicClientApplication, scopes: list[str]) -> dict:
    flow = app.initiate_device_flow(scopes=scopes)
    if "user_code" not in flow:
        raise RuntimeError(flow.get("error_description", "Could not start Microsoft sign-in."))
    return flow


def complete_device_flow(app: msal.PublicClientApplication, cache, flow: dict) -> str:
    """Blocks until the user finishes signing in (or the code expires). Returns an access token."""
    result = app.acquire_token_by_device_flow(flow)
    _save_cache(cache)
    if "access_token" not in result:
        raise RuntimeError(result.get("error_description", "Sign-in failed or was not completed in time."))
    return result["access_token"]


def sign_out() -> None:
    """Delete the saved session so the next sign-in is a fresh interactive one."""
    if os.path.exists(CACHE_PATH):
        os.remove(CACHE_PATH)
