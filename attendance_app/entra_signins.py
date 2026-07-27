"""
Microsoft Entra ID sign-in log lookup.
----------------------------------------
Uses the same interactive MSAL device-code login pattern as
sharepoint_sync.py (the signed-in user's own Microsoft 365 account) plus the
Microsoft Graph "auditLogs/signIns" report to pull each employee's sign-in
history for a date range -- used as an attendance proxy for remote staff who
only work through Microsoft Teams.

Requirements on the tenant side (see README):
  - The app registration needs Microsoft Graph (Delegated) permission
    AuditLog.Read.All and User.Read.All, admin-consented.
  - The signed-in user needs a directory role that can read other users'
    sign-in logs (e.g. Global Reader, Reports Reader, Security Reader, or
    Global Administrator).
  - The tenant needs an Azure AD Premium P1 or P2 license -- the signIns
    endpoint returns an error on tenants without one.
"""

import re
from datetime import datetime, timezone
from urllib.parse import quote
from zoneinfo import ZoneInfo

import pandas as pd
import requests

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
# The signInEventTypes filter (used to include non-interactive sign-ins, see
# fetch_signins_for_user) isn't recognized on the v1.0 signIns schema for
# every tenant -- it errors with "Could not find a property named
# 'signInEventTypes'". It's reliably available on beta, so that one call
# uses this base instead; /users lookups stay on the stable v1.0 endpoint.
GRAPH_BETA_BASE = "https://graph.microsoft.com/beta"
GRAPH_SCOPES = [
    "https://graph.microsoft.com/AuditLog.Read.All",
    "https://graph.microsoft.com/User.Read.All",
]

_GUID_RE = re.compile(r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$")


def _looks_like_guid(s: str) -> bool:
    return bool(_GUID_RE.match(s.strip()))


# --------------------------------------------------------------------------
# Graph calls  (auth itself lives in graph_auth.py, shared across the app)
# --------------------------------------------------------------------------
def _get(token: str, url: str, params: dict | None = None, extra_headers: dict | None = None) -> dict:
    headers = {"Authorization": f"Bearer {token}"}
    if extra_headers:
        headers.update(extra_headers)
    r = requests.get(url, headers=headers, params=params, timeout=30)
    if not r.ok:
        detail = ""
        try:
            detail = r.json().get("error", {}).get("message", "")
        except Exception:
            detail = r.text[:300]
        raise RuntimeError(f"Graph API error {r.status_code}: {detail}")
    return r.json()


def resolve_user(token: str, identifier: str) -> dict:
    """Look up a user by UPN, primary email, alias, or object id.

    Returns {"id", "displayName", "userPrincipalName", "found"}. Graph's
    GET /users/{id} only matches the exact userPrincipalName or object ID --
    it does NOT match a secondary email alias, so if that direct lookup
    fails this falls back to searching by mail / proxyAddresses (covers
    "tushar@alias.com" resolving to a UPN like "tushar.k@company.com").
    If every lookup fails, `found` is False and the raw identifier is used
    as a best-effort fallback so the sign-in query can still be attempted
    against it directly (though it will likely return zero rows).
    """
    identifier = identifier.strip()
    direct_url = f"{GRAPH_BASE}/users/{quote(identifier, safe='@')}"
    try:
        data = _get(token, direct_url, params={"$select": "id,displayName,userPrincipalName"})
        return {
            "id": data["id"],
            "displayName": data.get("displayName") or identifier,
            "userPrincipalName": data.get("userPrincipalName") or identifier,
            "found": True,
        }
    except RuntimeError:
        pass

    escaped = identifier.replace("'", "''")
    search_url = f"{GRAPH_BASE}/users"
    for filt in (f"mail eq '{escaped}'", f"proxyAddresses/any(x:x eq 'smtp:{escaped}')"):
        try:
            data = _get(
                token,
                search_url,
                params={
                    "$filter": filt,
                    "$select": "id,displayName,userPrincipalName",
                    "$count": "true",
                },
                extra_headers={"ConsistencyLevel": "eventual"},
            )
        except RuntimeError:
            continue
        results = data.get("value") or []
        if results:
            match = results[0]
            return {
                "id": match["id"],
                "displayName": match.get("displayName") or identifier,
                "userPrincipalName": match.get("userPrincipalName") or identifier,
                "found": True,
            }

    return {"id": identifier, "displayName": identifier, "userPrincipalName": identifier, "found": False}


def fetch_signins_for_user(
    token: str,
    upn_or_id: str,
    start_dt: datetime,
    end_dt: datetime,
) -> dict:
    """Fetch every sign-in log entry for one user within [start_dt, end_dt] (naive/aware datetimes, treated as UTC).

    Includes both interactive AND non-interactive sign-in events. The Graph
    API returns interactive sign-ins ONLY by default -- opening SharePoint or
    the Office365 Shell portal right after an interactive Outlook Web login
    reuses the existing SSO session silently, and that gets logged as a
    non-interactive event, which is excluded unless explicitly requested via
    the `signInEventTypes` filter below (hence "only Outlook Web ever shows
    up" if this filter is missing).

    Also deliberately does not filter by app server-side: app-name filtering
    is done client-side (see `teams_related_mask`) after fetching everything.

    Returns {"records", "filter", "pages"} -- `filter` and `pages` are for
    surfacing in a debug/diagnostics panel, since the signIns API silently
    returns zero rows (rather than erroring) for a lot of misconfigurations.
    """
    start_iso = start_dt.strftime("%Y-%m-%dT%H:%M:%SZ")
    end_iso = end_dt.strftime("%Y-%m-%dT%H:%M:%SZ")

    field = "userId" if _looks_like_guid(upn_or_id) else "userPrincipalName"
    escaped = upn_or_id.replace("'", "''")
    event_types = "(signInEventTypes/any(t:t eq 'interactiveUser') or signInEventTypes/any(t:t eq 'nonInteractiveUser'))"
    filter_parts = [
        f"createdDateTime ge {start_iso}",
        f"createdDateTime le {end_iso}",
        f"{field} eq '{escaped}'",
        event_types,
    ]
    filter_str = " and ".join(filter_parts)

    url = f"{GRAPH_BETA_BASE}/auditLogs/signIns"
    # $count + ConsistencyLevel:eventual are required by Graph for the any() lambda filter above.
    params = {"$filter": filter_str, "$orderby": "createdDateTime desc", "$count": "true"}
    headers = {"ConsistencyLevel": "eventual"}

    records: list[dict] = []
    pages = 0
    next_url, next_params = url, params
    while next_url:
        data = _get(token, next_url, next_params, extra_headers=headers)
        records.extend(data.get("value", []))
        pages += 1
        next_url = data.get("@odata.nextLink")
        next_params = None  # nextLink already carries the full query string
    return {"records": records, "filter": filter_str, "pages": pages}


# --------------------------------------------------------------------------
# Shaping results for the UI / export
# --------------------------------------------------------------------------
def _parse_graph_datetime(value: str) -> datetime:
    """Graph timestamps look like '...T16:29:35Z' or '...T16:29:35.1234567Z' -- fractional
    seconds can run up to 7 digits, more precision than Python's strptime/fromisoformat
    accept, so just drop them (not needed at attendance-tracking granularity)."""
    value = value.rstrip("Z")
    if "." in value:
        value = value.split(".", 1)[0]
    return datetime.strptime(value, "%Y-%m-%dT%H:%M:%S").replace(tzinfo=timezone.utc)


def signins_to_dataframe(records: list[dict], display_name: str, upn: str, tz_name: str = "Asia/Kolkata") -> pd.DataFrame:
    tz = ZoneInfo(tz_name)
    rows = []
    for rec in records:
        created = rec.get("createdDateTime")
        dt_local = None
        if created:
            dt_utc = _parse_graph_datetime(created)
            dt_local = dt_utc.astimezone(tz)
        status = rec.get("status") or {}
        location = rec.get("location") or {}
        device = rec.get("deviceDetail") or {}
        rows.append(
            {
                "Employee": display_name,
                "UPN": upn,
                "Date": dt_local.date() if dt_local else None,
                "Time": dt_local.strftime("%H:%M:%S") if dt_local else "",
                "DateTime": dt_local.replace(tzinfo=None) if dt_local else None,
                "App": rec.get("appDisplayName", ""),
                "Client": rec.get("clientAppUsed", ""),
                "Device": device.get("displayName", ""),
                "IP Address": rec.get("ipAddress", ""),
                "City": location.get("city", ""),
                "Country": location.get("countryOrRegion", ""),
                "Result": "Success" if (status.get("errorCode") or 0) == 0 else "Failed",
                "Failure Reason": status.get("failureReason", "") if (status.get("errorCode") or 0) != 0 else "",
            }
        )
    return pd.DataFrame(rows)


def teams_related_mask(df: pd.DataFrame) -> pd.Series:
    """True for rows whose app name looks Teams-related (interactive Teams client, or one of the
    companion services Teams silently piggybacks its auth on -- see fetch_signins_for_user)."""
    if df.empty:
        return pd.Series([], dtype=bool)
    pattern = r"teams|skype for business"
    return df["App"].str.contains(pattern, case=False, na=False, regex=True)


def build_daily_summary(df: pd.DataFrame) -> pd.DataFrame:
    """One row per employee per day: first/last successful sign-in time and count -- the attendance proxy."""
    cols = ["Employee", "UPN", "Date", "First Sign-in", "Last Sign-in", "Sign-in Count"]
    if df.empty:
        return pd.DataFrame(columns=cols)

    successful = df[df["Result"] == "Success"]
    if successful.empty:
        successful = df

    grouped = (
        successful.groupby(["Employee", "UPN", "Date"])
        .agg(**{"First Sign-in": ("Time", "min"), "Last Sign-in": ("Time", "max"), "Sign-in Count": ("Time", "count")})
        .reset_index()
    )
    return grouped.sort_values(["Employee", "Date"])


def build_pa_grid(df: pd.DataFrame, employees: list[tuple[str, str]], start_date, end_date) -> pd.DataFrame:
    """One row per employee, one column per calendar day in [start_date, end_date] --
    'P' if that employee has at least one successful sign-in that day, else 'A'.

    `employees` is the full list of (displayName, upn) queried, not derived from `df` --
    an employee with zero sign-ins in the whole range would otherwise silently disappear
    (no rows in `df`) instead of showing as all-'A'.
    """
    all_dates = list(pd.date_range(start_date, end_date, freq="D").date)

    present = set()
    if not df.empty:
        successful = df[df["Result"] == "Success"]
        present = set(zip(successful["Employee"], successful["UPN"], successful["Date"]))

    day_cols = [d.strftime("%d %b") for d in all_dates]
    rows = []
    for name, upn in employees:
        row = {"Employee": name, "UPN": upn}
        for d, col in zip(all_dates, day_cols):
            row[col] = "P" if (name, upn, d) in present else "A"
        rows.append(row)
    return pd.DataFrame(rows, columns=["Employee", "UPN"] + day_cols)
