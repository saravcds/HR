"""
SharePoint sync for Leave Tracker and WFH Monthly Intimation Tracker.
----------------------------------------------------------------------
Uses an interactive MSAL device-code login (the signed-in user's own
Microsoft 365 account) plus the Microsoft Graph API to read the two
trackers from the "AttendanceLeaves" SharePoint site, then builds a
per-employee/per-day lookup that the main app overlays onto the
weekly attendance grid.
"""

import io
import re
from datetime import date, datetime
from urllib.parse import quote

import msal
import pandas as pd
import requests

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
GRAPH_SCOPES = ["https://graph.microsoft.com/Sites.Read.All", "https://graph.microsoft.com/Files.Read.All"]


# --------------------------------------------------------------------------
# Auth (device-code flow, interactive, per click)
# --------------------------------------------------------------------------
def start_device_flow(client_id: str, tenant_id: str):
    """Kick off a device-code sign-in. Returns (msal_app, flow_dict)."""
    authority = f"https://login.microsoftonline.com/{tenant_id}"
    app = msal.PublicClientApplication(client_id, authority=authority)
    flow = app.initiate_device_flow(scopes=GRAPH_SCOPES)
    if "user_code" not in flow:
        raise RuntimeError(flow.get("error_description", "Could not start Microsoft sign-in."))
    return app, flow


def complete_device_flow(app: msal.PublicClientApplication, flow: dict) -> str:
    """Blocks until the user finishes signing in (or the code expires). Returns an access token."""
    result = app.acquire_token_by_device_flow(flow)
    if "access_token" not in result:
        raise RuntimeError(result.get("error_description", "Sign-in failed or was not completed in time."))
    return result["access_token"]


# --------------------------------------------------------------------------
# Graph file access
# --------------------------------------------------------------------------
def get_site_id(token: str, hostname: str, site_path: str) -> str:
    url = f"{GRAPH_BASE}/sites/{hostname}:{site_path}"
    r = requests.get(url, headers={"Authorization": f"Bearer {token}"}, timeout=30)
    r.raise_for_status()
    return r.json()["id"]


def fetch_file_bytes(token: str, site_id: str, filename: str) -> bytes:
    url = f"{GRAPH_BASE}/sites/{site_id}/drive/root:/{quote(filename)}:/content"
    r = requests.get(url, headers={"Authorization": f"Bearer {token}"}, timeout=60)
    r.raise_for_status()
    return r.content


# --------------------------------------------------------------------------
# Map each report day-column to an actual calendar date
# --------------------------------------------------------------------------
def resolve_week_dates(day_labels: list[str], week_start_raw: str, week_end_raw: str) -> dict[str, date]:
    """day_labels look like '1 Mon', '2 Tue', ... with no month/year. Use the
    report's week_start/week_end to figure out which calendar date each one is,
    handling weeks that straddle a month boundary."""
    start = pd.to_datetime(week_start_raw, errors="coerce", dayfirst=True)
    end = pd.to_datetime(week_end_raw, errors="coerce", dayfirst=True)
    if pd.isna(start) or pd.isna(end):
        return {}

    mapping = {}
    for label in day_labels:
        m = re.match(r"^(\d+)", label.strip())
        if not m:
            continue
        day_num = int(m.group(1))
        try:
            candidate = start.replace(day=day_num) if day_num >= start.day else end.replace(day=day_num)
        except ValueError:
            continue
        mapping[label] = candidate.date()
    return mapping


# --------------------------------------------------------------------------
# Leave Tracker.xlsx  ->  {(emp_code, date): "EL"/"SL"/"RH"/...}
# --------------------------------------------------------------------------
def parse_leave_tracker(file_bytes: bytes, week_dates: set[date]) -> dict[tuple[str, date], str]:
    result: dict[tuple[str, date], str] = {}
    if not week_dates:
        return result
    target_months = {d.strftime("%B") for d in week_dates}

    xl = pd.ExcelFile(io.BytesIO(file_bytes))
    for sheet in xl.sheet_names:
        if sheet.strip() not in target_months:
            continue
        sdf = xl.parse(sheet, header=0)
        cols = {str(c).strip().lower(): c for c in sdf.columns}
        code_col, date_col, type_col = cols.get("emp code"), cols.get("date"), cols.get("type")
        if not (code_col and date_col and type_col):
            continue

        for _, row in sdf.iterrows():
            emp_code = str(row.get(code_col, "")).strip().upper()
            raw_date, leave_type = row.get(date_col), row.get(type_col)
            if not emp_code or emp_code == "NAN" or pd.isna(raw_date) or pd.isna(leave_type):
                continue
            d = pd.to_datetime(raw_date, errors="coerce")
            if pd.isna(d) or d.date() not in week_dates:
                continue
            result[(emp_code, d.date())] = str(leave_type).strip().upper()
    return result


# --------------------------------------------------------------------------
# WFH_Monthly_Intimation_Tracker.xlsx  ->  {(emp_code, date): "WFH"}
# --------------------------------------------------------------------------
def parse_wfh_tracker(file_bytes: bytes, week_dates: set[date]) -> dict[tuple[str, date], str]:
    result: dict[tuple[str, date], str] = {}
    if not week_dates:
        return result
    years_by_month = {d.strftime("%B"): d.year for d in week_dates}

    xl = pd.ExcelFile(io.BytesIO(file_bytes))
    for sheet in xl.sheet_names:
        sheet_name = sheet.strip()
        if sheet_name not in years_by_month:
            continue
        try:
            month_num = datetime.strptime(sheet_name, "%B").month
        except ValueError:
            continue
        year = years_by_month[sheet_name]

        sdf = xl.parse(sheet, header=0)
        cols = {str(c).strip().lower(): c for c in sdf.columns}
        id_col, date_col = cols.get("employee id"), cols.get("wfh date")
        if not (id_col and date_col):
            continue

        for _, row in sdf.iterrows():
            emp_id = str(row.get(id_col, "")).strip().upper()
            raw = row.get(date_col)
            if not emp_id or emp_id == "NAN" or pd.isna(raw):
                continue

            dates_found = []
            if isinstance(raw, (pd.Timestamp, datetime)):
                dates_found.append(raw.date())
            else:
                # e.g. "12,13" or "5,6,7,8,9" -- day-of-month numbers with no month/year
                for part in str(raw).split(","):
                    part = part.strip()
                    if part.isdigit():
                        try:
                            dates_found.append(date(year, month_num, int(part)))
                        except ValueError:
                            pass

            for d in dates_found:
                if d in week_dates:
                    result[(emp_id, d)] = "WFH"
    return result
