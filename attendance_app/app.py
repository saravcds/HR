"""
CDS Weekly Attendance Report Viewer
------------------------------------
A Streamlit app that lets HR upload the weekly "Monthly Status Report"
attendance export (.xls / .xlsx), parses each employee's daily
Present/Absent status, and displays it as a clean weekly grid.

Run with:
    streamlit run app.py
"""

import base64
import io
import re
from datetime import datetime

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import sharepoint_sync
import greythr_sync
import graph_auth

# --------------------------------------------------------------------------
# PAGE CONFIG
# --------------------------------------------------------------------------
st.set_page_config(
    page_title="CDS Attendance Report",
    page_icon="assets/logo.png",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# --------------------------------------------------------------------------
# SHAREPOINT CONFIG
# --------------------------------------------------------------------------
SP_HOSTNAME = "cdigisol.sharepoint.com"
SP_SITE_PATH = "/sites/AttendanceLeaves"
SP_LEAVE_FILE = "Leave Tracker.xlsx"
SP_WFH_FILE = "WFH_Monthly_Intimation_Tracker.xlsx"

try:
    SP_CLIENT_ID = st.secrets["sharepoint"]["client_id"]
    SP_TENANT_ID = st.secrets["sharepoint"]["tenant_id"]
except Exception:
    SP_CLIENT_ID, SP_TENANT_ID = "", ""

# --------------------------------------------------------------------------
# GREYTHR CONFIG
# --------------------------------------------------------------------------
GT_DOMAIN = "caridigisystems.greythr.com"
GT_DOOR_NAME = "Door 1"
GT_PRIVATE_KEY_PATH = ".streamlit/greythr_private_key.pem"

try:
    GT_API_ID = st.secrets["greythr"]["secret_access_key"]
except Exception:
    GT_API_ID = ""

try:
    GT_PRIVATE_KEY_PEM = st.secrets["greythr"]["private_key_pem"]
except Exception:
    try:
        with open(GT_PRIVATE_KEY_PATH, "r") as _f:
            GT_PRIVATE_KEY_PEM = _f.read()
    except Exception:
        GT_PRIVATE_KEY_PEM = ""


def _load_logo_b64() -> str:
    try:
        with open("assets/logo.png", "rb") as f:
            return base64.b64encode(f.read()).decode()
    except Exception:
        return ""


LOGO_B64 = _load_logo_b64()

# --------------------------------------------------------------------------
# STYLING
# --------------------------------------------------------------------------
st.markdown(
    """
    <style>
        .main .block-container {padding-top: 1.5rem; max-width: 1200px;}
        #MainMenu {visibility: hidden;}
        footer {visibility: hidden;}

        /* ---- Corporate banner (shared look for top banner + report banner) ---- */
        .corp-banner {
            position: relative;
            display: flex;
            align-items: center;
            gap: 1.1rem;
            padding: 1.4rem 2rem;
            background:
                radial-gradient(circle at 1px 1px, rgba(45, 212, 191, 0.16) 1px, transparent 0),
                linear-gradient(180deg, #0b1220 0%, #101a2c 55%, #0b1220 100%);
            background-size: 26px 26px, 100% 100%;
            border-radius: 12px;
            border: 1px solid rgba(255, 255, 255, 0.06);
            box-shadow: 0 8px 24px rgba(8, 12, 24, 0.28);
            overflow: hidden;
        }
        .corp-banner::before {
            content: "";
            position: absolute;
            inset: 0;
            background-image:
                linear-gradient(rgba(255, 255, 255, 0.045) 1px, transparent 1px),
                linear-gradient(90deg, rgba(255, 255, 255, 0.045) 1px, transparent 1px);
            background-size: 26px 26px;
            mask-image: linear-gradient(120deg, rgba(0,0,0,0.9) 0%, rgba(0,0,0,0.15) 65%, transparent 100%);
            -webkit-mask-image: linear-gradient(120deg, rgba(0,0,0,0.9) 0%, rgba(0,0,0,0.15) 65%, transparent 100%);
            pointer-events: none;
        }
        .corp-banner::after {
            content: "";
            position: absolute;
            top: -40%;
            right: -10%;
            width: 60%;
            height: 220%;
            background: radial-gradient(circle, rgba(45, 212, 191, 0.14) 0%, transparent 70%);
            pointer-events: none;
        }
        .corp-banner .logo-chip {
            position: relative;
            z-index: 1;
            display: flex;
            align-items: center;
            justify-content: center;
            background: rgba(255, 255, 255, 0.06);
            border: 1px solid rgba(255, 255, 255, 0.12);
            border-radius: 10px;
            padding: 0.5rem;
            flex-shrink: 0;
        }
        .corp-banner .logo-chip img {
            display: block;
            border-radius: 4px;
        }
        .corp-banner .banner-text {
            position: relative;
            z-index: 1;
        }
        .corp-banner .eyebrow {
            color: #2dd4bf;
            font-size: 0.72rem;
            font-weight: 700;
            letter-spacing: 1.6px;
            text-transform: uppercase;
            margin: 0 0 0.2rem 0;
        }
        .corp-banner h1, .corp-banner h2 {
            color: #ffffff;
            font-size: 1.55rem;
            margin: 0;
            font-weight: 700;
            letter-spacing: 0.2px;
        }
        .corp-banner p {
            color: #9aa4b8;
            margin: 0.3rem 0 0 0;
            font-size: 0.92rem;
        }
        .metric-card {
            background: #f7f7f8;
            border: 1px solid #e6e6e8;
            border-radius: 10px;
            padding: 0.9rem 1.1rem;
            text-align: center;
        }
        .metric-card .value {
            font-size: 1.6rem;
            font-weight: 700;
            color: #111111;
        }
        .metric-card .label {
            font-size: 0.8rem;
            color: #6b6b6b;
            text-transform: uppercase;
            letter-spacing: 0.5px;
        }
        .status-P {background-color: #d9f2e3 !important; color: #146c3a !important; font-weight: 600;}
        .status-A {background-color: #fbdada !important; color: #a02323 !important; font-weight: 600;}
        .status-WO {background-color: #eef0f2 !important; color: #666666 !important;}
        .status-WOP {background-color: #fff3cd !important; color: #8a6400 !important;}
    </style>
    """,
    unsafe_allow_html=True,
)

# --------------------------------------------------------------------------
# HEADER (logo + title)
# --------------------------------------------------------------------------
_logo_img = (
    f'<img src="data:image/png;base64,{LOGO_B64}" height="44" />' if LOGO_B64 else '<span style="color:#fff;font-weight:700;">CDS</span>'
)


def render_banner(subtitle: str):
    banner_placeholder.markdown(
        f"""
        <div class="corp-banner">
            <div class="logo-chip">{_logo_img}</div>
            <div class="banner-text">
                <p class="eyebrow">CDS &middot; Human Resources</p>
                <h2>Weekly Attendance Report</h2>
                <p>{subtitle}</p>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


banner_placeholder = st.empty()
render_banner("Upload the weekly attendance export to view a clean, consolidated status grid.")

st.divider()

# --------------------------------------------------------------------------
# PARSING LOGIC
# --------------------------------------------------------------------------
def parse_attendance(file) -> tuple[pd.DataFrame, dict]:
    """Parse the raw attendance export into a tidy DataFrame.

    The source file has an irregular layout: each employee occupies a
    5-row block (Emp. Code/Name, Status, InTime, OutTime, Total), grouped
    under 'Department:' section headers, with the day columns defined by
    a 'Days' header row near the top of the sheet.
    """
    filename = getattr(file, "name", "uploaded_file")
    engine = "xlrd" if filename.lower().endswith(".xls") else None

    df = pd.read_excel(file, header=None, engine=engine)

    # --- Report title & period -------------------------------------------------
    title = str(df.iloc[0, 1]).strip() if pd.notna(df.iloc[0, 1]) else "Attendance Report"
    period_raw = str(df.iloc[1, 1]).strip() if pd.notna(df.iloc[1, 1]) else ""
    m = re.match(r"(.+?)\s+To\s+(.+)", period_raw, re.IGNORECASE)
    week_start, week_end = (m.group(1).strip(), m.group(2).strip()) if m else ("", "")

    # --- Company name ------------------------------------------------------
    company = ""
    for r in range(min(6, df.shape[0])):
        for c in range(df.shape[1]):
            val = df.iloc[r, c]
            if isinstance(val, str) and val.strip().lower() == "company:":
                for c2 in range(c + 1, df.shape[1]):
                    v2 = df.iloc[r, c2]
                    if pd.notna(v2) and str(v2).strip():
                        company = str(v2).strip()
                        break
                break

    # --- Locate the 'Days' header row -> day columns + labels --------------
    days_row_idx = None
    for r in range(df.shape[0]):
        val = df.iloc[r, 0]
        if isinstance(val, str) and val.strip() == "Days":
            days_row_idx = r
            break

    day_cols, day_labels = [], []
    if days_row_idx is not None:
        for c in range(1, df.shape[1]):
            v = df.iloc[days_row_idx, c]
            if isinstance(v, str) and re.match(r"^\d+\s+\w+", v.strip()):
                day_cols.append(c)
                day_labels.append(v.strip())

    # --- Walk the sheet, capturing Department / Employee / Status blocks ---
    records = []
    current_dept = ""
    r, nrows = 0, df.shape[0]
    while r < nrows:
        c0 = df.iloc[r, 0]
        if isinstance(c0, str):
            label = c0.strip()

            if label == "Department:":
                for c2 in range(1, df.shape[1]):
                    v2 = df.iloc[r, c2]
                    if pd.notna(v2) and str(v2).strip():
                        current_dept = str(v2).strip()
                        break

            elif label == "Emp. Code:":
                emp_code = ""
                for c2 in range(1, df.shape[1]):
                    v2 = df.iloc[r, c2]
                    if pd.notna(v2) and str(v2).strip() and str(v2).strip().lower() != "emp. name:":
                        emp_code = str(v2).strip()
                        break

                emp_name, name_label_col = "", None
                for c2 in range(df.shape[1]):
                    v2 = df.iloc[r, c2]
                    if isinstance(v2, str) and v2.strip() == "Emp. Name:":
                        name_label_col = c2
                        break
                if name_label_col is not None:
                    for c2 in range(name_label_col + 1, df.shape[1]):
                        v2 = df.iloc[r, c2]
                        if pd.notna(v2) and str(v2).strip():
                            emp_name = str(v2).strip()
                            break

                status_row = r + 1
                in_row, out_row = r + 2, r + 3
                statuses, in_times, out_times = {}, {}, {}
                if (
                    status_row < nrows
                    and isinstance(df.iloc[status_row, 0], str)
                    and df.iloc[status_row, 0].strip() == "Status"
                ):
                    for label_txt, col in zip(day_labels, day_cols):
                        v = df.iloc[status_row, col]
                        statuses[label_txt] = str(v).strip() if pd.notna(v) else ""
                if (
                    in_row < nrows
                    and isinstance(df.iloc[in_row, 0], str)
                    and df.iloc[in_row, 0].strip() == "InTime"
                ):
                    for label_txt, col in zip(day_labels, day_cols):
                        v = df.iloc[in_row, col]
                        in_times[f"__IN__{label_txt}"] = str(v).strip() if pd.notna(v) else ""
                if (
                    out_row < nrows
                    and isinstance(df.iloc[out_row, 0], str)
                    and df.iloc[out_row, 0].strip() == "OutTime"
                ):
                    for label_txt, col in zip(day_labels, day_cols):
                        v = df.iloc[out_row, col]
                        out_times[f"__OUT__{label_txt}"] = str(v).strip() if pd.notna(v) else ""

                rec = {"Employee Code": emp_code, "Employee Name": emp_name, "Department": current_dept}
                rec.update(statuses)
                rec.update(in_times)
                rec.update(out_times)
                records.append(rec)
        r += 1

    result_df = pd.DataFrame(records)
    meta = {
        "title": title,
        "week_start": week_start,
        "week_end": week_end,
        "company": company,
        "day_labels": day_labels,
    }
    return result_df, meta


def style_status_cell(val):
    val = str(val).strip().upper()
    if val == "P":
        return "background-color:#d9f2e3;color:#146c3a;font-weight:600;text-align:center;"
    if val == "A":
        return "background-color:#fbdada;color:#a02323;font-weight:600;text-align:center;"
    if val == "WOP":
        return "background-color:#fff3cd;color:#8a6400;font-weight:600;text-align:center;"
    if val in ("WO", "HO"):
        return "background-color:#eef0f2;color:#666666;text-align:center;"
    if val == "WFH":
        return "background-color:#e6e0fa;color:#5b3fa0;font-weight:600;text-align:center;"
    if val and val != "NAN":
        # Leave type codes from the Leave Tracker (EL, SL, RH, ...)
        return "background-color:#dbe9fb;color:#1e5b9c;font-weight:600;text-align:center;"
    return "text-align:center;"


def build_excel(df: pd.DataFrame, meta: dict) -> bytes:
    """Build a formatted .xlsx workbook mirroring the on-screen report."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Attendance"

    day_labels = meta["day_labels"]
    headers = ["Employee Code", "Employee Name", "Department"] + day_labels
    n_cols = len(headers)

    # Title rows
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
    title_cell = ws.cell(row=1, column=1, value=f"{meta['company']} - Weekly Attendance Report".strip(" -"))
    title_cell.font = Font(size=14, bold=True, color="FFFFFF")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26
    for c in range(1, n_cols + 1):
        ws.cell(row=1, column=c).fill = PatternFill("solid", fgColor="0F0F10")

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_cols)
    period_txt = f"Week of {meta['week_start']} to {meta['week_end']}" if meta["week_start"] else ""
    period_cell = ws.cell(row=2, column=1, value=period_txt)
    period_cell.font = Font(size=11, italic=True, color="444444")
    period_cell.alignment = Alignment(horizontal="center")
    ws.row_dimensions[2].height = 20

    # Header row
    header_row_idx = 4
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for j, h in enumerate(headers, start=1):
        cell = ws.cell(row=header_row_idx, column=j, value=h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="222222")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    fill_p = PatternFill("solid", fgColor="D9F2E3")
    fill_a = PatternFill("solid", fgColor="FBDADA")
    fill_wo = PatternFill("solid", fgColor="EEF0F2")
    fill_wop = PatternFill("solid", fgColor="FFF3CD")
    fill_wfh = PatternFill("solid", fgColor="E6E0FA")
    fill_leave = PatternFill("solid", fgColor="DBE9FB")
    font_p = Font(color="146C3A", bold=True)
    font_a = Font(color="A02323", bold=True)
    font_wo = Font(color="666666")
    font_wop = Font(color="8A6400", bold=True)
    font_wfh = Font(color="5B3FA0", bold=True)
    font_leave = Font(color="1E5B9C", bold=True)

    for i, (_, row) in enumerate(df.iterrows(), start=header_row_idx + 1):
        for j, h in enumerate(headers, start=1):
            val = row.get(h, "")
            cell = ws.cell(row=i, column=j, value=val)
            cell.border = border
            if h in day_labels:
                cell.alignment = Alignment(horizontal="center")
                v = str(val).strip().upper()
                if v == "P":
                    cell.fill, cell.font = fill_p, font_p
                elif v == "A":
                    cell.fill, cell.font = fill_a, font_a
                elif v == "WOP":
                    cell.fill, cell.font = fill_wop, font_wop
                elif v in ("WO", "HO"):
                    cell.fill, cell.font = fill_wo, font_wo
                elif v == "WFH":
                    cell.fill, cell.font = fill_wfh, font_wfh
                elif v and v != "NAN":
                    cell.fill, cell.font = fill_leave, font_leave
            else:
                cell.alignment = Alignment(horizontal="left" if h == "Employee Name" else "center")

    # Column widths
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 22
    for j in range(4, n_cols + 1):
        ws.column_dimensions[get_column_letter(j)].width = 10

    ws.freeze_panes = ws.cell(row=header_row_idx + 1, column=1)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def apply_leave_wfh_overlay(df: pd.DataFrame, day_labels: list, day_dates: dict, overlay_map: dict) -> pd.DataFrame:
    """Overlay synced Leave/WFH codes onto the day-by-day grid. WFH/Leave take
    precedence over the original P/A/WO/WOP value for that employee/day."""
    if not overlay_map:
        return df
    df = df.copy()
    for label in day_labels:
        day_date = day_dates.get(label)
        if day_date is None:
            continue
        codes = df["Employee Code"].astype(str).str.strip().str.upper()
        overlay_series = codes.map(lambda code: overlay_map.get((code, day_date)))
        df[label] = overlay_series.combine_first(df[label])
    return df


# --------------------------------------------------------------------------
# APP BODY
# --------------------------------------------------------------------------
uploaded_file = st.file_uploader(
    "Upload the weekly attendance file (.xls or .xlsx)",
    type=["xls", "xlsx"],
    help="This is the weekly 'Monthly Status Report' export from the attendance system.",
)

if uploaded_file is not None:
    try:
        df, meta = parse_attendance(uploaded_file)
    except Exception as e:
        st.error(f"Could not parse this file. Please confirm it matches the usual weekly export format.\n\nDetails: {e}")
        st.stop()

    if df.empty:
        st.warning("No employee records were found in this file. Please check the upload.")
        st.stop()

    day_labels = meta["day_labels"]
    day_dates = sharepoint_sync.resolve_week_dates(day_labels, meta["week_start"], meta["week_end"])

    # ---- Apply any previously synced Leave/WFH data for this exact week ----
    sp_sync_meta = st.session_state.get("sp_sync_meta")
    sp_synced_for_this_week = bool(
        sp_sync_meta
        and sp_sync_meta["week_start"] == meta["week_start"]
        and sp_sync_meta["week_end"] == meta["week_end"]
    )
    if sp_synced_for_this_week:
        df = apply_leave_wfh_overlay(df, day_labels, day_dates, st.session_state.get("sp_leave_wfh_map", {}))

    # ---- Update the top banner with this week's period ----
    period_txt = f"Week of {meta['week_start']} to {meta['week_end']}" if meta["week_start"] else "Weekly Report"
    render_banner(period_txt)

    # ---- SharePoint Leave / WFH sync ----
    sync_col1, sync_col2 = st.columns([1, 2.4])
    with sync_col1:
        sync_clicked = st.button("🔄 Sync Leave & WFH from SharePoint", use_container_width=True)
    with sync_col2:
        if sp_synced_for_this_week:
            st.caption(
                f"✅ Last synced {sp_sync_meta['synced_at']} — "
                f"{sp_sync_meta['leave_count']} leave entries, {sp_sync_meta['wfh_count']} WFH entries applied for this week."
            )
        else:
            sp_has_session = False
            if SP_CLIENT_ID and SP_TENANT_ID:
                try:
                    sp_has_session = graph_auth.has_saved_session(graph_auth.get_app(SP_CLIENT_ID, SP_TENANT_ID)[0])
                except Exception:
                    sp_has_session = False
            if sp_has_session:
                st.caption("Not yet synced for this week. Click Sync to pull Leave & WFH data from SharePoint (using your saved Microsoft sign-in).")
            else:
                st.caption("Not yet synced for this week. Click Sync to pull Leave & WFH data from SharePoint (you'll sign in with your Microsoft account).")

    if sync_clicked:
        if not SP_CLIENT_ID or not SP_TENANT_ID:
            st.error(
                "SharePoint isn't configured yet. Add `client_id` and `tenant_id` under a `[sharepoint]` "
                "section in `.streamlit/secrets.toml` (see `.streamlit/secrets.toml.example`)."
            )
        elif not day_dates:
            st.error(
                "Couldn't work out this week's calendar dates from the report header "
                f"('{meta['week_start']}' to '{meta['week_end']}'), so Leave/WFH can't be matched to a day."
            )
        else:
            try:
                msal_app, token_cache = graph_auth.get_app(SP_CLIENT_ID, SP_TENANT_ID)
                token = graph_auth.try_silent(msal_app, token_cache, sharepoint_sync.GRAPH_SCOPES)
                if not token:
                    with st.spinner("Starting Microsoft sign-in..."):
                        flow = graph_auth.start_device_flow(msal_app, sharepoint_sync.GRAPH_SCOPES)
                    st.info(flow["message"])
                    with st.spinner("Waiting for you to complete sign-in in the browser..."):
                        token = graph_auth.complete_device_flow(msal_app, token_cache, flow)
                with st.spinner("Fetching Leave Tracker and WFH Tracker from SharePoint..."):
                    site_id = sharepoint_sync.get_site_id(token, SP_HOSTNAME, SP_SITE_PATH)
                    leave_bytes = sharepoint_sync.fetch_file_bytes(token, site_id, SP_LEAVE_FILE)
                    wfh_bytes = sharepoint_sync.fetch_file_bytes(token, site_id, SP_WFH_FILE)

                week_dates_set = set(day_dates.values())
                leave_map = sharepoint_sync.parse_leave_tracker(leave_bytes, week_dates_set)
                wfh_map = sharepoint_sync.parse_wfh_tracker(wfh_bytes, week_dates_set)

                merged_map = {key: code for key, code in leave_map.items()}
                merged_map.update(wfh_map)  # WFH takes precedence if both exist for the same day

                st.session_state["sp_leave_wfh_map"] = merged_map
                st.session_state["sp_sync_meta"] = {
                    "week_start": meta["week_start"],
                    "week_end": meta["week_end"],
                    "leave_count": len(leave_map),
                    "wfh_count": len(wfh_map),
                    "synced_at": datetime.now().strftime("%d %b %Y, %I:%M %p"),
                }
                st.success(f"Synced: {len(leave_map)} leave entries and {len(wfh_map)} WFH entries applied for this week.")
                st.rerun()
            except Exception as e:
                st.error(f"Sync failed: {e}")

    # ---- GreytHR swipe push ----
    gt_col1, gt_col2 = st.columns([1, 2.4])
    with gt_col1:
        preview_clicked = st.button("📤 Preview push to GreytHR", use_container_width=True)
    with gt_col2:
        st.caption("Builds in/out swipe records from this week's InTime/OutTime and previews them before anything is sent to GreytHR.")

    if preview_clicked:
        if not GT_API_ID or not GT_PRIVATE_KEY_PEM:
            st.error(
                "GreytHR isn't configured yet. Add `secret_access_key` under a `[greythr]` section in "
                "`.streamlit/secrets.toml`, and place the private key file at "
                f"`{GT_PRIVATE_KEY_PATH}` (see `.streamlit/secrets.toml.example`)."
            )
        elif not day_dates:
            st.error(
                "Couldn't work out this week's calendar dates from the report header "
                f"('{meta['week_start']}' to '{meta['week_end']}'), so swipes can't be dated."
            )
        else:
            swipes, preview_rows = greythr_sync.build_swipes(df, day_labels, day_dates, door_name=GT_DOOR_NAME)
            if not swipes:
                st.warning("No employees have both an In and Out time recorded for this week, so there's nothing to push.")
            st.session_state["gt_pending_swipes"] = swipes
            st.session_state["gt_pending_preview"] = preview_rows
            st.session_state["gt_pending_week"] = (meta["week_start"], meta["week_end"])

    gt_pending_week = st.session_state.get("gt_pending_week")
    if gt_pending_week == (meta["week_start"], meta["week_end"]) and st.session_state.get("gt_pending_swipes"):
        pending_swipes = st.session_state["gt_pending_swipes"]
        pending_preview = st.session_state["gt_pending_preview"]
        st.info(f"Ready to push **{len(pending_swipes)} swipe records** ({len(pending_preview)} in/out day pairs) to `{GT_DOMAIN}`.")
        st.dataframe(pd.DataFrame(pending_preview), use_container_width=True, height=min(300, 45 + 35 * len(pending_preview)))

        confirm_col1, confirm_col2 = st.columns([1, 2.4])
        with confirm_col1:
            confirm_clicked = st.button("✅ Confirm & push to GreytHR", type="primary", use_container_width=True)
        with confirm_col2:
            st.caption("This writes directly to GreytHR's attendance records. Double-check the preview above first.")

        if confirm_clicked:
            try:
                with st.spinner(f"Pushing {len(pending_swipes)} swipes to GreytHR..."):
                    results = greythr_sync.push_swipes(GT_API_ID, GT_DOMAIN, GT_PRIVATE_KEY_PEM, pending_swipes)
                st.success(f"Pushed {len(pending_swipes)} swipes to GreytHR in {len(results)} batch(es).")
                for r in results:
                    if r.get("invalid_records"):
                        st.warning(f"Batch {r['batch']}: GreytHR flagged some records as invalid: {r['invalid_records']}")
                del st.session_state["gt_pending_swipes"]
                del st.session_state["gt_pending_preview"]
                del st.session_state["gt_pending_week"]
            except Exception as e:
                st.error(f"Push failed: {e}")

    st.write("")

    # ---- Summary metrics ----
    total_employees = len(df)
    present_counts = df[day_labels].apply(lambda col: (col.str.upper() == "P").sum()).sum() if day_labels else 0
    absent_counts = df[day_labels].apply(lambda col: (col.str.upper() == "A").sum()).sum() if day_labels else 0

    m1, m2, m3, m4 = st.columns(4)
    for col, label, value in zip(
        (m1, m2, m3, m4),
        ("Employees", "Departments", "Present marks", "Absent marks"),
        (total_employees, df["Department"].nunique(), int(present_counts), int(absent_counts)),
    ):
        with col:
            st.markdown(
                f"""<div class="metric-card"><div class="value">{value}</div>
                <div class="label">{label}</div></div>""",
                unsafe_allow_html=True,
            )

    st.write("")

    # ---- Filters ----
    with st.expander("Filters", expanded=False):
        dept_options = ["All"] + sorted(df["Department"].dropna().unique().tolist())
        selected_dept = st.selectbox("Department", dept_options)
        name_search = st.text_input("Search by employee name")
        status_options = ["Present", "Absent", "WFH", "Leave"]
        selected_statuses = st.multiselect("Status", status_options)

    filtered_df = df.copy()
    if selected_dept != "All":
        filtered_df = filtered_df[filtered_df["Department"] == selected_dept]
    if name_search:
        filtered_df = filtered_df[filtered_df["Employee Name"].str.contains(name_search, case=False, na=False)]
    if selected_statuses and day_labels:
        day_upper = filtered_df[day_labels].apply(lambda col: col.str.upper())
        known_other_codes = {"", "NAN", "P", "A", "WO", "HO", "WOP", "WFH"}
        status_masks = {
            "Present": day_upper == "P",
            "Absent": day_upper == "A",
            "WFH": day_upper == "WFH",
            "Leave": ~day_upper.isin(known_other_codes),  # any other non-blank code, e.g. EL/SL/RH
        }
        combined_mask = None
        for s in selected_statuses:
            row_match = status_masks[s].any(axis=1)
            combined_mask = row_match if combined_mask is None else (combined_mask | row_match)
        filtered_df = filtered_df[combined_mask]

    # ---- Data table ----
    display_cols = ["Employee Name", "Employee Code", "Department"] + day_labels
    styled = (
        filtered_df[display_cols]
        .style.map(style_status_cell, subset=day_labels)
        .set_properties(**{"text-align": "left"}, subset=["Employee Name"])
    )
    st.dataframe(styled, use_container_width=True, height=min(600, 45 + 35 * len(filtered_df)))

    st.caption(
        "P = Present  ·  A = Absent  ·  WO = Week Off  ·  WOP = Week Off (Present)  ·  "
        "WFH = Work From Home  ·  Other codes (EL, SL, RH, ...) = Leave type"
    )

    # ---- Excel export ----
    st.write("")
    excel_bytes = build_excel(filtered_df, meta)
    file_label = f"Attendance_{meta['week_start']}_to_{meta['week_end']}.xlsx".replace(" ", "_") if meta["week_start"] else "Attendance_Report.xlsx"
    st.download_button(
        label="Download report as Excel",
        data=excel_bytes,
        file_name=file_label,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

else:
    st.info("Upload the weekly attendance export above to generate the report.")
