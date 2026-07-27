"""
Teams Sign-in Tracker
----------------------
Pulls Microsoft Entra ID sign-in logs (Microsoft Graph auditLogs/signIns)
for a list of employees over a date range, and summarizes each employee's
first/last sign-in per day -- used as an attendance proxy for remote staff
who only work through Microsoft Teams.

This is a proxy, not an authoritative attendance record: a Teams sign-in
means the device authenticated to Microsoft 365, not that the person was
actively working the whole time in between.
"""

import io
from datetime import date, datetime, time, timedelta

import pandas as pd
import streamlit as st

import entra_signins
import graph_auth

st.set_page_config(
    page_title="Teams Sign-in Tracker",
    page_icon="🕒",
    layout="wide",
)

# --------------------------------------------------------------------------
# CONFIG -- reuses the same app registration as the SharePoint sync
# (needs additional Graph permissions granted, see README)
# --------------------------------------------------------------------------
try:
    CLIENT_ID = st.secrets["sharepoint"]["client_id"]
    TENANT_ID = st.secrets["sharepoint"]["tenant_id"]
except Exception:
    CLIENT_ID, TENANT_ID = "", ""

st.title("🕒 Teams Sign-in Tracker")
st.caption(
    "Looks up Microsoft Entra ID sign-in logs for remote employees who work through Microsoft Teams, "
    "and summarizes each person's first and last sign-in per day as an attendance proxy."
)
st.divider()

if not CLIENT_ID or not TENANT_ID:
    st.error(
        "Microsoft sign-in isn't configured yet. Add `client_id` and `tenant_id` under a `[sharepoint]` "
        "section in `.streamlit/secrets.toml` (see `.streamlit/secrets.toml.example`). This page reuses "
        "that same app registration, but it needs the `AuditLog.Read.All` and `User.Read.All` Graph "
        "permissions added and admin-consented -- see the README section on the Sign-in Tracker."
    )
    st.stop()

# --------------------------------------------------------------------------
# INPUTS
# --------------------------------------------------------------------------
col1, col2 = st.columns([1.4, 1])
with col1:
    identifiers_raw = st.text_area(
        "Employee UPNs / emails (one per line)",
        height=160,
        placeholder="jane.doe@company.com\njohn.smith@company.com",
        help="Each employee's Microsoft 365 sign-in email (User Principal Name). You can also paste an Entra object ID.",
    )
with col2:
    today = date.today()
    date_range = st.date_input(
        "Date range",
        value=(today - timedelta(days=6), today),
        max_value=today,
    )
    tz_name = st.text_input(
        "Time zone",
        value="Asia/Kolkata",
        help="IANA time zone name used to display sign-in times (e.g. Asia/Kolkata, Asia/Dubai, UTC).",
    )
    app_scope = st.radio(
        "Applications",
        ["All applications", "Teams-related only"],
        help=(
            "Teams often authenticates silently through companion services (Outlook Web, SharePoint Online, "
            "Office365 Shell WCSS-Client, ...) rather than logging its own 'Microsoft Teams' entry every "
            "session, so 'All applications' is usually the better attendance signal. 'Teams-related only' "
            "matches app names containing 'Teams' or 'Skype for Business'."
        ),
    )

msal_app, token_cache = graph_auth.get_app(CLIENT_ID, TENANT_ID)
has_session = graph_auth.has_saved_session(msal_app)

btn_col, status_col = st.columns([1, 2])
with btn_col:
    fetch_clicked = st.button(
        "🔄 Refresh sign-in logs" if has_session else "🔑 Sign in & fetch sign-in logs", type="primary"
    )
with status_col:
    if has_session:
        st.caption("✅ Using your saved Microsoft sign-in — no need to log in again.")
        if st.button("Sign out / use a different account", type="secondary"):
            graph_auth.sign_out()
            st.rerun()
    else:
        st.caption("First use will show a Microsoft sign-in code — after that, sessions are saved.")

# --------------------------------------------------------------------------
# FETCH
# --------------------------------------------------------------------------
if fetch_clicked:
    identifiers = [line.strip() for line in identifiers_raw.splitlines() if line.strip()]
    identifiers = list(dict.fromkeys(identifiers))  # dedupe, keep order

    if not identifiers:
        st.warning("Enter at least one employee UPN/email above.")
        st.stop()
    if not isinstance(date_range, tuple) or len(date_range) != 2:
        st.warning("Pick a start and end date.")
        st.stop()

    start_date, end_date = date_range
    start_dt = datetime.combine(start_date, time.min)
    end_dt = datetime.combine(end_date, time.max).replace(microsecond=0)

    try:
        token = graph_auth.try_silent(msal_app, token_cache, entra_signins.GRAPH_SCOPES)
        if not token:
            with st.spinner("Starting Microsoft sign-in..."):
                flow = graph_auth.start_device_flow(msal_app, entra_signins.GRAPH_SCOPES)
            st.info(flow["message"])
            with st.spinner("Waiting for you to complete sign-in in the browser..."):
                token = graph_auth.complete_device_flow(msal_app, token_cache, flow)
    except Exception as e:
        st.error(f"Sign-in failed: {e}")
        st.stop()

    all_frames = []
    resolution_rows = []
    employees_list = []
    progress = st.progress(0.0, text="Fetching sign-in logs...")
    try:
        for i, ident in enumerate(identifiers):
            progress.progress((i) / len(identifiers), text=f"Fetching sign-in logs for {ident}...")
            user = entra_signins.resolve_user(token, ident)
            # Prefer the object ID over the UPN string: auditLogs/signIns filters are
            # case-sensitive, and the log's userPrincipalName casing can differ from
            # the directory's canonical casing (e.g. "Tushar@x.com" vs "tushar@x.com").
            query_identity = user["id"] if user["found"] else user["userPrincipalName"]
            try:
                result = entra_signins.fetch_signins_for_user(token, query_identity, start_dt, end_dt)
            except RuntimeError as e:
                st.error(
                    f"Couldn't fetch sign-ins for {ident}: {e}\n\n"
                    "This usually means the app registration is missing admin-consented `AuditLog.Read.All` "
                    "permission, the signed-in account lacks a directory role like Reports Reader/Global Reader, "
                    "or the tenant doesn't have an Azure AD Premium P1/P2 license (required for the sign-in log API)."
                )
                st.stop()
            records = result["records"]
            created_times = sorted(r.get("createdDateTime", "") for r in records if r.get("createdDateTime"))
            resolution_rows.append(
                {
                    "Entered as": ident,
                    "Resolved name": user["displayName"] if user["found"] else "(not found in directory)",
                    "Resolved UPN": user["userPrincipalName"],
                    "Queried by": "object ID" if user["found"] else "UPN (unresolved)",
                    "Sign-ins found": len(records),
                    "Pages": result["pages"],
                    "Earliest returned (UTC)": created_times[0] if created_times else "",
                    "Latest returned (UTC)": created_times[-1] if created_times else "",
                    "Filter sent to Graph": result["filter"],
                }
            )
            df = entra_signins.signins_to_dataframe(records, user["displayName"], user["userPrincipalName"], tz_name)
            all_frames.append(df)
            employees_list.append((user["displayName"], user["userPrincipalName"]))
        progress.progress(1.0, text="Done.")
    finally:
        progress.empty()

    st.session_state["signin_resolution"] = resolution_rows
    st.session_state["signin_employees"] = list(dict.fromkeys(employees_list))

    not_found = [r["Entered as"] for r in resolution_rows if r["Resolved name"] == "(not found in directory)"]
    if not_found:
        st.warning(
            "Could not resolve these as Entra users -- the app tried an exact UPN/ID match, then mail, then "
            "any alias address, and none matched. Double-check the value is a real address for this account "
            "(check the 'Resolution' table below for exactly what was queried): " + ", ".join(not_found)
        )

    combined = pd.concat(all_frames, ignore_index=True) if all_frames else pd.DataFrame()
    st.session_state["signin_raw_df"] = combined
    st.session_state["signin_query_meta"] = {
        "start": start_date.isoformat(),
        "end": end_date.isoformat(),
        "tz": tz_name,
        "app_scope": app_scope,
        "fetched_at": datetime.now().strftime("%d %b %Y, %I:%M %p"),
    }

# --------------------------------------------------------------------------
# RESULTS
# --------------------------------------------------------------------------
raw_df = st.session_state.get("signin_raw_df")
meta = st.session_state.get("signin_query_meta")
resolution_rows = st.session_state.get("signin_resolution")
employees_list = st.session_state.get("signin_employees", [])


def _style_pa(val):
    if val == "P":
        return "background-color:#d9f2e3;color:#146c3a;font-weight:600;text-align:center;"
    if val == "A":
        return "background-color:#fbdada;color:#a02323;font-weight:600;text-align:center;"
    return "text-align:center;"

if raw_df is not None:
    st.divider()
    st.caption(f"Last fetched {meta['fetched_at']} · {meta['start']} to {meta['end']} · times shown in {meta['tz']}")

    if resolution_rows:
        with st.expander("Resolution (what each input actually matched)", expanded=raw_df.empty):
            st.dataframe(pd.DataFrame(resolution_rows), use_container_width=True, hide_index=True)

    if raw_df.empty:
        st.info("No sign-in records found for the selected employees and date range — try widening the date range.")
    else:
        apps_seen = sorted(raw_df["App"].dropna().unique().tolist())
        st.caption(f"Apps seen in this range: {', '.join(apps_seen)}")

        if app_scope == "Teams-related only":
            scoped_df = raw_df[entra_signins.teams_related_mask(raw_df)]
        else:
            scoped_df = raw_df

        if scoped_df.empty:
            st.warning(
                "No rows matched the 'Teams-related only' filter, but sign-ins from other apps were found "
                "(see 'Apps seen' above) — switch to 'All applications' to include them."
            )
        else:
            summary_df = entra_signins.build_daily_summary(scoped_df)
            start_d, end_d = date.fromisoformat(meta["start"]), date.fromisoformat(meta["end"])
            pa_df = entra_signins.build_pa_grid(scoped_df, employees_list, start_d, end_d)

            view_mode = st.radio(
                "Table view",
                ["First/last sign-in per day", "Day-by-day P/A grid"],
                horizontal=True,
                label_visibility="collapsed",
            )

            if view_mode == "First/last sign-in per day":
                st.subheader("Daily attendance summary")
                st.dataframe(summary_df, use_container_width=True, height=min(500, 45 + 35 * len(summary_df)))
            else:
                st.subheader("Day-by-day attendance (P = signed in, A = no sign-in)")
                day_cols = [c for c in pa_df.columns if c not in ("Employee", "UPN")]
                styled_pa = pa_df.style.map(_style_pa, subset=day_cols)
                st.dataframe(styled_pa, use_container_width=True, height=min(500, 45 + 35 * len(pa_df)))

            with st.expander(f"Raw sign-in log ({len(scoped_df)} events)"):
                st.dataframe(
                    scoped_df.drop(columns=["DateTime"]).sort_values(
                        ["Employee", "Date", "Time"], ascending=[True, True, False]
                    ),
                    use_container_width=True,
                    height=min(500, 45 + 35 * len(scoped_df)),
                )

            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                summary_df.to_excel(writer, sheet_name="Daily Summary", index=False)
                pa_df.to_excel(writer, sheet_name="P-A Grid", index=False)
                scoped_df.drop(columns=["DateTime"]).to_excel(writer, sheet_name="Raw Sign-ins", index=False)
            buf.seek(0)

            st.download_button(
                "Download as Excel",
                data=buf.getvalue(),
                file_name=f"Signin_Tracker_{meta['start']}_to_{meta['end']}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )
else:
    st.info("Enter employee UPNs/emails and a date range above, then click Sign in & fetch to pull sign-in logs.")
