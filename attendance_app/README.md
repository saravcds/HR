# CDS Weekly Attendance Report App

A Streamlit app for HR to upload the weekly attendance export file and view
a clean, professional weekly attendance grid (Employee Name + Present/Absent
per day), with a one-click Excel export.

## Files in this project

```
attendance_app/
├── app.py                          # the Streamlit application (weekly report)
├── pages/
│   └── 2_Signin_Tracker.py         # Teams sign-in / attendance tracker page
├── sharepoint_sync.py              # Leave/WFH SharePoint fetch + parsing
├── greythr_sync.py                 # GreytHR swipe push
├── entra_signins.py                # Entra ID sign-in log lookup (Graph API)
├── requirements.txt                # Python dependencies
├── .streamlit/
│   └── secrets.toml.example        # copy to secrets.toml and fill in
└── assets/
    └── logo.png                    # company logo shown in the app header
```

## 1. Setup in VS Code

1. Open VS Code.
2. `File > Open Folder…` and select this `attendance_app` folder
   (or copy these files into your own project folder).
3. Open the built-in terminal: `Terminal > New Terminal`.
4. Create and activate a virtual environment (recommended):

   **Windows**
   ```
   python -m venv venv
   venv\Scripts\activate
   ```

   **Mac / Linux**
   ```
   python3 -m venv venv
   source venv/bin/activate
   ```

5. Install the dependencies:
   ```
   pip install -r requirements.txt
   ```

## 2. Run the app

From the same terminal, inside the project folder:
```
streamlit run app.py
```
This opens the app in your browser automatically (usually
`http://localhost:8501`). If it doesn't open automatically, click the
"Local URL" link shown in the terminal.

## 3. Use the app

1. Click **"Upload the weekly attendance file"** and choose the weekly
   `.xls`/`.xlsx` export (e.g. `Attendance_Report_29-06-2026_to_05-07-2026.xls`).
2. The app automatically reads the report period, company name, and every
   employee's daily status, and displays:
   - A header showing the company and the week date range (e.g. "Week of
     Jun 29 2026 to Jul 05 2026")
   - Summary counts (employees, departments, present/absent marks)
   - A table with Employee Name, Employee Code, Department, and one column
     per day, color-coded:
     - Green = Present (P)
     - Red = Absent (A)
     - Grey = Week Off (WO)
     - Yellow = Week Off but worked (WOP)
     - Purple = Work From Home (WFH), from the SharePoint sync
     - Blue = Leave (EL/SL/RH/...), from the SharePoint sync
   - Optional filters by department, employee name, or status (Present /
     Absent / WFH / Leave) in the "Filters" section
3. Click **"🔄 Sync Leave & WFH from SharePoint"** to pull in that week's
   Leave Tracker and WFH Monthly Intimation data from SharePoint and overlay
   it onto the grid — leave days show the leave type (EL/SL/RH/...) in blue,
   WFH days show "WFH" in purple. See **SharePoint sync setup** below before
   using this the first time.
4. Click **"📤 Preview push to GreytHR"** to build in/out swipe records from
   this week's InTime/OutTime data and preview them before anything is sent.
   Review the preview table, then click **"✅ Confirm & push to GreytHR"** to
   actually send them. See **GreytHR push setup** below before using this the
   first time — this writes directly to GreytHR's attendance records, so the
   preview step is there to double-check before it happens.
5. Click **"Download report as Excel"** to save a formatted `.xlsx` copy of
   the (filtered) report to your computer.

## SharePoint sync setup (one-time)

The Sync button reads `Leave Tracker.xlsx` and
`WFH_Monthly_Intimation_Tracker.xlsx` from the `AttendanceLeaves` SharePoint
site, using your own Microsoft 365 sign-in (a device-code login prompt
appears each time you click Sync — no password is stored anywhere).

This requires a lightweight Azure AD app registration (no client secret):

1. Go to [entra.microsoft.com](https://entra.microsoft.com) → **App
   registrations** → **New registration**. Name it anything (e.g.
   `Attendance App`), leave the redirect URI blank, and register.
2. Under **Authentication**, enable **"Allow public client flows"** → Yes →
   Save.
3. Under **API permissions**, add **Microsoft Graph → Delegated →
   Sites.Read.All** and **Files.Read.All**. If your tenant requires admin
   consent for these, an admin needs to click **"Grant admin consent"** once.
4. Copy the **Application (client) ID** and **Directory (tenant) ID** from
   the app's Overview page.
5. In the project folder, copy `.streamlit/secrets.toml.example` to
   `.streamlit/secrets.toml` and paste in those two IDs:
   ```toml
   [sharepoint]
   client_id = "your-client-id-here"
   tenant_id = "your-tenant-id-here"
   ```
   `.streamlit/secrets.toml` is gitignored, so it stays local to your machine.

When you click **Sync**, the app will show a Microsoft sign-in code and a
link — open the link in a browser, enter the code, and sign in. Once
approved, the app fetches both files and merges them into the grid for the
currently loaded week only. The result stays applied while you filter or
re-download until you upload a different week or click Sync again.

## GreytHR push setup (one-time)

The push button converts each employee's daily InTime/OutTime (from the
uploaded attendance export) into GreytHR "swipe" records — one in-punch and
one out-punch per day worked — and posts them to GreytHR's **ASCA (Attendance
Swipe Capture API)**: `https://caridigisystems.greythr.com/v2/attendance/asca/swipes`,
door name `Door 1`. Full spec:
https://admin-help.greythr.com/admin/answers/142773372

Auth for this API isn't a bearer token — each request is signed with an RSA
private key (SHA1withRSA over the raw swipes string, base64-encoded) and sent
as three form fields: `id` (your GreytHR API key), `swipes`, and `sign`.

1. In the project folder, copy `.streamlit/secrets.toml.example` to
   `.streamlit/secrets.toml` (if you haven't already for SharePoint) and add:
   ```toml
   [greythr]
   secret_access_key = "your-greythr-api-id-here"
   private_key_pem = """
   -----BEGIN PRIVATE KEY-----
   ...paste the full .pem file GreytHR gave you...
   -----END PRIVATE KEY-----
   """
   ```
   `.streamlit/secrets.toml` is gitignored, so it stays local to your machine.
   If deploying to Streamlit Community Cloud, paste this same `[greythr]`
   block into that app's Settings → Secrets (same as the SharePoint section).
2. Employee codes in the attendance export (e.g. `CDS007`) are sent as-is as
   the GreytHR employee identifier — this assumes they already match
   GreytHR's own employee ID field.
3. Days where either InTime or OutTime is blank (absent, week off, etc.) are
   skipped automatically — only days with both a recorded in- and out-time
   generate swipes.
4. If an out-time is earlier than the in-time (an overnight shift), the
   out-punch hour is bumped past 24 on the same calendar date (e.g.
   `T25:30:00`), matching GreytHR's documented convention for that case.
5. GreytHR's own sample code treats a **200 status with an empty response
   body** as success — any non-empty body is treated as an error message.

## Teams Sign-in Tracker (Entra ID sign-in logs)

The sidebar has a second page, **Signin Tracker**, for tracking remote
employees who work only through Microsoft Teams. Give it a list of employee
UPNs/emails and a date range, and it queries Microsoft Entra ID's sign-in
logs (via Microsoft Graph) for each person, then summarizes the first and
last sign-in per day as an attendance proxy (it's not authoritative — a
Teams sign-in means the device authenticated to Microsoft 365, not that the
person worked the entire time in between).

This reuses the **same app registration** as the SharePoint sync (same
`client_id`/`tenant_id` in `secrets.toml`), but needs extra permissions and
a directory role:

1. In [entra.microsoft.com](https://entra.microsoft.com) → **App
   registrations**, open the same app used for SharePoint sync. Under **API
   permissions**, add **Microsoft Graph → Delegated → `AuditLog.Read.All`**
   and **`User.Read.All`**. An admin must click **"Grant admin consent"** —
   these are sensitive permissions and normal users can't consent to them.
2. The Microsoft account that clicks **"Sign in & fetch sign-in logs"** each
   time needs a directory role that can read *other users'* sign-in logs —
   e.g. **Reports Reader**, **Security Reader**, **Global Reader**, or an
   admin role. A plain user account can only see its own sign-ins.
3. The tenant needs an **Azure AD Premium P1 or P2** license — the
   `auditLogs/signIns` API Microsoft Graph endpoint returns an error on
   tenants without one, even if the requesting user has the right role.
4. By default sign-in logs are retained ~7–30 days depending on license, so
   pick a date range within that window.

Like the SharePoint sync, this uses a device-code sign-in (a code + link
shown in the app) — no password or token is stored by the app.

## 4. Using Claude Code inside VS Code to customize this app

Since you have Claude integrated in VS Code (the Claude Code extension):

- Open `app.py` and select any section you want changed (e.g. the color
  scheme, added columns, or extra summary metrics).
- Open the Claude Code panel/chat (usually in the VS Code sidebar or via the
  command palette: `Cmd/Ctrl+Shift+P` → "Claude Code: Open Chat").
- Describe the change in plain language, for example:
  - "Add a column showing total days present out of the week for each employee"
  - "Change the header color to our brand blue #123456"
  - "Add a chart showing attendance % by department"
- Claude will edit `app.py` directly. Save the file, and Streamlit will
  automatically reload in the browser (or press `R` in the running terminal
  / click "Rerun" in the app if it doesn't refresh automatically).

## Notes

- The parser is built for the standard "Monthly Status Report" layout
  (Department → Emp. Code/Emp. Name → Status/InTime/OutTime/Total blocks,
  with a "Days" header row defining the day columns). If your attendance
  system changes its export layout, the parsing logic in the
  `parse_attendance()` function in `app.py` may need small adjustments —
  Claude Code can help update it if you paste in a sample of the new format.
- To replace the logo, simply overwrite `assets/logo.png` with your own
  image (any standard PNG/JPG works — just keep the filename `logo.png`,
  or update the path in `app.py`).
