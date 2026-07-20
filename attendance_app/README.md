# CDS Weekly Attendance Report App

A Streamlit app for HR to upload the weekly attendance export file and view
a clean, professional weekly attendance grid (Employee Name + Present/Absent
per day), with a one-click Excel export.

## Files in this project

```
attendance_app/
├── app.py              # the Streamlit application
├── requirements.txt    # Python dependencies
└── assets/
    └── logo.png         # company logo shown in the app header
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
   - Optional filters by department or employee name (in the "Filters" section)
3. Click **"Download report as Excel"** to save a formatted `.xlsx` copy of
   the (filtered) report to your computer.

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
