# GCMS Event Management & Report Portal

## Features
- Event application form with automatic approval.
- Unique Event Number: `GCMS/EVT/YYYY-YY/001`.
- Event directory and event detail page.
- Report submission linked to the Event Number.
- Upload notice, attendance and event photographs.
- Automatic DOCX report generation with feedback pie chart.
- SQLite by default; MySQL supported through `DATABASE_URL`.

## Run on Windows (PowerShell)

```powershell
cd GCMS_Event_Portal
py -m venv venv
.\venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python app.py
```

Open: http://127.0.0.1:5000

## MySQL configuration (optional)
Create a database named `gcms_events`, then set the environment variable before running:

```powershell
$env:DATABASE_URL="mysql+pymysql://root:YOUR_PASSWORD@localhost/gcms_events"
python app.py
```

## Important before college deployment
This is an MVP starter project. Before real institutional use, add authenticated accounts and role permissions (Faculty, IQAC, Principal, Admin), CSRF protection, secure upload scanning, backups, HTTPS, and an audit log. Automatic approval is enabled as requested. Keep the generated Event Number as the permanent reference for both application and report.
