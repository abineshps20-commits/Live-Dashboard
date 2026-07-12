# CBA Dashboard Automation Portal

A full-stack web app that wraps your existing Excel-processing pipeline
(Risk → Migration → Excluded → Status → Billed) behind a browser dashboard:
upload the 5 source workbooks, get live KPIs/charts/a searchable data grid,
and download the generated `Dashboard_Output.xlsx`.

```
cba-portal/
├── backend/            Flask API + your existing processing modules
│   ├── app.py           ← new: the web server (auth, upload, analytics, download)
│   ├── processor.py      (cleaned up: imports moved to the top of the file)
│   ├── risk.py, migration.py, excluded.py, status.py, formatter.py,
│   │   risk_amount.py, status_amount.py, save_output.py   (unchanged logic)
│   ├── refresh_pivot.py  (unchanged — Windows + Excel only, see note below)
│   ├── desktop_app.py    (your original tkinter app, renamed so it doesn't
│   │                       clash with the new app.py; still works standalone)
│   ├── requirements.txt
│   └── data/, uploads/, outputs/   (created automatically at runtime)
└── frontend/
    ├── index.html        the dashboard UI (Tailwind + Chart.js + AG Grid)
    └── vendor/            self-hosted copies of Tailwind/Chart.js/AG Grid
                            (no external CDN calls — works offline / behind
                            a corporate firewall)
```

## Run it

```bash
cd backend
pip install -r requirements.txt
python app.py
```

Open **http://127.0.0.1:5000** in a browser. Flask serves the frontend
directly, so there's nothing separate to start.

## Using it

1. Click **Admin** (top right) → **Create Account** the first time, or
   **Log In** if you already have one. Accounts are stored locally in
   `backend/data/users.json` with hashed passwords.
2. Click **🔄 Refresh Dashboard** → choose your Dashboard file (required)
   and any of Risk / Migration / Excluded / Status (optional) → **Generate
   Dashboard**. This runs the same `process_dashboard()` pipeline your
   original app used.
3. KPIs, charts, the Top 5 Risk Accounts table, and the full data grid
   (search, sort, filter, resize, paginate, export CSV) update immediately.
4. **📥 Download Excel** downloads the generated `Dashboard_Output.xlsx`
   at any time after a refresh.

## How the analytics map to your columns

`backend/app.py` has a `COLUMN MAPPING` block near the top:

```python
COL_ACCOUNT   = 1   # A - SP AMPID (also shown as "Account Name" — swap in
                     #     a real name column here if you have one)
COL_SALES_ORG = 2   # B
COL_CA_NAME   = 8   # H
COL_STATUS    = 15  # O
COL_REMARKS   = 16  # P
COL_BASE_USD  = 17  # Q
COL_RISK_AMT  = 18  # R
```

These match what `processor.py`/`formatter.py` already write. If your real
Dashboard workbook's layout differs, adjust the numbers there — everything
downstream (KPIs, charts, grid) reads from these constants.

## Notes & things worth knowing

- **Auth is intentionally simple.** It's session-cookie + local JSON file
  storage, meant for a small internal ops team running this on a trusted
  machine/network — not a hardened multi-tenant auth system. If this needs
  to be exposed beyond a local/internal network, put it behind your
  organization's SSO / reverse proxy first.
- **`refresh_pivot.py` is not wired into the API.** It drives Excel via
  `win32com`, which only works on Windows with Excel installed — it won't
  run on Linux/macOS or a typical Linux server. There's an
  `ENABLE_PIVOT_REFRESH` flag at the top of `app.py`; flip it on only if
  you're running this on a Windows box with Excel installed.
- **The dev server is for local/internal use.** `python app.py` runs
  Flask's built-in server (`debug=True`). For anything beyond your own
  machine, run it behind a production WSGI server (e.g. `waitress` on
  Windows or `gunicorn` on Linux) and a reverse proxy.
- **Frontend has zero external dependencies.** Tailwind, Chart.js, and
  AG Grid are pre-built into `frontend/vendor/` — no CDN calls at runtime,
  so it works offline or behind a restrictive firewall.
- **Your original desktop app still works.** `backend/desktop_app.py` is
  untouched (just renamed) — run `python desktop_app.py` if you ever want
  the original tkinter GUI instead of the web version.

## What I built vs. left for later

Built (Phase 1 from your spec): file upload, 5 KPI cards, all 6 charts,
Top 5 Risk Accounts table, full AG Grid data table with search/sort/filter/
pagination/CSV export, Refresh + Download, admin login/signup.

Not built (your Phase 2/5): the cross-chart filter panel (Sales Org / CA
Name / Status / Risk / Migration) and click-to-drill-down from a chart into
its underlying accounts. The backend already returns per-account data in
`grid.rows`, so both are straightforward to add on top of this once Phase 1
is confirmed to match your real data — happy to build those next.
