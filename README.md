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
│   ├── requirements.txt, Procfile, runtime.txt   (Render/gunicorn deploy config)
│   └── data/, uploads/, outputs/   (created automatically at runtime)
├── render.yaml          one-click Render Blueprint config
└── frontend/
    ├── index.html        PUBLIC viewer — no admin code at all (see below)
    ├── admin.html         admin login + upload + refresh — not linked from index.html
    └── vendor/            self-hosted Tailwind/Chart.js/AG Grid + shared
                            app.css / app-common.js (no external CDN calls —
                            works offline / behind a corporate firewall)
```

## Who can see what

- **`/` — the public viewer.** Anyone with the link sees the dashboard,
  charts, and grid, and can download the Excel file. **No admin code of
  any kind ships on this page** — no login form, no upload form, nothing
  to discover by viewing source. It only ever calls the read-only
  `/api/dashboard-data` and `/api/download-dashboard` endpoints.
- **`/admin` — the admin panel.** A separate page with login/signup and
  the file upload + Refresh form. It's a real page (not hidden with CSS),
  it's just **not linked from `/` anywhere** — you reach it by typing/
  bookmarking the URL directly. `robots.txt` also blocks it from being
  indexed by search engines as a second layer.

So the flow is: bookmark `/admin`, log in there, upload the 5 files, hit
Generate — the confirmation screen shows you the key numbers and a
"View Live Dashboard" link. Everyone else just has `/` bookmarked and
never sees that any of this exists.

**Worth knowing:** this is "not discoverable," not "impossible to reach."
`/admin` still requires the correct username/password to do anything —
that's the real security boundary. Not linking it just means a casual
visitor never stumbles onto a login screen. If you want a harder boundary
(e.g. `/admin` unreachable from the public internet at all), that needs
network-level restriction — see the note in the deployment section below.

## Making the link reachable by other people

`app.py` binds to `0.0.0.0`, which means:

- **Same office/home network:** other people can already reach it at
  `http://<your-machine's-LAN-IP>:5000` (find your IP with `ipconfig`
  on Windows or `ifconfig`/`ip a` on Mac/Linux). Nothing else to do.
- **Anywhere on the internet:** `0.0.0.0` alone isn't enough — you need to
  either (a) deploy this to a small cloud VM (AWS/Azure/etc.) or a host like
  Render/Railway, or (b) port-forward your router to your machine and use a
  static IP or dynamic DNS name. Either way, for real multi-user traffic on
  the open internet, swap Flask's built-in dev server for a production WSGI
  server — `waitress-serve --listen=0.0.0.0:5000 app:app` on Windows, or
  `gunicorn -w 4 -b 0.0.0.0:5000 app:app` on Linux — and put it behind
  HTTPS (a reverse proxy like nginx + Let's Encrypt, or your cloud
  provider's load balancer).

## Deploying it online for free (Render)

This repo is already set up for [Render](https://render.com)'s free tier —
`Procfile`, `runtime.txt`, and `render.yaml` are all in place.

1. **Push this folder to a GitHub repo** (Render deploys from GitHub/GitLab).
2. **On Render:** New → Blueprint → pick your repo. It reads `render.yaml`
   automatically and configures everything (build command, start command,
   Python version). Or configure manually if you'd rather:
   - Root Directory: `backend`
   - Build Command: `pip install -r requirements.txt`
   - Start Command: `gunicorn app:app --bind 0.0.0.0:$PORT`
   - Plan: Free
3. Click **Deploy**. In a couple of minutes you'll get a live link like
   `https://cba-dashboard-portal.onrender.com` — that's a real, free,
   permanent URL. Share it with your team; that's the "live for everyone"
   link.
4. **Want your own domain instead** (e.g. `dashboard.yourcompany.com`)?
   Buy one from a low-markup registrar like Namecheap or Cloudflare
   (~$10–15/year — there's no such thing as a permanently free custom
   domain anymore, the old Freenom-style free-TLD services shut down in
   2024). Then in Render: your service → Settings → Custom Domain → follow
   the DNS instructions. Free to attach, even on Render's free plan.

**Two things worth knowing about the free tier:**
- **It sleeps.** After ~15 minutes with no traffic, the app spins down;
  the next visitor waits ~30–60 seconds for it to wake back up. Fine for
  an internal ops tool, not for something needing instant response 24/7.
- **Disk resets on every redeploy** (pushing new code), but *not* on
  sleep/wake — so admin accounts and the last generated dashboard survive
  normal idle periods, just not a fresh deploy. If that becomes a problem,
  Render's paid tier adds a persistent disk, or you'd migrate `users.json`/
  `state.json` to a small managed database (Render's free Postgres tier
  works well for this if you want to go that route later).

## Run it

```bash
cd backend
pip install -r requirements.txt
python app.py
```

Open **http://127.0.0.1:5000** in a browser. Flask serves the frontend
directly, so there's nothing separate to start.

## Using it

1. **Viewers:** open `/` — the dashboard, charts, and grid show whatever
   was last generated. **Download Excel** works for anyone too, no login.
2. **Admin:** open `/admin` directly (bookmark it — it's not linked from
   the public page). Click **Create Account** the first time, or **Log In**
   if you already have one. Accounts are stored locally in
   `backend/data/users.json` with hashed passwords.
3. Once logged in, upload your Dashboard file (required) and any of Risk /
   Migration / Excluded / Status (optional) → **Generate Dashboard**. This
   runs the same `process_dashboard()` pipeline your original app used.
   The confirmation screen shows the key numbers and links straight to the
   live dashboard at `/`.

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
