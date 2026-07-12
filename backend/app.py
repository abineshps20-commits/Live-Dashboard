"""
CBA Dashboard Automation Portal - Backend API
===============================================

Flask backend that wraps the existing processing pipeline
(processor.py / risk.py / migration.py / excluded.py / status.py /
formatter.py) behind a small HTTP API, and serves the frontend
(../frontend) as static files.

Access model:
    - Viewing the dashboard, and downloading the generated Excel file,
      is PUBLIC — no login needed. Anyone with the link sees whatever
      the admin last generated.
    - Running Refresh Dashboard (uploading files + re-processing) is
      the only thing gated behind admin login.
    That's what makes "one admin uploads, everyone else just watches
    the link" work.

Run locally:

    pip install -r requirements.txt
    python app.py

Then open http://127.0.0.1:5000 yourself, or http://<your-machine's-LAN-IP>:5000
from any other device on the same network (see README.md for details on
making this reachable beyond your own machine).

NOTE on refresh_pivot.py:
    That module drives Excel via win32com and only works on Windows
    with Excel installed. It is NOT wired into the API by default
    (ENABLE_PIVOT_REFRESH = False below) since it can't run on most
    servers / non-Windows machines. Flip the flag on if you deploy
    this on a Windows box with Excel installed and need pivot tables
    in the source workbook refreshed before processing.
"""

import os
import json
import uuid
import functools
from datetime import datetime, date, time

from flask import (
    Flask,
    request,
    jsonify,
    session,
    send_file,
    send_from_directory,
)
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from openpyxl.utils import get_column_letter

from processor import process_dashboard

# refresh_excel_pivots is only usable on Windows + Excel; imported lazily
# inside the (disabled-by-default) code path below so the app still runs
# fine on Linux/macOS without pywin32 installed.
ENABLE_PIVOT_REFRESH = False


# =====================================================================
# COLUMN MAPPING
# ---------------------------------------------------------------------
# These match the columns already used by processor.py / formatter.py.
# Adjust here if your Dashboard workbook's layout differs.
# =====================================================================

COL_ACCOUNT = 1     # A - SP AMPID (also used as "Account Name" below -
                     #     swap in a real account-name column if you have one)
COL_SALES_ORG = 2   # B
COL_CA_NAME = 8     # H
COL_STATUS = 15     # O
COL_REMARKS = 16    # P
COL_BASE_USD = 17   # Q - "Base in USD"
COL_RISK_AMT = 18   # R - "Risk Amount"

MIGRATION_STATUS_BUCKETS = [
    "Migrated to CBA",
    "Migration In-progress",
    "Risk",
    "Excluded",
    "WIP",
    "Billed",
]

FALLBACK_HEADERS = {
    COL_STATUS: "Status",
    COL_REMARKS: "Remarks",
    COL_BASE_USD: "Base in USD",
    COL_RISK_AMT: "Risk Amount",
}


# =====================================================================
# APP SETUP
# =====================================================================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
OUTPUT_DIR = os.path.join(BASE_DIR, "outputs")
FRONTEND_DIR = os.path.join(os.path.dirname(BASE_DIR), "frontend")

USERS_FILE = os.path.join(DATA_DIR, "users.json")
STATE_FILE = os.path.join(DATA_DIR, "state.json")
SECRET_FILE = os.path.join(DATA_DIR, "secret.key")

for d in (DATA_DIR, UPLOAD_DIR, OUTPUT_DIR):
    os.makedirs(d, exist_ok=True)


def get_or_create_secret():
    if os.path.exists(SECRET_FILE):
        with open(SECRET_FILE, "r") as f:
            return f.read().strip()
    secret = uuid.uuid4().hex + uuid.uuid4().hex
    with open(SECRET_FILE, "w") as f:
        f.write(secret)
    return secret


app = Flask(__name__, static_folder=None)
app.secret_key = get_or_create_secret()
app.config["MAX_CONTENT_LENGTH"] = 64 * 1024 * 1024  # 64 MB uploads


# =====================================================================
# SIMPLE JSON-FILE PERSISTENCE (users + last-run state)
# =====================================================================

def load_json(path, default):
    if not os.path.exists(path):
        return default
    try:
        with open(path, "r") as f:
            return json.load(f)
    except (json.JSONDecodeError, OSError):
        return default


def save_json(path, data):
    with open(path, "w") as f:
        json.dump(data, f, indent=2, default=str)


def load_users():
    return load_json(USERS_FILE, {})


def save_users(users):
    save_json(USERS_FILE, users)


def load_state():
    return load_json(STATE_FILE, {
        "last_refresh": None,
        "output_file": None,
        "output_filename": None,
        "analytics": None,
        "logs": [],
    })


def save_state(state):
    save_json(STATE_FILE, state)


# =====================================================================
# AUTH HELPERS
# =====================================================================

def require_login(view):
    @functools.wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("user"):
            return jsonify({"error": "Not authenticated"}), 401
        return view(*args, **kwargs)
    return wrapped


@app.post("/api/auth/signup")
def signup():
    payload = request.get_json(silent=True) or {}
    username = (payload.get("username") or "").strip()
    password = payload.get("password") or ""

    if not username or not password:
        return jsonify({"error": "Username and password are required"}), 400
    if len(password) < 6:
        return jsonify({"error": "Password must be at least 6 characters"}), 400

    users = load_users()
    if username.lower() in users:
        return jsonify({"error": "That username is already taken"}), 409

    users[username.lower()] = {
        "username": username,
        "password_hash": generate_password_hash(password),
        "created_at": datetime.utcnow().isoformat(),
    }
    save_users(users)

    session["user"] = username
    return jsonify({"username": username})


@app.post("/api/auth/login")
def login():
    payload = request.get_json(silent=True) or {}
    username = (payload.get("username") or "").strip()
    password = payload.get("password") or ""

    users = load_users()
    record = users.get(username.lower())

    if not record or not check_password_hash(record["password_hash"], password):
        return jsonify({"error": "Invalid username or password"}), 401

    session["user"] = record["username"]
    return jsonify({"username": record["username"]})


@app.post("/api/auth/logout")
def logout():
    session.clear()
    return jsonify({"ok": True})


@app.get("/api/auth/status")
def auth_status():
    user = session.get("user")
    return jsonify({"authenticated": bool(user), "username": user})


# =====================================================================
# ANALYTICS
# =====================================================================

def to_number(value):
    try:
        if value is None or value == "":
            return 0.0
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def json_safe_cell(value):
    """openpyxl hands back native Python datetime/date/time objects for any
    date-formatted cell. Those aren't JSON-serializable — convert them to
    ISO-8601 strings here, once, at the point we read the cell, so nothing
    downstream (the API response, the persisted state.json, the grid) ever
    has to deal with a raw datetime object again."""
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    return value


def build_analytics(ws):
    max_row = ws.max_row
    max_col = max(ws.max_column, COL_RISK_AMT)

    # ---- headers for the grid --------------------------------------
    headers = []
    for col in range(1, max_col + 1):
        raw = ws.cell(row=1, column=col).value
        header = raw if raw not in (None, "") else FALLBACK_HEADERS.get(
            col, get_column_letter(col)
        )
        headers.append(str(header))

    rows = []
    total_unbilled = 0.0
    risk_total = 0.0
    active_accounts = 0
    migrated_count = 0

    migration_counts = {k: 0 for k in MIGRATION_STATUS_BUCKETS}
    migration_counts["Other"] = 0

    wip_by_org = {}
    wip_by_ca = {}
    risk_by_org = {}
    risk_by_ca = {}
    risk_accounts = []

    for r in range(2, max_row + 1):
        account = json_safe_cell(ws.cell(row=r, column=COL_ACCOUNT).value)
        if account is None or str(account).strip() == "":
            continue

        sales_org = json_safe_cell(ws.cell(row=r, column=COL_SALES_ORG).value) or "Unassigned"
        ca_name = json_safe_cell(ws.cell(row=r, column=COL_CA_NAME).value) or "Unassigned"
        status = str(json_safe_cell(ws.cell(row=r, column=COL_STATUS).value) or "").strip()
        base_usd = to_number(ws.cell(row=r, column=COL_BASE_USD).value)
        risk_amt = to_number(ws.cell(row=r, column=COL_RISK_AMT).value)

        # grid row
        row_record = {}
        for col in range(1, max_col + 1):
            row_record[headers[col - 1]] = json_safe_cell(ws.cell(row=r, column=col).value)
        rows.append(row_record)

        # KPIs
        total_unbilled += base_usd
        risk_total += risk_amt
        if status == "Migrated to CBA":
            migrated_count += 1
        else:
            active_accounts += 1

        # migration status chart
        if status in migration_counts:
            migration_counts[status] += 1
        elif status:
            migration_counts["Other"] += 1

        # WIP analytics
        if status == "WIP":
            wip_by_org[sales_org] = wip_by_org.get(sales_org, 0.0) + base_usd
            wip_by_ca[ca_name] = wip_by_ca.get(ca_name, 0.0) + base_usd

        # Risk analytics
        if status == "Risk":
            risk_by_org[sales_org] = risk_by_org.get(sales_org, 0.0) + risk_amt
            risk_by_ca[ca_name] = risk_by_ca.get(ca_name, 0.0) + risk_amt
            risk_accounts.append({
                "account_name": account,
                "sales_org": sales_org,
                "ca_name": ca_name,
                "risk_amount": risk_amt,
            })

    risk_accounts.sort(key=lambda x: x["risk_amount"], reverse=True)

    def sorted_pairs(d, top=None):
        items = sorted(d.items(), key=lambda kv: kv[1], reverse=True)
        if top:
            items = items[:top]
        return {"labels": [k for k, _ in items], "values": [v for _, v in items]}

    current_unbilled = total_unbilled - risk_total

    return {
        "kpis": {
            "total_unbilled": round(total_unbilled, 2),
            "current_unbilled": round(current_unbilled, 2),
            "risk": round(risk_total, 2),
            "active_accounts": active_accounts,
            "migrated_to_cba": migrated_count,
        },
        "charts": {
            "unbilled_vs_risk": {
                "labels": ["Current Unbilled", "Risk"],
                "values": [round(current_unbilled, 2), round(risk_total, 2)],
            },
            "migration_status": {
                "labels": list(migration_counts.keys()),
                "values": list(migration_counts.values()),
            },
            "wip_by_sales_org": sorted_pairs(wip_by_org, top=10),
            "wip_by_ca_name": sorted_pairs(wip_by_ca, top=10),
            "risk_by_sales_org": sorted_pairs(risk_by_org, top=10),
            "risk_by_ca_name": sorted_pairs(risk_by_ca, top=10),
        },
        "top_risk_accounts": risk_accounts[:5],
        "grid": {
            "columns": headers,
            "rows": rows,
        },
    }


# =====================================================================
# CORE API: refresh + download
# =====================================================================

ALLOWED_EXT = {".xlsx"}


def save_upload(file_storage, tag):
    if not file_storage or file_storage.filename == "":
        return None

    filename = secure_filename(file_storage.filename)
    ext = os.path.splitext(filename)[1].lower()
    if ext not in ALLOWED_EXT:
        raise ValueError(f"{tag} file must be an .xlsx file")

    unique_name = f"{tag}_{uuid.uuid4().hex}{ext}"
    path = os.path.join(UPLOAD_DIR, unique_name)
    file_storage.save(path)
    return path


@app.post("/api/refresh-dashboard")
@require_login
def refresh_dashboard():
    logs = []
    uploaded_paths = []  # tracked so the `finally` block below can clean them up

    def log_callback(message):
        logs.append(message)

    try:
        dashboard_file = request.files.get("dashboard")
        if not dashboard_file or dashboard_file.filename == "":
            return jsonify({"error": "Dashboard file is mandatory."}), 400

        dashboard_path = save_upload(dashboard_file, "dashboard")
        risk_path = save_upload(request.files.get("risk"), "risk")
        migration_path = save_upload(request.files.get("migration"), "migration")
        excluded_path = save_upload(request.files.get("excluded"), "excluded")
        status_path = save_upload(request.files.get("status"), "status")

        uploaded_paths = [
            p for p in (dashboard_path, risk_path, migration_path, excluded_path, status_path)
            if p
        ]

        workbook = process_dashboard(
            dashboard_path=dashboard_path,
            risk_path=risk_path or "",
            migration_path=migration_path or "",
            excluded_path=excluded_path or "",
            status_path=status_path or "",
            progress_callback=None,
            log_callback=log_callback,
            cancel_check=None,
        )

        if ENABLE_PIVOT_REFRESH:
            from refresh_pivot import refresh_excel_pivots  # Windows + Excel only
            refresh_excel_pivots(dashboard_path)

        output_filename = "Dashboard_Output.xlsx"
        output_path = os.path.join(OUTPUT_DIR, output_filename)
        workbook.save(output_path)

        ws = workbook.active
        analytics = build_analytics(ws)

        now_iso = datetime.utcnow().isoformat() + "Z"
        state = load_state()
        state["last_refresh"] = now_iso
        state["output_file"] = output_path
        state["output_filename"] = output_filename
        state["analytics"] = analytics
        state["logs"] = logs
        save_state(state)

        return jsonify({
            "ok": True,
            "last_refresh": now_iso,
            "logs": logs,
            **analytics,
        })

    except ValueError as ve:
        return jsonify({"error": str(ve), "logs": logs}), 400
    except Exception as ex:  # noqa: BLE001
        return jsonify({"error": str(ex), "logs": logs}), 500
    finally:
        # ---- AUTO-DELETE UPLOADED INPUT FILES -------------------------
        # The 5 uploaded files (Dashboard/Risk/Migration/Excluded/Status)
        # are only needed for this one processing run. The result is
        # already saved separately to OUTPUT_DIR above, so there's no
        # reason to keep the raw uploads around — without this, every
        # refresh leaves 5 more files in backend/uploads/ forever since
        # save_upload() gives each one a unique UUID filename.
        # Runs on success AND on failure, so a failed upload doesn't
        # leave orphaned files behind either.
        for path in uploaded_paths:
            try:
                os.remove(path)
            except OSError:
                pass


@app.get("/api/download-dashboard")
def download_dashboard():
    """Public — anyone with the link can download the latest generated file,
    same as anyone can view it on the dashboard. Only *generating* a new one
    (POST /api/refresh-dashboard) requires an admin login."""
    state = load_state()
    output_file = state.get("output_file")

    if not output_file or not os.path.exists(output_file):
        return jsonify({"error": "No dashboard has been generated yet."}), 404

    return send_file(
        output_file,
        as_attachment=True,
        download_name=state.get("output_filename", "Dashboard_Output.xlsx"),
    )


@app.get("/api/dashboard-data")
def dashboard_data():
    """Public — this is what makes the dashboard 'live' for every visitor.
    Whoever last ran Refresh Dashboard (admin-only) generated this; everyone
    else just reads it, no login required."""
    state = load_state()
    if not state.get("analytics"):
        return jsonify({"has_data": False, "last_refresh": None})

    return jsonify({
        "has_data": True,
        "last_refresh": state.get("last_refresh"),
        "logs": state.get("logs", []),
        **state["analytics"],
    })


# =====================================================================
# STATIC FRONTEND
# =====================================================================

@app.get("/")
def index():
    return send_from_directory(FRONTEND_DIR, "index.html")


@app.get("/admin")
def admin_page():
    """Not linked from anywhere on the public page — reach it directly by
    URL. Bookmark it; don't share it with regular viewers."""
    return send_from_directory(FRONTEND_DIR, "admin.html")


@app.get("/robots.txt")
def robots():
    return (
        "User-agent: *\nDisallow: /admin\n",
        200,
        {"Content-Type": "text/plain"},
    )


@app.get("/<path:filename>")
def frontend_assets(filename):
    return send_from_directory(FRONTEND_DIR, filename)


if __name__ == "__main__":
    # host="0.0.0.0" makes this reachable from other machines on your network
    # (not just this one) — that's what makes the link "live for other users".
    # debug=False here on purpose: Werkzeug's debugger lets anyone who can
    # reach it run arbitrary code, which is fine on 127.0.0.1 only. Flip
    # debug=True back on only while developing on localhost.
    #
    # For real multi-user use, don't run this dev server directly — put it
    # behind a production WSGI server (waitress on Windows, gunicorn on
    # Linux) so it can handle concurrent requests properly. See README.md.
    app.run(host="0.0.0.0", port=5000, debug=False)
