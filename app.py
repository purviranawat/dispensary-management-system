from flask import Flask, jsonify, request, render_template, session, redirect, url_for, send_file
from openpyxl import Workbook, load_workbook
from datetime import datetime
from functools import wraps
import os
import sqlite3
import threading
import io
from dotenv import load_dotenv

# Load local configuration from .env (never commit that file).
load_dotenv()

app = Flask(__name__)

# Credentials and session signing key are supplied through environment
# variables. Keep the real values in your local .env file; never commit it.
EDITOR_USERNAME = os.environ.get("EDITOR_USERNAME")
EDITOR_PASSWORD = os.environ.get("EDITOR_PASSWORD")
VIEWER_USERNAME = os.environ.get("VIEWER_USERNAME")
VIEWER_PASSWORD = os.environ.get("VIEWER_PASSWORD")

app.secret_key = os.environ.get("FLASK_SECRET_KEY")
if not app.secret_key:
    raise RuntimeError("FLASK_SECRET_KEY is not configured. Create a local .env file; see .env.example.")
if not all([EDITOR_USERNAME, EDITOR_PASSWORD, VIEWER_USERNAME, VIEWER_PASSWORD]):
    raise RuntimeError("Login credentials are not configured. Set all EDITOR_* and VIEWER_* values in .env.")

BASE_DIR = os.path.dirname(__file__)
DB_PATH = os.path.join(BASE_DIR, "dispensary.db")

# Old Excel file — no longer the live data source, but if it exists the
# first time the app runs (and the new database is empty), its data is
# imported into SQLite once. After that it is only used as an export target.
LEGACY_EXCEL_PATH = os.path.join(BASE_DIR, "dispensary.xlsx")

LOG_SHEET = "IssueLog"
STOCK_SHEET = "Stock"

LOG_HEADERS = ["ID", "Date", "EmpID", "Employee", "Medicine", "Qty", "IssuedBy", "CreatedAt"]
STOCK_HEADERS = ["ID", "Medicine", "Category", "Qty", "Threshold", "Unit", "LastUpdated"]

db_lock = threading.Lock()


# ============================================================
# DATABASE (SQLite)
# ============================================================

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def init_db():
    with db_lock:
        conn = get_db()
        conn.execute("""
            CREATE TABLE IF NOT EXISTS entries (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                date TEXT,
                emp_id TEXT,
                employee TEXT,
                medicine TEXT,
                qty REAL,
                issued_by TEXT,
                created_at TEXT
            )
        """)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS stock (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                medicine TEXT UNIQUE,
                category TEXT,
                qty REAL,
                threshold REAL,
                unit TEXT,
                last_updated TEXT
            )
        """)
        conn.commit()
        conn.close()
    migrate_from_legacy_excel_if_needed()


def migrate_from_legacy_excel_if_needed():
    """One-time import: if the database has no data yet and an old
    dispensary.xlsx exists from the previous Excel-backed version,
    copy its rows into SQLite so nothing is lost."""
    if not os.path.exists(LEGACY_EXCEL_PATH):
        return

    with db_lock:
        conn = get_db()
        entry_count = conn.execute("SELECT COUNT(*) AS c FROM entries").fetchone()["c"]
        stock_count = conn.execute("SELECT COUNT(*) AS c FROM stock").fetchone()["c"]
        if entry_count > 0 or stock_count > 0:
            conn.close()
            return  # already has data, don't overwrite

        wb = load_workbook(LEGACY_EXCEL_PATH)
        if LOG_SHEET in wb.sheetnames:
            for row in wb[LOG_SHEET].iter_rows(min_row=2, values_only=True):
                if row is None or all(v is None for v in row):
                    continue
                vals = list(row) + [None] * (len(LOG_HEADERS) - len(row))
                _, date, emp_id, employee, medicine, qty, issued_by, created_at = vals[:8]
                conn.execute(
                    "INSERT INTO entries (date, emp_id, employee, medicine, qty, issued_by, created_at) "
                    "VALUES (?, ?, ?, ?, ?, ?, ?)",
                    (date, emp_id, employee, medicine, qty, issued_by, created_at),
                )
        if STOCK_SHEET in wb.sheetnames:
            for row in wb[STOCK_SHEET].iter_rows(min_row=2, values_only=True):
                if row is None or all(v is None for v in row):
                    continue
                vals = list(row) + [None] * (len(STOCK_HEADERS) - len(row))
                _, medicine, category, qty, threshold, unit, last_updated = vals[:7]
                conn.execute(
                    "INSERT INTO stock (medicine, category, qty, threshold, unit, last_updated) "
                    "VALUES (?, ?, ?, ?, ?, ?)",
                    (medicine, category, qty, threshold, unit, last_updated),
                )
        conn.commit()
        conn.close()


def entry_to_dict(row):
    return {
        "ID": row["id"],
        "Date": row["date"],
        "EmpID": row["emp_id"],
        "Employee": row["employee"],
        "Medicine": row["medicine"],
        "Qty": row["qty"],
        "IssuedBy": row["issued_by"],
        "CreatedAt": row["created_at"],
    }


def stock_to_dict(row):
    return {
        "ID": row["id"],
        "Medicine": row["medicine"],
        "Category": row["category"],
        "Qty": row["qty"],
        "Threshold": row["threshold"],
        "Unit": row["unit"],
        "LastUpdated": row["last_updated"],
    }


def load_data():
    conn = get_db()
    entries = [entry_to_dict(r) for r in conn.execute("SELECT * FROM entries ORDER BY id")]
    stock = [stock_to_dict(r) for r in conn.execute("SELECT * FROM stock ORDER BY id")]
    conn.close()
    return entries, stock


# ============================================================
# AUTH
# ============================================================

def login_required(f):
    """Decorator: redirect to /login if not logged in (for page routes),
    or return 401 JSON (for API routes)."""
    @wraps(f)
    def wrapped(*args, **kwargs):
        if not session.get("logged_in"):
            if request.path.startswith("/api/"):
                return jsonify({"error": "Not logged in"}), 401
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return wrapped


def editor_required(f):
    """Decorator: blocks write actions (add/edit/delete) for the
    read-only viewer role. Must be used together with login_required."""
    @wraps(f)
    def wrapped(*args, **kwargs):
        if session.get("role") != "editor":
            return jsonify({"error": "Read-only account — this action is not allowed"}), 403
        return f(*args, **kwargs)
    return wrapped


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "GET":
        if session.get("logged_in"):
            return redirect(url_for("index"))
        return render_template("login.html", error=None)

    username = (request.form.get("username") or "").strip()
    password = request.form.get("password") or ""

    if username == EDITOR_USERNAME and password == EDITOR_PASSWORD:
        session["logged_in"] = True
        session["role"] = "editor"
        session["username"] = EDITOR_USERNAME
        return redirect(url_for("index"))

    if username == VIEWER_USERNAME and password == VIEWER_PASSWORD:
        session["logged_in"] = True
        session["role"] = "viewer"
        session["username"] = VIEWER_USERNAME
        return redirect(url_for("index"))

    return render_template("login.html", error="Incorrect username or password.")


@app.route("/logout")
def logout():
    session.pop("logged_in", None)
    session.pop("role", None)
    session.pop("username", None)
    return redirect(url_for("login"))


@app.route("/api/whoami")
@login_required
def whoami():
    return jsonify({
        "role": session.get("role", "viewer"),
        "username": session.get("username", "viewer"),
    })


@app.route("/")
@login_required
def index():
    return render_template("index.html")


# ============================================================
# DATA API
# ============================================================

@app.route("/api/data", methods=["GET"])
@login_required
def get_data():
    entries, stock = load_data()
    return jsonify({"entries": entries, "stock": stock})


@app.route("/api/entries", methods=["POST"])
@login_required
@editor_required
def add_entry():
    data = request.get_json(force=True)
    emp_id = (data.get("empId") or "").strip()
    employee = (data.get("employee") or "").strip()
    med = (data.get("med") or "").strip()
    qty = data.get("qty")
    date = (data.get("date") or "").strip() or datetime.now().strftime("%Y-%m-%d")
    issued_by = (data.get("issuedBy") or "").strip()

    if not employee or not med or not isinstance(qty, (int, float)) or qty <= 0:
        return jsonify({"error": "employee, med and a positive qty are required"}), 400

    with db_lock:
        conn = get_db()
        created_at = datetime.now().isoformat(timespec="seconds")
        conn.execute(
            "INSERT INTO entries (date, emp_id, employee, medicine, qty, issued_by, created_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?)",
            (date, emp_id, employee, med, qty, issued_by, created_at),
        )

        stock_row = conn.execute("SELECT * FROM stock WHERE medicine = ?", (med,)).fetchone()
        if stock_row is not None and isinstance(stock_row["qty"], (int, float)):
            new_qty = max(0, stock_row["qty"] - qty)
            conn.execute(
                "UPDATE stock SET qty = ?, last_updated = ? WHERE id = ?",
                (new_qty, datetime.now().strftime("%Y-%m-%d"), stock_row["id"]),
            )

        conn.commit()
        conn.close()

    entries, stock = load_data()
    return jsonify({"entries": entries, "stock": stock}), 201


@app.route("/api/entries/<int:entry_id>", methods=["PUT"])
@login_required
@editor_required
def update_entry(entry_id):
    data = request.get_json(force=True)
    with db_lock:
        conn = get_db()
        row = conn.execute("SELECT * FROM entries WHERE id = ?", (entry_id,)).fetchone()
        if row is None:
            conn.close()
            return jsonify({"error": "entry not found"}), 404

        old_qty = row["qty"]
        old_med = row["medicine"]

        field_map = {
            "date": "date",
            "empId": "emp_id",
            "employee": "employee",
            "med": "medicine",
            "qty": "qty",
            "issuedBy": "issued_by",
        }
        updates = {}
        new_qty = old_qty
        new_med = old_med
        for key, col_name in field_map.items():
            if key in data:
                updates[col_name] = data[key]
                if key == "qty":
                    new_qty = data[key]
                if key == "med":
                    new_med = data[key]

        if updates:
            set_clause = ", ".join(f"{col} = ?" for col in updates)
            conn.execute(f"UPDATE entries SET {set_clause} WHERE id = ?",
                         (*updates.values(), entry_id))

        # Adjust stock if qty or medicine changed
        if (new_qty != old_qty) or (new_med != old_med):
            if old_med:
                old_stock = conn.execute("SELECT * FROM stock WHERE medicine = ?", (old_med,)).fetchone()
                if old_stock is not None and isinstance(old_stock["qty"], (int, float)) and isinstance(old_qty, (int, float)):
                    conn.execute("UPDATE stock SET qty = ? WHERE id = ?",
                                 (old_stock["qty"] + old_qty, old_stock["id"]))

            if new_med:
                new_stock = conn.execute("SELECT * FROM stock WHERE medicine = ?", (new_med,)).fetchone()
                if new_stock is not None and isinstance(new_stock["qty"], (int, float)) and isinstance(new_qty, (int, float)):
                    conn.execute("UPDATE stock SET qty = ? WHERE id = ?",
                                 (max(0, new_stock["qty"] - new_qty), new_stock["id"]))

        conn.commit()
        conn.close()

    entries, stock = load_data()
    return jsonify({"entries": entries, "stock": stock})


@app.route("/api/entries/<int:entry_id>", methods=["DELETE"])
@login_required
@editor_required
def delete_entry(entry_id):
    with db_lock:
        conn = get_db()
        row = conn.execute("SELECT * FROM entries WHERE id = ?", (entry_id,)).fetchone()
        if row is None:
            conn.close()
            return jsonify({"error": "entry not found"}), 404

        med = row["medicine"]
        qty = row["qty"]

        conn.execute("DELETE FROM entries WHERE id = ?", (entry_id,))

        if med and isinstance(qty, (int, float)):
            stock_row = conn.execute("SELECT * FROM stock WHERE medicine = ?", (med,)).fetchone()
            if stock_row is not None and isinstance(stock_row["qty"], (int, float)):
                conn.execute("UPDATE stock SET qty = ? WHERE id = ?",
                             (stock_row["qty"] + qty, stock_row["id"]))

        conn.commit()
        conn.close()

    entries, stock = load_data()
    return jsonify({"entries": entries, "stock": stock})


@app.route("/api/stock", methods=["POST"])
@login_required
@editor_required
def add_stock():
    data = request.get_json(force=True)
    name = (data.get("name") or "").strip()
    category = (data.get("category") or "").strip()
    qty = data.get("qty")
    threshold = data.get("threshold", 5)
    unit = (data.get("unit") or "").strip()

    if not name or not isinstance(qty, (int, float)) or qty < 0:
        return jsonify({"error": "name and a valid qty are required"}), 400

    with db_lock:
        conn = get_db()
        existing = conn.execute(
            "SELECT id FROM stock WHERE LOWER(medicine) = LOWER(?)", (name,)
        ).fetchone()
        if existing is not None:
            conn.close()
            return jsonify({"error": "medicine already exists"}), 409

        last_updated = datetime.now().strftime("%Y-%m-%d")
        conn.execute(
            "INSERT INTO stock (medicine, category, qty, threshold, unit, last_updated) "
            "VALUES (?, ?, ?, ?, ?, ?)",
            (name, category, qty, threshold, unit, last_updated),
        )
        conn.commit()
        conn.close()

    entries, stock = load_data()
    return jsonify({"entries": entries, "stock": stock}), 201


@app.route("/api/stock/<int:stock_id>", methods=["PUT"])
@login_required
@editor_required
def update_stock(stock_id):
    data = request.get_json(force=True)
    with db_lock:
        conn = get_db()
        row = conn.execute("SELECT * FROM stock WHERE id = ?", (stock_id,)).fetchone()
        if row is None:
            conn.close()
            return jsonify({"error": "stock item not found"}), 404

        field_map = {"name": "medicine", "category": "category", "qty": "qty",
                     "threshold": "threshold", "unit": "unit"}
        updates = {}
        for key, col_name in field_map.items():
            if key in data:
                updates[col_name] = data[key]

        if updates:
            updates["last_updated"] = datetime.now().strftime("%Y-%m-%d")
            set_clause = ", ".join(f"{col} = ?" for col in updates)
            conn.execute(f"UPDATE stock SET {set_clause} WHERE id = ?",
                         (*updates.values(), stock_id))
            conn.commit()
        conn.close()

    entries, stock = load_data()
    return jsonify({"entries": entries, "stock": stock})


@app.route("/api/stock/<int:stock_id>", methods=["DELETE"])
@login_required
@editor_required
def delete_stock(stock_id):
    with db_lock:
        conn = get_db()
        row = conn.execute("SELECT id FROM stock WHERE id = ?", (stock_id,)).fetchone()
        if row is None:
            conn.close()
            return jsonify({"error": "stock item not found"}), 404

        conn.execute("DELETE FROM stock WHERE id = ?", (stock_id,))
        conn.commit()
        conn.close()

    entries, stock = load_data()
    return jsonify({"entries": entries, "stock": stock})


# ============================================================
# EXCEL EXPORT (full backup, generated fresh from SQLite on demand)
# ============================================================

@app.route("/api/export/excel", methods=["GET"])
@login_required
def export_excel():
    entries, stock = load_data()

    wb = Workbook()
    log_ws = wb.active
    log_ws.title = LOG_SHEET
    log_ws.append(LOG_HEADERS)
    for e in entries:
        log_ws.append([e[h] for h in LOG_HEADERS])

    stock_ws = wb.create_sheet(STOCK_SHEET)
    stock_ws.append(STOCK_HEADERS)
    for m in stock:
        stock_ws.append([m[h] for h in STOCK_HEADERS])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    filename = f"dispensary-backup-{datetime.now().strftime('%Y-%m-%d')}.xlsx"
    return send_file(
        buf,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=filename,
    )


if __name__ == "__main__":
    init_db()
    app.run(debug=False, port=5000)
