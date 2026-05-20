"""
Job Manager — Flask backend
Creates SQLite DB in the same directory on startup.
Handles job creation including Z: drive folder structure.
"""

import os
import sqlite3
import math
import csv
import queue
import threading
from pathlib import Path
from datetime import datetime
from flask import Flask, jsonify, render_template, request, Response, stream_with_context
from job_generators import generate_roll_tracker
from checklist_generator import generate_checklist_html
from template_manager import match_templates, copy_template_to_job, get_template_file_info, validate_btw_path
from serial_registry import allocate_serials, peek_next_start, get_registry_summary, get_upc_history

# ── Server-Sent Events — live push to all connected browsers ──────────────────
_sse_clients: list = []
_sse_lock = threading.Lock()

def sse_subscribe():
    q = queue.Queue(maxsize=20)
    with _sse_lock:
        _sse_clients.append(q)
    return q

def sse_unsubscribe(q):
    with _sse_lock:
        try: _sse_clients.remove(q)
        except ValueError: pass

def broadcast(event, data="1"):
    """Push a named event to every connected browser. Fire and forget."""
    dead = []
    with _sse_lock:
        for q in _sse_clients:
            try: q.put_nowait(f"event: {event}\ndata: {data}\n\n")
            except queue.Full: dead.append(q)
        for q in dead:
            try: _sse_clients.remove(q)
            except ValueError: pass



try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    XLSX_AVAILABLE = True
except ImportError:
    XLSX_AVAILABLE = False

# ══════════════════════════════════════════════════════════════════════════════
# EPC Generation (SGTIN-96)
# ══════════════════════════════════════════════════════════════════════════════
def _dec_to_bin(value, length):
    return bin(int(value))[2:].zfill(length)

def _bin_to_hex(binary_str):
    hex_val = hex(int(binary_str, 2))[2:].upper()
    return hex_val.zfill(len(binary_str) // 4)

def generate_epc(upc, serial_number):
    """Convert a 12-digit UPC + serial number into a 96-bit SGTIN-96 EPC hex string."""
    gs1_company_prefix    = "0" + upc[:6]
    item_reference_number = upc[6:11]
    header        = "00110000"
    filter_value  = "001"
    partition     = "101"
    gs1_binary    = _dec_to_bin(gs1_company_prefix,    24)
    item_binary   = _dec_to_bin(item_reference_number, 20)
    serial_binary = _dec_to_bin(serial_number,         38)
    epc_binary    = header + filter_value + partition + gs1_binary + item_binary + serial_binary
    return _bin_to_hex(epc_binary)


def generate_db_files(job_dir, upc, quantity, start_serial, qty_db, lpr,
                      overage_pct=0.0):
    """
    Generate encoding database file(s) in job_dir/Data/.
    Splits into multiple files if quantity > qty_db (matching existing tool behaviour).
    Returns list of generated file paths and summary info.
    """
    data_dir = os.path.join(job_dir, "Data")
    os.makedirs(data_dir, exist_ok=True)

    # Apply overage
    adjusted_qty = quantity
    if overage_pct and overage_pct > 0:
        adjusted_qty = int(round(adjusted_qty * (1 + overage_pct / 100.0)))

    num_files     = math.ceil(adjusted_qty / qty_db) if qty_db > 0 else 1
    current_serial = start_serial
    generated     = []

    for file_index in range(1, num_files + 1):
        rows_this_file = min(qty_db, adjusted_qty - (file_index - 1) * qty_db)
        if rows_this_file <= 0:
            break

        # Build rows
        records = []
        for _ in range(rows_this_file):
            epc = generate_epc(upc, current_serial)
            records.append((current_serial, upc, epc))
            current_serial += 1

        suffix = f"_DB{file_index}" if num_files > 1 else ""

        if XLSX_AVAILABLE:
            fname = f"{upc}{suffix}.xlsx"
            fpath = os.path.join(data_dir, fname)
            _write_xlsx(fpath, records, file_index, num_files)
        else:
            fname = f"{upc}{suffix}.csv"
            fpath = os.path.join(data_dir, fname)
            _write_csv(fpath, records)

        generated.append(fpath)

    ending_serial = current_serial - 1
    return {
        "files":         generated,
        "file_count":    len(generated),
        "records_total": adjusted_qty,
        "start_serial":  start_serial,
        "end_serial":    ending_serial,
        "format":        "xlsx" if XLSX_AVAILABLE else "csv",
    }


def _write_xlsx(path, records, file_index, total_files):
    """Write records to a styled XLSX file."""
    wb = Workbook()
    ws = wb.active
    ws.title = f"DB{file_index}" if total_files > 1 else "Database"

    # Header styling
    hdr_font  = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
    hdr_fill  = PatternFill("solid", fgColor="1D4ED8")   # accent blue
    hdr_align = Alignment(horizontal="center", vertical="center")
    thin      = Side(style="thin", color="CBD5E0")
    border    = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = ["Serial #", "UPC", "EPC"]
    col_widths = [14, 16, 28]

    for col_idx, (header, width) in enumerate(zip(headers, col_widths), start=1):
        cell           = ws.cell(row=1, column=col_idx, value=header)
        cell.font      = hdr_font
        cell.fill      = hdr_fill
        cell.alignment = hdr_align
        cell.border    = border
        ws.column_dimensions[cell.column_letter].width = width

    ws.row_dimensions[1].height = 20

    # Data rows — alternating row shading
    alt_fill = PatternFill("solid", fgColor="EFF6FF")
    data_font  = Font(name="Calibri", size=10)
    mono_font  = Font(name="Courier New", size=10)

    for row_idx, (serial, upc, epc) in enumerate(records, start=2):
        fill = alt_fill if row_idx % 2 == 0 else None
        for col_idx, value in enumerate([serial, upc, epc], start=1):
            cell        = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font   = mono_font if col_idx == 3 else data_font
            cell.border = border
            if fill:
                cell.fill = fill

    ws.freeze_panes = "A2"
    wb.save(path)


def _write_csv(path, records):
    """Fallback CSV writer."""
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Serial #", "UPC", "EPC"])
        writer.writerows(records)



# ── Paths (from config.ini via config.py) ─────────────────────────────────────
from config import DB_PATH, Z_DRIVE_BASE, CHECKLIST_PDF, HOST, PORT, SERIAL_REGISTRY_DIR, validate_and_prepare


# ── Label sizes ────────────────────────────────────────────────────────────────
LABEL_SIZES = [
    "0.75 x 1.755","0.91 x 1.85","1 x 0.625","1 x 1","1.25 x 6","1.26 x 0.875",
    "1.3 x 0.9","1.5 x 0.5","1.5 x 3.25","1.7 x 0.7","1.7 x 0.83","1.75 x 0.688",
    "1.75 x 0.75","1.76 x 0.71","1.76 x 0.718","1.764 x 0.718","1.764 x 0.7188",
    "1.7647 x 0.7188","1.765 x 0.718","1.77 x 0.708","1.85 x 0.91","1.85 x 1.25",
    "1.8508 x 0.9058","1.875 x 0.5","1.875 x 1.875","2 x 0.5","2 x 0.75","2 x 1",
    "2 x 2","2 x 6","2.125 x 1","2.125 x 2.125","2.126 x 1.339","2.25 x 1",
    "2.25 x 1.34","2.375 x 1.325","2.375 x 1.35","2.375 x 1.375","2.5 x 0.75",
    "2.5 x 1","2.5 x 1.5","2.5 x 1.75","2.5 x 2","2.5 x 2.5","2.7 x 0.27",
    "2.7 x 0.39","2.75 x 0.625","2.75 x 0.7","2.75 x 0.7088","2.875 x 0.5",
    "2.9 x 0.47","2.9 x 0.5","2.9 x 0.59","2.91 x 0.47","2.91 x 0.49",
    "2.913 x 0.47","2.9133 x 0.47","2.95 x 0.59","2.953 x 0.59","2.953 x 0.5905",
    "2.953 x 0.5909","2.97 x 1.73","3 x 0.625","3 x 0.7","3 x 1","3 x 1.5",
    "3 x 2","3 x 6","3.125 x 1","3.25 x 1","3.25 x 1.125","3.25 x 1.5",
    "3.35 x 1","3.5 x 1.5","3.5 x 7","3.8 x 0.5","3.8 x 0.9","3.81 x 0.5",
    "3.82 x 1.065","3.875 x 0.5","3.9 x 1","4 x 0.5","4 x 0.75","4 x 1",
    "4 x 1.1","4 x 1.25","4 x 1.375","4 x 1.5","4 x 1.75","4 x 2","4 x 3",
    "4 x 3.125","4 x 4","4 x 6","4 x 8.25","4.125 x 1.5","4.125 x 4",
    "4.25 x 2.125","4.449 x 5.236","4.6 x 0.47","4.9 x 0.6","5.4 x 1.4",
    "6 x 1.5","6 x 2","6 x 2.5",
]

# ── Customer list ──────────────────────────────────────────────────────────────
CUSTOMERS = [
    "Abetech","Active Network","All Barcodes System","All-Tag","ALS",
    "American Barcode & RFID","APC","Apogee","Arrowhead Corporation",
    "Atlas Labels & Packaging","Avalon","B&G","BarcodesInc","Barcoding",
    "Barcom","BarTrac","Bay de Noc Lure Co","Bayer - Monsanto Caribe",
    "Berne Apparell","Better Life Tech","Bevi","BGR","Big Rock Sports",
    "Bio Connect","Black Tux","Blues Hog","Boat Bling Inc","Boat Bling LLC",
    "Bruin Manufacturing","Buckley Products","Buddeez","CDO Technologies",
    "Central (MCC)","Core Pacific","Dakota Stone","Decision Point",
    "Desoto Mill","Diamond Wipes","Direct Packaging","Dyagram",
    "Dyagram (LSC Communations)","EasySoft","Ecartes",
    "Enterprise Marketing Products","Expert Gardener","Fabry Industries",
    "Fas Pak","First Label","Forestry Systems","Fortis Solutions Group",
    "FS Label - Clear Wets","FuerzGrafica","G2 ID Source","Go2Partners",
    "Goodwin Ammonia Company","Grace Label","H3 SOLUTIONS","Harmoni",
    "Harvan","Harvest Food Soultions","Helmet Tracker","Horizon Tools",
    "Horne","I Race Ready","ID Image","ID Intergration","ID Label",
    "ID Tech","Imagine This","Insysiv","InThing (Tagit)","Iron America",
    "ISBN Project","Islander Group","ITW","Jakes Lures","JB Lures",
    "Johnson Controls Security Solutions LLC","Kanes ID","Kender Outdoors",
    "Label Logic","Liberty Labels","Liberty Systems","Lowry",
    "LSC Communations","LSC Communications SP Zoo (Tops)",
    "LSC Communications Switz","M&M Container (Industries)","M&Q Inc",
    "Machines & Media","Mainetti","MCC","Mid America Business Forms",
    "Midwest Can","Missouri Smoke","MTC Holsters LLC","Musky Mayhem Tackle",
    "Next Gen","Nutrien","Omni Systems","Pacific Packeging","Panther Martin",
    "Peak Technologies","Peregrine","Pesa","Pesa Label","Phenix Label",
    "PMI MAX","Point Blank","Portable Tech (PTSHomes)","Primary Markings",
    "QRG (Badger)","Randall","Ranger Label","RFID Solutions","RFID4U",
    "Rieadco Corporation","RMS Omega","RRD (RR Donnelley)","Samples",
    "Sato","SBT Comercial","Scorch Marker","SDG Sytems","Senitron",
    "Shark Eyes Inc","Shelter Logic Group","Silent Partner Tech",
    "Simple RFID","Smart Source","SMB International","Smead Manufacturing",
    "Soft As A Grape","Sonderen","Stephen Gould","StoreX",
    "Strategic Systems & Techology","Symbology","Syracuse",
    "Taylor Corporation","Texas Barcode","TLF","Tops Products Master File",
    "Trackomity","Trodat USA","Tursso","USTL","Vantage ID",
    "Venture Research","Vera Bradley","Versatile","Vista Outdoors",
    "Wes & Willy","Wilde Tool","William Frick","William W Harris",
    "WoodStock Line","Yakima Bait",
]

app = Flask(__name__)

# ── SSE broadcast after mutating requests ─────────────────────────────────────
# Maps URL rule patterns to the SSE events they should trigger.
# Only POST/PATCH/DELETE responses with 2xx status fire broadcasts.
_BROADCAST_MAP = {
    "/api/jobs/create":              ["jobs", "analytics", "alerts", "inventory"],
    "/api/jobs/batch-create":        ["jobs", "analytics", "alerts", "inventory"],
    "/api/jobs/<int:job_id>":        ["jobs"],
    "/api/jobs/<int:job_id>/archive":  ["jobs", "analytics"],
    "/api/jobs/<int:job_id>/unarchive":["jobs", "analytics"],
    "/api/shelf/materials":          ["inventory", "alerts"],
    "/api/shelf/materials/<int:mid>":["inventory", "alerts"],
    "/api/shelf/materials/<int:mid>/adjust": ["inventory", "alerts"],
    "/api/shelf/audit":              ["inventory", "alerts"],
    "/api/shelf/locations":          ["inventory"],
    "/api/shelf/locations/<lid>":    ["inventory"],
    "/api/settings":                 ["settings"],
    "/api/inventory":                ["inventory"],
    "/api/inventory/<int:aid>":      ["inventory"],
    "/api/templates":                ["jobs"],
    "/api/templates/<int:tid>":      ["jobs"],
    "/api/template-rules":           ["jobs"],
    "/api/template-rules/<int:rid>": ["jobs"],
}

@app.after_request
def _after_broadcast(response):
    """After any mutating request that succeeds, broadcast relevant SSE events."""
    if request.method not in ("POST", "PATCH", "DELETE", "PUT"):
        return response
    if not (200 <= response.status_code < 300):
        return response
    rule = request.url_rule
    if rule is None:
        return response
    events = _BROADCAST_MAP.get(str(rule), [])
    seen   = set()
    for evt in events:
        if evt not in seen:
            broadcast(evt)
            seen.add(evt)
    return response




# ── DB helpers ─────────────────────────────────────────────────────────────────
def _resolve_db_path():
    """
    Return the actual DB path to use.
    config.py already resolves Z: vs local fallback at import time,
    so DB_PATH is always the correct reachable path.
    """
    return DB_PATH


def get_db():
    conn = sqlite3.connect(_resolve_db_path())
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA foreign_keys=ON")
    return conn


def next_job_number(cur):
    cur.execute("SELECT job_number FROM jobs ORDER BY id DESC LIMIT 1")
    row = cur.fetchone()
    if not row:
        return "JOB-0001"
    try:
        num = int(row["job_number"].split("-")[1]) + 1
    except Exception:
        num = 1
    return f"JOB-{num:04d}"


def init_db():
    """
    Create the full database schema on first run.
    DB_PATH is already resolved by config.py — always points to a writable location.
    """
    db_path = DB_PATH
    conn = sqlite3.connect(db_path)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA foreign_keys=ON")
    cur  = conn.cursor()
    print(f"  [DB]   {db_path}")

    cur.execute("""CREATE TABLE IF NOT EXISTS _meta (
        key TEXT PRIMARY KEY, value TEXT NOT NULL)""")
    cur.execute("""INSERT OR IGNORE INTO _meta (key, value)
        VALUES ('schema_version','3'), ('created_at', datetime('now'))""")

    cur.execute("""CREATE TABLE IF NOT EXISTS app_settings (
        key   TEXT PRIMARY KEY,
        value TEXT NOT NULL
    )""")

    cur.execute("""CREATE TABLE IF NOT EXISTS jobs (
        id            INTEGER PRIMARY KEY AUTOINCREMENT,
        job_number    TEXT    NOT NULL UNIQUE,
        job_ticket    TEXT,
        title         TEXT    NOT NULL,
        customer      TEXT    NOT NULL,
        status        TEXT    NOT NULL DEFAULT 'Pending',
        priority      TEXT    NOT NULL DEFAULT 'Medium',
        due_date      TEXT,
        notes         TEXT,
        upc           TEXT,
        quantity      INTEGER,
        lpr           INTEGER,
        qty_db        INTEGER,
        start_serial  INTEGER,
        overage_pct   REAL    NOT NULL DEFAULT 0,
        label_size    TEXT,
        inlay_type    TEXT,
        part_number   TEXT,
        po_number     TEXT,
        folder_path   TEXT,
        archived_at   TEXT,
        created_at    TEXT    NOT NULL,
        updated_at    TEXT    NOT NULL
    )""")

    # ── Migrate existing databases that predate archived_at column ─────────────
    existing_cols = [r[1] for r in cur.execute("PRAGMA table_info(jobs)").fetchall()]
    if "archived_at" not in existing_cols:
        cur.execute("ALTER TABLE jobs ADD COLUMN archived_at TEXT")
        print("  [DB]   Migrated: added archived_at column to jobs")

    cur.execute("""CREATE TABLE IF NOT EXISTS btw_templates (
        id             INTEGER PRIMARY KEY AUTOINCREMENT,
        name           TEXT    NOT NULL,
        file_path      TEXT    NOT NULL,
        description    TEXT,
        notes          TEXT,
        thumbnail_path TEXT,
        active         INTEGER NOT NULL DEFAULT 1,
        created_at     TEXT    NOT NULL,
        updated_at     TEXT    NOT NULL
    )""")

    cur.execute("""CREATE TABLE IF NOT EXISTS rewind_scans (
        id          INTEGER PRIMARY KEY AUTOINCREMENT,
        job_id      INTEGER NOT NULL REFERENCES jobs(id),
        epc_hex     TEXT    NOT NULL,
        serial_num  INTEGER,
        decoded_upc TEXT,
        in_range    INTEGER NOT NULL DEFAULT 0,
        operator    TEXT,
        note        TEXT,
        scanned_at  TEXT    NOT NULL
    )""")

    cur.execute("""CREATE TABLE IF NOT EXISTS btw_rules (
        id               INTEGER PRIMARY KEY AUTOINCREMENT,
        template_id      INTEGER NOT NULL REFERENCES btw_templates(id) ON DELETE CASCADE,
        name             TEXT,
        match_customer   TEXT,
        match_upc        TEXT,
        match_label_size TEXT,
        match_inlay_type TEXT,
        priority         INTEGER NOT NULL DEFAULT 10,
        is_default       INTEGER NOT NULL DEFAULT 0,
        active           INTEGER NOT NULL DEFAULT 1,
        created_at       TEXT    NOT NULL
    )""")

    cur.execute("""CREATE TABLE IF NOT EXISTS btw_job_assignments (
        id          INTEGER PRIMARY KEY AUTOINCREMENT,
        job_id      INTEGER NOT NULL REFERENCES jobs(id) ON DELETE CASCADE,
        template_id INTEGER NOT NULL REFERENCES btw_templates(id),
        rule_id     INTEGER REFERENCES btw_rules(id),
        score       INTEGER,
        dest_path   TEXT,
        assigned_at TEXT    NOT NULL
    )""")

    # Inventory audit tables
    cur.execute("""CREATE TABLE IF NOT EXISTS inventory_audits (
        id          INTEGER PRIMARY KEY AUTOINCREMENT,
        audit_date  TEXT    NOT NULL,
        audited_by  TEXT,
        created_at  TEXT    NOT NULL
    )""")
    cur.execute("""CREATE TABLE IF NOT EXISTS inventory_items (
        id           INTEGER PRIMARY KEY AUTOINCREMENT,
        audit_id     INTEGER NOT NULL REFERENCES inventory_audits(id) ON DELETE CASCADE,
        material_type TEXT   NOT NULL,
        material_name TEXT   NOT NULL,
        quantity     INTEGER NOT NULL DEFAULT 0,
        unit         TEXT    NOT NULL DEFAULT 'units'
    )""")

    # ── Shelf inventory tables ────────────────────────────────────────────────
    cur.execute("""CREATE TABLE IF NOT EXISTS shelf_locations (
        id         TEXT    PRIMARY KEY,
        label      TEXT    NOT NULL,
        sort_order INTEGER NOT NULL DEFAULT 0,
        created_at TEXT    NOT NULL
    )""")

    cur.execute("""CREATE TABLE IF NOT EXISTS shelf_materials (
        id                INTEGER PRIMARY KEY AUTOINCREMENT,
        location_id       TEXT    NOT NULL REFERENCES shelf_locations(id) ON DELETE CASCADE,
        material_type     TEXT    NOT NULL,
        material_name     TEXT    NOT NULL,
        match_inlay_type  TEXT,
        unit              TEXT    NOT NULL DEFAULT 'labels',
        current_qty       INTEGER NOT NULL DEFAULT 0,
        par_qty           INTEGER NOT NULL DEFAULT 0,
        min_qty           INTEGER NOT NULL DEFAULT 0,
        low_qty           INTEGER NOT NULL DEFAULT 0,
        active            INTEGER NOT NULL DEFAULT 1,
        updated_at        TEXT    NOT NULL
    )""")

    cur.execute("""CREATE TABLE IF NOT EXISTS shelf_transactions (
        id               INTEGER PRIMARY KEY AUTOINCREMENT,
        material_id      INTEGER NOT NULL REFERENCES shelf_materials(id) ON DELETE CASCADE,
        transaction_type TEXT    NOT NULL,
        quantity_change  INTEGER NOT NULL,
        quantity_after   INTEGER NOT NULL,
        job_id           INTEGER REFERENCES jobs(id),
        note             TEXT,
        created_by       TEXT,
        created_at       TEXT    NOT NULL
    )""")

    # ── Migrate existing databases ─────────────────────────────────────────────
    conn.commit()  # Commit all CREATE TABLE IF NOT EXISTS statements first
    existing_cols = [r[1] for r in cur.execute("PRAGMA table_info(jobs)").fetchall()]
    if "archived_at" not in existing_cols:
        cur.execute("ALTER TABLE jobs ADD COLUMN archived_at TEXT")
        print("  [DB]   Migrated: added archived_at column to jobs")

    existing_tables = {r[0] for r in cur.execute(
        "SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
    if "app_settings" not in existing_tables:
        cur.execute("CREATE TABLE app_settings (key TEXT PRIMARY KEY, value TEXT NOT NULL)")
        print("  [DB]   Migrated: created app_settings table")

    cur.execute("""CREATE TABLE IF NOT EXISTS job_rolls (
        id           INTEGER PRIMARY KEY AUTOINCREMENT,
        job_id       INTEGER NOT NULL REFERENCES jobs(id) ON DELETE CASCADE,
        roll_number  INTEGER NOT NULL,
        quantity     INTEGER NOT NULL,
        serial_start INTEGER,
        serial_end   INTEGER,
        epc_start    TEXT,
        epc_end      TEXT,
        status       TEXT NOT NULL DEFAULT 'pending',
        completed_at TEXT,
        tag_printed_at TEXT,
        notes        TEXT,
        created_at   TEXT NOT NULL,
        UNIQUE(job_id, roll_number)
    )""")

    # Migrations
    # thumbnail_path on btw_templates
    tmpl_cols = [r[1] for r in cur.execute("PRAGMA table_info(btw_templates)").fetchall()]
    if "thumbnail_path" not in tmpl_cols:
        cur.execute("ALTER TABLE btw_templates ADD COLUMN thumbnail_path TEXT")
        print("  [DB]   Migrated: added thumbnail_path to btw_templates")

    # par_qty on shelf_materials
    smat_cols = [r[1] for r in cur.execute("PRAGMA table_info(shelf_materials)").fetchall()]
    if "par_qty" not in smat_cols:
        cur.execute("ALTER TABLE shelf_materials ADD COLUMN par_qty INTEGER NOT NULL DEFAULT 0")
        print("  [DB]   Migrated: added par_qty to shelf_materials")
    # inventory_audits/items are handled by CREATE TABLE IF NOT EXISTS above

    conn.close()
    print(f"[DB] Ready → {DB_PATH}")




# ══════════════════════════════════════════════════════════════════════════════
# Roll Engine — generate, track, and print roll tags
# ══════════════════════════════════════════════════════════════════════════════

import socket as _socket
import math as _math

from job_generators import generate_epc


def _generate_rolls_for_job(job: dict) -> list:
    """
    Build the roll list for a job from its stored parameters.
    Returns a list of dicts: roll_number, quantity, serial_start, serial_end,
    epc_start, epc_end.
    Does NOT write to DB — caller decides.
    """
    upc         = job.get("upc") or ""
    quantity    = int(job.get("quantity") or 0)
    lpr         = int(job.get("lpr") or 0)
    start_ser   = int(job.get("start_serial") or 0)
    overage_pct = float(job.get("overage_pct") or 0)

    if not quantity or not lpr or not start_ser or not upc:
        return []

    adj_qty = quantity
    if overage_pct > 0:
        adj_qty = int(round(adj_qty * (1 + overage_pct / 100.0)))

    rolls = []
    remaining  = adj_qty
    current_s  = start_ser
    roll_num   = 1
    while remaining > 0:
        rc  = min(lpr, remaining)
        s   = current_s
        e   = current_s + rc - 1
        rolls.append({
            "roll_number":  roll_num,
            "quantity":     rc,
            "serial_start": s,
            "serial_end":   e,
            "epc_start":    generate_epc(upc, s),
            "epc_end":      generate_epc(upc, e),
        })
        current_s += rc
        remaining -= rc
        roll_num  += 1

    return rolls


def _ensure_rolls(job_id: int, job: dict, cur) -> list:
    """
    Return existing job_rolls rows if present, otherwise generate and insert.
    Always returns a list of row dicts sorted by roll_number.
    """
    cur.execute("SELECT * FROM job_rolls WHERE job_id=? ORDER BY roll_number", (job_id,))
    existing = [dict(r) for r in cur.fetchall()]
    if existing:
        return existing

    now   = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    rolls = _generate_rolls_for_job(job)
    for r in rolls:
        cur.execute("""INSERT OR IGNORE INTO job_rolls
            (job_id, roll_number, quantity, serial_start, serial_end,
             epc_start, epc_end, status, created_at)
            VALUES (?,?,?,?,?,?,?,'pending',?)""", (
            job_id, r["roll_number"], r["quantity"],
            r["serial_start"], r["serial_end"],
            r["epc_start"], r["epc_end"], now))
    cur.connection.commit() if hasattr(cur, 'connection') else None
    cur.execute("SELECT * FROM job_rolls WHERE job_id=? ORDER BY roll_number", (job_id,))
    return [dict(r) for r in cur.fetchall()]


def _build_roll_label(roll: dict, job: dict, label_size: str = "1.85x0.91",
                       station_name: str = "") -> str:
    """
    LP+ immediate mode for Printronix T600.

    ONLY these three commands work on this unit:
      ~CLEAR   clear buffer
      ~PR      print a text line
      ~PRINT   fire the label

    Everything else (~FONT, ~AT, ~SK, ~PAGEWIDTH, ~FORMLENGTH, ~TEXT, ~LINE,
    ~CREATE, ~ENDCREATE, ~PRINTFORM) either prints as literal text or triggers
    an error message on the label. None of them are used here.

    To "fit" the label: blank ~PR lines are used as spacers, and the number
    of spacer lines scales with the label height so content spreads evenly
    across whatever stock is loaded.
    """
    jn     = (job.get("job_number")  or "?")
    po     = (job.get("po_number")   or job.get("job_ticket") or "")
    rn     =  roll.get("roll_number", "?")
    tot    =  job.get("_total_rolls", "?")
    dt     =  datetime.now().strftime("%m/%d/%y  %H:%M")
    ticket = po if po else jn

    # Approximate lines of blank space between fields based on label height.
    # At default LP+ font (~12pt), each line is roughly 0.18".
    # Taller labels get more breathing room between fields.
    try:
        h_str = label_size.split("x")[1]
        height = float(h_str)
    except Exception:
        height = 1.0

    if height >= 2.5:
        gap = '~PR;" "\n' * 2   # two blank lines between fields
        top = '~PR;" "\n' * 2   # leading space at top
    elif height >= 1.5:
        gap = '~PR;" "\n'       # one blank line
        top = '~PR;" "\n'
    else:
        gap = ""                   # no gap on tiny labels
        top = ""

    lines = (
        "~CLEAR\n"
        + top
        + f'~PR;"JOB TICKET #: {ticket}"\n'
        + gap
        + f'~PR;"ROLL #:       {rn} OF {tot}"\n'
        + gap
        + f'~PR;"DATE / TIME:  {dt}"\n'
        + "~PRINT\n"
    )
    return lines


def _send_label(ip: str, port: int, label_data: str, timeout: int = 5) -> dict:
    """Send raw PGL label data over TCP to the Printronix T600. Returns {success, error}."""
    # Quick client-side guard — if it doesn't look like an IP, give a clear message
    import re as _re
    if not _re.match(r'^\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}$', ip.strip()):
        return {
            "success": False,
            "error":   (f"'{ip}' is not a valid IP address. "
                        "Enter the printer's numeric IP (e.g. 192.168.1.105). "
                        "Find it on the printer's front panel: Menu → Network → IP Address.")
        }
    try:
        with _socket.create_connection((ip.strip(), port), timeout=timeout) as s:
            s.sendall(label_data.encode("utf-8"))
        return {"success": True}
    except _socket.timeout:
        return {"success": False,
                "error": f"Printer at {ip}:{port} timed out — check the IP is correct and the printer is on and connected to the network."}
    except ConnectionRefusedError:
        return {"success": False,
                "error": f"Printer at {ip}:{port} refused the connection — confirm port 9100 is open and PGL mode is active."}
    except OSError as e:
        msg = str(e)
        if "getaddrinfo" in msg or "11001" in msg or "Name or service" in msg:
            return {"success": False,
                    "error": (f"Could not reach '{ip}' — this looks like a hostname, not an IP address. "
                              "Enter the numeric IP shown on the printer's network settings page.")}
        return {"success": False, "error": f"Network error: {msg}"}


def _get_printer_cfg() -> dict:
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT key,value FROM app_settings WHERE key IN "
                "('zebra_printer_ip','zebra_printer_port','zebra_label_size','printer_station_name')")
    rows = {r["key"]: r["value"] for r in cur.fetchall()}
    conn.close()
    return {
        "ip":           rows.get("zebra_printer_ip",     "").strip(),
        "port":         int(rows.get("zebra_printer_port", "9100") or "9100"),
        "label_size":   rows.get("zebra_label_size",    "1.85x0.91").strip() or "1.85x0.91",
        "station_name": rows.get("printer_station_name", "").strip(),
    }


# ── Roll API ──────────────────────────────────────────────────────────────────

@app.route("/api/jobs/<int:job_id>/rolls", methods=["GET"])
def api_job_rolls(job_id):
    """List all rolls for a job, generating them if not yet created."""
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM jobs WHERE id=?", (job_id,))
    job = cur.fetchone()
    if not job:
        conn.close()
        return jsonify({"error": "Job not found"}), 404
    job = dict(job)
    rolls = _ensure_rolls(job_id, job, cur)
    conn.commit(); conn.close()
    job["_total_rolls"] = len(rolls)
    for r in rolls:
        r["_total_rolls"] = len(rolls)
    completed = sum(1 for r in rolls if r["status"] == "complete")
    return jsonify({
        "rolls":     rolls,
        "total":     len(rolls),
        "completed": completed,
        "pending":   len(rolls) - completed,
    })


@app.route("/api/jobs/<int:job_id>/rolls/<int:roll_num>/status", methods=["PATCH"])
def api_roll_status(job_id, roll_num):
    """Update roll status: pending → complete (or back)."""
    data    = request.get_json(silent=True) or {}
    status  = data.get("status", "complete")
    if status not in ("pending", "complete", "verified"):
        return jsonify({"error": "Invalid status"}), 400
    now  = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM jobs WHERE id=?", (job_id,))
    job = cur.fetchone()
    if not job:
        conn.close(); return jsonify({"error": "Job not found"}), 404
    _ensure_rolls(job_id, dict(job), cur)
    completed_at = now if status == "complete" else None
    cur.execute("""UPDATE job_rolls SET status=?, completed_at=?, notes=?
                   WHERE job_id=? AND roll_number=?""",
                (status, completed_at, data.get("notes"), job_id, roll_num))
    conn.commit(); conn.close()
    broadcast("jobs")
    return jsonify({"success": True, "status": status})


@app.route("/api/jobs/<int:job_id>/rolls/<int:roll_num>/print-tag", methods=["POST"])
def api_roll_print_tag(job_id, roll_num):
    """
    Generate ZPL for a roll-end tag and send it to the configured Zebra printer.
    Also accepts an optional printer_ip override in the request body.
    """
    data = request.get_json(silent=True) or {}
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM jobs WHERE id=?", (job_id,))
    job = cur.fetchone()
    if not job:
        conn.close(); return jsonify({"error": "Job not found"}), 404
    job = dict(job)

    rolls = _ensure_rolls(job_id, job, cur)
    roll  = next((r for r in rolls if r["roll_number"] == roll_num), None)
    if not roll:
        conn.close()
        return jsonify({"error": f"Roll {roll_num} not found"}), 404

    job["_total_rolls"] = len(rolls)

    # Printer config — request body can override
    cfg        = _get_printer_cfg()
    ip         = (data.get("printer_ip") or cfg["ip"]).strip()
    port       = int(data.get("printer_port") or cfg["port"])
    label_size = data.get("label_size") or cfg["label_size"]

    if not ip:
        conn.close()
        return jsonify({"error": "No printer IP configured. Set it in Settings → Printronix T600 Label Printer."}), 400

    label  = _build_roll_label(roll, job, label_size, cfg["station_name"])
    result = _send_label(ip, port, label)

    if result["success"]:
        now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        cur.execute("UPDATE job_rolls SET tag_printed_at=? WHERE job_id=? AND roll_number=?",
                    (now, job_id, roll_num))
        conn.commit()

    conn.close()
    return jsonify({**result, "label_preview": label[:300] + "…" if len(label) > 300 else label})


@app.route("/api/jobs/<int:job_id>/rolls/<int:roll_num>/print-preview", methods=["GET"])
def api_roll_print_preview(job_id, roll_num):
    """Return the raw ZPL that would be sent — for debugging."""
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM jobs WHERE id=?", (job_id,))
    job = cur.fetchone()
    if not job:
        conn.close(); return jsonify({"error": "Job not found"}), 404
    job = dict(job)
    rolls = _ensure_rolls(job_id, job, cur)
    roll  = next((r for r in rolls if r["roll_number"] == roll_num), None)
    conn.close()
    if not roll:
        return jsonify({"error": f"Roll {roll_num} not found"}), 404
    job["_total_rolls"] = len(rolls)
    cfg = _get_printer_cfg()
    label = _build_roll_label(roll, job, cfg["label_size"], cfg["station_name"])
    return jsonify({"pgl": label, "label_size": cfg["label_size"], "printer_ip": cfg["ip"]})


# ── EPC lookup — for scanner page ────────────────────────────────────────────

@app.route("/api/scan/epc")
def api_scan_epc():
    """
    Given an EPC hex string, find which job and roll it belongs to.
    Used by the Zebra scanner page when a label is scanned.

    ?epc=30340169B800000000XXXXXX
    """
    epc = (request.args.get("epc") or "").strip().upper()
    if not epc or len(epc) < 20:
        return jsonify({"error": "Invalid EPC"}), 400

    conn = get_db(); cur = conn.cursor()

    # Find all rolls whose epc_start/epc_end range could include this EPC
    # The serial number is embedded in bits 58-95 of the EPC (last 38 bits)
    # We decode it to get the serial and match against serial_start/end ranges
    try:
        from job_generators import generate_epc as _gen_epc
        # Decode serial from EPC: convert hex to 96-bit binary, extract bits 58-95
        bits = bin(int(epc, 16))[2:].zfill(96)
        serial = int(bits[58:96], 2)
        upc_company_bits = bits[14:38]
        upc_item_bits    = bits[38:58]
        company = str(int(upc_company_bits, 2)).zfill(7)[1:]  # remove leading 0 we added
        item    = str(int(upc_item_bits, 2)).zfill(5)
        # Rebuild 11-digit body and compute check digit
        body = company + item
        d = [int(c) for c in body]
        odd_sum = sum(d[i] for i in range(0, 11, 2))
        evn_sum = sum(d[i] for i in range(1, 11, 2))
        chk = (10 - ((odd_sum * 3 + evn_sum) % 10)) % 10
        upc = body + str(chk)
    except Exception:
        conn.close()
        return jsonify({"error": "Could not decode EPC", "raw": epc}), 400

    # Find matching roll by serial range
    cur.execute("""
        SELECT r.*, j.job_number, j.customer, j.upc, j.title,
               j.inlay_type, j.label_size, j.quantity, j.lpr,
               j.start_serial, j.overage_pct, j.status AS job_status,
               j.id AS job_id_direct
        FROM job_rolls r
        JOIN jobs j ON j.id = r.job_id
        WHERE r.serial_start <= ? AND r.serial_end >= ?
          AND j.upc = ?
        ORDER BY j.created_at DESC
        LIMIT 1
    """, (serial, serial, upc))
    row = cur.fetchone()

    if not row:
        # Try fuzzy — maybe the UPC decode was slightly off — search by serial alone
        cur.execute("""
            SELECT r.*, j.job_number, j.customer, j.upc, j.title,
                   j.id AS job_id_direct, j.status AS job_status
            FROM job_rolls r JOIN jobs j ON j.id = r.job_id
            WHERE r.serial_start <= ? AND r.serial_end >= ?
            ORDER BY j.created_at DESC LIMIT 1
        """, (serial, serial))
        row = cur.fetchone()

    conn.close()
    if not row:
        return jsonify({
            "found":  False, "epc": epc, "decoded_serial": serial, "decoded_upc": upc,
            "message": f"Serial {serial:,} not found in any job roll"
        })

    row = dict(row)
    position_in_roll = serial - (row["serial_start"] or 0) + 1
    return jsonify({
        "found":            True,
        "epc":              epc,
        "decoded_serial":   serial,
        "decoded_upc":      upc,
        "position_in_roll": position_in_roll,
        "roll": {
            "roll_number":  row["roll_number"],
            "quantity":     row["quantity"],
            "serial_start": row["serial_start"],
            "serial_end":   row["serial_end"],
            "epc_start":    row["epc_start"],
            "epc_end":      row["epc_end"],
            "status":       row["status"],
        },
        "job": {
            "id":           row["job_id_direct"],
            "job_number":   row["job_number"],
            "customer":     row["customer"],
            "title":        row["title"],
            "upc":          row["upc"],
            "inlay_type":   row.get("inlay_type"),
            "label_size":   row.get("label_size"),
            "job_status":   row["job_status"],
        }
    })


# ── Scanner landing page ──────────────────────────────────────────────────────

@app.route("/scanner")
def scanner_page():
    """Mobile-optimized Zebra scanner landing page."""
    return render_template("scanner.html")


@app.route("/scanner/<int:job_id>")
def scanner_job_page(job_id):
    """Scanner job detail page — pass job_id to template."""
    return render_template("scanner.html", job_id=job_id)




import zipfile, json, shutil, time

_backup_thread : threading.Thread | None = None
_backup_stop    = threading.Event()
_backup_lock    = threading.Lock()
_HERE_APP       = os.path.dirname(os.path.abspath(__file__))


def _get_backup_settings() -> dict:
    try:
        conn = get_db(); cur = conn.cursor()
        cur.execute("SELECT key,value FROM app_settings WHERE key LIKE 'backup_%'")
        rows = {r["key"]: r["value"] for r in cur.fetchall()}
        conn.close()
    except Exception:
        rows = {}
    return {
        "dir":      rows.get("backup_dir", ""),
        "interval": int(rows.get("backup_interval_hours", 24)),
        "auto":     rows.get("backup_auto", "1") == "1",
    }


def _save_backup_settings(directory: str, interval: int, auto: bool) -> None:
    conn = get_db(); cur = conn.cursor()
    for k, v in [("backup_dir", directory),
                 ("backup_interval_hours", str(interval)),
                 ("backup_auto", "1" if auto else "0")]:
        cur.execute("INSERT OR REPLACE INTO app_settings (key,value) VALUES (?,?)", (k, v))
    conn.commit(); conn.close()


def create_backup(backup_dir: str, label: str = "") -> dict:
    """
    Create a zip backup of the DB (live-safe via .backup()), serial registry,
    and template thumbnails. Returns {success, path, size_kb, filename, error}.
    """
    with _backup_lock:
        ts    = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        fname = f"backup_{ts}.zip" if not label else f"backup_{ts}_{label}.zip"
        fpath = os.path.join(backup_dir, fname)
        try:
            os.makedirs(backup_dir, exist_ok=True)
            import tempfile
            with zipfile.ZipFile(fpath, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
                # DB — safe online copy via SQLite backup API
                db_tmp = tempfile.mktemp(suffix=".db")
                try:
                    sc = sqlite3.connect(DB_PATH)
                    dc = sqlite3.connect(db_tmp)
                    sc.backup(dc); dc.close(); sc.close()
                    zf.write(db_tmp, "local.db")
                finally:
                    try: os.remove(db_tmp)
                    except OSError: pass
                # Serial registry
                if os.path.isdir(SERIAL_REGISTRY_DIR):
                    for f in os.listdir(SERIAL_REGISTRY_DIR):
                        fp = os.path.join(SERIAL_REGISTRY_DIR, f)
                        if os.path.isfile(fp): zf.write(fp, f"serial_registry/{f}")
                # Thumbnails
                if os.path.isdir(THUMBNAIL_DIR):
                    for f in os.listdir(THUMBNAIL_DIR):
                        fp = os.path.join(THUMBNAIL_DIR, f)
                        if os.path.isfile(fp): zf.write(fp, f"template_thumbnails/{f}")
                # Manifest — use a properly closed connection
                try:
                    _mc = get_db()
                    jc  = _mc.execute("SELECT COUNT(*) FROM jobs").fetchone()[0]
                    arc = _mc.execute("SELECT COUNT(*) FROM jobs WHERE archived_at IS NOT NULL").fetchone()[0]
                    _mc.close()
                except Exception:
                    jc = arc = 0
                zf.writestr("manifest.json", json.dumps({
                    "created_at":    datetime.now().isoformat(),
                    "db_path":       DB_PATH,
                    "registry_path": SERIAL_REGISTRY_DIR,
                    "job_count":     jc,
                    "archived_jobs": arc,
                    "app_version":   "1.0",
                }, indent=2))
            size_kb = round(os.path.getsize(fpath) / 1024, 1)
            return {"success": True, "path": fpath, "size_kb": size_kb,
                    "filename": os.path.basename(fpath)}
        except Exception as e:
            try: os.remove(fpath)
            except OSError: pass
            return {"success": False, "error": str(e)}


def restore_from_backup(backup_zip_path: str) -> dict:
    """
    Restore from a backup zip. Creates a safety backup first.
    Returns {success, safety_backup_path, manifest, error}.
    """
    with _backup_lock:
        if not os.path.isfile(backup_zip_path):
            return {"success": False, "error": "Backup file not found"}
        try:
            with zipfile.ZipFile(backup_zip_path, "r") as zf:
                names = zf.namelist()
                if "local.db" not in names:
                    return {"success": False, "error": "Invalid backup — missing local.db"}
                manifest = json.loads(zf.read("manifest.json").decode()) \
                    if "manifest.json" in names else {}

            # Safety backup before overwriting
            cfg = _get_backup_settings()
            safety_dir = cfg["dir"] or os.path.join(_HERE_APP, "backups")
            safety = _raw_create_backup(safety_dir, "pre_restore")
            if not safety["success"]:
                return {"success": False,
                        "error": f"Could not create safety backup: {safety['error']}"}

            import tempfile
            extract_tmp = tempfile.mkdtemp()
            try:
                with zipfile.ZipFile(backup_zip_path, "r") as zf:
                    zf.extractall(extract_tmp)
                # Restore DB via SQLite backup API (safe on live)
                src_conn = sqlite3.connect(os.path.join(extract_tmp, "local.db"))
                dst_conn = get_db()
                src_conn.backup(dst_conn)
                src_conn.close(); dst_conn.close()
                # Restore serial registry
                reg_src = os.path.join(extract_tmp, "serial_registry")
                if os.path.isdir(reg_src):
                    os.makedirs(SERIAL_REGISTRY_DIR, exist_ok=True)
                    for f in os.listdir(reg_src):
                        shutil.copy2(os.path.join(reg_src, f),
                                     os.path.join(SERIAL_REGISTRY_DIR, f))
                # Restore thumbnails
                thr_src = os.path.join(extract_tmp, "template_thumbnails")
                if os.path.isdir(thr_src):
                    os.makedirs(THUMBNAIL_DIR, exist_ok=True)
                    for f in os.listdir(thr_src):
                        shutil.copy2(os.path.join(thr_src, f),
                                     os.path.join(THUMBNAIL_DIR, f))
            finally:
                shutil.rmtree(extract_tmp, ignore_errors=True)
            return {"success": True, "safety_backup_path": safety["path"],
                    "restored_from": backup_zip_path, "manifest": manifest}
        except Exception as e:
            return {"success": False, "error": str(e)}


# Bypass the lock for the safety backup called during restore
def _raw_create_backup(backup_dir: str, label: str = "") -> dict:
    """Safety backup used during restore — bypasses the lock since it's called inside it."""
    ts    = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    fname = f"backup_{ts}_{label}.zip" if label else f"backup_{ts}.zip"
    fpath = os.path.join(backup_dir, fname)
    try:
        os.makedirs(backup_dir, exist_ok=True)
        import tempfile
        with zipfile.ZipFile(fpath, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
            # DB
            db_tmp = tempfile.mktemp(suffix=".db")
            try:
                sc = sqlite3.connect(DB_PATH); dc = sqlite3.connect(db_tmp)
                sc.backup(dc); dc.close(); sc.close()
                zf.write(db_tmp, "local.db")
            finally:
                try: os.remove(db_tmp)
                except OSError: pass
            # Serial registry
            if os.path.isdir(SERIAL_REGISTRY_DIR):
                for f in os.listdir(SERIAL_REGISTRY_DIR):
                    fp = os.path.join(SERIAL_REGISTRY_DIR, f)
                    if os.path.isfile(fp): zf.write(fp, f"serial_registry/{f}")
            # Thumbnails
            if os.path.isdir(THUMBNAIL_DIR):
                for f in os.listdir(THUMBNAIL_DIR):
                    fp = os.path.join(THUMBNAIL_DIR, f)
                    if os.path.isfile(fp): zf.write(fp, f"template_thumbnails/{f}")
            # Manifest
            try:
                _mc = sqlite3.connect(DB_PATH)
                jc  = _mc.execute("SELECT COUNT(*) FROM jobs").fetchone()[0]
                _mc.close()
            except Exception:
                jc = 0
            zf.writestr("manifest.json", json.dumps({
                "created_at":    datetime.now().isoformat(),
                "db_path":       DB_PATH,
                "registry_path": SERIAL_REGISTRY_DIR,
                "job_count":     jc,
                "label":         label,
            }, indent=2))
        return {"success": True, "path": fpath,
                "size_kb": round(os.path.getsize(fpath)/1024, 1),
                "filename": os.path.basename(fpath)}
    except Exception as e:
        try: os.remove(fpath)
        except OSError: pass
        return {"success": False, "error": str(e)}


def _list_backups(backup_dir: str) -> list:
    if not backup_dir or not os.path.isdir(backup_dir): return []
    result = []
    for fname in sorted(os.listdir(backup_dir), reverse=True):
        if not fname.startswith("backup_") or not fname.endswith(".zip"): continue
        fpath = os.path.join(backup_dir, fname)
        try:
            ts_part = fname[7:-4].split("_pre_restore")[0].replace("_", " ", 1)
            result.append({"filename": fname, "path": fpath,
                           "size_kb": round(os.path.getsize(fpath)/1024, 1),
                           "ts": ts_part, "is_safety": "pre_restore" in fname})
        except OSError: pass
    return result


def _start_backup_scheduler(interval_hours: int, backup_dir: str) -> None:
    global _backup_thread, _backup_stop
    _backup_stop.set()
    if _backup_thread and _backup_thread.is_alive():
        _backup_thread.join(timeout=2)
    _backup_stop.clear()
    if interval_hours <= 0 or not backup_dir: return
    def _run():
        interval_secs = interval_hours * 3600
        next_run      = time.time() + interval_secs
        while not _backup_stop.is_set():
            if time.time() >= next_run:
                try:
                    r = create_backup(backup_dir)
                    print(f"  [BAK] Auto: {r.get('filename','')} ({r.get('size_kb','')} KB)" if r["success"]
                          else f"  [BAK] Auto backup failed: {r.get('error','')}")
                except Exception as ex:
                    print(f"  [BAK] Exception: {ex}")
                next_run = time.time() + interval_secs
            _backup_stop.wait(timeout=60)
    _backup_thread = threading.Thread(target=_run, daemon=True, name="backup-scheduler")
    _backup_thread.start()
    print(f"  [BAK] Scheduler: every {interval_hours}h → {backup_dir}")


# ── Routes ─────────────────────────────────────────────────────────────────────
@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/customers")
def api_customers():
    return jsonify(sorted(CUSTOMERS))


@app.route("/api/label-sizes")
def api_label_sizes():
    return jsonify(LABEL_SIZES)


@app.route("/api/status")
def api_status():
    conn = get_db(); cur = conn.cursor()
    cur.execute("""SELECT name FROM sqlite_master
        WHERE type='table' AND name NOT LIKE 'sqlite_%' AND name!='_meta'
        ORDER BY name""")
    tables = [r["name"] for r in cur.fetchall()]
    info = []
    for t in tables:
        cur.execute(f"SELECT COUNT(*) AS cnt FROM [{t}]")
        info.append({"name":t,"rows":cur.fetchone()["cnt"]})
    cur.execute("SELECT value FROM _meta WHERE key='schema_version'")
    r = cur.fetchone(); ver = r["value"] if r else "—"
    cur.execute("SELECT value FROM _meta WHERE key='created_at'")
    r = cur.fetchone(); created = r["value"] if r else "—"
    conn.close()
    return jsonify({"db_path":DB_PATH,"db_size_kb":round(os.path.getsize(DB_PATH)/1024,2),
        "schema_version":ver,"created_at":created,"tables":info,"table_count":len(tables)})


@app.route("/api/tables")
def api_tables():
    conn = get_db(); cur = conn.cursor()
    cur.execute("""SELECT name FROM sqlite_master
        WHERE type='table' AND name NOT LIKE 'sqlite_%' AND name!='_meta' ORDER BY name""")
    tables = [r["name"] for r in cur.fetchall()]
    result = []
    for t in tables:
        cur.execute(f"PRAGMA table_info([{t}])")
        cols = [{"name":c["name"],"type":c["type"]} for c in cur.fetchall()]
        cur.execute(f"SELECT COUNT(*) AS cnt FROM [{t}]")
        result.append({"name":t,"columns":cols,"row_count":cur.fetchone()["cnt"]})
    conn.close()
    return jsonify(result)


@app.route("/api/table/<name>/rows")
def api_table_rows(name):
    page=int(request.args.get("page",1)); limit=int(request.args.get("limit",50))
    offset=(page-1)*limit
    conn=get_db(); cur=conn.cursor()
    cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?",(name,))
    if not cur.fetchone():
        conn.close(); return jsonify({"error":"Table not found"}),404
    cur.execute(f"SELECT COUNT(*) AS cnt FROM [{name}]")
    total=cur.fetchone()["cnt"]
    cur.execute(f"SELECT * FROM [{name}] LIMIT ? OFFSET ?",(limit,offset))
    rows=[dict(r) for r in cur.fetchall()]
    cur.execute(f"PRAGMA table_info([{name}])")
    cols=[c["name"] for c in cur.fetchall()]
    conn.close()
    return jsonify({"columns":cols,"rows":rows,"total":total,"page":page,"limit":limit})


@app.route("/api/query", methods=["POST"])
def api_query():
    data=request.get_json(silent=True) or {}
    sql=(data.get("sql") or "").strip()
    if not sql: return jsonify({"error":"No SQL provided"}),400
    if not sql.upper().startswith("SELECT"):
        return jsonify({"error":"Only SELECT statements are allowed"}),400
    try:
        conn=get_db(); cur=conn.cursor()
        cur.execute(sql)
        rows=[dict(r) for r in cur.fetchall()]
        cols=[d[0] for d in cur.description] if cur.description else []
        conn.close()
        return jsonify({"columns":cols,"rows":rows,"count":len(rows)})
    except Exception as e:
        return jsonify({"error":str(e)}),400


@app.route("/api/settings", methods=["GET","POST"])
def api_settings():
    import configparser as _cp, serial_registry as _sr
    _ini_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.ini")

    if request.method == "POST":
        data = request.get_json(silent=True) or {}
        ini = _cp.ConfigParser()
        ini.read(_ini_path, encoding="utf-8")
        for sec in ["paths", "server"]:
            if not ini.has_section(sec): ini.add_section(sec)

        ini_map = {
            "z_drive_base":    ("paths",  "z_drive_base"),
            "database":        ("paths",  "database"),
            "serial_registry": ("paths",  "serial_registry"),
            "checklist_pdf":   ("paths",  "checklist_pdf"),
            "port":            ("server", "port"),
            "host":            ("server", "host"),
        }
        ini_changed = False
        for key, (sec, opt) in ini_map.items():
            if key in data and data[key] is not None and str(data[key]).strip():
                ini.set(sec, opt, str(data[key]).strip())
                ini_changed = True
        if ini_changed:
            try:
                with open(_ini_path, "w", encoding="utf-8") as fh:
                    ini.write(fh)
            except Exception as e:
                return jsonify({"error": f"Could not write config.ini: {e}"}), 500

        db_keys = ["serial_start_default","default_overage_pct","default_priority",
                   "theme","btw_template_dir","zebra_printer_ip","zebra_printer_port",
                   "zebra_label_size","printer_station_name"]
        conn = get_db(); cur = conn.cursor()
        for key in db_keys:
            if key in data and data[key] is not None:
                cur.execute("INSERT OR REPLACE INTO app_settings (key,value) VALUES (?,?)",
                            (key, str(data[key])))
        conn.commit(); conn.close()
        return jsonify({"success": True, "config_updated": ini_changed})

    # GET — return combined config.ini + DB settings
    ini = _cp.ConfigParser()
    ini.read(_ini_path, encoding="utf-8")
    def ig(s, k, fb=""):
        try: return ini.get(s, k)
        except: return fb

    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT key,value FROM _meta ORDER BY key")
    meta = {r["key"]: r["value"] for r in cur.fetchall()}
    cur.execute("SELECT key,value FROM app_settings")
    db_cfg = {r["key"]: r["value"] for r in cur.fetchall()}
    conn.close()

    return jsonify({
        "database":             ig("paths",  "database",        DB_PATH),
        "serial_registry":      ig("paths",  "serial_registry", SERIAL_REGISTRY_DIR),
        "z_drive_base":         ig("paths",  "z_drive_base",    Z_DRIVE_BASE),
        "checklist_pdf":        ig("paths",  "checklist_pdf",   CHECKLIST_PDF),
        "host":                 ig("server", "host",            "0.0.0.0"),
        "port":                 ig("server", "port",            "5050"),
        "config_ini_path":      _ini_path,
        "db_path":              DB_PATH,
        "db_size_kb":           round(os.path.getsize(DB_PATH)/1024, 2) if os.path.isfile(DB_PATH) else 0,
        "flask_debug":          app.debug,
        "serial_start_default": db_cfg.get("serial_start_default", "26000000001"),
        "default_overage_pct":  db_cfg.get("default_overage_pct",  "0"),
        "default_priority":     db_cfg.get("default_priority",      "Medium"),
        "theme":                db_cfg.get("theme",                  "dark"),
        "btw_template_dir":     db_cfg.get("btw_template_dir",       ""),
        "zebra_printer_ip":     db_cfg.get("zebra_printer_ip",       ""),
        "zebra_printer_port":   db_cfg.get("zebra_printer_port",     "9100"),
        "zebra_label_size":     db_cfg.get("zebra_label_size",       "1.85x0.91"),
        "printer_station_name": db_cfg.get("printer_station_name",   ""),
        "registry_dir":         _sr.REGISTRY_DIR,
        "meta":                 meta,
    })

@app.route("/api/jobs")
def api_jobs():
    sf  = request.args.get("status","").strip()
    conn = get_db(); cur = conn.cursor()
    # Active jobs only (archived_at IS NULL)
    if sf:
        cur.execute("SELECT * FROM jobs WHERE archived_at IS NULL AND status=? ORDER BY created_at DESC", (sf,))
    else:
        cur.execute("SELECT * FROM jobs WHERE archived_at IS NULL ORDER BY created_at DESC")
    rows = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT status,COUNT(*) AS cnt FROM jobs WHERE archived_at IS NULL GROUP BY status")
    counts = {r["status"]: r["cnt"] for r in cur.fetchall()}
    cur.execute("SELECT COUNT(*) AS cnt FROM jobs WHERE archived_at IS NULL")
    total = cur.fetchone()["cnt"]
    conn.close()
    return jsonify({"jobs": rows, "total": total, "counts": counts})


@app.route("/api/jobs/<int:job_id>/archive", methods=["POST"])
def api_job_archive(job_id):
    """Move a job to the archive. Reversible via /unarchive."""
    now  = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT job_number FROM jobs WHERE id=?", (job_id,))
    row = cur.fetchone()
    if not row: conn.close(); return jsonify({"error": "Not found"}), 404
    cur.execute("UPDATE jobs SET archived_at=?, updated_at=? WHERE id=?", (now, now, job_id))
    conn.commit(); conn.close()
    return jsonify({"success": True, "archived_at": now, "job_number": row["job_number"]})


@app.route("/api/jobs/<int:job_id>/unarchive", methods=["POST"])
def api_job_unarchive(job_id):
    """Restore a job from the archive back to the active dashboard."""
    now  = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT job_number FROM jobs WHERE id=?", (job_id,))
    row = cur.fetchone()
    if not row: conn.close(); return jsonify({"error": "Not found"}), 404
    cur.execute("UPDATE jobs SET archived_at=NULL, updated_at=? WHERE id=?", (now, job_id))
    conn.commit(); conn.close()
    return jsonify({"success": True, "job_number": row["job_number"]})


@app.route("/api/archive")
def api_archive():
    """Return all archived jobs with optional search."""
    q      = request.args.get("q",        "").strip()
    cust   = request.args.get("customer", "").strip()
    yr     = request.args.get("year",     "").strip()
    conn   = get_db(); cur = conn.cursor()
    sql    = "SELECT * FROM jobs WHERE archived_at IS NOT NULL"
    params = []
    if cust:
        sql += " AND customer=?"; params.append(cust)
    if yr:
        sql += " AND substr(archived_at,1,4)=?"; params.append(yr)
    if q:
        sql += (" AND (job_number LIKE ? OR customer LIKE ? OR title LIKE ?"
                " OR job_ticket LIKE ? OR po_number LIKE ? OR upc LIKE ?)")
        p = f"%{q}%"
        params += [p, p, p, p, p, p]
    sql += " ORDER BY archived_at DESC"
    cur.execute(sql, params)
    rows = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT COUNT(*) AS cnt FROM jobs WHERE archived_at IS NOT NULL")
    total = cur.fetchone()["cnt"]
    cur.execute("SELECT DISTINCT customer FROM jobs WHERE archived_at IS NOT NULL ORDER BY customer")
    customers = [r["customer"] for r in cur.fetchall()]
    cur.execute("SELECT DISTINCT substr(archived_at,1,4) AS yr FROM jobs WHERE archived_at IS NOT NULL ORDER BY yr DESC")
    years = [r["yr"] for r in cur.fetchall()]
    conn.close()
    return jsonify({"jobs": rows, "total": total, "shown": len(rows),
                    "customers": customers, "years": years})


def _create_job_internal(data: dict) -> dict:
    """
    Core job creation logic — does all the work:
      • Validates input
      • Creates job DB row
      • Allocates serial numbers
      • Creates Z: drive folder + subfolders
      • Generates XLSX, checklist HTML, roll tracker HTML
      • Auto-matches BarTender template
      • Auto-deducts shelf inventory

    Returns the same shape the API used to return — including any errors per
    sub-step. The caller decides whether to commit a 200 or 4xx HTTP response.

    Used by both /api/jobs/create (single) and /api/jobs/batch-create (many).
    """
    customer = (data.get("customer") or "").strip()
    title    = (data.get("title")    or "").strip()
    if not customer: return {"error": "Customer is required", "_http": 400}
    if not title:    return {"error": "Job title is required", "_http": 400}

    job_ticket   = (data.get("job_ticket")  or "").strip() or None
    priority     = data.get("priority", "Medium")
    due_date     = data.get("due_date") or None
    notes        = (data.get("notes") or "").strip() or None
    upc          = (data.get("upc")   or "").strip() or None
    quantity     = data.get("quantity")
    lpr          = data.get("lpr")
    qty_db       = data.get("qty_db")
    start_serial = data.get("start_serial")
    overage_pct  = float(data.get("overage_pct") or 0)
    label_size   = (data.get("label_size")   or "").strip() or None
    inlay_type   = (data.get("inlay_type")   or "").strip() or None
    part_number  = (data.get("part_number")  or "").strip() or None
    po_number    = (data.get("po_number")    or "").strip() or None

    if upc and (len(upc) != 12 or not upc.isdigit()):
        return {"error": "UPC must be exactly 12 digits", "_http": 400}

    conn = get_db(); cur = conn.cursor()
    job_number = next_job_number(cur)

    # ── Folder structure ──────────────────────────────────────────────────────
    date_prefix = datetime.now().strftime("%m.%d.%y")
    middle = po_number or job_ticket or job_number
    if job_ticket and job_ticket != middle:
        right = job_ticket
    else:
        right = job_number
    job_folder_name = f"{date_prefix} - {middle} - {right}"

    if label_size:
        job_dir = os.path.join(Z_DRIVE_BASE, customer, label_size, job_folder_name)
    else:
        job_dir = os.path.join(Z_DRIVE_BASE, customer, job_folder_name)

    folder_created = False
    folder_error   = None
    db_files_info  = None
    db_files_error = None
    adj_qty        = None

    try:
        for sub in ["", "Data", "Print", "Proof"]:
            os.makedirs(os.path.join(job_dir, sub), exist_ok=True)
        folder_created = True
    except Exception as e:
        folder_error = str(e)

    # ── Serial allocation ─────────────────────────────────────────────────────
    serial_alloc = None
    serial_error = None
    start_serial = None
    if upc and quantity is not None:
        try:
            adj_qty = int(quantity)
            if overage_pct > 0:
                adj_qty = int(round(adj_qty * (1 + overage_pct / 100.0)))
            ov_note = f'+{overage_pct}%' if overage_pct > 0 else 'base'
            serial_alloc = allocate_serials(upc, job_number, adj_qty, ov_note)
            start_serial = serial_alloc['start']
        except Exception as e:
            serial_error = str(e)

    # ── Encoding DB files ─────────────────────────────────────────────────────
    if (folder_created and upc and quantity is not None
            and start_serial is not None and qty_db is not None):
        try:
            db_files_info = generate_db_files(
                job_dir      = job_dir,
                upc          = upc,
                quantity     = int(quantity),
                start_serial = int(start_serial),
                qty_db       = int(qty_db),
                lpr          = int(lpr) if lpr is not None else int(quantity),
                overage_pct  = overage_pct,
            )
        except Exception as e:
            db_files_error = str(e)

    # ── Checklist HTML ────────────────────────────────────────────────────────
    checklist_info = None
    if folder_created:
        checklist_info = generate_checklist_html(job_dir, {
            "job_number": job_number, "customer": customer, "title": title,
            "job_ticket": job_ticket, "po_number": po_number,
            "part_number": part_number, "inlay_type": inlay_type,
            "label_size": label_size, "upc": upc,
            "quantity":     int(quantity)     if quantity     is not None else 0,
            "lpr":          int(lpr)          if lpr          is not None else 0,
            "qty_db":       int(qty_db)       if qty_db       is not None else 0,
            "start_serial": int(start_serial) if start_serial is not None else 0,
            "due_date": due_date, "overage_pct": overage_pct,
        })

    # ── Roll tracker HTML ─────────────────────────────────────────────────────
    roll_tracker_info = None
    if (folder_created and upc and quantity is not None
            and lpr is not None and start_serial is not None and not serial_error):
        roll_tracker_info = generate_roll_tracker(job_dir, {
            "job_number": job_number, "customer": customer,
            "job_ticket": job_ticket, "po_number": po_number,
            "part_number": part_number, "inlay_type": inlay_type,
            "label_size": label_size, "due_date": due_date,
            "title": title, "upc": upc,
            "quantity": int(quantity), "lpr": int(lpr),
            "qty_db": int(qty_db) if qty_db is not None else int(quantity),
            "start_serial": int(start_serial),
            "overage_pct":  overage_pct,
        })

    # ── Insert job row ────────────────────────────────────────────────────────
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    try:
        cur.execute("""INSERT INTO jobs
            (job_number,job_ticket,title,customer,status,priority,due_date,notes,
             upc,quantity,lpr,qty_db,start_serial,overage_pct,
             label_size,inlay_type,part_number,po_number,folder_path,
             created_at,updated_at)
            VALUES (?,?,?,?,'Pending',?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", (
            job_number, job_ticket, title, customer, priority,
            due_date, notes, upc,
            int(quantity)     if quantity     is not None else None,
            int(lpr)          if lpr          is not None else None,
            int(qty_db)       if qty_db       is not None else None,
            int(start_serial) if start_serial is not None else None,
            overage_pct, label_size, inlay_type, part_number, po_number,
            job_dir, now, now,
        ))
        conn.commit()
        cur.execute("SELECT * FROM jobs WHERE id=?", (cur.lastrowid,))
        new_job = dict(cur.fetchone())
        conn.close()
    except Exception as e:
        conn.close()
        return {"error": f"DB error: {e}", "_http": 500}

    # ── Auto-match template ───────────────────────────────────────────────────
    template_result = None
    if folder_created:
        try:
            _c = get_db(); _cur = _c.cursor()
            _cur.execute("""
                SELECT r.*, t.name AS template_name, t.file_path,
                       t.active AS template_active, r.active AS rule_active
                FROM btw_rules r JOIN btw_templates t ON t.id = r.template_id
                WHERE r.active=1 AND t.active=1
            """)
            rules = [dict(r) for r in _cur.fetchall()]
            _c.close()
            job_stub = {"customer": customer, "upc": upc or "",
                        "label_size": label_size or "", "inlay_type": inlay_type or ""}
            matches = match_templates(rules, job_stub)
            if matches:
                best     = matches[0]
                copy_res = copy_template_to_job(
                    best["file_path"], job_dir, job_number, best["template_name"]
                )
                _c2 = get_db(); _cur2 = _c2.cursor()
                _cur2.execute("""INSERT INTO btw_job_assignments
                    (job_id, template_id, rule_id, score, dest_path, assigned_at)
                    VALUES (?,?,?,?,?,?)""",
                    (new_job["id"], best["template_id"], best["id"],
                     best["score"], copy_res.get("dest_path"), now))
                _c2.commit(); _c2.close()
                template_result = {
                    "matched":       True,
                    "template_name": best["template_name"],
                    "template_id":   best["template_id"],
                    "score":         best["score"],
                    "all_matches":   len(matches),
                    "file_copied":   copy_res["success"],
                    "dest_path":     copy_res.get("dest_path"),
                    "copy_error":    copy_res.get("error"),
                    "alternatives":  [m["template_name"] for m in matches[1:3]],
                }
            else:
                template_result = {"matched": False}
        except Exception as e:
            template_result = {"matched": False, "error": str(e)}

    # ── Auto-deplete shelf inventory ──────────────────────────────────────────
    if folder_created and inlay_type and adj_qty is not None:
        try:
            _c = get_db(); _cur = _c.cursor()
            _cur.execute("""SELECT * FROM shelf_materials
                            WHERE active=1
                            AND match_inlay_type IS NOT NULL
                            AND match_inlay_type != ''""")
            for mat in _cur.fetchall():
                pattern = (mat["match_inlay_type"] or "").lower().strip()
                if pattern and pattern in (inlay_type or "").lower():
                    deduct  = -adj_qty
                    new_qty = max(0, mat["current_qty"] + deduct)
                    _ts     = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                    _cur.execute(
                        "UPDATE shelf_materials SET current_qty=?, updated_at=? WHERE id=?",
                        (new_qty, _ts, mat["id"]))
                    _cur.execute("""INSERT INTO shelf_transactions
                        (material_id, transaction_type, quantity_change, quantity_after,
                         job_id, note, created_at)
                        VALUES (?, ?, ?, ?, ?, ?, ?)""",
                        (mat["id"], "job_depletion", deduct, new_qty,
                         new_job["id"], f"Auto-deducted by {job_number}", _ts))
            _c.commit(); _c.close()
        except Exception:
            pass

    return {
        "success":         True,
        "job":             new_job,
        "folder_created":  folder_created,
        "folder_path":     job_dir,
        "folder_error":    folder_error,
        "serial_alloc":    serial_alloc,
        "serial_error":    serial_error,
        "overage_pct":     overage_pct,
        "db_files":        db_files_info,
        "db_files_error":  db_files_error,
        "checklist":       checklist_info,
        "roll_tracker":    roll_tracker_info,
        "template_result": template_result,
    }


@app.route("/api/jobs/create", methods=["POST"])
def api_create_job():
    """Single-job creation — delegates to _create_job_internal()."""
    data   = request.get_json(silent=True) or {}
    result = _create_job_internal(data)
    if "_http" in result:
        status = result.pop("_http")
        return jsonify(result), status
    return jsonify(result), 201


@app.route("/api/jobs/batch-create", methods=["POST"])
def api_batch_create_jobs():
    """
    Create multiple jobs at once. Each row is processed independently;
    one failure does not abort the others.

    Request:  { "jobs": [ {<job payload>}, {<job payload>}, ... ] }
    Response: { "success": True, "results": [
                    { "ok": True,  "row": 0, "job_number": "JOB-0042", "...":... },
                    { "ok": False, "row": 1, "error": "..." },
                    ...
                ],
                "summary": { "total":N, "created":X, "failed":Y } }
    """
    data = request.get_json(silent=True) or {}
    jobs = data.get("jobs") or []
    if not isinstance(jobs, list) or not jobs:
        return jsonify({"error": "Expected 'jobs' to be a non-empty list"}), 400
    if len(jobs) > 100:
        return jsonify({"error": "Maximum 100 jobs per batch"}), 400

    results = []
    created = 0
    failed  = 0

    for idx, payload in enumerate(jobs):
        try:
            r = _create_job_internal(payload or {})
            if r.get("success"):
                created += 1
                results.append({
                    "ok":             True,
                    "row":            idx,
                    "job_number":     r["job"]["job_number"],
                    "job_id":         r["job"]["id"],
                    "folder_path":    r.get("folder_path"),
                    "folder_created": r.get("folder_created", False),
                    "serial_alloc":   r.get("serial_alloc"),
                    "template":       (r.get("template_result") or {}).get("template_name"),
                })
            else:
                failed += 1
                results.append({
                    "ok":    False,
                    "row":   idx,
                    "error": r.get("error", "Unknown error"),
                })
        except Exception as e:
            failed += 1
            results.append({"ok": False, "row": idx, "error": str(e)})

    return jsonify({
        "success": True,
        "results": results,
        "summary": {"total": len(jobs), "created": created, "failed": failed},
    }), 200




@app.route("/api/jobs/<int:job_id>")
def api_job_detail(job_id):
    conn=get_db(); cur=conn.cursor()
    cur.execute("SELECT * FROM jobs WHERE id=?",(job_id,))
    row=cur.fetchone(); conn.close()
    if not row: return jsonify({"error":"Not found"}),404
    job = dict(row)
    return jsonify({"job": job})


@app.route("/api/printer/test", methods=["POST"])
def api_printer_test():
    """Send a short ZPL test label to the printer to verify connectivity."""
    data = request.get_json(silent=True) or {}
    cfg  = _get_printer_cfg()
    ip   = (data.get("ip") or cfg["ip"]).strip()
    port = int(data.get("port") or cfg["port"])
    if not ip:
        return jsonify({"success": False, "error": "No printer IP provided"}), 400
    ts  = datetime.now().strftime("%m/%d/%y  %H:%M")
    pgl = (
        "~CLEAR\n"
        '~PR;"PRINTRONIX T600"\n'
        '~PR;"Printer Connected OK"\n'
        f'~PR;"Test sent: {ts}"\n'
        "~PRINT\n"
    )
    result = _send_label(ip, port, pgl)
    return jsonify(result), 200 if result["success"] else 502




@app.route("/api/jobs/<int:job_id>/status", methods=["PATCH"])
def api_job_status(job_id):
    """Update just the status of a job."""
    data   = request.get_json(silent=True) or {}
    status = (data.get("status") or "").strip()
    valid  = ["Pending", "In Progress", "Complete", "Cancelled", "On Hold"]
    if status not in valid:
        return jsonify({"error": f"Invalid status. Must be one of: {', '.join(valid)}"}), 400
    now  = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT id FROM jobs WHERE id=?", (job_id,))
    if not cur.fetchone():
        conn.close(); return jsonify({"error": "Not found"}), 404
    cur.execute("UPDATE jobs SET status=?, updated_at=? WHERE id=?", (status, now, job_id))
    conn.commit()
    cur.execute("SELECT * FROM jobs WHERE id=?", (job_id,))
    updated = dict(cur.fetchone())
    conn.close()
    return jsonify({"success": True, "job": updated})


@app.route("/api/jobs/<int:job_id>", methods=["PATCH"])
def api_job_edit(job_id):
    """Update editable fields on a job."""
    data = request.get_json(silent=True) or {}
    now  = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

    allowed = ["title", "job_ticket", "customer", "status", "priority",
               "due_date", "notes", "upc", "inlay_type", "part_number",
               "po_number", "label_size"]
    sets, vals = [], []
    for field in allowed:
        if field in data:
            sets.append(f"{field}=?")
            vals.append(data[field])
    if not sets:
        return jsonify({"error": "No valid fields to update"}), 400

    sets.append("updated_at=?"); vals.append(now)
    vals.append(job_id)

    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT id FROM jobs WHERE id=?", (job_id,))
    if not cur.fetchone():
        conn.close(); return jsonify({"error": "Not found"}), 404
    cur.execute(f"UPDATE jobs SET {', '.join(sets)} WHERE id=?", vals)
    conn.commit()
    cur.execute("SELECT * FROM jobs WHERE id=?", (job_id,))
    updated = dict(cur.fetchone())
    conn.close()
    return jsonify({"success": True, "job": updated})


@app.route("/api/jobs/<int:job_id>", methods=["DELETE"])
def api_job_delete(job_id):
    """Delete a job record from the database (does not delete Z: drive folder)."""
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT job_number, folder_path FROM jobs WHERE id=?", (job_id,))
    row = cur.fetchone()
    if not row:
        conn.close(); return jsonify({"error": "Not found"}), 404
    job_number  = row["job_number"]
    folder_path = row["folder_path"]
    cur.execute("DELETE FROM jobs WHERE id=?", (job_id,))
    conn.commit(); conn.close()
    return jsonify({"success": True, "job_number": job_number,
                    "note": "DB record deleted. Folder on Z: drive was NOT removed."})



@app.route("/api/jobs/<int:job_id>/open-folder", methods=["POST"])
def api_open_folder(job_id):
    """
    Open the job's Z: drive folder in Windows Explorer on the HOST machine.
    Only works when called from the server machine itself (or via the app on the host).
    Remote users clicking this will trigger it on the server — not their own machine.
    """
    import subprocess, platform
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT folder_path FROM jobs WHERE id=?", (job_id,))
    row = cur.fetchone(); conn.close()
    if not row:
        return jsonify({"error": "Job not found"}), 404
    folder = row["folder_path"]
    if not folder:
        return jsonify({"error": "No folder path recorded for this job"}), 400
    if not os.path.isdir(folder):
        return jsonify({"error": f"Folder does not exist on disk: {folder}", "path": folder}), 404
    try:
        if platform.system() == "Windows":
            subprocess.Popen(["explorer", folder])
        elif platform.system() == "Darwin":
            subprocess.Popen(["open", folder])
        else:
            subprocess.Popen(["xdg-open", folder])
        return jsonify({"success": True, "path": folder})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/jobs/<int:job_id>/folder-shortcut")
def api_folder_shortcut(job_id):
    """
    Return a folder shortcut file appropriate for the requesting platform.
    Windows → .url (Internet Shortcut), Mac → .webloc (plist XML).
    Both open the folder in Finder / Explorer when double-clicked.
    """
    import platform as _plat
    from flask import Response, request as _req
    from urllib.parse import quote

    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT job_number, folder_path FROM jobs WHERE id=?", (job_id,))
    row = cur.fetchone(); conn.close()
    if not row:
        return jsonify({"error": "Job not found"}), 404

    job_number  = row["job_number"]
    folder_path = row["folder_path"]
    if not folder_path:
        return jsonify({"error": "No folder path recorded for this job"}), 400

    # Normalise path to forward slashes for file:// URL
    url_path = folder_path.replace("\\", "/")
    if len(url_path) > 1 and url_path[1] == ":":
        file_url = "file:///" + url_path          # Windows: Z:/... → file:///Z:/...
    else:
        file_url = "file://" + url_path           # Unix: /Volumes/... → file:///Volumes/...

    parts = file_url.split("/")
    file_url_encoded = "/".join(quote(p, safe=":@!$&'()*+,;=") for p in parts)

    # Detect platform from User-Agent
    ua = _req.headers.get("User-Agent", "").lower()
    is_mac = "mac" in ua or "darwin" in ua or _plat.system() == "Darwin"

    # Folder base name for download filename
    folder_name = os.path.basename(folder_path.replace("\\", "/").rstrip("/")) or job_number

    if is_mac:
        # macOS .webloc — double-click opens in Finder
        content = (
            '<?xml version="1.0" encoding="UTF-8"?>\n'
            '<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" '
            '"http://www.apple.com/DTDs/PropertyList-1.0.dtd">\n'
            '<plist version="1.0">\n<dict>\n'
            f'\t<key>URL</key>\n\t<string>{file_url_encoded}</string>\n'
            '</dict>\n</plist>\n'
        )
        download_name = f"{folder_name}.webloc"
        mime = "application/octet-stream"
    else:
        # Windows .url — double-click opens in Explorer
        content = (
            "[InternetShortcut]\r\n"
            f"URL={file_url_encoded}\r\n"
            "IconIndex=0\r\n"
        )
        download_name = f"{folder_name}.url"
        mime = "application/octet-stream"

    return Response(
        content,
        mimetype=mime,
        headers={
            "Content-Disposition": f'attachment; filename="{download_name}"',
            "Cache-Control": "no-cache",
        }
    )


@app.route("/api/serial-registry")
def api_serial_registry():
    """Return summary of all UPC serial allocations."""
    try:
        return jsonify(get_registry_summary())
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/serial-registry/<upc>")
def api_serial_registry_upc(upc):
    """Return full allocation history for one UPC."""
    upc = upc.strip()
    hist = get_upc_history(upc)
    if hist is None:
        return jsonify({"error": f"No registry found for UPC {upc}",
                        "next_start": 26_000_000_001, "is_new": True}), 200
    return jsonify(hist)


@app.route("/api/validate-upc")
def api_validate_upc():
    """
    Validate a UPC-12 for SGTIN-96 EPC encoding correctness.

    Checks:
      1. Exactly 12 digits
      2. Check digit (GS1 mod-10 algorithm)
      3. EPC encode → decode round-trip produces the same UPC

    Returns { valid, error, check_digit_expected, check_digit_given, epc_sample }
    so the frontend can show a clear short message without technical detail.
    """
    upc = request.args.get("upc", "").strip()

    # ── 1. Format check ───────────────────────────────────────────────────────
    if not upc:
        return jsonify({"valid": False, "error": "No UPC provided"})
    if len(upc) != 12:
        return jsonify({"valid": False,
                        "error": f"UPC must be exactly 12 digits ({len(upc)} entered)"})
    if not upc.isdigit():
        return jsonify({"valid": False, "error": "UPC must contain digits only"})

    # ── 2. GS1 mod-10 check digit ─────────────────────────────────────────────
    digits      = [int(c) for c in upc]
    odd_sum     = sum(digits[i] for i in range(0, 11, 2))   # positions 1,3,5,7,9,11
    even_sum    = sum(digits[i] for i in range(1, 11, 2))   # positions 2,4,6,8,10
    check_calc  = (10 - ((odd_sum * 3 + even_sum) % 10)) % 10
    check_given = digits[11]

    if check_calc != check_given:
        return jsonify({
            "valid":                False,
            "error":               (f"Invalid check digit — digit 12 should be {check_calc}, "
                                    f"got {check_given}. "
                                    f"The correct UPC is {upc[:11]}{check_calc}."),
            "check_digit_expected": check_calc,
            "check_digit_given":    check_given,
            "corrected_upc":        upc[:11] + str(check_calc),
        })

    # ── 3. EPC round-trip verification ────────────────────────────────────────
    # Encode a test serial (serial 1) and decode it back
    try:
        from job_generators import generate_epc

        test_serial = 1
        epc_hex     = generate_epc(upc, test_serial)

        # Decode the 96-bit EPC back
        bits = bin(int(epc_hex, 16))[2:].zfill(96)

        # Layout: header(8) + filter(3) + partition(3) + company(24) + item(20) + serial(38)
        company_bits = bits[14:38]   # 24 bits
        item_bits    = bits[38:58]   # 20 bits
        serial_bits  = bits[58:96]   # 38 bits

        company_val = int(company_bits, 2)   # = 0 + upc[:6] as integer
        item_val    = int(item_bits,    2)   # = upc[6:11] as integer
        serial_val  = int(serial_bits,  2)

        # Reconstruct UPC digits (without check digit — we re-add it)
        company_str = str(company_val).zfill(7)   # 7 digits (leading "0" + 6 UPC digits)
        item_str    = str(item_val).zfill(5)       # 5 digits
        reconstructed_body = company_str[1:] + item_str  # drop leading "0", gives upc[:11]

        # Recompute check digit on reconstructed body
        rd = [int(c) for c in reconstructed_body]
        ro = sum(rd[i] for i in range(0, 11, 2))
        re_ = sum(rd[i] for i in range(1, 11, 2))
        reconstructed_check = (10 - ((ro * 3 + re_) % 10)) % 10
        reconstructed_upc   = reconstructed_body + str(reconstructed_check)

        if reconstructed_upc != upc:
            return jsonify({
                "valid": False,
                "error": (f"EPC round-trip mismatch — encoded as {epc_hex[:8]}…, "
                          f"decoded back as {reconstructed_upc} instead of {upc}. "
                          f"This UPC cannot be encoded to SGTIN-96 reliably."),
                "epc_sample":        epc_hex,
                "decoded_upc":       reconstructed_upc,
            })

        if serial_val != test_serial:
            return jsonify({
                "valid": False,
                "error": "Serial number round-trip mismatch — encoding is unreliable for this UPC.",
                "epc_sample": epc_hex,
            })

    except Exception as e:
        return jsonify({"valid": False, "error": f"EPC generation error: {e}"})

    # ── All checks passed ─────────────────────────────────────────────────────
    return jsonify({
        "valid":       True,
        "epc_sample":  epc_hex,
        "message":     f"Valid UPC-12 — EPC round-trip confirmed",
    })



@app.route("/api/upc-next-serial")
def api_upc_next_serial():
    upc = request.args.get("upc", "").strip()
    if not upc:
        return jsonify({"error": "upc param required"}), 400
    if len(upc) != 12 or not upc.isdigit():
        return jsonify({"error": "UPC must be exactly 12 digits"}), 400
    try:
        next_s = peek_next_start(upc)
        hist   = get_upc_history(upc)
        return jsonify({
            "upc":        upc,
            "next_start": next_s,
            "is_new_upc": hist is None,
            "last_end":   hist["last_end"] if hist else None,
            "allocations": hist["allocations"] if hist else 0,
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 500




# ══════════════════════════════════════════════════════════════════════════════
# Inventory API — weekly inlay/ribbon audit sessions
# ══════════════════════════════════════════════════════════════════════════════

@app.route("/api/inventory", methods=["GET"])
def api_inventory_list():
    """Return all audits with their line items, newest first."""
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM inventory_audits ORDER BY audit_date DESC, id DESC")
    audits = [dict(r) for r in cur.fetchall()]
    for a in audits:
        cur.execute("SELECT * FROM inventory_items WHERE audit_id=? ORDER BY material_type, id",
                    (a["id"],))
        a["items"] = [dict(r) for r in cur.fetchall()]
    conn.close()
    return jsonify({"audits": audits, "total": len(audits)})


@app.route("/api/inventory", methods=["POST"])
def api_inventory_create():
    """Create a new audit session with all its items in one call."""
    data       = request.get_json(silent=True) or {}
    audit_date = (data.get("audit_date") or "").strip()
    items      = data.get("items") or []
    if not audit_date:
        return jsonify({"error": "audit_date is required"}), 400
    if not items:
        return jsonify({"error": "At least one item is required"}), 400

    now  = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    conn = get_db(); cur = conn.cursor()
    cur.execute("INSERT INTO inventory_audits (audit_date, audited_by, created_at) VALUES (?,?,?)",
                (audit_date, data.get("audited_by") or None, now))
    conn.commit()
    aid = cur.lastrowid
    for item in items:
        name = (item.get("material_name") or "").strip()
        if not name: continue
        cur.execute("""INSERT INTO inventory_items
            (audit_id, material_type, material_name, quantity, unit)
            VALUES (?,?,?,?,?)""", (
            aid,
            (item.get("material_type") or "Other").strip(),
            name,
            int(item.get("quantity") or 0),
            (item.get("unit") or "units").strip(),
        ))
    conn.commit()
    cur.execute("SELECT * FROM inventory_audits WHERE id=?", (aid,))
    audit = dict(cur.fetchone())
    cur.execute("SELECT * FROM inventory_items WHERE audit_id=?", (aid,))
    audit["items"] = [dict(r) for r in cur.fetchall()]
    conn.close()
    return jsonify({"success": True, "audit": audit}), 201


@app.route("/api/inventory/<int:aid>", methods=["DELETE"])
def api_inventory_delete(aid):
    """Delete an entire audit session (cascades to items)."""
    conn = get_db(); cur = conn.cursor()
    cur.execute("DELETE FROM inventory_audits WHERE id=?", (aid,))
    conn.commit(); conn.close()
    return jsonify({"success": True})


# ── BarTender Template API
# ══════════════════════════════════════════════════════════════════════════════

@app.route("/api/templates/scan-dir")
def api_templates_scan_dir():
    """
    Recursively scan btw_template_dir for .btw files.
    Returns a tree structure of folders and files, with each file
    marked as already_registered if it's already in btw_templates.

    Response shape:
    {
      "root": "/path/to/dir",
      "tree": [
        { "type": "dir",  "name": "Folder A", "path": "...", "children": [...] },
        { "type": "file", "name": "abc.btw",  "path": "...", "already_registered": True,
          "template_id": 3, "template_name": "ABC Standard" }
      ],
      "total_files": 42,
      "error": null
    }
    """
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT value FROM app_settings WHERE key='btw_template_dir'")
    row = cur.fetchone()

    # Get all registered file paths for the already_registered flag
    cur.execute("SELECT id, name, file_path FROM btw_templates WHERE active=1")
    registered = {r["file_path"]: {"id": r["id"], "name": r["name"]}
                  for r in cur.fetchall()}
    conn.close()

    btw_dir = row["value"].strip() if row else ""
    if not btw_dir:
        return jsonify({"root": "", "tree": [], "total_files": 0,
                        "error": "No template directory configured. Set it in Settings → Shared Defaults."})

    if not os.path.isdir(btw_dir):
        return jsonify({"root": btw_dir, "tree": [], "total_files": 0,
                        "error": f"Directory not found: {btw_dir}"})

    def scan(directory):
        """Recursively build tree, folders before files, both sorted."""
        entries = []
        try:
            items = sorted(os.scandir(directory), key=lambda e: (not e.is_dir(), e.name.lower()))
        except PermissionError:
            return entries
        for item in items:
            if item.name.startswith("."):
                continue
            if item.is_dir(follow_symlinks=False):
                children = scan(item.path)
                if children:   # only include folders that have .btw files somewhere inside
                    entries.append({
                        "type":     "dir",
                        "name":     item.name,
                        "path":     item.path,
                        "children": children,
                    })
            elif item.is_file() and item.name.lower().endswith(".btw"):
                reg = registered.get(item.path)
                entries.append({
                    "type":               "file",
                    "name":               item.name,
                    "stem":               os.path.splitext(item.name)[0],
                    "path":               item.path,
                    "already_registered": bool(reg),
                    "template_id":        reg["id"]   if reg else None,
                    "template_name":      reg["name"] if reg else None,
                    "size_kb":            round(item.stat().st_size / 1024, 1),
                })
        return entries

    tree        = scan(btw_dir)
    total_files = sum(1 for f in Path(btw_dir).rglob("*.btw"))

    return jsonify({
        "root":        btw_dir,
        "tree":        tree,
        "total_files": total_files,
        "error":       None,
    })



@app.route("/api/templates", methods=["GET"])
def api_templates_list():
    conn = get_db(); cur = conn.cursor()
    cur.execute("""
        SELECT t.*,
               COUNT(DISTINCT r.id) AS rule_count,
               COUNT(DISTINCT a.id) AS use_count
        FROM btw_templates t
        LEFT JOIN btw_rules r ON r.template_id = t.id
        LEFT JOIN btw_job_assignments a ON a.template_id = t.id
        GROUP BY t.id
        ORDER BY t.name
    """)
    rows = [dict(r) for r in cur.fetchall()]
    conn.close()
    # Append live file info + thumbnail availability
    for r in rows:
        r["file_info"]     = get_template_file_info(r.get("file_path",""))
        r["has_thumbnail"] = bool(r.get("thumbnail_path") and
                                  os.path.isfile(r["thumbnail_path"]))
    return jsonify(rows)


@app.route("/api/templates", methods=["POST"])
def api_templates_create():
    data = request.get_json(silent=True) or {}
    name      = (data.get("name") or "").strip()
    file_path = (data.get("file_path") or "").strip()
    if not name:
        return jsonify({"error": "Template name is required"}), 400
    if not file_path:
        return jsonify({"error": "File path is required"}), 400
    # Validate — warn but don't block (file may be on Z: that isn't mounted)
    valid, msg = validate_btw_path(file_path)
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    conn = get_db(); cur = conn.cursor()
    cur.execute("""INSERT INTO btw_templates
        (name, file_path, description, notes, active, created_at, updated_at)
        VALUES (?,?,?,?,1,?,?)""",
        (name, file_path, data.get("description",""), data.get("notes",""), now, now))
    conn.commit()
    tid = cur.lastrowid
    cur.execute("SELECT * FROM btw_templates WHERE id=?", (tid,))
    row = dict(cur.fetchone())
    conn.close()
    return jsonify({"success": True, "template": row, "file_warning": None if valid else msg}), 201


@app.route("/api/templates/<int:tid>", methods=["GET"])
def api_templates_get(tid):
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM btw_templates WHERE id=?", (tid,))
    row = cur.fetchone(); conn.close()
    if not row: return jsonify({"error": "Not found"}), 404
    d = dict(row)
    d["file_info"] = get_template_file_info(d.get("file_path",""))
    d["has_thumbnail"] = bool(d.get("thumbnail_path") and
                              os.path.isfile(d["thumbnail_path"]))
    return jsonify(d)


# ── Template thumbnail endpoints ──────────────────────────────────────────────
THUMBNAIL_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                             "template_thumbnails")
ALLOWED_THUMB_EXT = {".png", ".jpg", ".jpeg", ".gif", ".webp"}
MAX_THUMB_BYTES   = 5 * 1024 * 1024   # 5MB cap


@app.route("/api/templates/<int:tid>/thumbnail", methods=["GET"])
def api_template_thumbnail_get(tid):
    """Serve the thumbnail image inline (used by <img> src in the UI)."""
    from flask import send_file, abort
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT thumbnail_path FROM btw_templates WHERE id=?", (tid,))
    row = cur.fetchone(); conn.close()
    if not row or not row["thumbnail_path"]:
        return abort(404)
    path = row["thumbnail_path"]
    if not os.path.isfile(path):
        return abort(404)
    return send_file(path, max_age=0)   # always fresh — replacements should reflect immediately


@app.route("/api/templates/<int:tid>/thumbnail", methods=["POST"])
def api_template_thumbnail_upload(tid):
    """
    Accept an image file via multipart form upload. Validates type and size,
    saves to template_thumbnails/{id}.{ext}, records path in DB.
    """
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400

    f = request.files["file"]
    if not f.filename:
        return jsonify({"error": "Empty filename"}), 400

    ext = os.path.splitext(f.filename)[1].lower()
    if ext not in ALLOWED_THUMB_EXT:
        return jsonify({"error": f"Unsupported file type. Allowed: {', '.join(sorted(ALLOWED_THUMB_EXT))}"}), 400

    # Verify template exists
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT id, thumbnail_path FROM btw_templates WHERE id=?", (tid,))
    row = cur.fetchone()
    if not row:
        conn.close(); return jsonify({"error": "Template not found"}), 404

    # Remove old thumbnail file if extension is changing
    old_path = row["thumbnail_path"]
    if old_path and os.path.isfile(old_path) and not old_path.endswith(ext):
        try: os.remove(old_path)
        except OSError: pass

    # Save new file
    os.makedirs(THUMBNAIL_DIR, exist_ok=True)
    new_path = os.path.join(THUMBNAIL_DIR, f"{tid}{ext}")

    # Stream to disk with size check
    f.save(new_path)
    if os.path.getsize(new_path) > MAX_THUMB_BYTES:
        os.remove(new_path)
        conn.close()
        return jsonify({"error": f"File too large (max {MAX_THUMB_BYTES // 1024 // 1024}MB)"}), 400

    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    cur.execute("UPDATE btw_templates SET thumbnail_path=?, updated_at=? WHERE id=?",
                (new_path, now, tid))
    conn.commit(); conn.close()
    return jsonify({"success": True, "thumbnail_path": new_path,
                    "size_kb": round(os.path.getsize(new_path) / 1024, 1)})


@app.route("/api/templates/<int:tid>/thumbnail", methods=["DELETE"])
def api_template_thumbnail_delete(tid):
    """Remove the thumbnail file and clear the DB reference."""
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT thumbnail_path FROM btw_templates WHERE id=?", (tid,))
    row = cur.fetchone()
    if row and row["thumbnail_path"] and os.path.isfile(row["thumbnail_path"]):
        try: os.remove(row["thumbnail_path"])
        except OSError: pass
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    cur.execute("UPDATE btw_templates SET thumbnail_path=NULL, updated_at=? WHERE id=?",
                (now, tid))
    conn.commit(); conn.close()
    return jsonify({"success": True})


@app.route("/api/templates/<int:tid>/detail")
def api_templates_get_detail(tid):
    """Full detail including rules and recent job assignment history."""
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM btw_templates WHERE id=?", (tid,))
    row = cur.fetchone()
    if not row:
        conn.close(); return jsonify({"error": "Not found"}), 404
    t = dict(row)
    cur.execute("SELECT * FROM btw_rules WHERE template_id=? ORDER BY priority", (tid,))
    t["rules"] = [dict(r) for r in cur.fetchall()]
    cur.execute("""
        SELECT a.*, j.job_number, j.customer, j.title
        FROM btw_job_assignments a
        JOIN jobs j ON j.id = a.job_id
        WHERE a.template_id=?
        ORDER BY a.assigned_at DESC LIMIT 50
    """, (tid,))
    t["history"] = [dict(r) for r in cur.fetchall()]
    t["file_info"] = get_template_file_info(t.get("file_path",""))
    t["has_thumbnail"] = bool(t.get("thumbnail_path") and
                              os.path.isfile(t["thumbnail_path"]))
    conn.close()
    return jsonify(t)


@app.route("/api/templates/<int:tid>", methods=["PATCH"])
def api_templates_update(tid):
    data = request.get_json(silent=True) or {}
    now  = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    allowed = ["name","file_path","description","notes","active"]
    sets, vals = [], []
    for f in allowed:
        if f in data:
            sets.append(f"{f}=?"); vals.append(data[f])
    if not sets:
        return jsonify({"error": "Nothing to update"}), 400
    sets.append("updated_at=?"); vals.append(now); vals.append(tid)
    conn = get_db(); cur = conn.cursor()
    cur.execute(f"UPDATE btw_templates SET {', '.join(sets)} WHERE id=?", vals)
    conn.commit()
    cur.execute("SELECT * FROM btw_templates WHERE id=?", (tid,))
    row = cur.fetchone(); conn.close()
    return jsonify({"success": True, "template": dict(row) if row else None})


@app.route("/api/templates/<int:tid>", methods=["DELETE"])
def api_templates_delete(tid):
    conn = get_db(); cur = conn.cursor()
    cur.execute("DELETE FROM btw_templates WHERE id=?", (tid,))
    conn.commit(); conn.close()
    return jsonify({"success": True})


# ── Template Rules ─────────────────────────────────────────────────────────────

@app.route("/api/template-rules", methods=["GET"])
def api_rules_list():
    conn = get_db(); cur = conn.cursor()
    cur.execute("""
        SELECT r.*, t.name AS template_name, t.file_path, t.active AS template_active
        FROM btw_rules r
        JOIN btw_templates t ON t.id = r.template_id
        ORDER BY r.priority, r.id
    """)
    rows = [dict(r) for r in cur.fetchall()]
    conn.close()
    return jsonify(rows)


@app.route("/api/template-rules", methods=["POST"])
def api_rules_create():
    data = request.get_json(silent=True) or {}
    tid  = data.get("template_id")
    if not tid:
        return jsonify({"error": "template_id is required"}), 400
    now  = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    conn = get_db(); cur = conn.cursor()
    cur.execute("""INSERT INTO btw_rules
        (template_id, name, match_customer, match_upc, match_label_size, match_inlay_type,
         priority, is_default, active, created_at)
        VALUES (?,?,?,?,?,?,?,?,1,?)""", (
        tid,
        data.get("name",""),
        (data.get("match_customer") or "").strip(),
        (data.get("match_upc")      or "").strip(),
        (data.get("match_label_size") or "").strip(),
        (data.get("match_inlay_type") or "").strip(),
        int(data.get("priority", 10)),
        1 if data.get("is_default") else 0,
        now
    ))
    conn.commit()
    rid = cur.lastrowid
    cur.execute("SELECT r.*, t.name AS template_name FROM btw_rules r JOIN btw_templates t ON t.id=r.template_id WHERE r.id=?", (rid,))
    row = cur.fetchone(); conn.close()
    return jsonify({"success": True, "rule": dict(row)}), 201


@app.route("/api/template-rules/<int:rid>", methods=["PATCH"])
def api_rules_update(rid):
    data = request.get_json(silent=True) or {}
    allowed = ["name","match_customer","match_upc","match_label_size",
               "match_inlay_type","priority","is_default","active","template_id"]
    sets, vals = [], []
    for f in allowed:
        if f in data:
            sets.append(f"{f}=?"); vals.append(data[f])
    if not sets:
        return jsonify({"error": "Nothing to update"}), 400
    vals.append(rid)
    conn = get_db(); cur = conn.cursor()
    cur.execute(f"UPDATE btw_rules SET {', '.join(sets)} WHERE id=?", vals)
    conn.commit()
    cur.execute("SELECT r.*, t.name AS template_name FROM btw_rules r JOIN btw_templates t ON t.id=r.template_id WHERE r.id=?", (rid,))
    row = cur.fetchone(); conn.close()
    return jsonify({"success": True, "rule": dict(row) if row else None})


@app.route("/api/template-rules/<int:rid>", methods=["DELETE"])
def api_rules_delete(rid):
    conn = get_db(); cur = conn.cursor()
    cur.execute("DELETE FROM btw_rules WHERE id=?", (rid,))
    conn.commit(); conn.close()
    return jsonify({"success": True})


# ── Template Matching ──────────────────────────────────────────────────────────

@app.route("/api/templates/match", methods=["POST"])
def api_templates_match():
    """Preview which templates would match a given set of job criteria."""
    data     = request.get_json(silent=True) or {}
    job_stub = {
        "customer":   (data.get("customer")   or "").strip(),
        "upc":        (data.get("upc")        or "").strip(),
        "label_size": (data.get("label_size") or "").strip(),
        "inlay_type": (data.get("inlay_type") or "").strip(),
    }
    conn = get_db(); cur = conn.cursor()
    cur.execute("""
        SELECT r.*, t.name AS template_name, t.file_path, t.description,
               t.active AS template_active, r.active AS rule_active
        FROM btw_rules r
        JOIN btw_templates t ON t.id = r.template_id
        WHERE r.active=1 AND t.active=1
    """)
    rules = [dict(r) for r in cur.fetchall()]
    conn.close()
    matches = match_templates(rules, job_stub)
    return jsonify({"matches": matches, "count": len(matches)})



# ══════════════════════════════════════════════════════════════════════════════
# Shelf Inventory API
# ══════════════════════════════════════════════════════════════════════════════

@app.route("/shelf-display")
def shelf_display_page():
    return render_template("shelf_display.html")


@app.route("/shelf/<location_id>")
def shelf_scan_page(location_id):
    return render_template("shelf_scan.html", location_id=location_id)


@app.route("/api/shelf/locations", methods=["GET"])
def api_shelf_locations():
    conn = get_db(); cur = conn.cursor()
    cur.execute("""
        SELECT l.*, GROUP_CONCAT(m.id) AS material_ids
        FROM shelf_locations l
        LEFT JOIN shelf_materials m ON m.location_id = l.id AND m.active=1
        GROUP BY l.id ORDER BY l.sort_order, l.id
    """)
    locs = [dict(r) for r in cur.fetchall()]
    # Attach materials
    for loc in locs:
        cur.execute("""SELECT * FROM shelf_materials WHERE location_id=? AND active=1
                       ORDER BY material_type, material_name""", (loc["id"],))
        loc["materials"] = [dict(r) for r in cur.fetchall()]
    conn.close()
    return jsonify(locs)


@app.route("/api/shelf/locations", methods=["POST"])
def api_shelf_location_create():
    data = request.get_json(silent=True) or {}
    lid  = (data.get("id") or "").strip().upper().replace(" ","")
    label = (data.get("label") or lid).strip()
    if not lid:
        return jsonify({"error": "Location ID is required"}), 400
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    conn = get_db(); cur = conn.cursor()
    try:
        cur.execute("INSERT INTO shelf_locations (id,label,sort_order,created_at) VALUES (?,?,?,?)",
                    (lid, label, int(data.get("sort_order",0)), now))
        conn.commit()
    except Exception as e:
        conn.close(); return jsonify({"error": str(e)}), 400
    conn.close()
    return jsonify({"success": True, "id": lid}), 201


@app.route("/api/shelf/locations/<lid>", methods=["PATCH","DELETE"])
def api_shelf_location_update(lid):
    conn = get_db(); cur = conn.cursor()
    if request.method == "DELETE":
        cur.execute("DELETE FROM shelf_locations WHERE id=?", (lid,))
        conn.commit(); conn.close()
        return jsonify({"success": True})
    data = request.get_json(silent=True) or {}
    cur.execute("UPDATE shelf_locations SET label=?, sort_order=? WHERE id=?",
                (data.get("label", lid), int(data.get("sort_order",0)), lid))
    conn.commit(); conn.close()
    return jsonify({"success": True})


@app.route("/api/shelf/materials", methods=["GET"])
def api_shelf_materials():
    conn = get_db(); cur = conn.cursor()
    cur.execute("""SELECT m.*, l.label AS location_label
                   FROM shelf_materials m JOIN shelf_locations l ON l.id=m.location_id
                   WHERE m.active=1 ORDER BY l.sort_order, m.material_type, m.material_name""")
    rows = [dict(r) for r in cur.fetchall()]
    conn.close()
    return jsonify(rows)


@app.route("/api/shelf/materials", methods=["POST"])
def api_shelf_material_create():
    data = request.get_json(silent=True) or {}
    lid  = (data.get("location_id") or "").strip()
    name = (data.get("material_name") or "").strip()
    mtype = (data.get("material_type") or "").strip()
    if not lid or not name or not mtype:
        return jsonify({"error": "location_id, material_type, and material_name required"}), 400
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    conn = get_db(); cur = conn.cursor()
    cur.execute("""INSERT INTO shelf_materials
        (location_id,material_type,material_name,match_inlay_type,unit,
         current_qty,par_qty,min_qty,low_qty,active,updated_at)
        VALUES (?,?,?,?,?,?,?,?,?,1,?)""", (
        lid, mtype, name,
        (data.get("match_inlay_type") or "").strip() or None,
        data.get("unit","labels"),
        int(data.get("current_qty",0)),
        int(data.get("par_qty",0)),
        int(data.get("min_qty",0)),
        int(data.get("low_qty",0)),
        now
    ))
    conn.commit()
    mid = cur.lastrowid
    cur.execute("SELECT * FROM shelf_materials WHERE id=?", (mid,))
    row = dict(cur.fetchone()); conn.close()
    return jsonify({"success": True, "material": row}), 201


@app.route("/api/shelf/materials/<int:mid>", methods=["PATCH","DELETE"])
def api_shelf_material_update(mid):
    conn = get_db(); cur = conn.cursor()
    if request.method == "DELETE":
        cur.execute("UPDATE shelf_materials SET active=0 WHERE id=?", (mid,))
        conn.commit(); conn.close()
        return jsonify({"success": True})
    data = request.get_json(silent=True) or {}
    now  = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    allowed = ["material_name","material_type","match_inlay_type",
               "unit","par_qty","min_qty","low_qty","location_id"]
    sets, vals = [], []
    for f in allowed:
        if f in data: sets.append(f"{f}=?"); vals.append(data[f])
    sets.append("updated_at=?"); vals.append(now); vals.append(mid)
    cur.execute(f"UPDATE shelf_materials SET {','.join(sets)} WHERE id=?", vals)
    conn.commit()
    cur.execute("SELECT * FROM shelf_materials WHERE id=?", (mid,))
    row = cur.fetchone(); conn.close()
    return jsonify({"success": True, "material": dict(row) if row else None})


@app.route("/api/shelf/materials/<int:mid>/adjust", methods=["POST"])
def api_shelf_adjust(mid):
    """Manual scan adjustment — called from QR mobile page and shelf tab."""
    data   = request.get_json(silent=True) or {}
    change = int(data.get("change", 0))
    ttype  = data.get("type", "adjustment")   # restock | adjustment | reconciliation
    note   = data.get("note") or None
    by     = data.get("created_by") or None
    now    = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM shelf_materials WHERE id=?", (mid,))
    mat = cur.fetchone()
    if not mat:
        conn.close(); return jsonify({"error": "Material not found"}), 404

    new_qty = max(0, mat["current_qty"] + change)
    cur.execute("UPDATE shelf_materials SET current_qty=?, updated_at=? WHERE id=?",
                (new_qty, now, mid))
    cur.execute("""INSERT INTO shelf_transactions
        (material_id,transaction_type,quantity_change,quantity_after,note,created_by,created_at)
        VALUES (?,?,?,?,?,?,?)""",
        (mid, ttype, change, new_qty, note, by, now))
    conn.commit()

    cur.execute("SELECT * FROM shelf_materials WHERE id=?", (mid,))
    row = dict(cur.fetchone()); conn.close()
    return jsonify({"success": True, "material": row, "new_qty": new_qty})


@app.route("/api/shelf/materials/<int:mid>/transactions", methods=["GET"])
def api_shelf_transactions(mid):
    conn = get_db(); cur = conn.cursor()
    cur.execute("""SELECT t.*, j.job_number
                   FROM shelf_transactions t
                   LEFT JOIN jobs j ON j.id = t.job_id
                   WHERE t.material_id=?
                   ORDER BY t.created_at DESC LIMIT 100""", (mid,))
    rows = [dict(r) for r in cur.fetchall()]
    conn.close()
    return jsonify(rows)


@app.route("/api/shelf/audit", methods=["POST"])
def api_shelf_audit():
    """
    Save a physical inventory count (reconciliation).
    Accepts: { note, counted_by, items: [{material_id, physical_count}] }
    For each item: records delta vs current_qty as a 'reconciliation' transaction,
    updates current_qty to the physical count.
    """
    data       = request.get_json(silent=True) or {}
    items      = data.get("items", [])
    note       = data.get("note", "Physical count").strip()
    counted_by = data.get("counted_by", "").strip() or None
    if not items:
        return jsonify({"error": "No items provided"}), 400

    now  = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    conn = get_db(); cur = conn.cursor()
    saved = []
    for item in items:
        mid   = int(item.get("material_id", 0))
        count = int(item.get("physical_count", 0))
        cur.execute("SELECT * FROM shelf_materials WHERE id=?", (mid,))
        mat = cur.fetchone()
        if not mat:
            continue
        delta = count - mat["current_qty"]
        cur.execute(
            "UPDATE shelf_materials SET current_qty=?, updated_at=? WHERE id=?",
            (count, now, mid))
        cur.execute("""INSERT INTO shelf_transactions
            (material_id, transaction_type, quantity_change, quantity_after,
             note, created_by, created_at)
            VALUES (?,?,?,?,?,?,?)""",
            (mid, "reconciliation", delta, count,
             f"Audit count: {note}", counted_by, now))
        saved.append({"id": mid, "new_qty": count, "delta": delta})

    conn.commit(); conn.close()
    return jsonify({"success": True, "items": saved, "count": len(saved)})



@app.route("/api/shelf/snapshot", methods=["GET"])
def api_shelf_snapshot():
    conn = get_db(); cur = conn.cursor()
    cur.execute("""
        SELECT m.*, l.label AS location_label, l.sort_order
        FROM shelf_materials m
        JOIN shelf_locations l ON l.id = m.location_id
        WHERE m.active=1
        ORDER BY l.sort_order, m.material_type, m.material_name
    """)
    rows = [dict(r) for r in cur.fetchall()]
    conn.close()
    return jsonify({"materials": rows, "ts": datetime.now().strftime('%H:%M:%S')})


# ── Cross-references: Templates ↔ Inventory ──────────────────────────────────

@app.route("/api/templates/<int:tid>/matching-inventory")
def api_template_matching_inventory(tid):
    """
    For a given template, return all shelf materials whose match_inlay_type
    overlaps with this template's rules' inlay_type criteria.

    Used by the Templates page to show "which inventory inlays does this
    template apply to?" in the template detail view.
    """
    conn = get_db(); cur = conn.cursor()

    # All inlay_type criteria configured on this template's rules
    cur.execute("""SELECT DISTINCT match_inlay_type FROM btw_rules
                   WHERE template_id=? AND active=1
                   AND match_inlay_type IS NOT NULL
                   AND match_inlay_type != ''""", (tid,))
    rule_inlays = [r["match_inlay_type"].lower().strip() for r in cur.fetchall()]

    # All active inlay-type shelf materials
    cur.execute("""SELECT * FROM shelf_materials
                   WHERE active=1 AND material_type='Inlay'""")
    mats = [dict(r) for r in cur.fetchall()]
    conn.close()

    # An inventory material matches if its match_inlay_type or material_name
    # contains any rule's inlay_type token, OR vice versa
    matched = []
    for mat in mats:
        mat_pattern = (mat.get("match_inlay_type") or mat.get("material_name") or "").lower()
        for ri in rule_inlays:
            if ri and (ri in mat_pattern or mat_pattern in ri):
                matched.append({
                    "id":            mat["id"],
                    "material_name": mat["material_name"],
                    "location_id":   mat["location_id"],
                    "current_qty":   mat["current_qty"],
                    "par_qty":       mat.get("par_qty", 0),
                    "low_qty":       mat.get("low_qty", 0),
                    "match_inlay_type": mat.get("match_inlay_type"),
                })
                break

    return jsonify({"matches": matched, "rule_inlay_types": rule_inlays})


@app.route("/api/shelf/materials/<int:mid>/matching-templates")
def api_material_matching_templates(mid):
    """
    For a given shelf material, return all BarTender templates whose rules
    would auto-match jobs using this material's inlay type.

    Used by the Inventory page to show "which templates exist for this inlay?"
    """
    conn = get_db(); cur = conn.cursor()

    cur.execute("SELECT * FROM shelf_materials WHERE id=?", (mid,))
    mat = cur.fetchone()
    if not mat:
        conn.close()
        return jsonify({"error": "Material not found"}), 404

    pattern = (mat["match_inlay_type"] or mat["material_name"] or "").lower().strip()
    if not pattern:
        conn.close()
        return jsonify({"matches": [], "material": dict(mat)})

    # Find all active rules whose inlay_type criterion overlaps
    cur.execute("""SELECT r.*, t.id AS t_id, t.name AS template_name,
                          t.file_path AS template_file, t.active AS t_active,
                          t.thumbnail_path
                   FROM btw_rules r
                   JOIN btw_templates t ON t.id = r.template_id
                   WHERE r.active=1 AND t.active=1
                   AND r.match_inlay_type IS NOT NULL
                   AND r.match_inlay_type != ''""")
    rules = [dict(r) for r in cur.fetchall()]
    conn.close()

    # Group by template (multiple rules could match)
    by_template = {}
    for r in rules:
        rule_p = (r["match_inlay_type"] or "").lower().strip()
        if rule_p and (rule_p in pattern or pattern in rule_p):
            tid = r["t_id"]
            if tid not in by_template:
                by_template[tid] = {
                    "template_id":    tid,
                    "template_name":  r["template_name"],
                    "file_path":      r["template_file"],
                    "has_thumbnail":  bool(r["thumbnail_path"] and
                                          os.path.isfile(r["thumbnail_path"])),
                    "matched_by":     [],
                }
            by_template[tid]["matched_by"].append(r["match_inlay_type"])

    return jsonify({
        "matches": list(by_template.values()),
        "material_pattern": pattern,
        "material": {"id": mat["id"], "material_name": mat["material_name"]},
    })


# ══════════════════════════════════════════════════════════════════════════════
# Tools — standalone file generation (no job required)
# ══════════════════════════════════════════════════════════════════════════════

@app.route("/api/tools/roll-tracker", methods=["POST"])
def api_tool_roll_tracker():
    """Generate a QC / Roll Tracker HTML and return it as a download."""
    import tempfile, shutil
    from flask import send_file
    data = request.get_json(silent=True) or {}
    tmp  = tempfile.mkdtemp()
    try:
        result = generate_roll_tracker(tmp, {
            "job_number":  data.get("job_number",  "STANDALONE"),
            "customer":    data.get("customer",    ""),
            "job_ticket":  data.get("job_ticket",  ""),
            "po_number":   data.get("po_number",   ""),
            "part_number": data.get("part_number", ""),
            "inlay_type":  data.get("inlay_type",  ""),
            "label_size":  data.get("label_size",  ""),
            "due_date":    data.get("due_date",    ""),
            "title":       data.get("title",       ""),
            "upc":         data.get("upc",         ""),
            "quantity":    int(data.get("quantity")    or 0),
            "lpr":         int(data.get("lpr")         or 0),
            "qty_db":      int(data.get("qty_db")      or 0),
            "start_serial":int(data.get("start_serial")or 0),
            "overage_pct": float(data.get("overage_pct") or 0),
        })
        if not result["success"]:
            return jsonify({"error": result["error"]}), 400
        fname = os.path.basename(result["path"])
        return send_file(result["path"], as_attachment=True,
                         download_name=fname, mimetype="text/html")
    except Exception as e:
        return jsonify({"error": str(e)}), 500
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


@app.route("/api/tools/checklist", methods=["POST"])
def api_tool_checklist():
    """Generate a standalone Encoding Checklist HTML and return it as a download."""
    import tempfile, shutil
    from flask import send_file
    data = request.get_json(silent=True) or {}
    tmp  = tempfile.mkdtemp()
    try:
        result = generate_checklist_html(tmp, {
            "job_number":  data.get("job_number",  "STANDALONE"),
            "customer":    data.get("customer",    ""),
            "job_ticket":  data.get("job_ticket",  ""),
            "po_number":   data.get("po_number",   ""),
            "part_number": data.get("part_number", ""),
            "inlay_type":  data.get("inlay_type",  ""),
            "label_size":  data.get("label_size",  ""),
            "due_date":    data.get("due_date",    ""),
            "title":       data.get("title",       ""),
            "upc":         data.get("upc",         ""),
            "quantity":    int(data.get("quantity")    or 0),
            "lpr":         int(data.get("lpr")         or 0),
            "qty_db":      int(data.get("qty_db")      or 0),
            "start_serial":int(data.get("start_serial")or 0),
            "overage_pct": float(data.get("overage_pct") or 0),
        })
        if not result["success"]:
            return jsonify({"error": result["error"]}), 400
        fname = os.path.basename(result["path"])
        return send_file(result["path"], as_attachment=True,
                         download_name=fname, mimetype="text/html")
    except Exception as e:
        return jsonify({"error": str(e)}), 500
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


@app.route("/api/tools/database", methods=["POST"])
def api_tool_database():
    """
    Generate encoding DB file(s) and return as download.
    Single file → direct download.  Multiple files → zip archive.
    """
    import tempfile, shutil, zipfile, io
    from flask import send_file
    data = request.get_json(silent=True) or {}
    upc          = (data.get("upc")          or "").strip()
    quantity     = int(data.get("quantity")    or 0)
    start_serial = int(data.get("start_serial")or 0)
    qty_db       = int(data.get("qty_db")      or quantity or 1)
    lpr          = int(data.get("lpr")         or quantity or 1)
    overage_pct  = float(data.get("overage_pct") or 0)

    if not upc or not quantity or not start_serial:
        return jsonify({"error": "UPC, quantity, and start serial are required"}), 400

    tmp = tempfile.mkdtemp()
    try:
        info = generate_db_files(
            job_dir      = tmp,
            upc          = upc,
            quantity     = quantity,
            start_serial = start_serial,
            qty_db       = qty_db,
            lpr          = lpr,
            overage_pct  = overage_pct,
        )
        files = info.get("files", [])
        if not files:
            return jsonify({"error": "No files generated"}), 500

        if len(files) == 1:
            fpath = files[0]
            ext   = "xlsx" if fpath.endswith(".xlsx") else "csv"
            mime  = ("application/vnd.openxmlformats-officedocument"
                     ".spreadsheetml.sheet" if ext == "xlsx" else "text/csv")
            return send_file(fpath, as_attachment=True,
                             download_name=os.path.basename(fpath), mimetype=mime)
        else:
            # Multiple files → zip
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
                for fpath in files:
                    zf.write(fpath, os.path.basename(fpath))
            buf.seek(0)
            zip_name = f"{upc}_DB_files.zip"
            return send_file(buf, as_attachment=True,
                             download_name=zip_name,
                             mimetype="application/zip")
    except Exception as e:
        return jsonify({"error": str(e)}), 500
    finally:
        shutil.rmtree(tmp, ignore_errors=True)



# ══════════════════════════════════════════════════════════════════════════════
# Analytics & Alerts API
# ══════════════════════════════════════════════════════════════════════════════

@app.route("/api/analytics")
def api_analytics():
    """Dashboard metrics derived from jobs + shelf tables."""
    conn = get_db(); cur = conn.cursor()

    # ── 1. Jobs completed per week (last 8 weeks) ─────────────────────────────
    cur.execute("""
        SELECT strftime('%Y-W%W', updated_at) AS week,
               COUNT(*) AS cnt
        FROM jobs
        WHERE status = 'Complete'
          AND updated_at >= date('now', '-8 weeks')
        GROUP BY week
        ORDER BY week
    """)
    weekly = [{"week": r["week"], "count": r["cnt"]} for r in cur.fetchall()]

    # ── 2. Jobs per customer (top 10 by total job count, all time) ────────────
    cur.execute("""
        SELECT customer,
               COUNT(*) AS total,
               SUM(CASE WHEN status='Complete' THEN 1 ELSE 0 END)    AS done,
               SUM(CASE WHEN status='In Progress' THEN 1 ELSE 0 END) AS active,
               SUM(CASE WHEN status='Pending' THEN 1 ELSE 0 END)     AS pending
        FROM jobs
        GROUP BY customer
        ORDER BY total DESC
        LIMIT 10
    """)
    customers = [dict(r) for r in cur.fetchall()]

    # ── 3. Average turnaround time (created_at → updated_at on Complete) ──────
    cur.execute("""
        SELECT created_at, updated_at
        FROM jobs
        WHERE status = 'Complete'
          AND created_at IS NOT NULL AND updated_at IS NOT NULL
        ORDER BY updated_at DESC
        LIMIT 50
    """)
    turns_days = []
    for r in cur.fetchall():
        try:
            t0 = datetime.strptime(r["created_at"], "%Y-%m-%d %H:%M:%S")
            t1 = datetime.strptime(r["updated_at"], "%Y-%m-%d %H:%M:%S")
            delta = (t1 - t0).total_seconds() / 86400.0
            if delta >= 0: turns_days.append(delta)
        except (ValueError, TypeError):
            pass
    avg_turn  = round(sum(turns_days) / len(turns_days), 1) if turns_days else None
    fast_turn = round(min(turns_days), 1) if turns_days else None
    slow_turn = round(max(turns_days), 1) if turns_days else None

    # ── 4. Overall totals ─────────────────────────────────────────────────────
    cur.execute("SELECT COUNT(*) AS c FROM jobs")
    total_jobs = cur.fetchone()["c"]
    cur.execute("SELECT COUNT(*) AS c FROM jobs WHERE status='Complete'")
    total_done = cur.fetchone()["c"]
    cur.execute("SELECT COUNT(*) AS c FROM jobs WHERE archived_at IS NULL AND status NOT IN ('Complete','Cancelled')")
    active_jobs = cur.fetchone()["c"]

    conn.close()
    return jsonify({
        "weekly":          weekly,
        "customers":       customers,
        "turnaround": {
            "avg_days":    avg_turn,
            "fastest":     fast_turn,
            "slowest":     slow_turn,
            "sample_size": len(turns_days),
        },
        "totals": {
            "all_time_jobs": total_jobs,
            "completed":     total_done,
            "active":        active_jobs,
        },
    })


@app.route("/api/alerts")
def api_alerts():
    """Materials below their warn/critical thresholds."""
    conn = get_db(); cur = conn.cursor()
    cur.execute("""
        SELECT m.*, l.label AS location_label
        FROM shelf_materials m
        JOIN shelf_locations l ON l.id = m.location_id
        WHERE m.active = 1
          AND (
            (m.low_qty > 0 AND m.current_qty < m.low_qty)
            OR
            (m.min_qty > 0 AND m.current_qty < m.min_qty)
          )
        ORDER BY
          CASE WHEN m.low_qty > 0 AND m.current_qty < m.low_qty THEN 0 ELSE 1 END,
          m.current_qty ASC
    """)
    alerts = []
    for r in cur.fetchall():
        d = dict(r)
        d["severity"] = "critical" if (d["low_qty"] > 0 and d["current_qty"] < d["low_qty"]) else "warn"
        alerts.append(d)
    conn.close()
    return jsonify({"alerts": alerts, "count": len(alerts)})



# ══════════════════════════════════════════════════════════════════════════════
# File Serve API — direct print/view from dashboard
# ══════════════════════════════════════════════════════════════════════════════

@app.route("/api/jobs/<int:job_id>/file/<path:filename>")
def api_job_file(job_id, filename):
    """
    Serve a file from inside the job's folder for inline view + print.
    Used by the dashboard print buttons. Path-traversal-safe.
    """
    from flask import send_file, abort, request as _req
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT folder_path FROM jobs WHERE id=?", (job_id,))
    row = cur.fetchone(); conn.close()
    if not row or not row["folder_path"]:
        return abort(404)

    folder = row["folder_path"]
    # Reject traversal attempts
    if ".." in filename or filename.startswith("/") or filename.startswith("\\"):
        return abort(400)

    target = os.path.normpath(os.path.join(folder, filename))
    if not target.startswith(os.path.normpath(folder)):
        return abort(400)
    if not os.path.isfile(target):
        return abort(404, description=f"File not found: {filename}")

    # If ?print=1, inject window.print() into HTML files
    if filename.lower().endswith(".html") and _req.args.get("print") == "1":
        with open(target, "r", encoding="utf-8") as f:
            content = f.read()
        # Inject auto-print before </body>
        snippet = ("\n<script>window.addEventListener('load',"
                   "()=>setTimeout(()=>window.print(),300));</script>\n")
        if "</body>" in content:
            content = content.replace("</body>", snippet + "</body>", 1)
        else:
            content += snippet
        from flask import Response
        return Response(content, mimetype="text/html")

    return send_file(target)



@app.route("/rewind")
def rewind_page():
    return render_template("rewind.html")


# ── Rewind room API ───────────────────────────────────────────────────────────

def _decode_epc(epc_hex: str) -> dict:
    """
    Decode a 24-char SGTIN-96 EPC hex string back to UPC + serial number.
    Returns { upc, serial, valid, error }.
    Does not touch the database.
    """
    epc_hex = epc_hex.strip().upper()
    # Strip any common Serial Magic prefixes/suffixes (whitespace, newlines)
    epc_hex = ''.join(c for c in epc_hex if c in '0123456789ABCDEF')

    if len(epc_hex) != 24:
        return {"valid": False, "error": f"Expected 24 hex chars, got {len(epc_hex)}"}

    try:
        bits        = bin(int(epc_hex, 16))[2:].zfill(96)
        company_val = int(bits[14:38], 2)   # 24 bits → gs1 company prefix
        item_val    = int(bits[38:58], 2)   # 20 bits → item reference
        serial_val  = int(bits[58:96], 2)   # 38 bits → serial number

        company_str = str(company_val).zfill(7)   # 7-digit company (0 + 6 UPC digits)
        item_str    = str(item_val).zfill(5)       # 5-digit item ref
        body        = company_str[1:] + item_str   # 11 digits (no check digit)

        # Recompute GS1 mod-10 check digit
        d    = [int(c) for c in body]
        odd  = sum(d[i] for i in range(0, 11, 2))
        even = sum(d[i] for i in range(1, 11, 2))
        chk  = (10 - ((odd * 3 + even) % 10)) % 10
        upc  = body + str(chk)

        return {"valid": True, "upc": upc, "serial": serial_val, "epc": epc_hex}
    except Exception as e:
        return {"valid": False, "error": str(e)}


@app.route("/api/rewind/jobs")
def api_rewind_jobs():
    """
    Return jobs that haven't been archived — available for rewind room selection.
    READ ONLY — never modifies job records.
    """
    conn = get_db(); cur = conn.cursor()
    cur.execute("""
        SELECT j.id, j.job_number, j.customer, j.title, j.upc,
               j.quantity, j.start_serial, j.overage_pct, j.lpr,
               j.label_size, j.inlay_type, j.status, j.created_at,
               (SELECT COUNT(*) FROM rewind_scans rs WHERE rs.job_id = j.id) AS scan_count,
               (SELECT MAX(rs.scanned_at) FROM rewind_scans rs WHERE rs.job_id = j.id) AS last_scan
        FROM jobs j
        WHERE j.archived_at IS NULL
        ORDER BY j.created_at DESC
        LIMIT 100
    """)
    rows = [dict(r) for r in cur.fetchall()]

    # Compute expected end serial for each job
    for r in rows:
        if r['start_serial'] and r['quantity']:
            qty = r['quantity']
            if r.get('overage_pct'):
                qty = int(round(qty * (1 + float(r['overage_pct']) / 100)))
            r['end_serial'] = r['start_serial'] + qty - 1
            r['adj_qty']    = qty
        else:
            r['end_serial'] = None
            r['adj_qty']    = r['quantity']

    conn.close()
    return jsonify(rows)


@app.route("/api/rewind/scan", methods=["POST"])
def api_rewind_scan():
    """
    Log a single EPC scan from the rewind room.
    ONLY writes to rewind_scans table — job and inventory data are never touched.
    """
    data     = request.get_json(silent=True) or {}
    job_id   = data.get("job_id")
    epc_raw  = (data.get("epc") or "").strip()
    operator = (data.get("operator") or "").strip() or None

    if not job_id or not epc_raw:
        return jsonify({"error": "job_id and epc are required"}), 400

    # Decode the EPC
    decoded = _decode_epc(epc_raw)

    # Fetch job details to check range (read-only)
    conn = get_db(); cur = conn.cursor()
    cur.execute("""SELECT id, upc, start_serial, quantity, overage_pct
                   FROM jobs WHERE id = ? AND archived_at IS NULL""", (job_id,))
    job = cur.fetchone()
    if not job:
        conn.close()
        return jsonify({"error": "Job not found"}), 404

    # Determine if serial is in expected range
    in_range = False
    range_info = {}
    if decoded["valid"] and job["start_serial"] and job["quantity"]:
        adj_qty   = int(job["quantity"])
        if job["overage_pct"]:
            adj_qty = int(round(adj_qty * (1 + float(job["overage_pct"]) / 100)))
        start = int(job["start_serial"])
        end   = start + adj_qty - 1
        in_range  = start <= decoded["serial"] <= end
        range_info = {"start": start, "end": end, "adj_qty": adj_qty}

        # Also check UPC matches
        if decoded["upc"] != job["upc"]:
            in_range = False
            decoded["upc_mismatch"] = True

    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    cur.execute("""INSERT INTO rewind_scans
        (job_id, epc_hex, serial_num, decoded_upc, in_range, operator, scanned_at)
        VALUES (?, ?, ?, ?, ?, ?, ?)""", (
        job_id,
        epc_raw,
        decoded.get("serial"),
        decoded.get("upc"),
        1 if in_range else 0,
        operator,
        now,
    ))
    conn.commit()

    # Running totals
    cur.execute("SELECT COUNT(*) FROM rewind_scans WHERE job_id=?", (job_id,))
    total = cur.fetchone()[0]
    cur.execute("SELECT COUNT(*) FROM rewind_scans WHERE job_id=? AND in_range=1", (job_id,))
    total_ok = cur.fetchone()[0]
    conn.close()

    return jsonify({
        "success":   True,
        "decoded":   decoded,
        "in_range":  in_range,
        "range":     range_info,
        "totals":    {"scanned": total, "ok": total_ok, "bad": total - total_ok},
    })


@app.route("/api/rewind/scans/<int:job_id>")
def api_rewind_scans(job_id):
    """Return scan log for a job. Read-only."""
    conn = get_db(); cur = conn.cursor()
    cur.execute("""SELECT * FROM rewind_scans WHERE job_id=?
                   ORDER BY scanned_at DESC LIMIT 200""", (job_id,))
    rows = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT COUNT(*) FROM rewind_scans WHERE job_id=? AND in_range=1", (job_id,))
    ok  = cur.fetchone()[0]
    cur.execute("SELECT COUNT(*) FROM rewind_scans WHERE job_id=?", (job_id,))
    tot = cur.fetchone()[0]
    conn.close()
    return jsonify({"scans": rows, "totals": {"scanned": tot, "ok": ok, "bad": tot - ok}})



@app.route("/api/events")
def api_events():
    def stream(q):
        # Send a heartbeat comment every 20s to keep proxies/NAT alive
        import time
        last_hb = time.time()
        try:
            while True:
                try:
                    msg = q.get(timeout=20)
                    yield msg
                except queue.Empty:
                    # Heartbeat — SSE comment lines start with ':'
                    yield ": heartbeat\n\n"
                    last_hb = time.time()
        except GeneratorExit:
            pass
        finally:
            sse_unsubscribe(q)

    q = sse_subscribe()
    # Send an immediate ping so the client knows the stream is live
    def gen():
        yield ": connected\n\n"
        yield from stream(q)

    return Response(
        stream_with_context(gen()),
        mimetype="text/event-stream",
        headers={
            "Cache-Control":    "no-cache",
            "X-Accel-Buffering":"no",   # disable nginx buffering if proxied
        }
    )



# ══════════════════════════════════════════════════════════════════════════════
# Backup API
# ══════════════════════════════════════════════════════════════════════════════

@app.route("/api/backup/settings", methods=["GET"])
def api_backup_settings_get():
    cfg = _get_backup_settings()
    return jsonify(cfg)


@app.route("/api/backup/settings", methods=["POST"])
def api_backup_settings_post():
    data     = request.get_json(silent=True) or {}
    bdir     = (data.get("dir") or "").strip()
    interval = int(data.get("interval", 24))
    auto     = bool(data.get("auto", True))
    _save_backup_settings(bdir, interval, auto)
    # Restart scheduler with new settings
    if auto and bdir:
        _start_backup_scheduler(interval, bdir)
    else:
        _backup_stop.set()
    broadcast("settings")
    return jsonify({"success": True})


@app.route("/api/backup/list", methods=["GET"])
def api_backup_list():
    cfg = _get_backup_settings()
    return jsonify({"backups": _list_backups(cfg["dir"]), "dir": cfg["dir"]})


@app.route("/api/backup/create", methods=["POST"])
def api_backup_create():
    data  = request.get_json(silent=True) or {}
    bdir  = (data.get("dir") or _get_backup_settings()["dir"] or "").strip()
    if not bdir:
        return jsonify({"error": "No backup directory configured"}), 400
    result = create_backup(bdir, label=data.get("label", ""))
    if result["success"]:
        broadcast("settings")
    return jsonify(result), 200 if result["success"] else 500


@app.route("/api/backup/restore", methods=["POST"])
def api_backup_restore():
    data    = request.get_json(silent=True) or {}
    bpath   = (data.get("path") or "").strip()
    if not bpath:
        return jsonify({"error": "No backup path provided"}), 400
    result  = restore_from_backup(bpath)
    if result["success"]:
        broadcast("jobs")
        broadcast("inventory")
        broadcast("analytics")
    return jsonify(result), 200 if result["success"] else 500


@app.route("/api/backup/delete", methods=["POST"])
def api_backup_delete():
    data  = request.get_json(silent=True) or {}
    bpath = (data.get("path") or "").strip()
    cfg   = _get_backup_settings()
    # Safety: only delete from the configured backup directory
    if not bpath or not cfg["dir"] or not bpath.startswith(cfg["dir"]):
        return jsonify({"error": "Invalid path"}), 400
    try:
        os.remove(bpath)
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/backup/download/<path:filename>")
def api_backup_download(filename):
    """Download a backup zip file directly."""
    from flask import send_file, abort
    cfg   = _get_backup_settings()
    fpath = os.path.join(cfg["dir"], os.path.basename(filename))
    if not cfg["dir"] or not os.path.isfile(fpath):
        return abort(404)
    return send_file(fpath, as_attachment=True,
                     download_name=os.path.basename(fpath),
                     mimetype="application/zip")


# ── Entry point ────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    validate_and_prepare()
    init_db()
    # Start auto-backup scheduler if configured
    _bcfg = _get_backup_settings()
    if _bcfg["auto"] and _bcfg["dir"]:
        _start_backup_scheduler(_bcfg["interval"], _bcfg["dir"])
    print(f"[APP] Listening on http://{HOST}:{PORT}")
    app.run(host=HOST, port=PORT, debug=False, threaded=True)
