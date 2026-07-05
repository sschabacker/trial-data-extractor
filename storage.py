"""
storage.py
==========
All persistence lives here. The Flask routes in app.py never touch the
database directly: they call these functions. That separation is the
"thin routes" idea: routes handle HTTP, this module handles data.

Why SQLite (rather than a spreadsheet + JSON sidecar):

  * A spreadsheet-backed store has to load, re-parse, and re-save the
    ENTIRE workbook for every PDF, which grows quadratically with the
    pile. A SQLite INSERT writes one row.
  * Splitting row data across a spreadsheet and a separate status file,
    joined by filename, means two sources of truth that can disagree.
    One table keeps them in sync.
  * SQLite writes are atomic (a transaction either fully happens or
    doesn't), so killing the app mid-batch can't corrupt the store the
    way interrupting an openpyxl save can corrupt an xlsx.
  * SQLite ships with Python (import sqlite3, no install). It's a whole
    database living in one ordinary file: tde.db.

Excel is an EXPORT format, generated fresh from the database whenever
you click Export.
"""

import io
import json
import os
import sqlite3

import openpyxl
from openpyxl.styles import PatternFill, Font

from config import (DB_FILE, LEGACY_EXCEL, LEGACY_STATUS,
                    EXPORT_HEADERS, FIELD_TO_HEADER, FIELD_ORDER)


# ── Connection helpers ───────────────────────────────────────────────────────

def get_conn():
    """Open a connection to the database file.

    row_factory = sqlite3.Row makes query results behave like dicts
    (row["year"]) instead of bare tuples (row[3]), which keeps the rest
    of the code readable.
    """
    conn = sqlite3.connect(DB_FILE)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    """Create the table if it doesn't exist yet. Safe to call every
    startup ("IF NOT EXISTS" makes it a no-op after the first time)."""
    with get_conn() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS files (
                filename    TEXT PRIMARY KEY,
                path        TEXT DEFAULT '',
                status      TEXT DEFAULT 'UNVERIFIED',
                note        TEXT DEFAULT '',
                format      TEXT DEFAULT 'AIR',   -- report layout tag
                year        TEXT DEFAULT '',
                product     TEXT DEFAULT '',
                crop        TEXT DEFAULT '',
                target      TEXT DEFAULT '',
                objective   TEXT DEFAULT '',
                location    TEXT DEFAULT '',
                country     TEXT DEFAULT '',
                cooperator  TEXT DEFAULT '',
                sources     TEXT,   -- JSON: {field: source line(s)}
                confidence  TEXT,   -- JSON: {field: ok/empty/ambiguous}
                cell_flags  TEXT DEFAULT '[]',    -- JSON: [field, ...] user-flagged cells
                added_at    TEXT DEFAULT (datetime('now')),
                updated_at  TEXT DEFAULT (datetime('now'))
            )
        """)
    # PRIMARY KEY on filename = the database itself refuses duplicate
    # filenames, so duplicate detection is enforced at the storage layer.
    _migrate_schema()


def _migrate_schema():
    """Add columns introduced after the first release to databases that
    predate them. SQLite has no 'ADD COLUMN IF NOT EXISTS', so we check the
    existing columns first. Safe to run every startup."""
    with get_conn() as conn:
        cols = {r["name"] for r in conn.execute("PRAGMA table_info(files)")}
        if "format" not in cols:
            conn.execute(
                "ALTER TABLE files ADD COLUMN format TEXT DEFAULT 'AIR'")
        if "cell_flags" not in cols:
            conn.execute(
                "ALTER TABLE files ADD COLUMN cell_flags TEXT DEFAULT '[]'")
        if "batch" not in cols:
            conn.execute(
                "ALTER TABLE files ADD COLUMN batch TEXT DEFAULT ''")


# ── Legacy migration ─────────────────────────────────────────────────────────

def migrate_legacy_if_needed():
    """If the database is empty but a legacy Excel export exists, import
    it (plus statuses/paths from the legacy status file). Runs once; after
    that the table has rows and this becomes a no-op. Returns rows imported."""
    with get_conn() as conn:
        count = conn.execute("SELECT COUNT(*) FROM files").fetchone()[0]
    if count > 0 or not os.path.exists(LEGACY_EXCEL):
        return 0

    status_store = {}
    if os.path.exists(LEGACY_STATUS):
        with open(LEGACY_STATUS) as f:
            status_store = json.load(f)

    wb = openpyxl.load_workbook(LEGACY_EXCEL, read_only=True)
    ws = wb.active
    headers = [c.value for c in next(ws.iter_rows(max_row=1))]
    header_to_field = {v: k for k, v in FIELD_TO_HEADER.items()}

    imported = 0
    with get_conn() as conn:
        for raw in ws.iter_rows(min_row=2, values_only=True):
            if not any(raw):
                continue
            rec = dict(zip(headers, raw))
            fname = rec.get("Original or Reference File Name") or ""
            if not fname:
                continue
            entry = status_store.get(fname, {})
            fields = {f: str(rec.get(h) or "")
                      for h, f in header_to_field.items()}
            conn.execute("""
                INSERT OR IGNORE INTO files
                  (filename, path, status, note,
                   year, product, crop, target, objective,
                   location, country, cooperator, sources, confidence)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,NULL,NULL)
            """, (fname, entry.get("path", ""),
                  entry.get("status", "UNVERIFIED"), entry.get("note", ""),
                  fields["year"], fields["product"], fields["crop"],
                  fields["target"], fields["objective"], fields["location"],
                  fields["country"], fields["cooperator"]))
            imported += 1
    # Migrated rows have sources/confidence = NULL because the legacy
    # store never kept them. The /check route backfills them lazily: the
    # first time you inspect a migrated row, it re-extracts and caches.
    return imported


# ── Reads ────────────────────────────────────────────────────────────────────

def _row_to_dict(row):
    d = dict(row)
    d["sources"] = json.loads(d["sources"]) if d["sources"] else None
    d["confidence"] = json.loads(d["confidence"]) if d["confidence"] else None
    d["cell_flags"] = json.loads(d["cell_flags"]) if d.get("cell_flags") else []
    # format may be absent on a row dict built before migration; default AIR.
    d["format"] = d.get("format") or "AIR"
    # Pre-compute the little triage numbers the table shows.
    if d["confidence"]:
        d["blanks"] = sum(1 for v in d["confidence"].values() if v == "empty")
        d["ambiguous"] = sum(1 for v in d["confidence"].values() if v == "ambiguous")
    else:
        # No cached confidence (migrated row): count empty values directly.
        d["blanks"] = sum(1 for f in FIELD_ORDER if not d.get(f))
        d["ambiguous"] = 0
    return d


def get_all():
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT * FROM files ORDER BY added_at, filename").fetchall()
    return [_row_to_dict(r) for r in rows]


# ── Batches ──────────────────────────────────────────────────────────────────
# Every row has a `batch`. '' is the active working set (what you're QC-ing now).
# "Clear batch list" stamps the active set with the next batch_NNN label, which
# drops it from the working view but keeps the data in the db and in exports.

def get_view(batch=""):
    """Rows for one batch. '' is the active/working set (not yet cleared)."""
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT * FROM files WHERE COALESCE(batch,'') = ? "
            "ORDER BY added_at, filename", (batch,)).fetchall()
    return [_row_to_dict(r) for r in rows]


def list_batches():
    """[{batch, count}] for every batch present, including '' (active)."""
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT COALESCE(batch,'') AS b, COUNT(*) AS n "
            "FROM files GROUP BY b").fetchall()
    return [{"batch": r["b"], "count": r["n"]} for r in rows]


def next_batch_label():
    nums = []
    for b in list_batches():
        if b["batch"].startswith("batch_"):
            try:
                nums.append(int(b["batch"].split("_")[1]))
            except (IndexError, ValueError):
                pass
    return f"batch_{(max(nums) + 1) if nums else 1:03d}"


def finalize_current_batch():
    """Stamp the active (uncleared) rows with the next batch label and drop them
    from the working view. Returns {batch, count} or None if nothing active."""
    active = get_view("")
    if not active:
        return None
    label = next_batch_label()
    with get_conn() as conn:
        conn.execute(
            "UPDATE files SET batch = ? WHERE COALESCE(batch,'') = ''", (label,))
    return {"batch": label, "count": len(active)}


def get_one(filename):
    with get_conn() as conn:
        row = conn.execute(
            "SELECT * FROM files WHERE filename = ?", (filename,)).fetchone()
    return _row_to_dict(row) if row else None


def existing_filenames():
    with get_conn() as conn:
        return {r["filename"] for r in
                conn.execute("SELECT filename FROM files").fetchall()}


def status_counts():
    """Authoritative banner numbers, straight from the database."""
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT status, COUNT(*) AS n FROM files GROUP BY status"
        ).fetchall()
    counts = {"UNVERIFIED": 0, "FLAGGED": 0, "VERIFIED": 0}
    for r in rows:
        if r["status"] in counts:
            counts[r["status"]] = r["n"]
    return counts


# ── Writes ───────────────────────────────────────────────────────────────────
# Note every query uses ? placeholders instead of f-strings. That's a
# "parameterized query": sqlite inserts the values safely, so a filename
# containing a quote character can't break (or hijack) the SQL.

def upsert_file(row):
    """Insert a freshly extracted row, or replace it if the filename
    already exists (used by the overwrite flow). 'Upsert' = update or
    insert in one statement."""
    with get_conn() as conn:
        conn.execute("""
            INSERT INTO files
              (filename, path, status, note, format,
               year, product, crop, target, objective,
               location, country, cooperator, sources, confidence, cell_flags)
            VALUES (?,?, 'UNVERIFIED', '', ?, ?,?,?,?,?,?,?,?,?,?, '[]')
            ON CONFLICT(filename) DO UPDATE SET
              path=excluded.path, status='UNVERIFIED', note='',
              format=excluded.format,
              year=excluded.year, product=excluded.product,
              crop=excluded.crop, target=excluded.target,
              objective=excluded.objective, location=excluded.location,
              country=excluded.country, cooperator=excluded.cooperator,
              sources=excluded.sources, confidence=excluded.confidence,
              cell_flags='[]',
              updated_at=datetime('now')
        """, (row["filename"], row["path"], row.get("format", "AIR"),
              row["year"], row["product"], row["crop"], row["target"],
              row["objective"], row["location"], row["country"],
              row["cooperator"],
              json.dumps(row["sources"]), json.dumps(row["confidence"])))


def update_extraction_cache(filename, sources, confidence):
    """Backfill the QC cache for a migrated row without touching the
    stored field values."""
    with get_conn() as conn:
        conn.execute("""
            UPDATE files SET sources = ?, confidence = ?,
                             updated_at = datetime('now')
            WHERE filename = ?
        """, (json.dumps(sources), json.dumps(confidence), filename))


def update_fields_preserve_status(row):
    """Refresh a row's extracted values (and format/sources/confidence) WITHOUT
    touching its QC state (status, note, cell_flags). This is what the bulk
    re-extract uses so verification work is preserved while values get the
    latest extractor's output."""
    with get_conn() as conn:
        conn.execute("""
            UPDATE files SET
              path = ?, format = ?,
              year = ?, product = ?, crop = ?, target = ?, objective = ?,
              location = ?, country = ?, cooperator = ?,
              sources = ?, confidence = ?,
              updated_at = datetime('now')
            WHERE filename = ?
        """, (row["path"], row.get("format", "AIR"),
              row["year"], row["product"], row["crop"], row["target"],
              row["objective"], row["location"], row["country"],
              row["cooperator"],
              json.dumps(row["sources"]), json.dumps(row["confidence"]),
              row["filename"]))


def set_status(filename, status, note=""):
    with get_conn() as conn:
        conn.execute("""
            UPDATE files SET status = ?, note = ?,
                             updated_at = datetime('now')
            WHERE filename = ?
        """, (status, note, filename))


def bulk_set_status(filenames, status, note=None):
    """Set status on many files at once. If a note is given (used by bulk
    flag), it's written to every selected row too."""
    with get_conn() as conn:
        if note is None:
            conn.executemany(
                "UPDATE files SET status = ?, updated_at = datetime('now') "
                "WHERE filename = ?",
                [(status, f) for f in filenames])
        else:
            conn.executemany(
                "UPDATE files SET status = ?, note = ?, "
                "updated_at = datetime('now') WHERE filename = ?",
                [(status, note, f) for f in filenames])


def set_field(filename, field, value):
    """Update a single extracted field's stored value (used by the
    'insert boilerplate objective' button). The field name is checked
    against a whitelist so it can't be used to write arbitrary columns."""
    allowed = {"year", "product", "crop", "target", "objective",
               "location", "country", "cooperator"}
    if field not in allowed:
        raise ValueError(f"Field not allowed: {field}")
    with get_conn() as conn:
        # The column name is safe (whitelisted above); the value is still
        # passed as a parameter to stay injection-proof.
        conn.execute(
            f"UPDATE files SET {field} = ?, updated_at = datetime('now') "
            "WHERE filename = ?", (value, filename))


def delete_file(filename):
    with get_conn() as conn:
        conn.execute("DELETE FROM files WHERE filename = ?", (filename,))


def toggle_cell_flag(filename, field):
    """Flip a manual per-cell flag on/off. These are user-applied 'eyeball
    this' marks, distinct from the auto blank/ambiguous confidence states.
    Returns the new list of flagged fields for this file (or None if the
    file/field is invalid)."""
    if field not in FIELD_ORDER:
        return None
    with get_conn() as conn:
        row = conn.execute(
            "SELECT cell_flags FROM files WHERE filename = ?",
            (filename,)).fetchone()
        if row is None:
            return None
        flags = json.loads(row["cell_flags"]) if row["cell_flags"] else []
        if field in flags:
            flags.remove(field)
        else:
            flags.append(field)
        conn.execute(
            "UPDATE files SET cell_flags = ?, updated_at = datetime('now') "
            "WHERE filename = ?", (json.dumps(flags), filename))
    return flags


# ── Export ───────────────────────────────────────────────────────────────────

def export_workbook():
    """Build the Excel file fresh from the database and return it as an
    in-memory byte stream. One worksheet per batch (active rows go on a
    "Current" sheet); filenames link to the source PDF; manually-flagged cells
    get a red fill so a downstream reviewer sees what to double-check."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)            # start clean; we add named sheets per batch
    gold = PatternFill("solid", fgColor="FFC000")
    red = PatternFill("solid", fgColor="FFC7CE")   # Excel's classic "bad" red
    bold = Font(bold=True)
    link_font = Font(color="0563C1", underline="single")

    header_to_field = {v: k for k, v in FIELD_TO_HEADER.items()}
    fname_col = EXPORT_HEADERS.index("Original or Reference File Name") + 1

    # Group rows by batch ('' = the active/working set).
    groups = {}
    for row in get_all():
        groups.setdefault(row.get("batch") or "", []).append(row)

    def sheet_order(label):
        if label == "":
            return (0, 0)                      # Current first
        if label.startswith("batch_"):
            try:
                return (1, int(label.split("_")[1]))
            except (IndexError, ValueError):
                pass
        return (2, label)

    for label in sorted(groups, key=sheet_order) or [""]:
        ws = wb.create_sheet(title=("Current" if label == "" else label)[:31])
        ws.append(EXPORT_HEADERS)
        for cell in ws[1]:
            cell.fill = gold
            cell.font = bold
        for row in groups.get(label, []):
            ws.append([
                row["filename"] if h == "Original or Reference File Name"
                else row[header_to_field[h]]
                for h in EXPORT_HEADERS
            ])
            r = ws.max_row
            path = row.get("path") or ""
            if path:
                cell = ws.cell(row=r, column=fname_col)
                cell.hyperlink = path
                cell.font = link_font
            flagged = set(row.get("cell_flags") or [])
            if flagged:
                for col, h in enumerate(EXPORT_HEADERS, start=1):
                    if header_to_field.get(h) in flagged:
                        ws.cell(row=r, column=col).fill = red

    if not wb.sheetnames:               # empty db: still return a valid file
        ws = wb.create_sheet(title="Current")
        ws.append(EXPORT_HEADERS)
        for cell in ws[1]:
            cell.fill = gold
            cell.font = bold

    stream = io.BytesIO()
    wb.save(stream)
    stream.seek(0)
    return stream
