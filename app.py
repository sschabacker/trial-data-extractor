"""
app.py
======
Flask wrapper for the Trial Data Extractor.
Run with: python app.py  ->  open http://localhost:5000

Routes are deliberately thin: parse the request, call extractor.py or
storage.py, shape the JSON response. All extraction logic lives in
extractor.py; all persistence lives in storage.py.

Key routes:
  * /check serves the cached extraction stored at add time, so opening a
    row doesn't re-parse the PDF.
  * /recheck re-runs extraction fresh and reports which fields changed vs
    what's stored (a quick regression check when you tweak the regex).
  * /apply_recheck overwrites the stored row with a fresh extraction.
  * /snippet renders a cropped PNG of the actual PDF region a field came
    from, so QC happens against the real document.
  * /bulk_verify handles the checkbox column.

On first launch, a legacy Excel/JSON store is imported if one is present.
"""

import io
import os
import re
import sys
import glob
import json
import webbrowser
from threading import Timer

from flask import (Flask, request, jsonify, render_template,
                   send_file, Response, stream_with_context)

import storage
from config import FIELD_ORDER, ACTIVE_INGREDIENT
from extractor import extract_all, results_to_row

import pdfplumber

# When packaged as a PyInstaller exe, the templates folder is unpacked
# to a temp dir that PyInstaller exposes as sys._MEIPASS. Point Flask
# there so render_template still finds index.html.
if getattr(sys, "frozen", False):
    app = Flask(__name__,
                template_folder=os.path.join(sys._MEIPASS, "templates"))
else:
    app = Flask(__name__)


# ── Helpers ──────────────────────────────────────────────────────────────────


def row_for_ui(row):
    """Shape a storage row into what the table needs (no big JSON blobs)."""
    return {
        "filename":   row["filename"],
        "path":       row["path"],
        "status":     row["status"],
        "note":       row["note"],
        "format":     row["format"],
        "blanks":     row["blanks"],
        "ambiguous":  row["ambiguous"],
        "cell_flags": row["cell_flags"],
        **{f: row[f] for f in FIELD_ORDER},
    }


def _persist_extraction(results, pdf_path, fmt="AIR"):
    """Store a fresh extraction. Returns the filename."""
    storage.upsert_file(results_to_row(results, pdf_path, fmt))
    return os.path.basename(pdf_path)


def process_one_pdf(pdf_path):
    """Extract a PDF and persist it. Returns the UI-shaped row."""
    results, fmt = extract_all(pdf_path)
    fname = _persist_extraction(results, pdf_path, fmt)
    return row_for_ui(storage.get_one(fname))


# ── Pages ────────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template("index.html",
                           active_ingredient=ACTIVE_INGREDIENT.capitalize())


@app.route("/load")
def load():
    batch = request.args.get("batch")
    if batch == "__all__":
        rows = storage.get_all()
    elif batch is None:
        rows = storage.get_view("")          # active working set by default
    else:
        rows = storage.get_view(batch)
    return jsonify([row_for_ui(r) for r in rows])


@app.route("/clear_batch", methods=["POST"])
def clear_batch():
    result = storage.finalize_current_batch()
    if not result:
        return jsonify({"error": "Nothing in the active list to clear."}), 400
    return jsonify({"ok": True, **result})


@app.route("/batches")
def batches():
    return jsonify(storage.list_batches())


# ── Adding files ─────────────────────────────────────────────────────────────

@app.route("/add", methods=["POST"])
def add():
    pdf_path = request.json.get("path", "").strip().strip('"\'')
    overwrite = request.json.get("overwrite", False)
    if not pdf_path or not os.path.exists(pdf_path):
        return jsonify({"error": "File not found"}), 400

    fname = os.path.basename(pdf_path)
    if fname in storage.existing_filenames() and not overwrite:
        # 409 = HTTP "Conflict": the frontend shows the overwrite modal.
        return jsonify({"duplicate": True, "filename": fname}), 409

    try:
        return jsonify(process_one_pdf(pdf_path))
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/add_folder", methods=["POST"])
def add_folder():
    folder = request.json.get("folder", "").strip().strip('"\'')
    if not folder or not os.path.isdir(folder):
        return jsonify({"error": "Folder not found"}), 400
    pdfs = sorted(glob.glob(os.path.join(folder, "*.pdf")))
    if not pdfs:
        return jsonify({"error": "No PDFs found in that folder"}), 400

    existing = storage.existing_filenames()
    new_paths = [p for p in pdfs if os.path.basename(p) not in existing]
    dupes = [p for p in pdfs if os.path.basename(p) in existing]
    return jsonify({
        "total": len(pdfs),
        "new": [os.path.basename(p) for p in new_paths],
        "new_paths": new_paths,
        "dupes": [os.path.basename(p) for p in dupes],
        "dupe_paths": dupes,
    })


@app.route("/process_folder_stream", methods=["POST"])
def process_folder_stream():
    """Stream results back one JSON line at a time (NDJSON) so the UI
    updates live. Now each file is one cheap SQLite insert instead of a
    full workbook re-save, so big batches stay fast start to finish."""
    paths = request.json.get("paths", [])

    def generate():
        total = len(paths)
        for i, pdf_path in enumerate(paths):
            fname = os.path.basename(pdf_path)
            try:
                row = process_one_pdf(pdf_path)
                payload = {"ok": True, "index": i, "total": total, **row}
            except Exception as e:
                payload = {"ok": False, "index": i, "total": total,
                           "filename": fname, "error": str(e)}
            yield json.dumps(payload) + "\n"

    return Response(stream_with_context(generate()),
                    mimetype="application/x-ndjson")


# ── QC checker ───────────────────────────────────────────────────────────────

@app.route("/check")
def check():
    """Instant checker data: stored values + the extraction cache saved
    at add time. Only parses the PDF if the cache is missing (e.g. a
    migrated row), then saves the cache for next time."""
    fname = request.args.get("filename", "")
    row = storage.get_one(fname)
    if not row:
        return jsonify({"error": "File not in the log"}), 404

    sources, confidence = row["sources"], row["confidence"]
    backfilled = False

    if sources is None:
        # Migrated row: no cache yet. Extract once and store it.
        if not row["path"] or not os.path.exists(row["path"]):
            return jsonify({
                "stored": {f: row[f] for f in FIELD_ORDER},
                "sources": None, "confidence": None,
                "status": row["status"], "note": row["note"],
                "warning": "PDF path unknown or moved, so source text "
                           "and snippets are unavailable for this row.",
            })
        results, _fmt = extract_all(row["path"])
        sources = {f: r.source for f, r in results.items()}
        confidence = {f: r.confidence for f, r in results.items()}
        storage.update_extraction_cache(fname, sources, confidence)
        backfilled = True

    return jsonify({
        "stored": {f: row[f] for f in FIELD_ORDER},
        "sources": sources,
        "confidence": confidence,
        "status": row["status"],
        "note": row["note"],
        "backfilled": backfilled,
    })


@app.route("/recheck")
def recheck():
    """Re-run extraction fresh and diff against stored values. Useful
    after editing extractor.py: changed fields = your change's effect."""
    fname = request.args.get("filename", "")
    row = storage.get_one(fname)
    if not row:
        return jsonify({"error": "File not in the log"}), 404
    if not row["path"] or not os.path.exists(row["path"]):
        return jsonify({"error": "PDF path not found. Was the file moved?"}), 404

    try:
        results, _fmt = extract_all(row["path"])
    except Exception as e:
        return jsonify({"error": str(e)}), 500

    fresh = {f: r.value for f, r in results.items()}
    return jsonify({
        "stored": {f: row[f] for f in FIELD_ORDER},
        "fresh": fresh,
        "sources": {f: r.source for f, r in results.items()},
        "confidence": {f: r.confidence for f, r in results.items()},
        "changed": [f for f in FIELD_ORDER if fresh[f] != (row[f] or "")],
        "status": row["status"],
        "note": row["note"],
    })


@app.route("/apply_recheck", methods=["POST"])
def apply_recheck():
    """Overwrite the stored row with a fresh extraction (after the user
    has seen the diff and clicked apply)."""
    fname = request.json.get("filename", "")
    row = storage.get_one(fname)
    if not row:
        return jsonify({"error": "File not in the log"}), 404
    if not row["path"] or not os.path.exists(row["path"]):
        return jsonify({"error": "PDF path not found"}), 404
    try:
        results, fmt = extract_all(row["path"])
        _persist_extraction(results, row["path"], fmt)
        return jsonify(row_for_ui(storage.get_one(fname)))
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ── Native pickers ───────────────────────────────────────────────────────────
# These open the normal Windows file/folder dialog so nobody has to
# copy-paste paths. tkinter ships with Python on Windows. If it's
# missing (some minimal installs), the buttons report that instead of
# crashing, and the paste-a-path inputs still work.

def _pick(kind):
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)   # dialog in front, not behind
        if kind == "folder":
            path = filedialog.askdirectory(title="Select folder containing PDFs")
        else:
            path = filedialog.askopenfilename(
                title="Select a PDF",
                filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")])
        root.destroy()
    except Exception as e:
        return None, f"Picker unavailable on this system ({e})"
    return (os.path.normpath(path) if path else ""), None


@app.route("/select_folder", methods=["POST"])
def select_folder():
    path, err = _pick("folder")
    if err:
        return jsonify({"error": err}), 501
    if not path:
        return jsonify({"cancelled": True})
    return jsonify({"folder": path})


@app.route("/select_file", methods=["POST"])
def select_file():
    path, err = _pick("file")
    if err:
        return jsonify({"error": err}), 501
    if not path:
        return jsonify({"cancelled": True})
    return jsonify({"path": path})


# ── Status updates ───────────────────────────────────────────────────────────
# Each of these returns fresh counts straight from the database, so the
# header banner always reflects stored truth, not client-side math.

@app.route("/verify", methods=["POST"])
def verify():
    storage.set_status(request.json.get("filename", ""), "VERIFIED")
    return jsonify({"ok": True, "counts": storage.status_counts()})


@app.route("/flag", methods=["POST"])
def flag():
    storage.set_status(request.json.get("filename", ""), "FLAGGED",
                       note=request.json.get("note", ""))
    return jsonify({"ok": True, "counts": storage.status_counts()})


@app.route("/bulk_verify", methods=["POST"])
def bulk_verify():
    filenames = request.json.get("filenames", [])
    storage.bulk_set_status(filenames, "VERIFIED")
    return jsonify({"ok": True, "count": len(filenames),
                    "counts": storage.status_counts()})


@app.route("/bulk_flag", methods=["POST"])
def bulk_flag():
    filenames = request.json.get("filenames", [])
    note = request.json.get("note", "")
    storage.bulk_set_status(filenames, "FLAGGED", note=note)
    return jsonify({"ok": True, "count": len(filenames),
                    "counts": storage.status_counts()})


@app.route("/set_objective", methods=["POST"])
def set_objective():
    """Save a value into the objective field (used by the boilerplate
    'insert' button). Returns the refreshed row for the table."""
    fname = request.json.get("filename", "")
    value = request.json.get("value", "")
    if not storage.get_one(fname):
        return jsonify({"error": "File not in the log"}), 404
    storage.set_field(fname, "objective", value)
    return jsonify(row_for_ui(storage.get_one(fname)))


@app.route("/toggle_cell_flag", methods=["POST"])
def toggle_cell_flag():
    """Flip a manual per-cell flag (the 'eyeball this value' red flag). These
    are separate from the auto blank/ambiguous states and ride into the Excel
    export as red-filled cells."""
    fname = request.json.get("filename", "")
    field = request.json.get("field", "")
    flags = storage.toggle_cell_flag(fname, field)
    if flags is None:
        return jsonify({"error": "File or field not found"}), 404
    return jsonify({"ok": True, "filename": fname, "cell_flags": flags})


@app.route("/reextract_all", methods=["POST"])
def reextract_all():
    """Re-run the current extractor over every file already in the log and
    refresh stored values, streaming one NDJSON line per file so the UI can
    show live progress. Modes:
      flag_changed (default): keep QC status, but bump a VERIFIED row to
                              FLAGGED if its values changed, so you re-glance
                              only what moved.
      keep:  refresh values, never change status.
      reset: clean slate (every row back to UNVERIFIED).
    """
    mode = (request.get_json(silent=True) or {}).get("mode", "flag_changed")
    existing = storage.get_all()
    total = len(existing)

    def generate():
        for i, old in enumerate(existing):
            path = old.get("path") or ""
            ok = True
            changed = reflagged = False
            if not path or not os.path.exists(path):
                ok = False
            else:
                try:
                    results, fmt = extract_all(path)
                    new_row = results_to_row(results, path, fmt)
                    changed = any((old.get(f) or "") != (new_row.get(f) or "")
                                  for f in FIELD_ORDER)
                    if mode == "reset":
                        _persist_extraction(results, path, fmt)
                    else:
                        storage.update_fields_preserve_status(new_row)
                        if (mode == "flag_changed" and changed
                                and old["status"] == "VERIFIED"):
                            storage.set_status(
                                old["filename"], "FLAGGED",
                                note="Re-extracted: values changed, re-check")
                            reflagged = True
                except Exception:
                    ok = False
            yield json.dumps({"ok": ok, "index": i, "total": total,
                              "filename": old["filename"],
                              "changed": changed, "reflagged": reflagged}) + "\n"

    return Response(stream_with_context(generate()),
                    mimetype="application/x-ndjson")


# ── PDF snippet images ───────────────────────────────────────────────────────

def _render_snippet(pdf_path, source_line):
    """Find the page region containing the first line of `source_line`
    and return a cropped PNG (as bytes). Returns None if not found."""
    first_line = source_line.strip().splitlines()[0]
    tokens = first_line.split()[:6]
    if not tokens:
        return None
    # Match the first few words separated by any whitespace, so we don't
    # depend on pdfplumber's exact spacing.
    pattern = r"\s+".join(re.escape(t) for t in tokens)

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            try:
                hits = page.search(pattern, regex=True, case=True)
            except Exception:
                hits = []
            if not hits:
                continue
            h = hits[0]
            pad = 16
            # Show a couple of neighboring lines above/below for context,
            # which helps when QC-ing against the surrounding layout.
            vpad = 30
            x0 = 24
            x1 = max(float(page.width) - 24, h["x1"] + pad)
            top = max(h["top"] - vpad, 0)
            bottom = min(h["bottom"] + vpad, float(page.height))
            try:
                # resolution=220 renders crisp enough to read when the
                # snippet is enlarged in the lightbox.
                img = page.crop((x0, top, x1, bottom)).to_image(resolution=220)
                buf = io.BytesIO()
                img.save(buf, format="PNG")
                buf.seek(0)
                return buf
            except Exception:
                return None
    return None


@app.route("/snippet")
def snippet():
    fname = request.args.get("filename", "")
    field = request.args.get("field", "")
    row = storage.get_one(fname)
    if not row or not row["sources"] or field not in row["sources"]:
        return jsonify({"error": "No source cached for this field"}), 404
    if not row["path"] or not os.path.exists(row["path"]):
        return jsonify({"error": "PDF path not found"}), 404
    source = row["sources"].get(field, "")
    if not source:
        return jsonify({"error": "Field had no source line"}), 404
    buf = _render_snippet(row["path"], source)
    if buf is None:
        return jsonify({"error": "Could not locate that text on a page"}), 404
    return send_file(buf, mimetype="image/png")


# ── Export ───────────────────────────────────────────────────────────────────

@app.route("/export")
def export():
    stream = storage.export_workbook()
    return send_file(
        stream, as_attachment=True,
        download_name="trial_data_export.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument"
                 ".spreadsheetml.sheet")


# ── Startup ──────────────────────────────────────────────────────────────────

def _open_browser():
    webbrowser.open("http://localhost:5000")


if __name__ == "__main__":
    storage.init_db()
    imported = storage.migrate_legacy_if_needed()
    frozen = getattr(sys, "frozen", False)
    print("=" * 54)
    print("  Trial Data Extractor  (SQLite-backed)")
    if imported:
        print(f"  Imported {imported} rows from a legacy Excel/status store")
    print("  Open: http://localhost:5000")
    print("=" * 54)

    # Pop the browser open once the server is up. In dev, Flask's
    # auto-reloader runs this script twice; WERKZEUG_RUN_MAIN is only
    # set in the process that actually serves, so we open once not twice.
    if frozen or os.environ.get("WERKZEUG_RUN_MAIN") == "true":
        Timer(1.0, _open_browser).start()

    # Inside an exe there's no source code to watch, so the debug
    # reloader would only cause trouble. Plain serving when frozen.
    app.run(debug=not frozen, port=5000, use_reloader=not frozen)
