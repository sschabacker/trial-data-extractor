"""
qc_report.py  -  Spot-check / audit tool for the Trial Data Extractor.

Reads the same tde.db the app uses (READ ONLY, safe to run while the app is
open) and gives you a fast "QC the QC" pass:

  * status breakdown (unverified / flagged / recheck / verified)
  * field completeness, so you can see what still needs filling in
  * worklists for everything that needs a human: flagged, recheck, ambiguous,
    and hand-flagged cells
  * which files are missing each field
  * a random spot-check sample so you can eyeball extraction accuracy

It also writes qc_worklist.csv (one row per file that needs attention, with the
reason and the PDF path) that you can open in Excel and work straight through.

Run it from the project folder:
    python qc_report.py
    python qc_report.py --sample 20      (bigger spot-check sample)
"""

import argparse
import csv
import os
import random
import sys

import storage
from config import FIELD_ORDER

RECHECK_PREFIX = "Re-extracted:"

SHORT_LABEL = {
    "year": "Year", "product": "Product", "crop": "Crop",
    "target": "Pest/Target", "objective": "Objective", "location": "Location",
    "country": "Country", "cooperator": "Cooperator",
}


def is_recheck(r):
    return r["status"] == "FLAGGED" and (r.get("note") or "").startswith(RECHECK_PREFIX)


def eff_status(r):
    return "RECHECK" if is_recheck(r) else r["status"]


def blank_fields(r):
    conf = r.get("confidence") or {}
    out = []
    for f in FIELD_ORDER:
        value = (r.get(f) or "").strip()
        if not value or conf.get(f) == "empty":
            out.append(f)
    return out


def ambiguous_fields(r):
    conf = r.get("confidence") or {}
    return [f for f in FIELD_ORDER if conf.get(f) == "ambiguous"]


def rule(char="="):
    return char * 64


def bar(n, total, width=22):
    filled = int(round((n / total) * width)) if total else 0
    pct = (n / total * 100) if total else 0
    return f"{'#' * filled}{'.' * (width - filled)} {n:4d}/{total} ({pct:5.1f}%)"


def show_list(items, cap=20):
    """Print up to `cap` items, then a count of the rest."""
    for line in items[:cap]:
        print(f"    {line}")
    extra = len(items) - cap
    if extra > 0:
        print(f"    ... and {extra} more (see qc_worklist.csv)")


def main():
    ap = argparse.ArgumentParser(description="Spot-check / audit the TDE database.")
    ap.add_argument("--sample", type=int, default=12,
                    help="how many random rows to spot-check (default 12)")
    args = ap.parse_args()

    if not os.path.exists(storage.DB_FILE):
        print(f"No database found at {storage.DB_FILE}")
        print("Run this from the project folder, after you've scanned some PDFs.")
        sys.exit(1)

    rows = storage.get_all()
    total = len(rows)
    if not total:
        print("The database is empty: nothing to check yet.")
        return

    # ---- overview ----------------------------------------------------------
    counts = {"UNVERIFIED": 0, "FLAGGED": 0, "RECHECK": 0, "VERIFIED": 0}
    for r in rows:
        counts[eff_status(r)] = counts.get(eff_status(r), 0) + 1

    print(rule())
    print(f"  TDE QC REPORT   |   {total} files   |   {storage.DB_FILE}")
    print(rule())
    print("\nSTATUS")
    for k in ("UNVERIFIED", "FLAGGED", "RECHECK", "VERIFIED"):
        print(f"  {k:11s} {counts[k]:4d}   {bar(counts[k], total)}")

    # ---- field completeness ------------------------------------------------
    print("\nFIELD COMPLETENESS (filled)")
    for f in FIELD_ORDER:
        filled = sum(1 for r in rows if (r.get(f) or "").strip())
        print(f"  {SHORT_LABEL[f]:12s} {bar(filled, total)}")

    # ---- worklists ---------------------------------------------------------
    flagged = [r for r in rows if r["status"] == "FLAGGED" and not is_recheck(r)]
    recheck = [r for r in rows if is_recheck(r)]
    ambig = [r for r in rows if ambiguous_fields(r)]
    cellfl = [r for r in rows if r.get("cell_flags")]

    print("\n" + rule("-"))
    print("NEEDS ATTENTION")
    print(rule("-"))

    print(f"\nFlagged ({len(flagged)}):")
    show_list([f"{r['filename']:42s} {r.get('note') or ''}" for r in flagged])

    print(f"\nRecheck / re-extracted ({len(recheck)}):")
    show_list([r["filename"] for r in recheck])

    print(f"\nAmbiguous fields ({len(ambig)}):")
    show_list([f"{r['filename']:42s} {', '.join(ambiguous_fields(r))}" for r in ambig])

    print(f"\nHand-flagged cells ({len(cellfl)}):")
    show_list([f"{r['filename']:42s} {', '.join(r['cell_flags'])}" for r in cellfl])

    # ---- which files are missing each field --------------------------------
    print("\n" + rule("-"))
    print("BLANKS BY FIELD (fill these in)")
    print(rule("-"))
    for f in FIELD_ORDER:
        missing = [r for r in rows if f in blank_fields(r)]
        if not missing:
            continue
        print(f"\n{SHORT_LABEL[f]} blank ({len(missing)}):")
        show_list([r["filename"] for r in missing], cap=12)

    # ---- random spot-check sample ------------------------------------------
    print("\n" + rule("-"))
    print(f"SPOT-CHECK SAMPLE ({min(args.sample, total)} random files)")
    print("Eyeball these against the PDF; open the path to verify.")
    print(rule("-"))
    for r in random.sample(rows, min(args.sample, total)):
        print(f"\n  {r['filename']}   [{eff_status(r)}]")
        for f in FIELD_ORDER:
            val = (r.get(f) or "").strip() or "(blank)"
            print(f"    {SHORT_LABEL[f]:12s}: {val}")
        if r.get("path"):
            print(f"    {'PDF':12s}: {r['path']}")

    # ---- write the worklist CSV --------------------------------------------
    attention = [r for r in rows
                 if eff_status(r) != "VERIFIED"
                 or blank_fields(r) or ambiguous_fields(r) or r.get("cell_flags")]
    out_path = os.path.join(os.path.dirname(os.path.abspath(storage.DB_FILE)),
                            "qc_worklist.csv")
    with open(out_path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["filename", "status", "missing_fields",
                    "ambiguous_fields", "flagged_cells", "note", "pdf_path"])
        for r in attention:
            w.writerow([
                r["filename"], eff_status(r),
                "; ".join(SHORT_LABEL[f] for f in blank_fields(r)),
                "; ".join(SHORT_LABEL[f] for f in ambiguous_fields(r)),
                "; ".join(r.get("cell_flags") or []),
                r.get("note") or "", r.get("path") or "",
            ])

    print("\n" + rule())
    print(f"  {len(attention)} files need attention  ->  {out_path}")
    print(rule())


if __name__ == "__main__":
    main()
