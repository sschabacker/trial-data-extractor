# Trial Data Extractor (TDE)

A local web app that turns piles of research trial PDFs into a clean,
verified spreadsheet. It reads each report, pulls the fields that matter
into a database, and gives you a side-by-side QC screen to check every
extracted value against the source text before you export to Excel with
links back to the original files.

Built against several thousand real reports spanning multiple formats and
two decades of house styles; the messiness of that pile is what most of the
design below exists to handle.

> **A note on the data:** TDE was built and tested against a large set of
> proprietary agricultural trial reports, which are **not** included in
> this repository. The sample under `sample_data/` is **entirely
> synthetic** (invented company, researcher, product, location, and
> results) so the app runs end to end without exposing any real data.

---

## What it does

- **Reads trial PDFs and extracts structured fields** (year, product,
  crop, target/pest, objective, location, country, and cooperator) into
  a local database.
- **Side-by-side QC checker.** For every field, it shows the stored value
  next to the exact source line it came from, plus a PDF snippet, so you
  can verify extraction at a glance.
- **Confidence + status tracking.** Each record is Unverified, Flagged,
  Recheck, or Verified; individual fields are marked ok / empty /
  ambiguous, and ambiguous cells are surfaced for review.
- **Keyboard-driven review.** Verify-and-advance, flag, and move through
  records without leaving the keyboard.
- **Batch management.** Scan a folder of PDFs, scope the view to a single
  batch or all batches, and sort by "needs attention", flagged-first,
  status, and more.
- **Smart handling of edge cases.** Trials with no pest (crop-safety /
  tolerance / phytotoxicity studies) are tagged rather than left blank;
  a boilerplate button fills a templated objective when the report has
  none.
- **Excel export** with the original file names and source links
  preserved for downstream use.

---

## Design decisions

The parts I care about most are the ones a user never sees:

- **The machine extracts; a human verifies.** Low-confidence fields are
  flagged for review rather than silently guessed. The tool's job is to
  make verification fast, not to pretend extraction is perfect.
- **Reviewed records get out of the way.** Sorting always lands a reviewer
  on what still needs attention, so a several-thousand-document pile stays
  workable.
- **SQLite is the live store; Excel is export-only.** The spreadsheet is a
  deliverable, not a database, so nothing downstream can corrupt the
  source of truth.
- **One function per field.** Each extractor returns the value, its source
  line, and a confidence flag, so new report formats can be added without
  rewiring the pipeline, and every value stays traceable to its origin.
- **Synthetic fixtures only.** The public repo runs end to end without
  exposing any of the proprietary documents it was built against.

---

## How to run it

TDE runs locally as a Flask app; nothing is uploaded anywhere.

1. Install dependencies:
   ```
   pip install -r requirements.txt
   ```
2. Start the app (Windows):
   ```
   run_tde.bat
   ```
   This launches the server and prints `http://localhost:5000`. Keep the
   console window open while you work; close it (or Ctrl+C) to stop.
   On other platforms, run `python app.py` and open that URL.
3. In the browser: add a **single PDF** or point **Scan Folder** at a
   directory of reports.
4. Work through records in the **QC checker** (verify, flag, or
   re-extract), then **Export Excel** when you're done.

Want to try it immediately? Point it at the `sample_data/` folder to run
the synthetic report through the full pipeline.

---

## How it works

- **`app.py`**: Flask server and the QC / batch routes.
- **`extractor.py`**: the core extraction logic. One function per field,
  each returns the value, the source line it came from, and a confidence
  flag, in a single pass over the PDF.
- **`storage.py`**: SQLite data layer (the live store; Excel is
  export-only).
- **`config.py`**: settings in one place (active ingredient, paths,
  export headers).
- **`qc_report.py`**: a read-only audit script: status breakdown, field
  completeness, worklists, and a random spot-check sample.
- **`convert_to_pdf.py`**: batch-converts Word reports to PDF (a feeder
  step) via LibreOffice, with resume/retry for large piles.
- **`group_pdfs.py`**: splits thousands of PDFs into numbered batch
  folders so they can be fed in manageable chunks.
- **`templates/`**: the browser UI.

**Tech:** Python, Flask, pdfplumber, SQLite, openpyxl.

---

## Status & roadmap

TDE is in active use and active development. Known bugs and planned work
are tracked in [Issues](../../issues), including a dedicated detection mode
for crop-safety / sun-damage / water trials (where the "target" is not a
pest) and a fix for product names with numeric suffixes being truncated in
some report formats.

---

## Related work

This is one of several research tools I maintain; see also
[visual-similarity-pipeline](https://github.com/sschabacker/visual-similarity-pipeline),
an ML pipeline predicting human similarity judgments with a leak-proof
split and noise-ceiling benchmark.

---

## License & citation

Licensed under **AGPL-3.0**: free to use, study, and build on, with
attribution required and derivatives kept open (including over a
network). See `LICENSE`. If you use this tool, please cite it (see
`CITATION.cff`).

---

*Built by Sydney Schabacker.*
