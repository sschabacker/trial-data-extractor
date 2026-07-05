"""
convert_to_pdf.py
=================
Batch-convert Word files (.doc / .docx) into PDFs so the Trial Data
Extractor can read them. This is a FEEDER step, separate from TDE: it
turns Word documents into the PDFs the extractor already handles. It
does not touch app.py, the database, or anything else.

Built to handle large piles (thousands of files) reliably:

  * Converts in BATCHES, so LibreOffice starts up a handful of times
    instead of once per file. Much faster on big folders.
  * WAITS for each PDF to actually finish writing before judging it,
    which fixes the "no PDF produced" false failure on Windows (the
    LibreOffice launcher returns before the file is done).
  * Uses its own private LibreOffice profile, so conversion works even
    if you have LibreOffice open in a window, and avoids profile locks.
  * RESUMES: if a PDF already exists in the output folder, that file is
    skipped. So if the run gets interrupted, just run it again and it
    picks up where it left off instead of starting over.
  * RETRIES stragglers one by one at the end with a longer time limit.

USAGE (terminal, from the project folder):

    python convert_to_pdf.py  "C:\\full\\path\\to\\the\\word\\files"

PDFs are written to a "converted_pdfs" subfolder next to the Word files.
Point TDE's Scan Folder at that subfolder when it's done.
"""

import os
import sys
import glob
import time
import shutil
import tempfile
import subprocess


BATCH_SIZE = 20            # files handed to LibreOffice per startup
PER_FILE_SECONDS = 6       # how long to wait per file for the PDF to appear


def find_soffice():
    """Locate the LibreOffice program (soffice). Returns a path or None."""
    env = os.environ.get("SOFFICE_PATH")
    if env and os.path.exists(env):
        return env
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    for c in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if os.path.exists(c):
            return c
    return None


def _profile_env_arg():
    """A private LibreOffice profile folder, passed as a -env: flag.
    This is what lets headless conversion run even when LibreOffice is
    already open, and dodges 'profile is locked' problems."""
    profile = os.path.join(tempfile.gettempdir(), "tde_lo_profile")
    uri = "file:///" + profile.replace("\\", "/").replace(" ", "%20")
    return f"-env:UserInstallation={uri}"


def _expected_pdf(out_folder, word_name):
    return os.path.join(out_folder, os.path.splitext(word_name)[0] + ".pdf")


def _wait_for(paths, timeout):
    """Wait (up to timeout seconds) for these PDF paths to appear.
    Returns the set that never showed up."""
    remaining = set(paths)
    start = time.time()
    while remaining and (time.time() - start) < timeout:
        remaining = {p for p in remaining if not os.path.exists(p)}
        if remaining:
            time.sleep(1)
    return remaining


def _convert_batch(soffice, in_folder, out_folder, names, env_arg):
    """Convert one batch of Word files. Returns the list of names whose
    PDF was successfully produced."""
    # Pass bare filenames with cwd set to the input folder, so the
    # command line stays short even when the full paths are very long.
    cmd = [soffice, "--headless", env_arg,
           "--convert-to", "pdf", "--outdir", out_folder] + names
    timeout = max(45, PER_FILE_SECONDS * len(names) * 3)
    try:
        subprocess.run(cmd, cwd=in_folder, timeout=timeout,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except subprocess.TimeoutExpired:
        pass  # some PDFs may still have been written; we check by file below
    expected = {n: _expected_pdf(out_folder, n) for n in names}
    missing = _wait_for(expected.values(), PER_FILE_SECONDS * len(names))
    return [n for n, p in expected.items() if p not in missing]


def convert_folder(in_folder, out_folder=None):
    soffice = find_soffice()
    if not soffice:
        print("ERROR: Could not find LibreOffice (soffice).")
        print("Install the free LibreOffice from https://www.libreoffice.org,")
        print("or set SOFFICE_PATH to the full path of soffice.exe.")
        return 1

    if not os.path.isdir(in_folder):
        print(f"ERROR: Not a folder: {in_folder}")
        return 1

    if out_folder is None:
        out_folder = os.path.join(in_folder, "converted_pdfs")
    os.makedirs(out_folder, exist_ok=True)

    # Gather Word files, skipping Word's temp lock files (~$...).
    word_files = []
    for ext in ("*.doc", "*.docx", "*.DOC", "*.DOCX"):
        word_files.extend(glob.glob(os.path.join(in_folder, ext)))
    names = sorted({os.path.basename(f) for f in word_files
                    if not os.path.basename(f).startswith("~$")})

    if not names:
        print(f"No .doc or .docx files found in {in_folder}")
        return 0

    # RESUME: skip files already converted.
    todo = [n for n in names if not os.path.exists(_expected_pdf(out_folder, n))]
    already = len(names) - len(todo)

    print(f"Found {len(names)} Word file(s).")
    if already:
        print(f"  {already} already converted, skipping those.")
    print(f"  {len(todo)} to convert now.")
    print(f"Output folder: {out_folder}\n")
    if not todo:
        print("Everything is already converted. Point TDE at the folder above.")
        return 0

    env_arg = _profile_env_arg()
    ok, failed = already, []
    total = len(names)

    for i in range(0, len(todo), BATCH_SIZE):
        batch = todo[i:i + BATCH_SIZE]
        done = _convert_batch(soffice, in_folder, out_folder, batch, env_arg)
        ok += len(done)
        batch_fail = [n for n in batch if n not in done]
        failed.extend(batch_fail)
        bnum = i // BATCH_SIZE + 1
        bcount = (len(todo) + BATCH_SIZE - 1) // BATCH_SIZE
        print(f"  Batch {bnum}/{bcount}: {len(done)} ok"
              f"{(', ' + str(len(batch_fail)) + ' need retry') if batch_fail else ''}"
              f"   (running total {ok}/{total})")

    # RETRY stragglers individually, with more breathing room.
    if failed:
        print(f"\nRetrying {len(failed)} straggler(s) one at a time...")
        still = []
        for n in failed:
            done = _convert_batch(soffice, in_folder, out_folder, [n], env_arg)
            if done:
                ok += 1
            else:
                still.append(n)
        failed = still

    print(f"\nDone. {ok}/{total} converted.")
    if failed:
        print(f"{len(failed)} could not be converted:")
        for n in failed[:15]:
            print(f"  - {n}")
        if len(failed) > 15:
            print(f"  ...and {len(failed) - 15} more.")
        print("Re-running this command will retry just these "
              "(the rest are skipped).")
    print(f"\nPoint TDE's Scan Folder at:\n  {out_folder}")
    return 0


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python convert_to_pdf.py <folder_of_word_files> "
              "[output_folder]")
        sys.exit(1)
    in_folder = sys.argv[1]
    out_folder = sys.argv[2] if len(sys.argv) > 2 else None
    sys.exit(convert_folder(in_folder, out_folder))
