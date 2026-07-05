"""
group_pdfs.py
=============
Gather every PDF under a source folder (the freshly converted ones plus
any PDFs that were already sitting in there) and split them into numbered
batch folders of 500. Then you feed TDE one batch folder at a time, so it
never has to chew through thousands of files in a single go.

Creates a "grouped" folder in the current directory with:
    grouped/batch_001/   (up to 500 PDFs)
    grouped/batch_002/
    ...
    grouped/batch_paths.txt   (the list of folder paths, for copy-paste)

By default it COPIES, so your originals are never touched. If disk space
or OneDrive sync is a worry, add the word "move" to relocate them instead.

USAGE (terminal, from the project folder):
    python group_pdfs.py "C:\\...\\pdfs"
    python group_pdfs.py "C:\\...\\pdfs" 500
    python group_pdfs.py "C:\\...\\pdfs" 500 move
"""

import os
import sys
import shutil

BATCH_SIZE_DEFAULT = 500


def find_pdfs(source, exclude_dir):
    """Walk the source folder and collect every PDF. Deduplicates by
    filename (if the same name shows up twice, keeps the first found).
    Skips the output 'grouped' folder so re-runs don't re-grab copies."""
    exclude_abs = os.path.abspath(exclude_dir)
    pdfs = {}
    for root, dirs, files in os.walk(source):
        # Don't descend into the output folder, even if it lives inside
        # the source folder.
        dirs[:] = [d for d in dirs
                   if os.path.abspath(os.path.join(root, d)) != exclude_abs]
        for f in files:
            if f.lower().endswith(".pdf") and f not in pdfs:
                pdfs[f] = os.path.join(root, f)
    return pdfs


def main():
    if len(sys.argv) < 2:
        print('Usage: python group_pdfs.py "<source_folder>" '
              '[batch_size] [move|copy]')
        return 1

    source = sys.argv[1]
    batch_size = BATCH_SIZE_DEFAULT
    mode = "copy"
    for a in sys.argv[2:]:
        if a.isdigit():
            batch_size = int(a)
        elif a.lower() in ("move", "copy"):
            mode = a.lower()

    if not os.path.isdir(source):
        print("ERROR: Not a folder:", source)
        return 1
    if batch_size < 1:
        print("ERROR: batch size must be 1 or more.")
        return 1

    out = os.path.join(os.getcwd(), "grouped")
    os.makedirs(out, exist_ok=True)

    pdfs = find_pdfs(source, out)
    names = sorted(pdfs)            # sorted so batches are in a stable order
    if not names:
        print("No PDFs found under", source)
        return 0

    total = len(names)
    nbatches = (total + batch_size - 1) // batch_size
    print(f"Found {total} PDF(s). Splitting into {nbatches} "
          f"batch(es) of up to {batch_size}.")
    print(f"Mode: {mode} (originals "
          f"{'relocated' if mode == 'move' else 'left in place'}).")
    print(f"Output: {out}\n")

    placed = skipped = 0
    batch_paths = []
    for b in range(nbatches):
        chunk = names[b * batch_size:(b + 1) * batch_size]
        bdir = os.path.join(out, f"batch_{b + 1:03d}")
        os.makedirs(bdir, exist_ok=True)
        batch_paths.append(bdir)
        for n in chunk:
            dest = os.path.join(bdir, n)
            if os.path.exists(dest):
                skipped += 1          # already grouped (safe to re-run)
                continue
            if mode == "move":
                shutil.move(pdfs[n], dest)
            else:
                shutil.copy2(pdfs[n], dest)
            placed += 1
        print(f"  batch_{b + 1:03d}: {len(chunk)} files")

    # Save the batch folder paths so you can copy-paste them into TDE.
    listing = os.path.join(out, "batch_paths.txt")
    with open(listing, "w", encoding="utf-8") as fh:
        for p in batch_paths:
            fh.write(p + "\n")

    verb = "moved" if mode == "move" else "copied"
    print(f"\nDone. {placed} {verb}, {skipped} already grouped.")
    print(f"\nBatch folders to feed TDE one at a time "
          f"(also saved in batch_paths.txt):")
    for p in batch_paths:
        print("  " + p)
    return 0


if __name__ == "__main__":
    sys.exit(main())
