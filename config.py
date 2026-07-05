"""
config.py
=========
One place for settings. Change values here, restart the app, done.
Keeps the target ingredient and other settings out of the extractor code.
"""

import os
import sys

# The active ingredient the Product Name extractor looks for.
ACTIVE_INGREDIENT = "demothrin"

# Where files live. Two cases:
#   * Normal run: the folder this file is in.
#   * Packaged as a PyInstaller exe ("frozen"): __file__ points into a
#     hidden TEMP folder that gets wiped after the app closes, so the
#     database would silently vanish. Instead we anchor to the folder
#     the .exe itself sits in.
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# SQLite database file: the live data store. Excel is export-only.
DB_FILE = os.path.join(BASE_DIR, "tde.db")

# Legacy files. If tde.db doesn't exist yet but these do, they are
# imported automatically on first launch so existing data carries over.
LEGACY_EXCEL = os.path.join(BASE_DIR, "trial_data_output.xlsx")
LEGACY_STATUS = os.path.join(BASE_DIR, "status_store.json")

# Column headers used in the Excel EXPORT (stable order for anything
# consuming the output downstream).
EXPORT_HEADERS = [
    "Year", "Product Name", "Crop", "Target", "Objective",
    "Location/State", "Country",
    "Cooperator (Affiliation | Cooperator | Researcher)",
    "Original or Reference File Name",
]

# Internal short field keys <-> export header names.
# Everywhere inside the app we use the short keys (easier to type, no
# spaces or slashes). Only at export time do we translate to the long
# human headers.
FIELD_TO_HEADER = {
    "year":       "Year",
    "product":    "Product Name",
    "crop":       "Crop",
    "target":     "Target",
    "objective":  "Objective",
    "location":   "Location/State",
    "country":    "Country",
    "cooperator": "Cooperator (Affiliation | Cooperator | Researcher)",
}

FIELD_ORDER = ["year", "product", "crop", "target", "objective",
               "location", "country", "cooperator"]
