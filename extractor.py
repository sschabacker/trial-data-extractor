"""
extractor.py
============
Core extraction logic for structured trial report PDFs.

Every field extractor returns a FieldResult, which bundles three things:

    value       what goes in the spreadsheet
    source      the raw PDF line(s) the value came from
    confidence  "ok" / "empty" / "ambiguous"

There is ONE extractor per field, registered in FIELD_EXTRACTORS, and the
value and its source are produced by the same code in the same pass, so
they can't drift apart. Adding a new field means writing one function and
adding one dict entry. The PDF is parsed once per call.
"""

import os
import re
from dataclasses import dataclass

import pdfplumber

from config import ACTIVE_INGREDIENT, FIELD_ORDER


# ── Result container ──────────────────────────────────────────────────────────
# A dataclass is just a small class that Python writes the boilerplate for
# (the __init__, the repr, etc). Think of it as a named bundle of values,
# like a row in a tiny table.

@dataclass
class FieldResult:
    value: str = ""
    source: str = ""
    confidence: str = "empty"   # "ok" | "empty" | "ambiguous"

    @classmethod
    def found(cls, value, source, ambiguous=False):
        """Build a result, deciding confidence automatically."""
        value = (value or "").strip()
        if not value:
            return cls("", source or "", "empty")
        return cls(value, source or "", "ambiguous" if ambiguous else "ok")


# ── Label-boundary capture ───────────────────────────────────────────────────
# These reports lay fields out in columns, e.g.:
#
#     Researcher A. Rivera        Affiliation ACME Agriscience
#
# Capturing "everything after the label" and chopping at the first run of
# 2+ spaces only works when pdfplumber preserves the wide gap. The more
# durable trick: we KNOW every label that can appear on these reports, so
# we capture "everything until the next known label". A value like a
# researcher's name will never contain the literal word "Affiliation", so
# this survives even when the spacing collapses to a single space. We also
# stop at a 2+ space gap and take whichever cut comes first.

KNOWN_LABELS = [
    "Publication Date", "Common Name", "State/Province", "City",
    "Country", "Researcher", "Cooperator", "Affiliation", "Objective",
    "Texture", "CEC", "Trial ID", "Protocol", "Crop", "Variety",
    "Pest", "Infest", "Maintenance Data", "Treatment Component",
    "Component Description",
]

# "Alternation" = a regex OR-list: (?:Label1|Label2|...). re.escape makes
# sure characters like "/" in "State/Province" are treated literally.
_NEXT_LABEL = "|".join(re.escape(lbl) for lbl in KNOWN_LABELS)
_NEXT_LABEL_RE = re.compile(rf"\s(?:{_NEXT_LABEL})\b")
_WIDE_GAP_RE = re.compile(r"\s{2,}")


def _clean(val):
    """Normalize a captured value. The reports use '---' for blank."""
    val = (val or "").strip()
    return "" if val == "---" else val


def _truncate_value(raw, stop_tokens=()):
    """
    Given everything after a label on a line, cut the value off at the
    earliest of: a 2+ space gap, the next known label, or a custom stop
    token (e.g. '%' on soil lines). Returns the cleaned value.
    """
    cut = len(raw)

    m = _WIDE_GAP_RE.search(raw)
    if m:
        cut = min(cut, m.start())

    m = _NEXT_LABEL_RE.search(raw)
    if m:
        cut = min(cut, m.start())

    for tok in stop_tokens:
        pos = raw.find(tok)
        if pos != -1:
            cut = min(cut, pos)

    return _clean(raw[:cut])


def find_label(text, label, stop_tokens=(), line_start_only=False):
    """
    Find `label` in the text and return (value, source_line).
    The label must sit at the start of a line or after whitespace, so
    e.g. 'Cooperator' can't accidentally match inside another word.
    Returns ("", "") if not found.
    """
    if line_start_only:
        pattern = re.compile(rf"^{re.escape(label)}[ \t]+(.+)$", re.MULTILINE)
    else:
        # (?:^|[ \t]) and NOT \s: \s also matches newlines, which would
        # let the match start on the previous line and break the source
        # line lookup below.
        pattern = re.compile(rf"(?:^|[ \t]){re.escape(label)}[ \t]+(.+)$",
                             re.MULTILINE)

    m = pattern.search(text)
    if not m:
        return "", ""

    value = _truncate_value(m.group(1), stop_tokens)
    # The source is the whole line the value sits on, for the QC panel.
    line_start = text.rfind("\n", 0, m.start(1)) + 1
    line_end = text.find("\n", m.start(1))
    if line_end == -1:
        line_end = len(text)
    return value, text[line_start:line_end].strip()


# ── PDF reading (one pass) ───────────────────────────────────────────────────

def read_pdf_text(pdf_path):
    """Extract the full text of the PDF once. Everything else works on
    this string, so the (slow) PDF parse happens a single time."""
    chunks = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            t = page.extract_text()
            if t:
                chunks.append(t)
    return "\n".join(chunks)


# ── Per-field extractors ─────────────────────────────────────────────────────
# Each one takes the full text and returns a FieldResult. They are pure
# functions: text in, result out. That makes them trivially testable
# without a real PDF.

def extract_year(text):
    value, source = find_label(text, "Publication Date")
    if not source:
        return FieldResult("", "", "empty")
    if not value:
        return FieldResult("", source, "empty")

    # Prefer a real 4-digit year anywhere in the date string
    # (handles '1994', '12-Mar-1994', '1994-03-12', ...).
    m = re.search(r"\b((?:19|20)\d{2})\b", value)
    if m:
        return FieldResult.found(m.group(1), source)

    # Fall back to a trailing 2-digit year ('12-Mar-94' -> 1994).
    m = re.search(r"\b(\d{2})\s*$", value)
    if m:
        y = int(m.group(1))
        year = ("20" if y < 50 else "19") + m.group(1)
        return FieldResult.found(year, source)

    # We found a Publication Date line but couldn't parse a year out of
    # it. That deserves a human look, so mark it ambiguous.
    return FieldResult(value, source, "ambiguous")


# Headers / trailers that mark the END of the free-text objective block in
# AIR reports. The objective can wrap across several lines, so we capture
# everything from "Objective:" up to whichever of these comes first. The
# "Data available in DevDW" line is trailing metadata, not the objective, so
# it's a terminator too (keeps it out of the captured value).
_OBJECTIVE_END_RE = re.compile(
    r"\n(?:Trial Details|Trial History|Trial Discipline|Reg Category|"
    r"Data available in DevDW)"
)


def extract_objective(text):
    m = re.search(r"^Objective:[ \t]*", text, re.MULTILINE)
    if not m:
        return FieldResult("", "", "empty")

    tail = text[m.end():]
    end = _OBJECTIVE_END_RE.search(tail)
    if end:
        block = tail[:end.start()]
    else:
        # No section boundary found: cap the grab so an unexpected layout
        # can't swallow the rest of the report.
        block = tail[:800]

    # The objective wraps across lines in the PDF; collapse them into one
    # paragraph (single line objectives pass through unchanged).
    obj = " ".join(ln.strip() for ln in block.splitlines() if ln.strip())
    obj = _clean(obj)
    if not obj:
        return FieldResult("", block.strip(), "empty")
    return FieldResult.found(obj, block.strip())


def extract_crop(text):
    value, source = find_label(text, "Common Name")
    return FieldResult.found(value, source)


def extract_location(text):
    city, city_src = find_label(text, "City", stop_tokens=("%", "CEC"),
                                line_start_only=True)
    state, state_src = find_label(text, "State/Province",
                                  stop_tokens=("Texture",),
                                  line_start_only=True)
    if city:
        city = city.title()
    value = ", ".join(filter(None, [city, state]))
    source = "\n".join(filter(None, [city_src, state_src]))
    return FieldResult.found(value, source)


def extract_country(text):
    # Country lines look like 'Country United States Of America ...'.
    # Require a capital letter after the label so we skip stray mentions.
    m = re.search(r"^Country\s+([A-Z].*)$", text, re.MULTILINE)
    if not m:
        return FieldResult("", "", "empty")
    value = _truncate_value(m.group(1), stop_tokens=("%",))
    return FieldResult.found(value, m.group(0).strip())


def extract_cooperator(text):
    affiliation, aff_src = find_label(text, "Affiliation")
    cooperator, coop_src = find_label(text, "Cooperator")
    researcher, res_src = find_label(text, "Researcher")
    value = " | ".join(filter(None, [affiliation, cooperator, researcher]))
    # Dedupe source lines: two labels often share one physical line.
    seen, src_lines = set(), []
    for s in (aff_src, coop_src, res_src):
        if s and s not in seen:
            seen.add(s)
            src_lines.append(s)
    return FieldResult.found(value, "\n".join(src_lines))


def _treatment_section(text):
    """Return just the Treatment Data block. Scoping the product search to
    this region keeps prose from the Comments page (which can mention the
    ingredient in a sentence) from being mistaken for treatment rows."""
    m = re.search(
        r"Treatment Data.*?(?=Treatment Component|Maintenance Data|$)",
        text, re.DOTALL
    )
    return m.group(0) if m else text


def _product_from_line(line, code_to_desc, ingredient):
    """Resolve one treatment line to (trade_name, formulation).
    Kept separate so the caller can compare trade names (the thing that
    actually matters) independently of formulation (which often varies
    legitimately within a single trial)."""
    low = line.lower()
    ing_match = re.search(rf"({re.escape(ingredient)}[\w\s+-]*?)(?:\s+---)", low)
    ing_block = ing_match.group(1) if ing_match else low
    ingredients = [i.strip() for i in ing_block.split("+")]
    pos = next((i for i, x in enumerate(ingredients) if ingredient in x), 0)

    codes = re.findall(r"\b([A-Z]{4,8})\b", line)
    code = codes[pos] if pos < len(codes) else (codes[0] if codes else "")

    form_chunks = re.findall(
        r"(SL|EC|SC|WP|WG|GR|AL|SP|AS|EW|ME)\s+([\d.]+\s*(?:g/L|%\w[\w/]*))",
        line
    )
    form_str = (f"{form_chunks[pos][0]} {form_chunks[pos][1]}"
                if form_chunks and pos < len(form_chunks) else "")

    trade = code_to_desc.get(code, code)
    return trade, form_str


def extract_product(text, ingredient=None):
    ingredient = (ingredient or ACTIVE_INGREDIENT).lower()

    # Build code -> trade-name map from the Treatment Component section.
    code_to_desc = {}
    comp_section = re.search(
        r"Treatment Component\s+Component Description(.+?)Maintenance Data",
        text, re.DOTALL
    )
    if comp_section:
        for entry in re.findall(
            r"\b([A-Z]{3,8})\s+([\w][\w\s.]+?)(?=\s{2,}|\b[A-Z]{3,8}\s|\n|$)",
            comp_section.group(1)
        ):
            code_to_desc[entry[0].strip()] = entry[1].strip()

    # Only look at treatment rows, not the whole document.
    section = _treatment_section(text)
    matches = [ln for ln in section.splitlines()
               if ingredient in ln.lower() and "---" in ln]
    if not matches:
        return FieldResult("", "", "empty")

    # Resolve each matching row to (trade, formulation).
    trades, forms, pairs, src_lines = [], [], [], []
    for line in matches:
        trade, form = _product_from_line(line, code_to_desc, ingredient)
        if not trade:
            continue
        if trade not in trades:
            trades.append(trade)
        if form and form not in forms:
            forms.append(form)
        display = f"{trade} ({form})" if form else trade
        if display not in pairs:
            pairs.append(display)
        src_lines.append(line.strip())

    if not pairs:
        return FieldResult("", matches[0].strip(), "empty")

    # The red flag fires only when the TRADE NAME disagrees across rows:
    # that means the extractor may be grabbing the wrong line. If only the
    # formulation varies (same product tested at two concentrations) the
    # value is trustworthy, so we stay "ok" and just surface the variants
    # in the source so QC can see them at a glance.
    ambiguous = len(trades) > 1

    # Value is the first trade + first formulation, kept as one clean cell
    # for the Excel export. The multi-formulation fact is surfaced in the
    # source annotation below instead of in the cell.
    value = pairs[0]

    source = "\n".join(src_lines[:4])
    if len(trades) > 1:
        source = "TRADE NAMES DISAGREE:\n" + source
    elif len(forms) > 1:
        source = (f"One product, {len(forms)} formulations "
                  f"({', '.join(forms)}):\n" + source)
    return FieldResult.found(value, source, ambiguous=ambiguous)


# When a trial has no pest, it's usually a crop-safety / tolerance / health
# study (phytotoxicity, sun, water, etc.). Rather than itemize every kind, we
# tag the target with ONE general label so QC reads it as "this isn't a pest"
# instead of a blank that needs flagging.
CROP_HEALTH_TAG = "Crop Health & Safety"
_CROP_HEALTH_RE = re.compile(
    r"crop safety|phytotox|tolerance|crop tol|selectivit|"
    r"sun(?:\s|-)?(?:damage|scald|burn)|sunburn|water stress|"
    r"crop health|crop response|crop injury|\bsafety\b",
    re.IGNORECASE,
)


def _crop_health_tag_from(*texts):
    """Return the general crop-health tag if any provided text mentions a
    crop-safety / tolerance / health concept; else ''."""
    for t in texts:
        if t and _CROP_HEALTH_RE.search(t):
            return CROP_HEALTH_TAG
    return ""


def extract_target(text):
    pest_line_re = re.compile(
        r"Pest\s+\w+\s+--\s+[\w\s.(),/]+?--\s+(.+?)\s+Infest(?:/Inoc)?"
    )
    names, src_lines = [], []
    for line in text.splitlines():
        m = pest_line_re.search(line)
        if m:
            name = m.group(1).strip()
            if name and name not in names:
                names.append(name)
            src_lines.append(line.strip())
    if names:
        return FieldResult.found("; ".join(names), "\n".join(src_lines))

    # No pest found. If the objective / category says this is a crop-safety or
    # tolerance study, tag it generally so it isn't a false blank.
    obj = extract_objective(text).value
    cat = re.search(r"Reg Category\s+(.+)", text)
    tag = _crop_health_tag_from(obj, cat.group(1) if cat else "")
    if tag:
        src = cat.group(0).strip() if cat else "(crop-safety objective)"
        return FieldResult.found(tag, src)
    return FieldResult.found("", "")


# ── The field registry ────────────────────────────────────────────
# Maps each field name to its extractor function. To add a field, write one
# function and add one dict entry. (extract_product is wrapped in a lambda so
# it picks up the configured ingredient at call time.)

FIELD_EXTRACTORS = {
    "year":       extract_year,
    "product":    lambda text: extract_product(text),
    "crop":       extract_crop,
    "target":     extract_target,
    "objective":  extract_objective,
    "location":   extract_location,
    "country":    extract_country,
    "cooperator": extract_cooperator,
}


def extract_from_text(text):
    """Run the field extractors against already-extracted text. Split out
    from extract_all so it can be unit-tested without a PDF.
    Returns {field: FieldResult}."""
    return {field: FIELD_EXTRACTORS[field](text) for field in FIELD_ORDER}


def extract_all(pdf_path):
    """Parse the PDF once and return (results, fmt), where results is
    {field: FieldResult}. fmt is always 'AIR': this build handles the
    primary structured report layout."""
    text = read_pdf_text(pdf_path)
    return extract_from_text(text), "AIR"


# ── Convenience views over the results ───────────────────────────────────

def results_to_row(results, pdf_path, fmt="AIR"):
    """Flatten FieldResults into a plain dict for storage / the UI."""
    row = {field: r.value for field, r in results.items()}
    row["filename"] = os.path.basename(pdf_path)
    row["path"] = pdf_path
    row["format"] = fmt
    row["sources"] = {field: r.source for field, r in results.items()}
    row["confidence"] = {field: r.confidence for field, r in results.items()}
    return row
