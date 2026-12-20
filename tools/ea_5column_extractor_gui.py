#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
EA 5-COLUMN EXTRACTOR
=====================
Census mapping & listing support tool.

Purpose
-------
Takes listing / mapping spreadsheets from ANY of the field layouts in use
(HLF..., HL13A/HL13B..., agriculture LS..., short exports, plain CSV) and
extracts one standard 5-column table per EA:

    NEW_EA_NUM | HOMESTEAD_NUMBER | Latitude | Longitude | HEAD OF HOUSEHOLD

Features
--------
  * Add many files (.xlsx / .xlsm / .csv) or a whole folder; every sheet is read.
  * Column mapping is auto-detected per LAYOUT (a layout = a distinct header row),
    so 60 sheets sharing a header are mapped once.
  * Anything not auto-detected can be mapped by hand; choices are remembered in a
    profile file and re-used on the next run.
  * Head of household is built as SURNAME + GIVEN NAME when the source keeps them
    apart, otherwise the source's full-name field is used.
  * Outputs: workbook with one sheet per EA, a single combined sheet, and a KML
    for Maps.me navigation (one folder per EA, pins labelled with the homestead
    number and the head of household).
  * QC pass: coordinates outside the country bounds, low-precision coordinates, blank or
    placeholder names, duplicate homestead numbers, EA code / sheet name
    mismatches. Flagged cells are coloured and every issue is listed on a
    QC_REPORT sheet and in the QC tab.

Requires: Python 3.8+, openpyxl.      pip install openpyxl
Run:      python ea_5column_extractor_gui.py
"""

import csv
import hashlib
import json
import os
import queue
import re
import sys
import threading
import traceback
from datetime import datetime

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
except ImportError:  # pragma: no cover
    print("openpyxl is required:  pip install openpyxl")
    raise

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    TK_AVAILABLE = True
except ImportError:  # allows the core to be imported/tested without a display
    TK_AVAILABLE = False


APP_NAME = "EA 5-Column Extractor"
APP_VERSION = "1.0"
PROFILE_FILE = os.path.join(os.path.expanduser("~"), ".ea_5col_extractor_profiles.json")

DEFAULT_HEADERS = ["NEW_EA_NUM", "HOMESTEAD_NUMBER", "Latitude", "Longitude",
                   "HEAD OF HOUSEHOLD"]

# Country bounding box (generous margin)
DEFAULT_BOUNDS = {"lat_min": -27.40, "lat_max": -25.65, "lon_min": 30.70, "lon_max": 32.25}
DEFAULT_MIN_DECIMALS = 4

# Values that are not real household-head names
PLACEHOLDER_NAMES = {
    "VACANT", "DEFUNCT", "DESTROYED", "UNDER CONSTRUCTION", "UNDERCONSTRUCTION",
    "N/A", "NA", "NONE", "NIL", "UNKNOWN", "X", "XX", "XXX", "-", "--", "0",
}

# ---------------------------------------------------------------------------
# Field aliases.  Order matters: the first alias found wins.
# ---------------------------------------------------------------------------
ALIASES = {
    "ea": [
        "EAEANUMBER", "CLUSTER", "NEW_EA_NUM", "EA_NUMBER", "EANUMBER",
        "EA_CODE", "EACODE", "EA", "EA_NUM", "NEWEANUM",
    ],
    # HL10 / HLF10 first: on HLF layouts HLF1 and HLF10 are DIFFERENT homestead
    # numbers and HLF10 is the corrected listing number.
    "homestead": [
        "HL10HOMESTEADNUMBER", "HLF10", "HOMESTEAD_NUMBER", "HOMESTEADNUMBER",
        "HMSTD_NUMBER", "HOMESTEAD", "HMSTD", "HL10_2HOMESTEADNUMBER", "HLF1",
        "SERIAL_NO", "SERIALNO",
    ],
    "lat": [
        "HL03A1GPSAUTOLATITUDE", "HLF4", "LATITUDE", "LAT", "GPS_LATITUDE",
        "GPSLATITUDE", "Y_COORD", "YCOORD",
    ],
    "lat_alt": ["HL03A2GPSMANUALLATITUDE", "MANUAL_LATITUDE", "LATITUDE_MANUAL"],
    "lon": [
        "HL03B1GPSAUTOLONGITUDE", "HLF5", "LONGITUDE", "LON", "LONG",
        "GPS_LONGITUDE", "GPSLONGITUDE", "X_COORD", "XCOORD",
    ],
    "lon_alt": ["HL03B2GPSMANUALLONGITUDE", "MANUAL_LONGITUDE", "LONGITUDE_MANUAL"],
    "surname": [
        "HL13ASURNAMEOFHOUSEHOLDHEAD", "HLF13", "SURNAMEOFHOUSEHOLDHEAD",
        "SURNAME", "FAMILY_NAME", "LAST_NAME", "LASTNAME",
    ],
    "given": [
        "HL13BNAMEOFHOUSEHOLDHEAD", "HLF12", "NAMEOFHOUSEHOLDHEAD",
        "FIRST_NAME", "FIRSTNAME", "GIVEN_NAME", "GIVENNAME", "OTHER_NAMES",
    ],
    "fullname": [
        "FULLNAMEOFHOUSEHOLDHEAD", "HEAD_OF_HOUSEHOLD", "HEADOFHOUSEHOLD",
        "FULLNAME", "FULL_NAME", "NAME_OF_HEAD", "NAMEOFHEAD", "HEAD",
        "HEAD_NAME", "HOUSEHOLDHEAD",
    ],
}

# Words that rule a header out when matching is only partial. Stops, for example,
# HL14SEXOFTHEHOUSEHOLDHEAD being taken as the head-of-household name.
EXCLUDE_TOKENS = {
    "surname": ["SEX", "AGE", "EDUC", "STATUS", "NUMBER", "CODE", "DATE", "TIME",
                "TOTAL", "MEMBERS", "STRUCTURE", "BUSINESS", "AREA"],
    "given": ["SEX", "AGE", "EDUC", "STATUS", "NUMBER", "CODE", "DATE", "TIME",
              "TOTAL", "MEMBERS", "STRUCTURE", "BUSINESS", "AREA"],
    "fullname": ["SEX", "AGE", "EDUC", "STATUS", "NUMBER", "CODE", "DATE", "TIME",
                 "TOTAL", "MEMBERS", "STRUCTURE", "BUSINESS", "AREA"],
    "ea": ["NAME", "DATE", "TIME", "AREA", "SUP", "LIST"],
    "homestead": ["NAME", "DATE", "TIME", "STATUS"],
    "lat": ["ACCURACY", "ALTITUDE"],
    "lon": ["ACCURACY", "ALTITUDE"],
    "lat_alt": ["ACCURACY", "ALTITUDE"],
    "lon_alt": ["ACCURACY", "ALTITUDE"],
}

# Order fields are resolved in
FIELD_ORDER = ["ea", "homestead", "lat", "lon", "lat_alt", "lon_alt",
               "fullname", "surname", "given"]

FIELD_LABELS = [
    ("ea", "EA number"),
    ("homestead", "Homestead number"),
    ("lat", "Latitude"),
    ("lon", "Longitude"),
    ("surname", "Surname"),
    ("given", "Given name"),
    ("fullname", "Full name (if not split)"),
    ("lat_alt", "Latitude (manual / backup)"),
    ("lon_alt", "Longitude (manual / backup)"),
]

FILL_BAD = PatternFill("solid", fgColor="FFC7CE")     # red - hard problem
FILL_WARN = PatternFill("solid", fgColor="FFEB9C")    # amber - check it
FILL_HEAD = PatternFill("solid", fgColor="DDEBF7")


# ===========================================================================
#  Helpers
# ===========================================================================
def norm(text):
    """Normalise a header for matching: upper case, letters and digits only."""
    if text is None:
        return ""
    return re.sub(r"[^A-Z0-9]", "", str(text).upper())


def clean_text(value):
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def to_number(value):
    """Return a float for numeric-looking values, else None."""
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", ".").replace("°", "")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def decimals_of(value):
    """How many decimal places a coordinate actually carries."""
    text = repr(float(value))
    if "e" in text or "E" in text:
        return 8
    if "." not in text:
        return 0
    return len(text.split(".")[1].rstrip("0"))


def safe_sheet_title(name, used):
    """Excel-legal, unique sheet name."""
    title = re.sub(r"[\[\]\:\*\?\/\\]", "_", str(name)).strip() or "SHEET"
    title = title[:31]
    base, n = title, 2
    while title.upper() in used:
        suffix = "_%d" % n
        title = base[: 31 - len(suffix)] + suffix
        n += 1
    used.add(title.upper())
    return title


def xml_escape(text):
    return (str(text).replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


def layout_key(headers):
    """Identity of a header row - sheets sharing it are mapped together."""
    joined = "|".join(norm(h) for h in headers)
    return hashlib.sha1(joined.encode("utf-8")).hexdigest()[:12]


# ===========================================================================
#  Reading
# ===========================================================================
def list_sheets(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in (".csv", ".txt"):
        return [os.path.splitext(os.path.basename(path))[0]]
    if ext in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            return list(wb.sheetnames)
        finally:
            wb.close()
    raise ValueError("Unsupported file type: %s (convert .xls to .xlsx first)" % ext)


def read_sheet(path, sheet_name, header_row=1, max_rows=None):
    """Return (headers, rows). Rows are lists aligned to headers."""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".csv", ".txt"):
        with open(path, "r", encoding="utf-8-sig", newline="") as fh:
            sample = fh.read(8192)
            fh.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
            except csv.Error:
                dialect = csv.excel
            reader = list(csv.reader(fh, dialect))
        if not reader:
            return [], []
        headers = reader[header_row - 1] if len(reader) >= header_row else []
        body = reader[header_row:]
        if max_rows:
            body = body[:max_rows]
        return headers, [list(r) for r in body]

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[sheet_name]
        headers, rows, seen = [], [], 0
        for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if idx < header_row:
                continue
            if idx == header_row:
                headers = list(row)
                continue
            rows.append(list(row))
            seen += 1
            if max_rows and seen >= max_rows:
                break
        return headers, rows
    finally:
        wb.close()


# ===========================================================================
#  Mapping
# ===========================================================================
def auto_map(headers):
    """Best-guess column index for every field.

    Pass 1 takes exact header matches for every field first, so a precise name
    like FULLNAMEOFHOUSEHOLDHEAD is never stolen by a looser alias.  Pass 2 then
    fills what is left with partial matches, skipping headers that carry an
    excluded word (SEX, AGE, CODE, ...).
    """
    normed = [norm(h) for h in headers]
    mapping = dict((f, None) for f in ALIASES)
    taken = set()

    def claim(field, index):
        mapping[field] = index
        if field not in ("lat_alt", "lon_alt"):
            taken.add(index)

    # pass 1 - exact
    for field in FIELD_ORDER:
        for alias in ALIASES[field]:
            target = norm(alias)
            hit = next((i for i, h in enumerate(normed)
                        if h and h == target and i not in taken), None)
            if hit is not None:
                claim(field, hit)
                break

    # pass 2 - partial, with exclusions
    for field in FIELD_ORDER:
        if mapping[field] is not None:
            continue
        excludes = EXCLUDE_TOKENS.get(field, [])
        for alias in ALIASES[field]:
            target = norm(alias)
            if len(target) < 3:
                continue
            hit = None
            for i, h in enumerate(normed):
                if not h or i in taken:
                    continue
                if any(norm(x) in h for x in excludes):
                    continue
                if h.startswith(target) or h.endswith(target) or target in h:
                    hit = i
                    break
            if hit is not None:
                claim(field, hit)
                break
    return mapping


def mapping_ok(mapping):
    """Enough columns to build a row?"""
    if mapping.get("ea") is None and mapping.get("homestead") is None:
        return False
    if mapping.get("lat") is None or mapping.get("lon") is None:
        return False
    if mapping.get("fullname") is None and mapping.get("surname") is None \
            and mapping.get("given") is None:
        return False
    return True


def describe_mapping(headers, mapping):
    out = {}
    for field, _label in FIELD_LABELS:
        idx = mapping.get(field)
        out[field] = headers[idx] if idx is not None and idx < len(headers) else ""
    return out


# ===========================================================================
#  Extraction + QC
# ===========================================================================
class Options(object):
    def __init__(self):
        self.headers = list(DEFAULT_HEADERS)
        self.name_order_surname_first = True
        self.uppercase_names = False
        self.ea_from_sheet_name = True      # fall back to the sheet name
        self.skip_blank_rows = True
        self.bounds = dict(DEFAULT_BOUNDS)
        self.min_decimals = DEFAULT_MIN_DECIMALS
        self.check_bounds = True
        self.check_precision = True
        self.check_names = True
        self.check_duplicates = True
        self.drop_invalid_from_kml = True


def build_name(row, mapping, opts):
    surname = clean_text(row[mapping["surname"]]) if mapping.get("surname") is not None \
        and mapping["surname"] < len(row) else ""
    given = clean_text(row[mapping["given"]]) if mapping.get("given") is not None \
        and mapping["given"] < len(row) else ""
    if surname or given:
        parts = [surname, given] if opts.name_order_surname_first else [given, surname]
        name = " ".join(p for p in parts if p)
    else:
        name = ""
    if not name and mapping.get("fullname") is not None and mapping["fullname"] < len(row):
        name = clean_text(row[mapping["fullname"]])
    return name.upper() if (name and opts.uppercase_names) else name


def extract_sheet(headers, rows, mapping, opts, source_label, sheet_name):
    """Return (out_rows, issues).  out_rows = [ea, homestead, lat, lon, name]."""
    out_rows, issues = [], []
    seen_homesteads = {}

    i_ea = mapping.get("ea")
    i_hm = mapping.get("homestead")
    i_lat, i_lon = mapping.get("lat"), mapping.get("lon")
    i_lat2, i_lon2 = mapping.get("lat_alt"), mapping.get("lon_alt")

    for n, row in enumerate(rows, start=2):
        if not row or all(v is None or str(v).strip() == "" for v in row):
            continue

        ea = row[i_ea] if i_ea is not None and i_ea < len(row) else None
        if (ea is None or str(ea).strip() == "") and opts.ea_from_sheet_name:
            ea = sheet_name
        homestead = row[i_hm] if i_hm is not None and i_hm < len(row) else None

        lat = to_number(row[i_lat]) if i_lat is not None and i_lat < len(row) else None
        if lat is None and i_lat2 is not None and i_lat2 < len(row):
            lat = to_number(row[i_lat2])
        lon = to_number(row[i_lon]) if i_lon is not None and i_lon < len(row) else None
        if lon is None and i_lon2 is not None and i_lon2 < len(row):
            lon = to_number(row[i_lon2])

        name = build_name(row, mapping, opts)

        blank_key = (ea is None or str(ea).strip() == "") and homestead in (None, "") \
            and lat is None and lon is None and not name
        if blank_key and opts.skip_blank_rows:
            continue

        num = to_number(homestead)
        if num is not None and float(num).is_integer():
            homestead = int(num)

        flags = []   # (column index 1-5, severity, message)

        if ea is None or str(ea).strip() == "":
            flags.append((1, "bad", "EA number missing"))
        elif sheet_name and str(ea).strip() != str(sheet_name).strip() \
                and re.fullmatch(r"\d{6,12}", str(sheet_name).strip() or ""):
            flags.append((1, "warn", "EA %s does not match sheet name %s" % (ea, sheet_name)))

        if homestead is None or str(homestead).strip() == "":
            flags.append((2, "bad", "Homestead number missing"))

        for col, value, axis in ((3, lat, "lat"), (4, lon, "lon")):
            if value is None:
                flags.append((col, "bad", "%s missing or not numeric"
                              % ("Latitude" if axis == "lat" else "Longitude")))
                continue
            if opts.check_bounds:
                lo = opts.bounds["lat_min"] if axis == "lat" else opts.bounds["lon_min"]
                hi = opts.bounds["lat_max"] if axis == "lat" else opts.bounds["lon_max"]
                if not (lo <= value <= hi):
                    flags.append((col, "bad", "%s %s is outside the country bounds (%s to %s)"
                                  % ("Latitude" if axis == "lat" else "Longitude",
                                     value, lo, hi)))
                    continue
            if opts.check_precision and decimals_of(value) < opts.min_decimals:
                flags.append((col, "warn", "%s %s has only %d decimals (~%s accuracy)"
                              % ("Latitude" if axis == "lat" else "Longitude", value,
                                 decimals_of(value),
                                 {0: "110 km", 1: "11 km", 2: "1.1 km",
                                  3: "110 m"}.get(decimals_of(value), "low"))))

        if opts.check_names:
            if not name:
                flags.append((5, "bad", "Head of household is blank"))
            elif name.strip().upper() in PLACEHOLDER_NAMES:
                flags.append((5, "warn", "Head of household is a placeholder (%s)" % name))

        if opts.check_duplicates and homestead not in (None, ""):
            key = (str(ea).strip(), str(homestead).strip())
            if key in seen_homesteads:
                flags.append((2, "warn", "Homestead %s repeats (also on source row %d)"
                              % (homestead, seen_homesteads[key])))
            else:
                seen_homesteads[key] = n

        out_rows.append([ea, homestead, lat, lon, name])
        for col, severity, message in flags:
            issues.append({
                "source": source_label, "sheet": sheet_name, "source_row": n,
                "out_row": len(out_rows) + 1, "column": opts.headers[col - 1],
                "col_index": col, "severity": severity, "message": message,
            })

    return out_rows, issues


# ===========================================================================
#  Writers
# ===========================================================================
def _style_sheet(ws, headers):
    for i, head in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=i, value=head)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
        cell.fill = FILL_HEAD
    ws.freeze_panes = "A2"
    for col, width in zip("ABCDEFG", (14, 20, 14, 14, 38, 22, 16)):
        ws.column_dimensions[col].width = width


def write_per_ea_workbook(blocks, opts, issues_by_block):
    """blocks = [(label, sheet_name, rows)] - one output sheet per input sheet."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    used = set()
    for index, (label, sheet_name, rows) in enumerate(blocks):
        title_source = str(rows[0][0]) if rows and rows[0][0] not in (None, "") else sheet_name
        ws = wb.create_sheet(safe_sheet_title(title_source, used))
        _style_sheet(ws, opts.headers)
        for r, row in enumerate(rows, start=2):
            for c, value in enumerate(row, start=1):
                cell = ws.cell(row=r, column=c, value=value)
                if c in (3, 4) and isinstance(value, float):
                    cell.number_format = "0.000000"
        for issue in issues_by_block.get(index, []):
            cell = ws.cell(row=issue["out_row"], column=issue["col_index"])
            cell.fill = FILL_BAD if issue["severity"] == "bad" else FILL_WARN
    return wb


def write_combined_sheet(wb, blocks, opts):
    ws = wb.create_sheet("ALL_EAS", 0) if wb.sheetnames else wb.create_sheet("ALL_EAS")
    _style_sheet(ws, opts.headers + ["SOURCE FILE", "SOURCE SHEET"])
    r = 2
    for label, sheet_name, rows in blocks:
        for row in rows:
            for c, value in enumerate(row, start=1):
                cell = ws.cell(row=r, column=c, value=value)
                if c in (3, 4) and isinstance(value, float):
                    cell.number_format = "0.000000"
            ws.cell(row=r, column=6, value=label)
            ws.cell(row=r, column=7, value=sheet_name)
            r += 1
    ws.auto_filter.ref = "A1:G%d" % max(r - 1, 1)
    return ws


def write_qc_sheet(wb, issues):
    ws = wb.create_sheet("QC_REPORT")
    heads = ["SEVERITY", "SOURCE FILE", "SHEET", "SOURCE ROW", "COLUMN", "ISSUE"]
    _style_sheet(ws, heads)
    for col, width in zip("ABCDEF", (12, 34, 18, 12, 20, 70)):
        ws.column_dimensions[col].width = width
    for r, issue in enumerate(issues, start=2):
        ws.cell(row=r, column=1, value=issue["severity"].upper()).fill = \
            FILL_BAD if issue["severity"] == "bad" else FILL_WARN
        ws.cell(row=r, column=2, value=issue["source"])
        ws.cell(row=r, column=3, value=issue["sheet"])
        ws.cell(row=r, column=4, value=issue["source_row"])
        ws.cell(row=r, column=5, value=issue["column"])
        ws.cell(row=r, column=6, value=issue["message"])
    ws.auto_filter.ref = "A1:F%d" % max(len(issues) + 1, 1)
    return ws


def write_kml(path, blocks, opts):
    """One folder per EA; pin name = homestead number, description = head."""
    written = skipped = 0
    lat_lo, lat_hi = opts.bounds["lat_min"], opts.bounds["lat_max"]
    lon_lo, lon_hi = opts.bounds["lon_min"], opts.bounds["lon_max"]
    out = ['<?xml version="1.0" encoding="UTF-8"?>',
           '<kml xmlns="http://www.opengis.net/kml/2.2">', "<Document>",
           "<name>%s</name>" % xml_escape(os.path.splitext(os.path.basename(path))[0]),
           '<Style id="hh"><IconStyle><scale>1.0</scale><Icon>'
           '<href>http://maps.google.com/mapfiles/kml/pushpin/ylw-pushpin.png</href>'
           "</Icon></IconStyle></Style>"]

    grouped = {}
    order = []
    for label, sheet_name, rows in blocks:
        for row in rows:
            ea = str(row[0]) if row[0] not in (None, "") else sheet_name
            if ea not in grouped:
                grouped[ea] = []
                order.append(ea)
            grouped[ea].append(row)

    for ea in order:
        out.append("<Folder><name>%s</name>" % xml_escape(ea))
        for ea_value, homestead, lat, lon, name in grouped[ea]:
            if lat is None or lon is None:
                skipped += 1
                continue
            if opts.drop_invalid_from_kml and not (lat_lo <= lat <= lat_hi
                                                   and lon_lo <= lon <= lon_hi):
                skipped += 1
                continue
            title = "%s" % (homestead if homestead not in (None, "") else "?")
            desc = "EA %s\nHomestead %s\n%s" % (ea, title, name or "")
            out.append(
                "<Placemark><name>%s</name><description>%s</description>"
                "<styleUrl>#hh</styleUrl>"
                "<Point><coordinates>%.6f,%.6f,0</coordinates></Point></Placemark>"
                % (xml_escape("%s %s" % (title, name or "")).strip(),
                   xml_escape(desc), lon, lat))
            written += 1
        out.append("</Folder>")
    out.append("</Document></kml>")

    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(out))
    return written, skipped


# ===========================================================================
#  Job runner (no Tk in here - importable and testable on its own)
# ===========================================================================
def run_extraction(tasks, opts, out_dir, base_name, want_per_ea, want_combined,
                   want_kml, progress=None):
    """tasks = [{path, sheet, headers, mapping}] already mapped.  Returns a report."""
    blocks, issues_by_block, all_issues = [], {}, []
    for index, task in enumerate(tasks):
        label = os.path.basename(task["path"])
        if progress:
            progress(index, len(tasks), "%s / %s" % (label, task["sheet"]))
        headers, rows = read_sheet(task["path"], task["sheet"],
                                   header_row=task.get("header_row", 1))
        out_rows, issues = extract_sheet(headers, rows, task["mapping"], opts,
                                         label, task["sheet"])
        blocks.append((label, task["sheet"], out_rows))
        issues_by_block[index] = issues
        all_issues.extend(issues)

    os.makedirs(out_dir, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    written = []

    if want_per_ea:
        wb = write_per_ea_workbook(blocks, opts, issues_by_block)
        if all_issues:
            write_qc_sheet(wb, all_issues)
        path = os.path.join(out_dir, "%s_BY_EA_%s.xlsx" % (base_name, stamp))
        wb.save(path)
        written.append(path)

    if want_combined:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        write_combined_sheet(wb, blocks, opts)
        if all_issues:
            write_qc_sheet(wb, all_issues)
        path = os.path.join(out_dir, "%s_COMBINED_%s.xlsx" % (base_name, stamp))
        wb.save(path)
        written.append(path)

    kml_stats = None
    if want_kml:
        path = os.path.join(out_dir, "%s_%s.kml" % (base_name, stamp))
        kml_stats = write_kml(path, blocks, opts)
        written.append(path)

    return {
        "files": written,
        "sheets": len(blocks),
        "rows": sum(len(b[2]) for b in blocks),
        "issues": all_issues,
        "bad": sum(1 for i in all_issues if i["severity"] == "bad"),
        "warn": sum(1 for i in all_issues if i["severity"] == "warn"),
        "kml": kml_stats,
    }


# ===========================================================================
#  Profiles (remembered manual mappings)
# ===========================================================================
def load_profiles():
    try:
        with open(PROFILE_FILE, "r", encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return {}


def save_profiles(profiles):
    try:
        with open(PROFILE_FILE, "w", encoding="utf-8") as fh:
            json.dump(profiles, fh, indent=1)
        return True
    except Exception:
        return False


# ===========================================================================
#  GUI
# ===========================================================================
class ExtractorApp(object):
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("%s  v%s" % (APP_NAME, APP_VERSION))
        self.root.geometry("1180x800")
        self.root.minsize(1000, 680)

        self.files = []              # input file paths
        self.layouts = {}            # key -> {headers, mapping, sheets:[(path,sheet)], auto}
        self.layout_order = []
        self.profiles = load_profiles()
        self.opts = Options()
        self.msgq = queue.Queue()
        self.busy = False
        self.preview_cache = {}      # layout key -> (sheet index, headers, sample rows)
        self.preview_rows_n = 12     # sample rows pulled for the column inspector

        self._build_vars()
        self._build_ui()
        self.root.after(120, self._drain_queue)

    # ---------------- variables ----------------
    def _build_vars(self):
        self.var_out_dir = tk.StringVar(value=os.path.join(os.path.expanduser("~"), "Desktop"))
        self.var_base = tk.StringVar(value="EA_EXTRACT")
        self.var_per_ea = tk.BooleanVar(value=True)
        self.var_combined = tk.BooleanVar(value=True)
        self.var_kml = tk.BooleanVar(value=True)
        self.var_header_row = tk.IntVar(value=1)
        self.var_recursive = tk.BooleanVar(value=True)

        self.var_h = [tk.StringVar(value=h) for h in DEFAULT_HEADERS]
        self.var_surname_first = tk.BooleanVar(value=True)
        self.var_upper = tk.BooleanVar(value=False)
        self.var_ea_fallback = tk.BooleanVar(value=True)

        self.var_chk_bounds = tk.BooleanVar(value=True)
        self.var_chk_prec = tk.BooleanVar(value=True)
        self.var_chk_names = tk.BooleanVar(value=True)
        self.var_chk_dupes = tk.BooleanVar(value=True)
        self.var_min_dec = tk.IntVar(value=DEFAULT_MIN_DECIMALS)
        self.var_lat_min = tk.StringVar(value=str(DEFAULT_BOUNDS["lat_min"]))
        self.var_lat_max = tk.StringVar(value=str(DEFAULT_BOUNDS["lat_max"]))
        self.var_lon_min = tk.StringVar(value=str(DEFAULT_BOUNDS["lon_min"]))
        self.var_lon_max = tk.StringVar(value=str(DEFAULT_BOUNDS["lon_max"]))

        self.var_status = tk.StringVar(value="Ready.  Add the spreadsheets to process.")
        self.var_preview_sheet = tk.StringVar()
        self.map_vars = {}
        self.map_samples = {}

    # ---------------- layout ----------------
    def _build_ui(self):
        top = ttk.Frame(self.root, padding=(10, 8))
        top.pack(fill="x")
        ttk.Label(top, text=APP_NAME, font=("Segoe UI", 14, "bold")).pack(side="left")
        ttk.Label(top, text="   extract  NEW_EA_NUM | HOMESTEAD_NUMBER | Latitude | "
                            "Longitude | HEAD OF HOUSEHOLD",
                  foreground="#555").pack(side="left")

        bar = ttk.Frame(self.root, padding=(10, 6))
        bar.pack(side="bottom", fill="x")
        self.progress = ttk.Progressbar(bar, mode="determinate", length=240)
        self.progress.pack(side="left")
        ttk.Label(bar, textvariable=self.var_status).pack(side="left", padx=10)
        self.btn_run = ttk.Button(bar, text="RUN EXTRACTION", command=self.on_run)
        self.btn_run.pack(side="right")
        ttk.Button(bar, text="Open output folder",
                   command=self.open_output).pack(side="right", padx=6)

        self.nb = ttk.Notebook(self.root)
        self.nb.pack(fill="both", expand=True, padx=10, pady=(0, 6))
        self._tab_files()
        self._tab_mapping()
        self._tab_settings()
        self._tab_qc()
        self._tab_log()

    # ---- tab 1: files
    def _tab_files(self):
        tab = ttk.Frame(self.nb, padding=10)
        self.nb.add(tab, text="1. Input files")

        btns = ttk.Frame(tab)
        btns.pack(fill="x")
        ttk.Button(btns, text="Add files...", command=self.add_files).pack(side="left")
        ttk.Button(btns, text="Add folder...", command=self.add_folder).pack(side="left", padx=6)
        ttk.Checkbutton(btns, text="include sub-folders",
                        variable=self.var_recursive).pack(side="left")
        ttk.Button(btns, text="Remove selected",
                   command=self.remove_selected).pack(side="left", padx=(20, 6))
        ttk.Button(btns, text="Clear all", command=self.clear_files).pack(side="left")
        ttk.Label(btns, text="   Header row:").pack(side="left", padx=(20, 2))
        ttk.Spinbox(btns, from_=1, to=20, width=4,
                    textvariable=self.var_header_row).pack(side="left")

        frame = ttk.Frame(tab)
        frame.pack(fill="both", expand=True, pady=8)
        self.lst_files = tk.Listbox(frame, selectmode="extended", activestyle="none")
        sb = ttk.Scrollbar(frame, orient="vertical", command=self.lst_files.yview)
        self.lst_files.configure(yscrollcommand=sb.set)
        self.lst_files.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")

        ttk.Button(tab, text="SCAN FILES  ->  detect layouts and columns",
                   command=self.on_scan).pack(anchor="w")
        ttk.Label(tab, foreground="#555",
                  text="Supported: .xlsx, .xlsm, .csv   (save .xls as .xlsx first). "
                       "Every sheet in every file is read.").pack(anchor="w", pady=(6, 0))

    # ---- tab 2: mapping
    def _tab_mapping(self):
        tab = ttk.Frame(self.nb, padding=8)
        self.nb.add(tab, text="2. Column mapping")

        top = ttk.LabelFrame(tab, text="Layouts found  (sheets sharing the same header row)",
                             padding=6)
        top.pack(fill="x")
        cols = ("sheets", "ea", "homestead", "lat", "lon", "name", "status")
        lsb = ttk.Scrollbar(top, orient="vertical")
        self.tree_layouts = ttk.Treeview(top, columns=cols, show="tree headings", height=6,
                                         yscrollcommand=lsb.set)
        lsb.configure(command=self.tree_layouts.yview)
        lsb.pack(side="right", fill="y")
        self.tree_layouts.heading("#0", text="Layout")
        self.tree_layouts.column("#0", width=140, anchor="w")
        for key, text, width in (("sheets", "Sheets", 55), ("ea", "EA number", 140),
                                 ("homestead", "Homestead", 150), ("lat", "Latitude", 140),
                                 ("lon", "Longitude", 140), ("name", "Head of household", 190),
                                 ("status", "Status", 80)):
            self.tree_layouts.heading(key, text=text)
            self.tree_layouts.column(key, width=width, anchor="w")
        self.tree_layouts.pack(fill="x", expand=True)
        self.tree_layouts.bind("<<TreeviewSelect>>", self.on_layout_selected)
        self.tree_layouts.tag_configure("bad", background="#FFC7CE")
        self.tree_layouts.tag_configure("ok", background="#E2EFDA")

        pane = ttk.PanedWindow(tab, orient="horizontal")
        pane.pack(fill="both", expand=True, pady=6)

        # ---------- left: the sheet's own columns, with real sample data ----------
        left = ttk.LabelFrame(pane, text="Columns in the selected layout - with sample data",
                              padding=6)
        pane.add(left, weight=3)

        picker = ttk.Frame(left)
        picker.pack(fill="x")
        ttk.Label(picker, text="Sample from:").pack(side="left")
        self.cbo_preview_sheet = ttk.Combobox(picker, textvariable=self.var_preview_sheet,
                                              state="readonly", width=44)
        self.cbo_preview_sheet.pack(side="left", padx=4)
        self.cbo_preview_sheet.bind("<<ComboboxSelected>>", self.on_preview_sheet_changed)
        ttk.Button(picker, text="Open full sheet",
                   command=self.open_raw_view).pack(side="left", padx=4)

        grid = ttk.Frame(left)
        grid.pack(fill="both", expand=True, pady=(6, 4))
        icols = ("num", "header", "s1", "s2", "s3", "mapped")
        self.tree_cols = ttk.Treeview(grid, columns=icols, show="headings", height=11)
        for key, text, width, anchor in (("num", "#", 40, "e"), ("header", "Column header", 230, "w"),
                                         ("s1", "Sample 1", 140, "w"), ("s2", "Sample 2", 140, "w"),
                                         ("s3", "Sample 3", 140, "w"),
                                         ("mapped", "Mapped as", 130, "w")):
            self.tree_cols.heading(key, text=text)
            self.tree_cols.column(key, width=width, anchor=anchor)
        vsb = ttk.Scrollbar(grid, orient="vertical", command=self.tree_cols.yview)
        self.tree_cols.configure(yscrollcommand=vsb.set)
        self.tree_cols.pack(side="left", fill="both", expand=True)
        vsb.pack(side="left", fill="y")
        self.tree_cols.tag_configure("used", background="#E2EFDA")
        self.tree_cols.bind("<Button-3>", self.on_column_right_click)
        self.tree_cols.bind("<Double-1>", lambda e: self.on_column_right_click(e, menu=True))

        self.col_menu = tk.Menu(self.root, tearoff=0)
        for field, label in FIELD_LABELS:
            self.col_menu.add_command(
                label="Use this column as  ->  %s" % label,
                command=lambda f=field: self.assign_selected_column(f))
        self.col_menu.add_separator()
        self.col_menu.add_command(label="Clear this column from the mapping",
                                  command=lambda: self.assign_selected_column(None))

        ttk.Label(left, foreground="#555",
                  text="Send the selected column to:").pack(anchor="w")
        quick = ttk.Frame(left)
        quick.pack(fill="x")
        for field, short in (("ea", "EA"), ("homestead", "Homestead"), ("lat", "Latitude"),
                             ("lon", "Longitude"), ("surname", "Surname"),
                             ("given", "Given name"), ("fullname", "Full name"), (None, "Clear")):
            ttk.Button(quick, text=short,
                       command=lambda f=field: self.assign_selected_column(f)).pack(
                           side="left", expand=True, fill="x", padx=1)

        # ---------- right: the mapping itself ----------
        right = ttk.LabelFrame(pane, text="Mapping for this layout", padding=6)
        pane.add(right, weight=2)
        for field, label in FIELD_LABELS:
            row = ttk.Frame(right)
            row.pack(fill="x", pady=1)
            ttk.Label(row, text=label, width=22).pack(side="left")
            var = tk.StringVar()
            combo = ttk.Combobox(row, textvariable=var, width=26, state="readonly")
            combo.pack(side="left")
            combo.bind("<<ComboboxSelected>>", lambda e, f=field: self.on_combo_changed(f))
            sample = ttk.Label(right, text="", foreground="#0B6", width=48, anchor="w")
            sample.pack(fill="x", padx=(24, 0))
            self.map_vars[field] = (var, combo)
            self.map_samples[field] = sample

        buttons = ttk.Frame(right)
        buttons.pack(fill="x", pady=(8, 0))
        ttk.Button(buttons, text="APPLY to this layout",
                   command=self.apply_mapping).pack(side="left", expand=True, fill="x")
        ttk.Button(buttons, text="Preview result",
                   command=self.preview_rows).pack(side="left", expand=True, fill="x", padx=4)
        buttons2 = ttk.Frame(right)
        buttons2.pack(fill="x", pady=2)
        ttk.Button(buttons2, text="Auto-detect this layout again",
                   command=self.redetect_mapping).pack(side="left", expand=True, fill="x")
        ttk.Label(right, foreground="#555", wraplength=290, justify="left",
                  text="Applied mappings are saved and re-used\nfor this layout next time."
                  ).pack(anchor="w", pady=(6, 0))

    # ---- tab 3: settings
    def _tab_settings(self):
        tab = ttk.Frame(self.nb, padding=10)
        self.nb.add(tab, text="3. Output & settings")

        out = ttk.LabelFrame(tab, text="Output", padding=8)
        out.pack(fill="x")
        line = ttk.Frame(out)
        line.pack(fill="x", pady=2)
        ttk.Label(line, text="Folder", width=12).pack(side="left")
        ttk.Entry(line, textvariable=self.var_out_dir, width=70).pack(side="left")
        ttk.Button(line, text="Browse...", command=self.pick_out_dir).pack(side="left", padx=6)
        line = ttk.Frame(out)
        line.pack(fill="x", pady=2)
        ttk.Label(line, text="File name", width=12).pack(side="left")
        ttk.Entry(line, textvariable=self.var_base, width=30).pack(side="left")
        ttk.Label(line, text="   (a date-time stamp is added automatically)",
                  foreground="#555").pack(side="left")
        line = ttk.Frame(out)
        line.pack(fill="x", pady=(6, 2))
        ttk.Checkbutton(line, text="Workbook - one sheet per EA",
                        variable=self.var_per_ea).pack(side="left")
        ttk.Checkbutton(line, text="Workbook - single combined sheet",
                        variable=self.var_combined).pack(side="left", padx=12)
        ttk.Checkbutton(line, text="KML for Maps.me",
                        variable=self.var_kml).pack(side="left")

        head = ttk.LabelFrame(tab, text="Column headings", padding=8)
        head.pack(fill="x", pady=8)
        for i, var in enumerate(self.var_h):
            cell = ttk.Frame(head)
            cell.grid(row=0, column=i, padx=4)
            ttk.Label(cell, text="Column %d" % (i + 1)).pack(anchor="w")
            ttk.Entry(cell, textvariable=var, width=20).pack()

        name = ttk.LabelFrame(tab, text="Head of household", padding=8)
        name.pack(fill="x")
        ttk.Checkbutton(name, text="Build as SURNAME + GIVEN NAME (untick for GIVEN + SURNAME)",
                        variable=self.var_surname_first).pack(anchor="w")
        ttk.Checkbutton(name, text="Force UPPER CASE", variable=self.var_upper).pack(anchor="w")
        ttk.Checkbutton(name, text="Use the sheet name as the EA number when the column is blank",
                        variable=self.var_ea_fallback).pack(anchor="w")

        qc = ttk.LabelFrame(tab, text="Quality checks", padding=8)
        qc.pack(fill="x", pady=8)
        ttk.Checkbutton(qc, text="Coordinates outside the country bounds",
                        variable=self.var_chk_bounds).grid(row=0, column=0, sticky="w")
        ttk.Checkbutton(qc, text="Blank or placeholder head of household",
                        variable=self.var_chk_names).grid(row=1, column=0, sticky="w")
        ttk.Checkbutton(qc, text="Duplicate homestead numbers in the same EA",
                        variable=self.var_chk_dupes).grid(row=2, column=0, sticky="w")
        prec = ttk.Frame(qc)
        prec.grid(row=3, column=0, sticky="w")
        ttk.Checkbutton(prec, text="Low-precision coordinates - fewer than",
                        variable=self.var_chk_prec).pack(side="left")
        ttk.Spinbox(prec, from_=1, to=8, width=3, textvariable=self.var_min_dec).pack(side="left")
        ttk.Label(prec, text="decimals").pack(side="left")

        box = ttk.Frame(qc)
        box.grid(row=0, column=1, rowspan=4, sticky="w", padx=30)
        for i, (text, var) in enumerate((("Lat min", self.var_lat_min),
                                         ("Lat max", self.var_lat_max),
                                         ("Lon min", self.var_lon_min),
                                         ("Lon max", self.var_lon_max))):
            ttk.Label(box, text=text, width=8).grid(row=i, column=0, sticky="w")
            ttk.Entry(box, textvariable=var, width=12).grid(row=i, column=1, pady=1)

    # ---- tab 4: QC results
    def _tab_qc(self):
        tab = ttk.Frame(self.nb, padding=10)
        self.nb.add(tab, text="4. QC results")
        cols = ("severity", "source", "sheet", "row", "column", "issue")
        self.tree_qc = ttk.Treeview(tab, columns=cols, show="headings")
        for key, text, width in (("severity", "Severity", 80), ("source", "File", 200),
                                 ("sheet", "Sheet", 110), ("row", "Row", 60),
                                 ("column", "Column", 150), ("issue", "Issue", 420)):
            self.tree_qc.heading(key, text=text)
            self.tree_qc.column(key, width=width, anchor="w")
        sb = ttk.Scrollbar(tab, orient="vertical", command=self.tree_qc.yview)
        self.tree_qc.configure(yscrollcommand=sb.set)
        self.tree_qc.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        self.tree_qc.tag_configure("bad", background="#FFC7CE")
        self.tree_qc.tag_configure("warn", background="#FFEB9C")

    # ---- tab 5: log
    def _tab_log(self):
        tab = ttk.Frame(self.nb, padding=10)
        self.nb.add(tab, text="5. Log")
        self.txt_log = tk.Text(tab, wrap="none", height=10)
        sb = ttk.Scrollbar(tab, orient="vertical", command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=sb.set, state="disabled")
        self.txt_log.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")

    # ---------------- helpers ----------------
    def log(self, message):
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", "[%s] %s\n" % (datetime.now().strftime("%H:%M:%S"), message))
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")

    def set_status(self, text):
        self.var_status.set(text)

    def _drain_queue(self):
        try:
            while True:
                kind, payload = self.msgq.get_nowait()
                if kind == "log":
                    self.log(payload)
                elif kind == "status":
                    self.set_status(payload)
                elif kind == "progress":
                    done, total = payload
                    self.progress["maximum"] = max(total, 1)
                    self.progress["value"] = done
                elif kind == "done":
                    self.on_finished(payload)
                elif kind == "error":
                    self.busy = False
                    self.btn_run.configure(state="normal")
                    self.set_status("Failed.")
                    messagebox.showerror(APP_NAME, payload)
        except queue.Empty:
            pass
        self.root.after(120, self._drain_queue)

    # ---------------- file actions ----------------
    def add_files(self):
        paths = filedialog.askopenfilenames(
            title="Select listing / mapping spreadsheets",
            filetypes=[("Spreadsheets", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")])
        self._add(paths)

    def add_folder(self):
        folder = filedialog.askdirectory(title="Select a folder of spreadsheets")
        if not folder:
            return
        found = []
        if self.var_recursive.get():
            for root, _dirs, names in os.walk(folder):
                found += [os.path.join(root, n) for n in names]
        else:
            found = [os.path.join(folder, n) for n in os.listdir(folder)]
        self._add([p for p in found
                   if os.path.splitext(p)[1].lower() in (".xlsx", ".xlsm", ".csv")
                   and not os.path.basename(p).startswith("~$")])

    def _add(self, paths):
        added = 0
        for path in paths:
            if path not in self.files:
                self.files.append(path)
                self.lst_files.insert("end", path)
                added += 1
        if added:
            self.log("Added %d file(s); %d in the list." % (added, len(self.files)))
            self.set_status("%d file(s) ready.  Click SCAN FILES." % len(self.files))

    def remove_selected(self):
        for index in reversed(self.lst_files.curselection()):
            self.lst_files.delete(index)
            del self.files[index]

    def clear_files(self):
        self.files = []
        self.lst_files.delete(0, "end")
        self.layouts, self.layout_order = {}, []
        self.preview_cache = {}
        for item in self.tree_layouts.get_children():
            self.tree_layouts.delete(item)
        for item in self.tree_cols.get_children():
            self.tree_cols.delete(item)

    def pick_out_dir(self):
        folder = filedialog.askdirectory(title="Output folder")
        if folder:
            self.var_out_dir.set(folder)

    def open_output(self):
        folder = self.var_out_dir.get()
        if not os.path.isdir(folder):
            messagebox.showinfo(APP_NAME, "The output folder does not exist yet.")
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(folder)                                  # noqa: S606
            elif sys.platform == "darwin":
                os.system('open "%s"' % folder)
            else:
                os.system('xdg-open "%s"' % folder)
        except Exception as exc:
            messagebox.showinfo(APP_NAME, str(exc))

    # ---------------- scanning ----------------
    def on_scan(self):
        if not self.files:
            messagebox.showinfo(APP_NAME, "Add at least one spreadsheet first.")
            return
        self.layouts, self.layout_order = {}, []
        self.preview_cache = {}
        header_row = self.var_header_row.get()
        problems = 0
        for path in self.files:
            try:
                sheets = list_sheets(path)
            except Exception as exc:
                self.log("SKIPPED %s - %s" % (os.path.basename(path), exc))
                problems += 1
                continue
            for sheet in sheets:
                try:
                    headers, _rows = read_sheet(path, sheet, header_row=header_row, max_rows=1)
                except Exception as exc:
                    self.log("SKIPPED %s / %s - %s" % (os.path.basename(path), sheet, exc))
                    problems += 1
                    continue
                if not headers or all(h is None for h in headers):
                    self.log("SKIPPED %s / %s - no header row" % (os.path.basename(path), sheet))
                    continue
                key = layout_key(headers)
                if key not in self.layouts:
                    saved = self.profiles.get(key, {}).get("mapping")
                    mapping = auto_map(headers)
                    if saved:
                        mapping.update({k: v for k, v in saved.items() if k in mapping})
                    self.layouts[key] = {"headers": list(headers), "mapping": mapping,
                                         "sheets": [], "saved": bool(saved)}
                    self.layout_order.append(key)
                self.layouts[key]["sheets"].append((path, sheet))

        self.refresh_layout_tree()
        unmapped = sum(1 for k in self.layout_order if not mapping_ok(self.layouts[k]["mapping"]))
        total_sheets = sum(len(self.layouts[k]["sheets"]) for k in self.layout_order)
        self.log("Scan complete: %d sheet(s), %d layout(s), %d need manual mapping."
                 % (total_sheets, len(self.layout_order), unmapped))
        self.set_status("%d sheet(s) in %d layout(s).%s"
                        % (total_sheets, len(self.layout_order),
                           "  %d need mapping - see tab 2." % unmapped if unmapped else
                           "  All mapped - go to tab 3."))
        self.nb.select(1)
        if self.layout_order:       # land on something that needs attention
            first = next((k for k in self.layout_order
                          if not mapping_ok(self.layouts[k]["mapping"])), self.layout_order[0])
            self.tree_layouts.selection_set(first)
            self.tree_layouts.see(first)
        if problems:
            self.log("%d file(s)/sheet(s) could not be read - see above." % problems)

    def refresh_layout_tree(self):
        for item in self.tree_layouts.get_children():
            self.tree_layouts.delete(item)
        for n, key in enumerate(self.layout_order, start=1):
            info = self.layouts[key]
            desc = describe_mapping(info["headers"], info["mapping"])
            ok = mapping_ok(info["mapping"])
            name_col = desc["fullname"] or (" + ".join(x for x in (desc["surname"],
                                                                   desc["given"]) if x))
            self.tree_layouts.insert(
                "", "end", iid=key, text="Layout %d  (%s)" % (n, key),
                values=(len(info["sheets"]), desc["ea"], desc["homestead"], desc["lat"],
                        desc["lon"], name_col, "OK" if ok else "MAP IT"),
                tags=("ok" if ok else "bad",))

    def on_layout_selected(self, _event=None):
        key = self._selected_layout()
        if not key:
            return
        info = self.layouts[key]
        choices = ["(none)"] + ["%d: %s" % (i + 1, h) for i, h in enumerate(info["headers"])]
        for field, _label in FIELD_LABELS:
            var, combo = self.map_vars[field]
            combo["values"] = choices
            idx = info["mapping"].get(field)
            var.set(choices[idx + 1] if idx is not None and idx < len(info["headers"])
                    else "(none)")

        sheets = ["%s  /  %s" % (os.path.basename(p), s) for p, s in info["sheets"]]
        self.cbo_preview_sheet["values"] = sheets[:400]
        if sheets:
            index = self.preview_cache.get(key, (0,))[0]
            index = index if index < len(sheets) else 0
            self.var_preview_sheet.set(sheets[index])
        self.load_preview(key)
        self.refresh_column_inspector()
        self.refresh_samples()

    def _selected_layout(self):
        selection = self.tree_layouts.selection()
        return selection[0] if selection else None

    # ---------------- sample data / column inspector ----------------
    def load_preview(self, key, sheet_index=None, force=False):
        """Read a few real rows from one sheet of this layout."""
        info = self.layouts.get(key)
        if not info or not info["sheets"]:
            return
        if sheet_index is None:
            sheet_index = self.preview_cache.get(key, (0,))[0]
        sheet_index = min(sheet_index, len(info["sheets"]) - 1)
        cached = self.preview_cache.get(key)
        if cached and cached[0] == sheet_index and not force:
            return
        path, sheet = info["sheets"][sheet_index]
        try:
            headers, rows = read_sheet(path, sheet, header_row=self.var_header_row.get(),
                                       max_rows=self.preview_rows_n)
        except Exception as exc:
            self.log("Could not read sample data from %s / %s - %s"
                     % (os.path.basename(path), sheet, exc))
            headers, rows = info["headers"], []
        self.preview_cache[key] = (sheet_index, headers, rows)

    def on_preview_sheet_changed(self, _event=None):
        key = self._selected_layout()
        if not key:
            return
        index = self.cbo_preview_sheet.current()
        self.load_preview(key, sheet_index=max(index, 0), force=True)
        self.refresh_column_inspector()
        self.refresh_samples()

    def _samples_for(self, key, col_index, count=3):
        cached = self.preview_cache.get(key)
        if not cached:
            return []
        _i, _headers, rows = cached
        out = []
        for row in rows:
            if col_index < len(row):
                text = clean_text(row[col_index])
                if text:
                    out.append(text if len(text) <= 30 else text[:29] + "…")
            if len(out) >= count:
                break
        return out

    def refresh_column_inspector(self):
        for item in self.tree_cols.get_children():
            self.tree_cols.delete(item)
        key = self._selected_layout()
        if not key:
            return
        info = self.layouts[key]
        reverse = {}
        for field, label in FIELD_LABELS:
            idx = info["mapping"].get(field)
            if idx is not None:
                reverse.setdefault(idx, []).append(label.split(" (")[0])
        for i, header in enumerate(info["headers"]):
            samples = self._samples_for(key, i)
            samples += [""] * (3 - len(samples))
            mapped = ", ".join(reverse.get(i, []))
            self.tree_cols.insert("", "end", iid=str(i),
                                  values=(i + 1, header, samples[0], samples[1], samples[2],
                                          mapped),
                                  tags=("used",) if mapped else ())

    def refresh_samples(self):
        """Green sample line under each mapping dropdown."""
        key = self._selected_layout()
        for field, _label in FIELD_LABELS:
            label = self.map_samples.get(field)
            if not label:
                continue
            idx = self.layouts[key]["mapping"].get(field) if key else None
            if idx is None:
                label.configure(text="")
            else:
                samples = self._samples_for(key, idx, count=2)
                label.configure(text=("e.g.  " + "   |   ".join(samples)) if samples
                                else "(no data in the sample rows)")

    def on_combo_changed(self, field):
        """Dropdown edited - reflect it straight away in the mapping and the samples."""
        key = self._selected_layout()
        if not key:
            return
        value = self.map_vars[field][0].get()
        self.layouts[key]["mapping"][field] = None if value in ("", "(none)") \
            else int(value.split(":")[0]) - 1
        self.refresh_column_inspector()
        self.refresh_samples()

    def on_column_right_click(self, event, menu=False):
        item = self.tree_cols.identify_row(event.y)
        if item:
            self.tree_cols.selection_set(item)
        elif not self.tree_cols.selection():
            return
        try:
            self.col_menu.tk_popup(event.x_root, event.y_root)
        finally:
            self.col_menu.grab_release()

    def assign_selected_column(self, field):
        key = self._selected_layout()
        if not key:
            messagebox.showinfo(APP_NAME, "Select a layout first.")
            return
        selection = self.tree_cols.selection()
        if not selection:
            messagebox.showinfo(APP_NAME, "Select a column in the list on the left first.")
            return
        index = int(selection[0])
        mapping = self.layouts[key]["mapping"]
        if field is None:                       # clear this column wherever it is used
            for f, idx in list(mapping.items()):
                if idx == index:
                    mapping[f] = None
        else:
            for f, idx in list(mapping.items()):    # a column can only feed one field
                if idx == index and f != field:
                    mapping[f] = None
            mapping[field] = index
        self.on_layout_selected_refresh_only()

    def on_layout_selected_refresh_only(self):
        """Redraw the editor from the mapping without re-reading the sample rows."""
        key = self._selected_layout()
        if not key:
            return
        info = self.layouts[key]
        choices = ["(none)"] + ["%d: %s" % (i + 1, h) for i, h in enumerate(info["headers"])]
        for field, _label in FIELD_LABELS:
            var, combo = self.map_vars[field]
            combo["values"] = choices
            idx = info["mapping"].get(field)
            var.set(choices[idx + 1] if idx is not None and idx < len(info["headers"])
                    else "(none)")
        self.refresh_column_inspector()
        self.refresh_samples()

    def open_raw_view(self):
        """Open the sample sheet as a normal grid - headers across, rows down."""
        key = self._selected_layout()
        if not key:
            messagebox.showinfo(APP_NAME, "Select a layout first.")
            return
        self.load_preview(key)
        index, headers, rows = self.preview_cache[key]
        path, sheet = self.layouts[key]["sheets"][index]

        win = tk.Toplevel(self.root)
        win.title("%s  /  %s   -   first %d rows" % (os.path.basename(path), sheet, len(rows)))
        win.geometry("1100x420")
        shown = min(len(headers), 150)
        columns = tuple(str(i) for i in range(shown))
        tree = ttk.Treeview(win, columns=columns, show="headings")
        for i in range(shown):
            tree.heading(str(i), text="%d: %s" % (i + 1, headers[i]))
            tree.column(str(i), width=150, anchor="w", stretch=False)
        for row in rows:
            tree.insert("", "end", values=tuple(
                clean_text(row[i]) if i < len(row) else "" for i in range(shown)))
        hsb = ttk.Scrollbar(win, orient="horizontal", command=tree.xview)
        vsb = ttk.Scrollbar(win, orient="vertical", command=tree.yview)
        tree.configure(xscrollcommand=hsb.set, yscrollcommand=vsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        win.rowconfigure(0, weight=1)
        win.columnconfigure(0, weight=1)
        note = "Showing the first %d of %d columns." % (shown, len(headers)) \
            if shown < len(headers) else "%d columns." % len(headers)
        ttk.Label(win, text=note + "  Scroll sideways to see them all.",
                  foreground="#555").grid(row=2, column=0, sticky="w", padx=6, pady=4)

    def apply_mapping(self):
        key = self._selected_layout()
        if not key:
            messagebox.showinfo(APP_NAME, "Select a layout in the list first.")
            return
        mapping = dict(self.layouts[key]["mapping"])
        for field, _label in FIELD_LABELS:      # pick up anything typed in the dropdowns
            value = self.map_vars[field][0].get()
            mapping[field] = None if value in ("", "(none)") else int(value.split(":")[0]) - 1
        self.layouts[key]["mapping"] = mapping
        if not mapping_ok(mapping):
            messagebox.showwarning(
                APP_NAME,
                "Saved, but this layout is still incomplete.\n\nIt needs an EA number or a "
                "homestead number, a latitude, a longitude, and at least one name column.")
        self.profiles[key] = {"mapping": mapping,
                              "headers": [str(h) for h in self.layouts[key]["headers"]],
                              "saved": datetime.now().isoformat(timespec="seconds")}
        save_profiles(self.profiles)
        self.refresh_layout_tree()
        self.tree_layouts.selection_set(key)
        self.log("Mapping applied to layout %s (%d sheet(s)) and saved for future runs."
                 % (key, len(self.layouts[key]["sheets"])))

    def redetect_mapping(self):
        key = self._selected_layout()
        if not key:
            return
        self.layouts[key]["mapping"] = auto_map(self.layouts[key]["headers"])
        self.refresh_layout_tree()
        self.tree_layouts.selection_set(key)
        self.on_layout_selected_refresh_only()

    def preview_rows(self):
        key = self._selected_layout()
        if not key:
            messagebox.showinfo(APP_NAME, "Select a layout first.")
            return
        info = self.layouts[key]
        path, sheet = info["sheets"][0]
        headers, rows = read_sheet(path, sheet, header_row=self.var_header_row.get(), max_rows=10)
        opts = self.collect_options()
        out_rows, issues = extract_sheet(headers, rows, info["mapping"], opts,
                                         os.path.basename(path), sheet)
        win = tk.Toplevel(self.root)
        win.title("Preview - %s / %s" % (os.path.basename(path), sheet))
        win.geometry("860x320")
        tree = ttk.Treeview(win, columns=tuple(range(5)), show="headings")
        for i, head in enumerate(opts.headers):
            tree.heading(i, text=head)
            tree.column(i, width=(120, 140, 120, 120, 300)[i], anchor="w")
        for row in out_rows:
            tree.insert("", "end", values=tuple("" if v is None else v for v in row))
        tree.pack(fill="both", expand=True)
        ttk.Label(win, text="%d preview row(s), %d QC flag(s)."
                  % (len(out_rows), len(issues))).pack(anchor="w", padx=8, pady=4)

    # ---------------- options ----------------
    def collect_options(self):
        opts = Options()
        opts.headers = [v.get().strip() or DEFAULT_HEADERS[i]
                        for i, v in enumerate(self.var_h)]
        opts.name_order_surname_first = bool(self.var_surname_first.get())
        opts.uppercase_names = bool(self.var_upper.get())
        opts.ea_from_sheet_name = bool(self.var_ea_fallback.get())
        opts.check_bounds = bool(self.var_chk_bounds.get())
        opts.check_precision = bool(self.var_chk_prec.get())
        opts.check_names = bool(self.var_chk_names.get())
        opts.check_duplicates = bool(self.var_chk_dupes.get())
        opts.min_decimals = int(self.var_min_dec.get())
        try:
            opts.bounds = {"lat_min": float(self.var_lat_min.get()),
                           "lat_max": float(self.var_lat_max.get()),
                           "lon_min": float(self.var_lon_min.get()),
                           "lon_max": float(self.var_lon_max.get())}
        except ValueError:
            opts.bounds = dict(DEFAULT_BOUNDS)
            self.log("Bounds were not numeric - using the default bounds.")
        return opts

    # ---------------- run ----------------
    def on_run(self):
        if self.busy:
            return
        if not self.layout_order:
            messagebox.showinfo(APP_NAME, "Scan the files first (tab 1).")
            return
        if not (self.var_per_ea.get() or self.var_combined.get() or self.var_kml.get()):
            messagebox.showinfo(APP_NAME, "Choose at least one output in tab 3.")
            return

        tasks, skipped = [], []
        for key in self.layout_order:
            info = self.layouts[key]
            if not mapping_ok(info["mapping"]):
                skipped += info["sheets"]
                continue
            for path, sheet in info["sheets"]:
                tasks.append({"path": path, "sheet": sheet, "mapping": info["mapping"],
                              "header_row": self.var_header_row.get()})
        if not tasks:
            messagebox.showwarning(APP_NAME, "No layout is fully mapped yet - see tab 2.")
            return
        if skipped:
            if not messagebox.askyesno(
                    APP_NAME, "%d sheet(s) are not mapped and will be skipped.\n\nContinue?"
                    % len(skipped)):
                return
            for path, sheet in skipped:
                self.log("SKIPPED (unmapped): %s / %s" % (os.path.basename(path), sheet))

        opts = self.collect_options()
        self.busy = True
        self.btn_run.configure(state="disabled")
        for item in self.tree_qc.get_children():
            self.tree_qc.delete(item)
        self.set_status("Working...")
        self.log("Processing %d sheet(s)..." % len(tasks))

        args = (tasks, opts, self.var_out_dir.get(), self.var_base.get().strip() or "EA_EXTRACT",
                bool(self.var_per_ea.get()), bool(self.var_combined.get()),
                bool(self.var_kml.get()))
        threading.Thread(target=self._worker, args=args, daemon=True).start()

    def _worker(self, tasks, opts, out_dir, base, per_ea, combined, kml):
        def progress(done, total, label):
            self.msgq.put(("progress", (done, total)))
            self.msgq.put(("status", "Reading %s  (%d/%d)" % (label, done + 1, total)))
        try:
            report = run_extraction(tasks, opts, out_dir, base, per_ea, combined, kml,
                                    progress=progress)
            self.msgq.put(("progress", (len(tasks), len(tasks))))
            self.msgq.put(("done", report))
        except Exception:
            self.msgq.put(("error", traceback.format_exc()))

    def on_finished(self, report):
        self.busy = False
        self.btn_run.configure(state="normal")
        for issue in report["issues"][:5000]:
            self.tree_qc.insert("", "end", tags=(issue["severity"],),
                                values=(issue["severity"].upper(), issue["source"],
                                        issue["sheet"], issue["source_row"],
                                        issue["column"], issue["message"]))
        self.log("Done: %d sheet(s), %d row(s), %d error flag(s), %d warning(s)."
                 % (report["sheets"], report["rows"], report["bad"], report["warn"]))
        for path in report["files"]:
            self.log("Wrote  %s" % path)
        if report["kml"]:
            written, skipped = report["kml"]
            self.log("KML: %d pin(s) written, %d skipped for bad coordinates."
                     % (written, skipped))
        self.set_status("Finished - %d row(s) from %d sheet(s)."
                        % (report["rows"], report["sheets"]))
        if report["issues"]:
            self.nb.select(3)
        messagebox.showinfo(
            APP_NAME,
            "Extraction complete.\n\n%d sheet(s), %d row(s)\n%d error flag(s), %d warning(s)\n\n%s"
            % (report["sheets"], report["rows"], report["bad"], report["warn"],
               "\n".join(os.path.basename(p) for p in report["files"])))

    def run(self):
        self.root.mainloop()


def main():
    if not TK_AVAILABLE:
        print("tkinter is not available in this Python installation.\n"
              "On Windows use the python.org installer; on Linux: sudo apt install python3-tk")
        return 1
    ExtractorApp().run()
    return 0


if __name__ == "__main__":
    sys.exit(main())
