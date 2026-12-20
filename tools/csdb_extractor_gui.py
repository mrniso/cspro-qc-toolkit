"""
CSDB -> EXCEL EXTRACTOR (Tabbed GUI)

Nine modes, selectable via tabs (1-8 extract to Excel, 9 builds a new CSDB):
  1. SINGLE EA              - type one EA code
  2. BATCH (INKHUNDLA)      - tick any number of tinkhundla, in any region
  3. BATCH + EA LIST        - the original mode: point at an ea_list.txt
  4. EA LIST -> INKHUNDLA   - ea_list.txt, filed into inkhundla folders
  5. MERGED (INKHUNDLA)     - tick tinkhundla; ONE file per inkhundla holding
                              every EA's rows, plus an "EA Summary" sheet
  6. REGION (ONE FILE)      - tick regions; ONE file per region holding every
                              household in the region, plus "Inkhundla
                              Summary" and "EA Summary" sheets. Can add the
                              second file (same combine rule as tab 7).
  7. EXCEL / CSV SOURCE     - the source is a spreadsheet (.xlsx/.xlsm/.xlsb/.csv,
                              e.g. a CSPro export) instead of a CSDB - or (v4.4)
                              the main + second file + RESTICKERING CSDBs, with the
                              same MOST CASES / COMBINE / REPLACE rule as tab 8. Split it
                              per EA, per inkhundla or per region - same
                              layouts as the CSDB tabs - plus a split report.
  8. main + second file            - TWO or THREE source files (main server + second server + optional RESTICKERING;
                              v4.4: also a MOST CASES rule - see MULTI-SOURCE). For an EA in both files,
                              either COMBINE household by household (default:
                              main-file households the second file doesn't have are
                              kept, second-file wins for the same household) or
                              REPLACE the whole EA with the second-file version.
                              Per-EA or merged output, plus a source report
                              with a "Check possible duplicates" sheet.
  9. MERGE CSDB (main + second file) - same two source files and the same COMBINE /
                              REPLACE choice, but the output is a new .csdb
                              (a copy of the main file with the second-file cases
                              merged in). The two source files are not
                              changed. Plus a merge report.
                              OPTIONAL THIRD FILE: the RESTICKERING CSDB
                              (listing cases a tablet synced to the
                              Restickering server). Merged in a second
                              verified pass, optionally only for chosen EAs.

Tabs 1-6 use the shared Source CSDB (tab 6 can add the second file too);
tab 7 has its own spreadsheet field; tabs 8-9 share their own two CSDB fields.
The output folder is shared by tabs 1-8; tab 9 has its own output file field.
Output layout (tabs 1-4): <output folder>/[<Inkhundla>/]<EA>/<EA>.xlsx
Output layout (tab 5):    <output folder>/[<Region>/]<Inkhundla>.xlsx
Output layout (tab 6):    <output folder>/<Region>_ALL_EAs.xlsx
Output layout (tab 7):    per EA / per inkhundla / per region, by option
Output layout (tab 8):    tab 5 or tabs 1-4 layout, by option

The region / inkhundla / EA lookup is EMBEDDED in this file -
no external Excel file is needed. To update it, edit LOOKUP_DATA below.
"""

import csv
import io
import os
import pickle
import re
import shutil
import sys
import tempfile
import time
import queue
import sqlite3
import threading
import traceback

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ----------------------------------------------------------------------------
# EMBEDDED LOOKUP
# ----------------------------------------------------------------------------
# EXAMPLE lookup - made-up regions, areas and EA codes. Replace with your own.
REGION_CODES = {
    "North": 1,
    "Central": 2,
    "South": 3,
    "East": 4,
}

# region -> inkhundla (area) -> (area code, whitespace-separated EA codes)
LOOKUP_DATA = {
    "North": {
        "North Area 1": (1, """
            101100000 101100010 101100020 101100030 101100040
            """),
        "North Area 2": (2, """
            102100000 102100010 102100020 102100030 102100040
            """),
    },
    "Central": {
        "Central Area 1": (3, """
            203100000 203100010 203100020 203100030 203100040
            """),
        "Central Area 2": (4, """
            204100000 204100010 204100020 204100030 204100040
            """),
    },
    "South": {
        "South Area 1": (5, """
            305100000 305100010 305100020 305100030 305100040
            """),
        "South Area 2": (6, """
            306100000 306100010 306100020 306100030 306100040
            """),
    },
    "East": {
        "East Area 1": (7, """
            407100000 407100010 407100020 407100030 407100040
            """),
        "East Area 2": (8, """
            408100000 408100010 408100020 408100030 408100040
            """),
    },
}


def build_lookup():
    """{region: {inkhundla: (inkhundla_code, [ea, ea, ...])}}"""
    tree = {}
    for region, inks in LOOKUP_DATA.items():
        tree[region] = {}
        for ink, (code, blob) in inks.items():
            tree[region][ink] = (code, sorted(set(blob.split())))
    return tree


LOOKUP = build_lookup()

# reverse index: ea -> (region, inkhundla, inkhundla code)
EA_INDEX = {}
for _region, _inks in LOOKUP.items():
    for _ink, (_code, _eas) in _inks.items():
        for _ea in _eas:
            EA_INDEX[_ea] = (_region, _ink, _code)

UNMATCHED_FOLDER = "_NOT_IN_LOOKUP_"


def group_by_inkhundla(eas, with_region=False, keep_unmatched=True):
    """
    Sort a flat list of EA codes into their inkhundla.
    Returns (jobs, unmatched) where jobs = [(folder_parts, [ea, ...]), ...]
    """
    buckets = {}
    unmatched = []
    for ea in eas:
        hit = EA_INDEX.get(ea)
        if hit:
            region, ink, code = hit
            parts = (region, ink) if with_region else (ink,)
        else:
            unmatched.append(ea)
            if not keep_unmatched:
                continue
            parts = (UNMATCHED_FOLDER,)
        buckets.setdefault(parts, [])
        if ea not in buckets[parts]:
            buckets[parts].append(ea)

    jobs = [(parts, sorted(v)) for parts, v in sorted(buckets.items())]
    return jobs, unmatched


# ----------------------------------------------------------------------------
# COLUMN LABELS  ("VAR: LABEL" format)
# ----------------------------------------------------------------------------
COLUMN_LABELS = {
    "ea":                         "EA: EA NUMBER",
    "hl10_2":                     "HL10_2: HOMESTEAD NUMBER",
    "hl11_1":                     "HL11_1: HOUSEHOLD NUMBER",
    "name_or_owner_of_structure": "NAME OR OWNER OF STRUCTURE",
    "reg":                        "REG: REGION",
    "reg_c":                      "REG_C: REGION CODE",
    "inkhu":                      "INKHU: INKHUNDLA NAME",
    "inkhu_c":                    "INKHU_C: INKHUNDLA CODE",
    "marea":                      "MAREA: MAJOR AREA NAME",
    "marea_c":                    "MAREA_C: MAJOR AREA CODE",
    "sup_name":                   "SUP_NAME: SUPERVISOR'S NAME",
    "sup_code":                   "SUP_CODE: SUPERVISOR'S CODE",
    "list_name":                  "LIST_NAME: LISTER'S NAME",
    "list_code":                  "LIST_CODE: LISTER'S CODE",
    "start_date":                 "START_DATE: INTERVIEW START DATE",
    "start_time":                 "START_TIME: INTERVIEW START TIME",
    "hl03a1":                     "HL03A1: GPS AUTO LATITUDE",
    "hl03a2":                     "HL03A2: GPS MANUAL LATITUDE",
    "hl03b1":                     "HL03B1: GPS AUTO LONGITUDE",
    "hl03b2":                     "HL03B2: GPS MANUAL LONGITUDE",
    "hl03c1":                     "HL03C1: GPS AUTO ACCURACY",
    "hl03c2":                     "HL03C2: GPS MANUAL ACCURACY",
    "hl03d1":                     "HL03D1: GPS AUTO ALTITUDE",
    "hl03d2":                     "HL03D2: GPS MANUAL ALTITUDE",
    "conduct_int":                "CONDUCT_INT: ABLE TO CONDUCT THE INTERVIEW",
    "reason_ni":                  "REASON_NI: REASON FOR NOT INTERVIEWING",
    "reason_ni_other":            "REASON_NI_OTHER: OTHER REASON FOR NOT INTERVIEWING",
    "hl02a":                      "HL02A: NAME OF SUB AREA",
    "hl02b":                      "HL02B: NAME OF MINOR AREA",
    "hl04":                       "HL04: STRUCTURE TYPE",
    "hl04_other":                 "HL04_OTHER: OTHER STRUCTURE TYPE",
    "hl05_a":                     "HL05_A: OWNER OF STRUCTURE",
    "hl05_b":                     "HL05_B: NAME OF STRUCTURE",
    "hl06":                       "HL06: PHYSICAL ADDRESS OF STRUCTURE",
    "hl07":                       "HL07: STRUCTURE STATUS",
    "hl09":                       "HL09: REGULAR OR COLLECTIVE",
    "hl10":                       "HL10: HOMESTEAD NUMBER",
    "hl11":                       "HL11: HOUSEHOLD NUMBER",
    "hl12":                       "HL12: STATUS OF HOUSEHOLD",
    "hl12_spec_2":                "HL12_SPEC_2: TEMPORARY ABSENT",
    "hl12_spec_3":                "HL12_SPEC_3: SHORT TERM OCCUPIED",
    "hl12_other":                 "HL12_OTHER: OTHER STATUS OF HOUSEHOLD",
    "hl13a":                      "HL13A: SURNAME OF HOUSEHOLD HEAD",
    "hl13b":                      "HL13B: NAME OF HOUSEHOLD HEAD",
    "hl14":                       "HL14: SEX OF THE HOUSEHOLD HEAD",
    "hl15":                       "HL15: AGE OF HOUSEHOLD HEAD",
    "hl16":                       "HL16: HIGHEST COMPLETED LEVEL OF FORMAL EDUCATION",
    "hl17":                       "HL17: TOTAL NUMBER OF USUAL HOUSEHOLD MEMBERS",
    "hl18m":                      "HL18M: NUMBER OF USUAL HOUSEHOLD MEMBERS BY SEX (MALE)",
    "hl18f":                      "HL18F: NUMBER OF USUAL HOUSEHOLD MEMBERS BY SEX (FEMALE)",
    "hl19":                       "HL19: HOW MANY ROOMS DOES THE HOUSING UNIT HAVE",
    "hl20":                       "HL20: HOW MANY ROOMS ARE USED FOR SLEEPING",
    "hl21":                       "HL21: WHAT IS THE MAIN TYPE OF HOUSING UNIT",
    "hl22":                       "HL22: MAIN MATERIAL OF THE DWELLING FLOOR",
    "hl22_other":                 "HL22_OTHER: OTHER MATERIAL OF DWELLING FLOOR",
    "hl23":                       "HL23: MAIN MATERIAL OF ROOF",
    "hl23_other":                 "HL23_OTHER: OTHER MATERIAL OF ROOF",
    "hl24":                       "HL24: MAIN MATERIAL OF EXTERIOR WALLS",
    "hl24_other":                 "HL24_OTHER: OTHER MATERIAL OF EXTERIOR WALLS",
    "hl24a":                      "HL24A: OPEN CAMERA",
    "hl25":                       "HL25: WHAT ARE THE MAIN SOURCES OF INCOME",
    "hl25_other":                 "HL25_OTHER: OTHER SOURCES OF INCOME",
    "hl26":                       "HL26: DOES ANY MEMBER OF THE HH OWN OR RUN A BUSINESS",
    # Business 1
    "hl28_1":                     "HL28_1: NAME OF THE BUSINESS 1",
    "hl29_1":                     "HL29_1: NUMBER OF PEOPLE WORKING 1",
    "hl30_1":                     "HL30_1: APPROXIMATE TURNOVER TIMEFRAME 1",
    "hl31_1":                     "HL31_1: TURNOVER STATUS 1",
    "hl32a_1":                    "HL32A_1: TURNOVER AMOUNT 1",
    "hl32b_1":                    "HL32B_1: TURNOVER RANGE 1",
    # Business 2
    "hl28_2":                     "HL28_2: NAME OF THE BUSINESS 2",
    "hl29_2":                     "HL29_2: NUMBER OF PEOPLE WORKING 2",
    "hl30_2":                     "HL30_2: APPROXIMATE TURNOVER TIMEFRAME 2",
    "hl31_2":                     "HL31_2: TURNOVER STATUS 2",
    "hl32a_2":                    "HL32A_2: TURNOVER AMOUNT 2",
    "hl32b_2":                    "HL32B_2: TURNOVER RANGE 2",
    # Business 3
    "hl28_3":                     "HL28_3: NAME OF THE BUSINESS 3",
    "hl29_3":                     "HL29_3: NUMBER OF PEOPLE WORKING 3",
    "hl30_3":                     "HL30_3: APPROXIMATE TURNOVER TIMEFRAME 3",
    "hl31_3":                     "HL31_3: TURNOVER STATUS 3",
    "hl32a_3":                    "HL32A_3: TURNOVER AMOUNT 3",
    "hl32b_3":                    "HL32B_3: TURNOVER RANGE 3",
    # Contact & Exit
    "hl33":                       "HL33: DO YOU HAVE A PHONE NUMBER",
    "hl34a":                      "HL34A: BEST NUMBER",
    "hl34b":                      "HL34B: SECOND BEST NUMBER",
    "hl34c":                      "HL34C: OTHER ALTERNATIVE NUMBER",
    "hl35":                       "HL35: BEST DAY AND TIME TO CALL",
    "hl35_weekdays_other":        "HL35_WEEKDAYS_OTHER: WEEKDAYS SPECIFY",
    "hl35_weekends_other":        "HL35_WEEKENDS_OTHER: WEEKENDS SPECIFY",
    "int_status":                 "INT_STATUS: INTERVIEW STATUS",
    "int_status_other":           "INT_STATUS_OTHER: OTHER INTERVIEW STATUS",
    "end_date":                   "END_DATE: INTERVIEW END DATE",
    "end_time":                   "END_TIME: INTERVIEW END TIME",
}

# {predicate} is filled in below: one version filters a single EA (kept for
# reference/backward-compat), the batched version run_extraction actually
# uses filters a whole chunk of EAs at once with "l.ea IN (...)".
EA_QUERY_TEMPLATE = """
    SELECT
        l.ea, l.hl10_2, l.hl11_1, l.name_or_owner_of_structure,
        g.reg, g.reg_c, g.inkhu, g.inkhu_c, g.marea, g.marea_c, g.sup_name, g.sup_code,
        q.list_name, q.list_code, q.start_date, q.start_time,
        q.hl03a1, q.hl03a2, q.hl03b1, q.hl03b2,
        q.hl03c1, q.hl03c2, q.hl03d1, q.hl03d2,
        q.conduct_int, q.reason_ni, q.reason_ni_other,
        h.hl02a, h.hl02b, h.hl04, h.hl04_other,
        h.hl05_a, h.hl05_b, h.hl06, h.hl07, h.hl09, h.hl10,
        h.hl11, h.hl12, h.hl12_spec_2, h.hl12_spec_3, h.hl12_other,
        h.hl13a, h.hl13b, h.hl14, h.hl15, h.hl16, h.hl17,
        h.hl18m, h.hl18f, h.hl19, h.hl20, h.hl21, h.hl22,
        h.hl22_other, h.hl23, h.hl23_other, h.hl24, h.hl24_other,
        h.hl24a, h.hl25, h.hl25_other, h.hl26,
        MAX(CASE WHEN b.occ = 1 THEN b.hl28 END) AS hl28_1,
        MAX(CASE WHEN b.occ = 2 THEN b.hl28 END) AS hl28_2,
        MAX(CASE WHEN b.occ = 3 THEN b.hl28 END) AS hl28_3,
        MAX(CASE WHEN b.occ = 1 THEN b.hl29 END) AS hl29_1,
        MAX(CASE WHEN b.occ = 2 THEN b.hl29 END) AS hl29_2,
        MAX(CASE WHEN b.occ = 3 THEN b.hl29 END) AS hl29_3,
        MAX(CASE WHEN b.occ = 1 THEN b.hl30 END) AS hl30_1,
        MAX(CASE WHEN b.occ = 2 THEN b.hl30 END) AS hl30_2,
        MAX(CASE WHEN b.occ = 3 THEN b.hl30 END) AS hl30_3,
        MAX(CASE WHEN b.occ = 1 THEN b.hl31 END) AS hl31_1,
        MAX(CASE WHEN b.occ = 2 THEN b.hl31 END) AS hl31_2,
        MAX(CASE WHEN b.occ = 3 THEN b.hl31 END) AS hl31_3,
        MAX(CASE WHEN b.occ = 1 THEN b.hl32a END) AS hl32a_1,
        MAX(CASE WHEN b.occ = 2 THEN b.hl32a END) AS hl32a_2,
        MAX(CASE WHEN b.occ = 3 THEN b.hl32a END) AS hl32a_3,
        MAX(CASE WHEN b.occ = 1 THEN b.hl32b END) AS hl32b_1,
        MAX(CASE WHEN b.occ = 2 THEN b.hl32b END) AS hl32b_2,
        MAX(CASE WHEN b.occ = 3 THEN b.hl32b END) AS hl32b_3,
        c.hl33, c.hl34a, c.hl34b, c.hl34c, c.hl35,
        c.hl35_weekdays_other, c.hl35_weekends_other,
        e.int_status, e.int_status_other, e.end_date, e.end_time
    FROM "level-1" l
    JOIN cases cs                  ON cs.id = l."case-id"
    LEFT JOIN general_items g      ON l."level-1-id" = g."level-1-id"
    LEFT JOIN quest_details_rec q  ON l."level-1-id" = q."level-1-id"
    LEFT JOIN hl_rec h             ON l."level-1-id" = h."level-1-id"
    LEFT JOIN business_details b   ON l."level-1-id" = b."level-1-id"
    LEFT JOIN contact_section c    ON l."level-1-id" = c."level-1-id"
    LEFT JOIN end_int_rec e        ON l."level-1-id" = e."level-1-id"
    WHERE {predicate}
    GROUP BY l."level-1-id"
"""

EA_QUERY = EA_QUERY_TEMPLATE.format(predicate="l.ea = ? AND cs.deleted = 0")

HEADER_FILL = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF", name="Arial", size=10)

# ----------------------------------------------------------------------------
# PERFORMANCE: indexes + batched fetch
#
# A CSPro .csdb export only ships with primary keys - no secondary indexes
# on the columns EA_QUERY joins and filters on. Early in a census that's
# invisible; but as "level-1" and its six child tables (general_items,
# quest_details_rec, hl_rec, business_details, contact_section,
# end_int_rec) grow, every EA_QUERY execution silently turns into a full
# scan of each of those tables. Running that once per EA - which is what
# the extractor used to do - means the total scanning work grows with
# (EA count x table size), which is why the exact same script that felt
# instant early on can crawl once real household-listing volume piles up.
#
# Two independent fixes, both safe/no-ops on a fresh run:
#   1. ensure_indexes() adds indexes (IF NOT EXISTS, so this is a one-time
#      cost written into the .csdb file itself) on every join/filter column
#      EA_QUERY touches.
#   2. fetch_rows_by_ea() replaces "one EA_QUERY execution per EA" with a
#      handful of EA_QUERY executions, each covering a whole chunk of EAs
#      via "l.ea IN (...)" - so a 300-EA batch run does a few queries
#      instead of 300, and Python groups the combined result by EA.
# ----------------------------------------------------------------------------
_INDEX_STATEMENTS = [
    ("idx_level1_ea",            '"level-1"',        "ea"),
    ("idx_level1_caseid",        '"level-1"',         '"case-id"'),
    ("idx_general_items_l1id",   "general_items",     '"level-1-id"'),
    ("idx_quest_details_l1id",   "quest_details_rec", '"level-1-id"'),
    ("idx_hl_rec_l1id",          "hl_rec",            '"level-1-id"'),
    ("idx_business_details_l1id", "business_details", '"level-1-id"'),
    ("idx_contact_section_l1id", "contact_section",   '"level-1-id"'),
    ("idx_end_int_rec_l1id",     "end_int_rec",       '"level-1-id"'),
    ("idx_cases_deleted",        "cases",             "deleted"),
]


def indexes_already_built(conn):
    cur = conn.cursor()
    cur.execute("SELECT name FROM sqlite_master WHERE type='index' AND name='idx_level1_ea'")
    return cur.fetchone() is not None


def ensure_indexes(conn):
    """
    Best-effort. Each CREATE INDEX is wrapped individually so a read-only
    file, a locked file, or a schema that doesn't quite match (a column
    genuinely missing) never blocks extraction - it just falls back to the
    old, slower, un-indexed speed for that one column. Safe to call on
    every run: IF NOT EXISTS makes every call after the first a no-op.
    """
    cur = conn.cursor()
    built = []
    for name, table, col in _INDEX_STATEMENTS:
        try:
            cur.execute(f"CREATE INDEX IF NOT EXISTS {name} ON {table} ({col})")
            built.append(name)
        except sqlite3.Error:
            pass
    conn.commit()
    return built


def fetch_rows_by_ea(cur, ea_ints, chunk_size=400, cancelled=None):
    """
    Runs EA_QUERY_TEMPLATE with "l.ea IN (...)" once per chunk of EAs,
    instead of once per EA with "l.ea = ?" - see the module-level note
    above. `cancelled` (optional) is checked between chunks so a Cancel
    click on a very large batch still takes effect promptly.

    Returns (rows_by_ea, raw_headers): rows_by_ea maps int(ea) -> list of
    result rows for that EA; raw_headers is the column-name list from
    cur.description (same regardless of chunk, so taken from the first
    one), or [] if ea_ints was empty.
    """
    rows_by_ea = {}
    raw_headers = []
    for start in range(0, len(ea_ints), chunk_size):
        if cancelled and cancelled():
            break
        chunk = ea_ints[start:start + chunk_size]
        placeholders = ",".join("?" for _ in chunk)
        query = EA_QUERY_TEMPLATE.format(predicate=f"l.ea IN ({placeholders}) AND cs.deleted = 0")
        cur.execute(query, chunk)
        if not raw_headers:
            raw_headers = [d[0] for d in cur.description]
        for row in cur.fetchall():
            rows_by_ea.setdefault(row[0], []).append(row)
    return rows_by_ea, raw_headers


# ----------------------------------------------------------------------------
# HELPERS
# ----------------------------------------------------------------------------
def safe_name(text):
    """Make a string safe to use as a folder name."""
    return re.sub(r'[\\/:*?"<>|]+', "_", str(text)).strip() or "UNNAMED"


def safe_path(subfolder):
    """subfolder may be None, a string, or a tuple/list of folder levels."""
    if not subfolder:
        return ""
    if isinstance(subfolder, (list, tuple)):
        return os.path.join(*[safe_name(p) for p in subfolder])
    return safe_name(subfolder)


def normalise_ea(value):
    """Return a 9-character EA code string, or None if it isn't numeric."""
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None
    if text.endswith(".0"):
        text = text[:-2]
    if not text.isdigit():
        return None
    return text.zfill(9)


def write_ea_workbook(headers, rows, dest, sheet_title):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title[:31]

    for col_idx, label in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=label)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", wrap_text=True)

    for row_idx, row in enumerate(rows, start=2):
        for col_idx, value in enumerate(row, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)

    # Column widths, computed from the plain Python data rather than by
    # re-reading every openpyxl Cell object back out of the sheet via
    # ws.columns (which is what this used to do) - same result, but
    # without paying cell-object overhead for every cell a second time.
    col_widths = [len(str(h)) for h in headers]
    for row in rows:
        for idx, value in enumerate(row):
            length = len(str(value)) if value is not None else 0
            if length > col_widths[idx]:
                col_widths[idx] = length
    for idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = min(width + 2, 50)

    wb.save(dest)


def run_extraction(source, output_folder, eas, subfolder, log, progress, cancelled):
    """
    Core worker. `eas` is a list of 9-char EA strings.
    `subfolder` (or None) is an extra folder level under output_folder.
    Returns (created, missing, empty).
    """
    sub = safe_path(subfolder)
    base = os.path.join(output_folder, sub) if sub else output_folder
    os.makedirs(base, exist_ok=True)

    conn = sqlite3.connect(source)
    cur = conn.cursor()

    if not indexes_already_built(conn):
        log("  Optimizing source file for faster extraction (one-time, may take a moment)...")
    ensure_indexes(conn)

    cur.execute("SELECT DISTINCT substr(key, 1, 9) FROM cases WHERE deleted = 0")
    available = {row[0] for row in cur.fetchall() if row[0]}

    matched = [ea for ea in eas if ea in available]
    missing = [ea for ea in eas if ea not in available]

    if missing:
        log(f"  ! {len(missing)} EA(s) not in the source file:")
        for ea in missing:
            log(f"      - {ea}")

    log(f"  {len(matched)} EA(s) matched.")
    progress(0, len(matched))

    # One batched pass (a handful of "l.ea IN (...)" queries, chunked) that
    # fetches every matched EA's rows at once, instead of one EA_QUERY
    # execution - and one join/table-scan - per EA. See the module-level
    # PERFORMANCE note above fetch_rows_by_ea for why this is what actually
    # fixes slow extraction on a large source file.
    rows_by_ea, raw_headers = fetch_rows_by_ea(
        cur, [int(ea) for ea in matched], cancelled=cancelled) if matched else ({}, [])
    labeled_headers = [COLUMN_LABELS.get(c.lower(), c) for c in raw_headers]

    created, empty = [], []
    for i, ea in enumerate(matched, start=1):
        if cancelled():
            log("\n** Cancelled by user **")
            break

        rows = rows_by_ea.get(int(ea), [])
        if not rows:
            log(f"  ! No data rows for EA {ea}")
            empty.append(ea)
            progress(i, len(matched))
            continue

        ea_folder = os.path.join(base, ea)
        os.makedirs(ea_folder, exist_ok=True)
        dest = os.path.join(ea_folder, f"{ea}.xlsx")
        write_ea_workbook(labeled_headers, rows, dest, ea)

        created.append(ea)
        rel = os.path.join(sub, ea) if sub else ea
        log(f"  OK  {rel}/{ea}.xlsx  ({len(rows)} rows)")
        progress(i, len(matched))

    conn.close()
    return created, missing, empty


# ----------------------------------------------------------------------------
# MERGED MODE: one workbook per inkhundla
# ----------------------------------------------------------------------------
STATUS_OK = "OK"
STATUS_MISSING = "NOT IN SOURCE FILE"
STATUS_EMPTY = "NO DATA ROWS"

SUMMARY_HEADERS = ["EA", "ROWS", "STATUS"]


def safe_sheet_title(text):
    """Excel sheet names: max 31 chars, no []:*?/\\ and no leading/trailing apostrophe."""
    title = re.sub(r"[\[\]:*?/\\]+", "_", str(text)).strip().strip("'")
    return (title or "DATA")[:31]


def _header_row(ws, labels):
    cells = []
    for label in labels:
        cell = WriteOnlyCell(ws, value=label)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cells.append(cell)
    return cells


def write_inkhundla_workbook(headers, ea_results, dest, sheet_title, sources=None):
    """
    One workbook for a whole inkhundla.

    ea_results: [(ea, status, rows), ...] in EA order. Every EA from the
    lookup is listed, including ones with no data, so the summary sheet
    shows the gaps.

    sources (optional, main + second file tab): {ea: "main-file" / "second-file" / ...}. When
    given, the summary sheet gets a SOURCE column.

    Sheet 1 (<inkhundla name>): every data row from every EA under a single
             header row - the same columns as the per-EA files.
    Sheet 2 (EA Summary):       EA, number of rows, status[, source].

    Written in openpyxl write-only mode so memory stays flat even for a big
    urban inkhundla (tens of thousands of rows x ~100 columns).
    """
    wb = Workbook(write_only=True)

    # -- data sheet ------------------------------------------------------
    ws = wb.create_sheet(title=safe_sheet_title(sheet_title))

    col_widths = [len(str(h)) for h in headers]
    for _ea, _status, rows in ea_results:
        for row in rows:
            for idx, value in enumerate(row):
                length = len(str(value)) if value is not None else 0
                if length > col_widths[idx]:
                    col_widths[idx] = length
    # write-only sheets need widths / panes set before the first row
    for idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = min(width + 2, 50)
    ws.freeze_panes = "A2"

    ws.append(_header_row(ws, headers))
    total_rows = 0
    for _ea, _status, rows in ea_results:
        for row in rows:
            ws.append(row)
            total_rows += 1
    if headers and total_rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{total_rows + 1}"

    # -- summary sheet ---------------------------------------------------
    ss = wb.create_sheet(title="EA Summary")
    for letter, width in (("A", 14), ("B", 10), ("C", 24), ("D", 30)):
        ss.column_dimensions[letter].width = width
    ss.freeze_panes = "A2"
    ss.append(_header_row(ss, SUMMARY_HEADERS + (["SOURCE"] if sources is not None else [])))
    with_data = 0
    for ea, status, rows in ea_results:
        line = [int(ea), len(rows), status]
        if sources is not None:
            line.append(sources.get(ea, ""))
        ss.append(line)
        if status == STATUS_OK:
            with_data += 1
    ss.append([])
    bold = Font(bold=True)
    total_cells = []
    totals = ["TOTAL", total_rows, f"{with_data} of {len(ea_results)} EAs have data"]
    if sources is not None:
        tally = {}
        for src in sources.values():
            if src:
                tally[src] = tally.get(src, 0) + 1
        totals.append(", ".join(f"{n} {src}" for src, n in sorted(tally.items())))
    for value in totals:
        cell = WriteOnlyCell(ss, value=value)
        cell.font = bold
        total_cells.append(cell)
    ss.append(total_cells)

    wb.save(dest)
    return total_rows, with_data


def _log_ea_list(log, title, eas, per_line=8):
    log(f"  ! {len(eas)} EA(s) {title}:")
    for start in range(0, len(eas), per_line):
        log("      " + "  ".join(eas[start:start + per_line]))


def run_merged_extraction(source, output_folder, inkhundlas, with_region,
                          log, progress, cancelled):
    """
    Merged-mode worker. `inkhundlas` is [(region, inkhundla, [ea, ...]), ...].
    Writes <output folder>/[<Region>/]<Inkhundla>.xlsx - one file per
    inkhundla - and returns (files_written, missing_eas, empty_eas).

    An inkhundla with no data rows at all gets no file (it is logged).
    A file that can't be saved (usually because it is open in Excel) is
    logged and skipped, and the rest of the run carries on.
    """
    os.makedirs(output_folder, exist_ok=True)
    conn = sqlite3.connect(source)
    written, all_missing, all_empty = [], [], []
    try:
        cur = conn.cursor()
        if not indexes_already_built(conn):
            log("Optimizing source file for faster extraction (one-time, may take a moment)...")
        ensure_indexes(conn)

        cur.execute("SELECT DISTINCT substr(key, 1, 9) FROM cases WHERE deleted = 0")
        available = {row[0] for row in cur.fetchall() if row[0]}

        progress(0, len(inkhundlas))
        for i, (region, ink, eas) in enumerate(inkhundlas, start=1):
            if cancelled():
                log("\n** Cancelled by user **")
                break

            log(f"\n=== {region} / {ink}: {len(eas)} EA(s) in lookup ===")
            matched = [ea for ea in eas if ea in available]
            missing = [ea for ea in eas if ea not in available]

            rows_by_ea, raw_headers = fetch_rows_by_ea(
                cur, [int(ea) for ea in matched], cancelled=cancelled) if matched else ({}, [])
            if cancelled():
                # a cancel mid-fetch leaves a partial result - don't save it
                log("\n** Cancelled by user **")
                break

            missing_set = set(missing)
            ea_results, empty = [], []
            for ea in eas:
                if ea in missing_set:
                    ea_results.append((ea, STATUS_MISSING, []))
                    continue
                rows = rows_by_ea.get(int(ea), [])
                if rows:
                    ea_results.append((ea, STATUS_OK, rows))
                else:
                    ea_results.append((ea, STATUS_EMPTY, []))
                    empty.append(ea)

            all_missing += missing
            all_empty += empty
            if missing:
                _log_ea_list(log, "not in the source file", missing)
            if empty:
                _log_ea_list(log, "with no data rows", empty)

            if not any(status == STATUS_OK for _ea, status, _rows in ea_results):
                log("  ! No data for any EA in this inkhundla - no file written.")
                progress(i, len(inkhundlas))
                continue

            folder = os.path.join(output_folder, safe_name(region)) if with_region else output_folder
            os.makedirs(folder, exist_ok=True)
            filename = f"{safe_name(ink)}.xlsx"
            dest = os.path.join(folder, filename)
            rel = os.path.join(safe_name(region), filename) if with_region else filename

            labeled_headers = [COLUMN_LABELS.get(c.lower(), c) for c in raw_headers]
            try:
                total_rows, with_data = write_inkhundla_workbook(
                    labeled_headers, ea_results, dest, ink)
            except PermissionError:
                log(f"  !! Could not save {rel} - is it open in Excel? Close it and run again.")
                progress(i, len(inkhundlas))
                continue

            written.append(dest)
            log(f"  OK  {rel}  ({with_data} of {len(eas)} EAs, {total_rows} rows)")
            progress(i, len(inkhundlas))
    finally:
        conn.close()
    return written, all_missing, all_empty


# ----------------------------------------------------------------------------
# main + second file MODE: two source files
#
# The main server and a second server each export
# their own .csdb with the same dictionary. What happens to an EA that has
# data in BOTH files depends on the rule picked in the GUI:
#
#   COMBINE (default) - household by household. Every second-file household is
#       used. A main-file household is dropped only when the second file has the
#       SAME household - same case ID, or same EA + homestead number +
#       household number + name (name compared in capitals, spaces tidied).
#       Every other main-file household is kept. Used when main-file listers and second-file
#       enumerators each listed part of the same EA.
#   REPLACE - whole EA. If the second file has the EA, every main-file household
#       in it is dropped (the old behaviour).
#
# Either way: EAs only in the second file are added, EAs only in the main file are used as they
# are, and a main-file case whose case ID the second file has under ANOTHER EA is
# dropped (so it isn't counted twice). Deleted cases are never extracted.
#
# In a combined EA, a main-file household and a second-file household that share a
# homestead + household number (but not the name), or share a name (but
# not the numbers), are listed on a "Check possible duplicates" sheet - the
# two teams may have listed the same household, or used the same numbers.
# ----------------------------------------------------------------------------
EA_RULE_COMBINE = "combine"
EA_RULE_REPLACE = "replace"

SRC_PHC = "PHC"
SRC_AGRIC = "AGRIC"
SRC_AGRIC_REPLACED = "AGRIC (replaced PHC)"
SRC_COMBINED = "PHC + AGRIC"
STATUS_MISSING_BOTH = "NOT IN EITHER FILE"
STATUS_NOT_SAVED = "NOT SAVED - FILE OPEN IN EXCEL?"
STATUS_MOVED = "ALL CASES ARE UNDER ANOTHER EA IN AGRIC"

DATA_SOURCE_HEADER = "DATA SOURCE"
SOURCE_REPORT_NAME = "_SOURCE_REPORT_PHC_AGRIC.xlsx"
SOURCE_REPORT_HEADERS = ["REGION", "INKHUNDLA", "EA", "SOURCE USED",
                         "PHC ROWS", "AGRIC ROWS", "PHC ROWS DROPPED",
                         "ROWS WRITTEN", "POSSIBLE DUPLICATES", "STATUS"]

DUP_SAME_NUMBER = "Same homestead + household number, different name"
DUP_SAME_NAME = "Same name, different homestead / household number"
DUP_HEADERS = ["REGION", "INKHUNDLA", "EA", "WHAT TO CHECK",
               "PHC HOMESTEAD", "PHC HOUSEHOLD", "PHC NAME / OWNER",
               "AGRIC HOMESTEAD", "AGRIC HOUSEHOLD", "AGRIC NAME / OWNER"]

COUNT_QUERY_TEMPLATE = """
    SELECT l.ea, COUNT(*)
    FROM "level-1" l
    JOIN cases cs ON cs.id = l."case-id"
    WHERE cs.deleted = 0 AND l.ea IN ({placeholders})
    GROUP BY l.ea
"""

# EA_QUERY with the case ID and case key in front, so households can be
# matched between the two files. The two extra columns are stripped off
# before anything is written.
EA_QUERY_IDS_TEMPLATE = EA_QUERY_TEMPLATE.replace(
    "SELECT\n", "SELECT\n        cs.id AS _case_id, cs.key AS _case_key,\n", 1)


def _tidy_name(text):
    return " ".join(str(text or "").upper().split())


def household_key(key):
    """
    CSPro case key = EA (9) + homestead no. (4) + household no. (3) + name (60).
    Two cases with the same household_key are taken to be the same household.
    """
    if key is None:
        return None
    key = str(key)
    return key[:16] + "|" + _tidy_name(key[16:])


def split_key(key):
    """(homestead, household, name) from a case key, numbers as int where possible."""
    key = str(key or "")
    hs, hh = key[9:13].strip(), key[13:16].strip()
    return (int(hs) if hs.isdigit() else hs, int(hh) if hh.isdigit() else hh,
            key[16:].strip())


def find_possible_duplicates(phc_keys, agric_keys):
    """
    phc_keys: case keys of the main-file households KEPT in one EA.
    agric_keys: case keys of the second-file households in the same EA.
    Returns [(reason, phc_key, agric_key), ...].
    """
    by_number, by_name = {}, {}
    for k in agric_keys:
        by_number.setdefault(k[9:16], []).append(k)
        name = _tidy_name(k[16:])
        if name:
            by_name.setdefault(name, []).append(k)
    found = []
    for k in phc_keys:
        for a in by_number.get(k[9:16], []):
            found.append((DUP_SAME_NUMBER, k, a))
        name = _tidy_name(k[16:])
        for a in by_name.get(name, []) if name else []:
            if a[9:16] != k[9:16]:
                found.append((DUP_SAME_NAME, k, a))
    return found


def dup_record(region, ink, ea, reason, phc_key, agric_key):
    return (region, ink, int(ea) if str(ea).isdigit() else ea, reason,
            *split_key(phc_key), *split_key(agric_key))


class SourceFileError(Exception):
    """A source file that can't be used - shown to the user as-is, no traceback."""


def open_checked_source(path, label, log):
    """
    Open a .csdb and prove it has every table/column EA_QUERY needs, before
    any work starts - so a wrong file (or a second-file server on an older
    dictionary) fails up front with a clear message instead of halfway
    through. Returns (conn, raw_headers).
    """
    conn = sqlite3.connect(path)
    try:
        cur = conn.execute(EA_QUERY_TEMPLATE.format(predicate="0"))
        cur.fetchall()
        raw_headers = [d[0] for d in cur.description]
    except sqlite3.DatabaseError as exc:
        conn.close()
        raise SourceFileError(
            f"The {label} file can't be used as a PHC listing CSDB:\n{path}\n\n"
            f"SQLite says: {exc}\n\n"
            f"Check that you picked the right file, and that the {label} server "
            f"uses the same CSPro dictionary as the PHC one.")
    if not indexes_already_built(conn):
        log(f"Optimizing the {label} file for faster extraction (one-time, may take a moment)...")
    ensure_indexes(conn)
    return conn, raw_headers


def available_eas(conn):
    """EA codes (9-char strings) that have at least one non-deleted case."""
    cur = conn.execute("SELECT DISTINCT substr(key, 1, 9) FROM cases WHERE deleted = 0")
    return {row[0] for row in cur.fetchall() if row[0]}


def agric_case_ids(conn):
    """Every case ID (deleted or not) in the second-file EAs that have live cases."""
    cur = conn.execute(
        "SELECT id FROM cases WHERE substr(key, 1, 9) IN "
        "(SELECT DISTINCT substr(key, 1, 9) FROM cases WHERE deleted = 0)")
    return {row[0] for row in cur.fetchall()}


def count_rows_by_ea(cur, ea_ints, chunk_size=400):
    """
    {ea: number of rows EA_QUERY would return}. Cheap - lets us decide which
    file each EA comes from without pulling every row out of both files.
    """
    counts = {}
    for start in range(0, len(ea_ints), chunk_size):
        chunk = ea_ints[start:start + chunk_size]
        placeholders = ",".join("?" for _ in chunk)
        cur.execute(COUNT_QUERY_TEMPLATE.format(placeholders=placeholders), chunk)
        for ea, n in cur.fetchall():
            counts[ea] = n
    return counts


def fetch_cases_by_ea(cur, ea_ints, chunk_size=400, cancelled=None):
    """
    Like fetch_rows_by_ea, but returns {ea: [(case id, case key, row), ...]}
    where row has exactly the EA_QUERY columns.
    """
    cases_by_ea = {}
    for start in range(0, len(ea_ints), chunk_size):
        if cancelled and cancelled():
            break
        chunk = ea_ints[start:start + chunk_size]
        placeholders = ",".join("?" for _ in chunk)
        cur.execute(EA_QUERY_IDS_TEMPLATE.format(
            predicate=f"l.ea IN ({placeholders}) AND cs.deleted = 0"), chunk)
        for row in cur.fetchall():
            cases_by_ea.setdefault(row[2], []).append((row[0], row[1], row[2:]))
    return cases_by_ea


def _household_order(row):
    """Sort rows by homestead number, then household number."""
    def num(v):
        try:
            return (0, int(v))
        except (TypeError, ValueError):
            return (1, str(v or ""))
    return (num(row[1]), num(row[2]))


def combine_ea(p_count, a_count, phc_list, agric_list, agric_ids):
    """
    Decide which households of ONE EA are used, given both files' cases.

    phc_list / agric_list: [(case id, case key, row), ...] for the EA.
    agric_ids: every second-file case ID (a main-file case with one of these is dropped).

    Returns (source, rows, phc_dropped, possible_duplicates):
      source  - SRC_PHC / SRC_AGRIC / SRC_AGRIC_REPLACED / SRC_COMBINED, or None
      rows    - data rows, each with DATA SOURCE (main-file / second-file) added at the end
      phc_dropped - main-file rows left out because the second file has the same household
      possible_duplicates - [(reason, phc_key, agric_key), ...] (combined EAs only)
    """
    a_keys = {household_key(k) for _cid, k, _row in agric_list}
    kept = [(cid, k, row) for cid, k, row in phc_list
            if not (cid in agric_ids or (agric_list and household_key(k) in a_keys))]
    if a_count and kept:
        source = SRC_COMBINED
    elif a_count and p_count:
        source = SRC_AGRIC_REPLACED
    elif a_count:
        source = SRC_AGRIC
    elif kept:
        source = SRC_PHC
    else:
        source = None
    rows = [tuple(row) + (SRC_PHC,) for _c, _k, row in kept] + \
           [tuple(row) + (SRC_AGRIC,) for _c, _k, row in agric_list]
    found = []
    if source == SRC_COMBINED:
        rows.sort(key=_household_order)
        found = find_possible_duplicates([k for _c, k, _r in kept],
                                         [k for _c, k, _r in agric_list])
    return source, rows, p_count - len(kept), found


def write_source_report(records, dest, dup_records=()):
    """One row per EA processed (where its data came from), plus the duplicates to check."""
    wb = Workbook(write_only=True)
    ws = wb.create_sheet(title="Source per EA")
    for letter, width in zip("ABCDEFGHIJ", (12, 22, 12, 22, 11, 12, 14, 14, 14, 34)):
        ws.column_dimensions[letter].width = width
    ws.freeze_panes = "A2"
    ws.append(_header_row(ws, SOURCE_REPORT_HEADERS))
    for rec in records:
        ws.append(list(rec))
    if records:
        ws.auto_filter.ref = f"A1:J{len(records) + 1}"
    _write_dup_sheet(wb, dup_records)
    wb.save(dest)


def _write_dup_sheet(wb, dup_records, headers=None):
    ds = wb.create_sheet(title="Check possible duplicates")
    for letter, width in zip("ABCDEFGHIJ", (12, 22, 12, 46, 11, 11, 32, 11, 11, 32)):
        ds.column_dimensions[letter].width = width
    ds.freeze_panes = "A2"
    ds.append(_header_row(ds, headers or DUP_HEADERS))
    for rec in dup_records:
        ds.append(list(rec))
    if dup_records:
        ds.auto_filter.ref = f"A1:J{len(dup_records) + 1}"
    else:
        ds.append(["None found."])


def run_combined_extraction(phc_source, agric_source, output_folder, inkhundlas,
                            merged, with_region, log, progress, cancelled,
                            ea_rule=EA_RULE_COMBINE):
    """
    main + second file worker. `inkhundlas` is [(region, inkhundla, [ea, ...]), ...].

    merged=False -> <output>/[<Region>/]<Inkhundla>/<EA>/<EA>.xlsx  (one file per EA)
    merged=True  -> <output>/[<Region>/]<Inkhundla>.xlsx            (one file per inkhundla)
    ea_rule      -> EA_RULE_COMBINE or EA_RULE_REPLACE (see the note above)

    Every data row gets a last column, DATA SOURCE (main-file / second-file).
    Always also writes <output>/_SOURCE_REPORT_PHC_AGRIC.xlsx.
    Returns a dict of counts for the end-of-run message.
    """
    combine = ea_rule != EA_RULE_REPLACE
    os.makedirs(output_folder, exist_ok=True)
    result = {"written": 0, "from_phc": 0, "from_agric": 0, "replaced": 0, "combined": 0,
              "phc_dropped": 0, "duplicates": 0, "moved": 0,
              "missing": 0, "empty": 0, "not_saved": 0, "cancelled": False,
              "report": None}
    records, dup_records = [], []

    phc_conn, phc_headers = open_checked_source(phc_source, "PHC", log)
    try:
        agric_conn, agric_headers = open_checked_source(agric_source, "AGRIC", log)
    except SourceFileError:
        phc_conn.close()
        raise

    try:
        if phc_headers != agric_headers:
            # same SQL on both, so this can only differ if SQLite renamed a column
            raise SourceFileError("The PHC and AGRIC files returned different columns - "
                                  "they don't seem to share a dictionary.")
        labeled_headers = [COLUMN_LABELS.get(c.lower(), c) for c in phc_headers]
        labeled_headers.append(DATA_SOURCE_HEADER)
        phc_cur, agric_cur = phc_conn.cursor(), agric_conn.cursor()

        phc_avail = available_eas(phc_conn)
        agric_avail = available_eas(agric_conn)
        agric_ids = agric_case_ids(agric_conn)
        log(f"PHC file:   {len(phc_avail)} EA(s) with cases.")
        log(f"AGRIC file: {len(agric_avail)} EA(s) with cases.")
        log("EA in both files: " + (
            "COMBINE household by household - PHC households the AGRIC file doesn't have "
            "are kept." if combine else
            "REPLACE the whole EA - every PHC household in it is dropped."))

        # second-file EAs the user didn't tick - easy to miss, so say so up front
        selected = {ea for _r, _i, eas in inkhundlas for ea in eas}
        outside = {}
        not_in_lookup = []
        for ea in sorted(agric_avail - selected):
            hit = EA_INDEX.get(ea)
            if hit:
                outside.setdefault((hit[0], hit[1]), []).append(ea)
            else:
                not_in_lookup.append(ea)
        if outside:
            log(f"\nNOTE: the AGRIC file also has EAs in {len(outside)} inkhundla you did NOT tick "
                f"(not extracted this run):")
            for (region, ink), eas in sorted(outside.items()):
                log(f"      {region} / {ink}: {len(eas)} EA(s)")
        if not_in_lookup:
            log(f"\nNOTE: {len(not_in_lookup)} AGRIC EA(s) are not in the built-in lookup, "
                f"so they have no inkhundla folder and are skipped:")
            for start in range(0, len(not_in_lookup), 8):
                log("      " + "  ".join(not_in_lookup[start:start + 8]))

        total_eas = sum(len(eas) for _r, _i, eas in inkhundlas)
        done = 0
        progress(0, total_eas)

        for region, ink, eas in inkhundlas:
            if cancelled():
                result["cancelled"] = True
                break
            log(f"\n=== {region} / {ink}: {len(eas)} EA(s) in lookup ===")

            ea_ints = [int(ea) for ea in eas]
            phc_counts = count_rows_by_ea(phc_cur, ea_ints)
            agric_counts = count_rows_by_ea(agric_cur, ea_ints)

            # main-file rows are only needed where they can be used
            need_agric = [int(ea) for ea in eas if agric_counts.get(int(ea))]
            need_phc = [int(ea) for ea in eas if phc_counts.get(int(ea))
                        and (combine or not agric_counts.get(int(ea)))]
            agric_cases = fetch_cases_by_ea(agric_cur, need_agric, cancelled=cancelled) \
                if need_agric else {}
            phc_cases = fetch_cases_by_ea(phc_cur, need_phc, cancelled=cancelled) \
                if need_phc else {}
            if cancelled():
                # a cancel mid-fetch leaves partial rows - don't write them
                result["cancelled"] = True
                break

            # -- decide, EA by EA, which households are used ---------------
            plan, ea_rows, statuses, dropped, dups_here = {}, {}, {}, {}, {}
            for ea in eas:
                p, a = phc_counts.get(int(ea), 0), agric_counts.get(int(ea), 0)
                plan[ea], rows, dropped[ea], found = combine_ea(
                    p, a, phc_cases.get(int(ea), []), agric_cases.get(int(ea), []), agric_ids)
                if plan[ea] == SRC_COMBINED:
                    dups_here[ea] = len(found)
                    dup_records.extend(dup_record(region, ink, ea, *f) for f in found)
                ea_rows[ea] = rows

                if plan[ea] is None:
                    if p:
                        statuses[ea] = STATUS_MOVED
                    elif ea not in phc_avail and ea not in agric_avail:
                        statuses[ea] = STATUS_MISSING_BOTH
                    else:
                        statuses[ea] = STATUS_EMPTY
                else:
                    statuses[ea] = STATUS_OK if rows else STATUS_EMPTY

            # -- log what came from where ---------------------------------
            by_src = {s: [ea for ea in eas if plan[ea] == s]
                      for s in (SRC_PHC, SRC_AGRIC, SRC_AGRIC_REPLACED, SRC_COMBINED)}
            none = [ea for ea in eas if plan[ea] is None]
            log(f"  {len(by_src[SRC_PHC])} from PHC,  {len(by_src[SRC_AGRIC])} only in AGRIC,  "
                f"{len(by_src[SRC_COMBINED])} combined,  "
                f"{len(by_src[SRC_AGRIC_REPLACED])} replaced by AGRIC,  "
                f"{len(none)} with no data")
            for ea in by_src[SRC_COMBINED]:
                p, a = phc_counts[int(ea)], agric_counts[int(ea)]
                kept_n = p - dropped[ea]
                same = f", {dropped[ea]} PHC replaced by the same household in AGRIC" \
                    if dropped[ea] else ""
                flag = f"   <-- {dups_here[ea]} possible duplicate(s), check!" \
                    if dups_here.get(ea) else ""
                log(f"  ++ {ea}  PHC {kept_n} kept + AGRIC {a} = {kept_n + a} rows{same}{flag}")
            for ea in by_src[SRC_AGRIC_REPLACED]:
                p, a = phc_counts[int(ea)], agric_counts[int(ea)]
                why = "" if not combine else "  (every PHC household is also in AGRIC)"
                flag = "   <-- AGRIC has FEWER rows than PHC, check!" if a < p else ""
                log(f"  << {ea}  AGRIC {a} rows replaces PHC {p} rows{why}{flag}")
            if by_src[SRC_AGRIC]:
                _log_ea_list(log, "only in AGRIC (added)", by_src[SRC_AGRIC])
            moved_list = [ea for ea in by_src[SRC_PHC] if dropped[ea]]
            for ea in moved_list:
                log(f"  !! {ea}  {dropped[ea]} PHC row(s) left out: AGRIC has the same case "
                    f"ID under another EA")
            for status, title in ((STATUS_MISSING_BOTH, "not in either file"),
                                  (STATUS_EMPTY, "with cases but no data rows"),
                                  (STATUS_MOVED, "whose PHC cases are all under another EA "
                                                 "in AGRIC")):
                listed = [ea for ea in none if statuses[ea] == status]
                if listed:
                    _log_ea_list(log, title, listed)

            parts = (region, ink) if with_region else (ink,)
            processed = list(eas)      # trimmed below if a cancel lands mid-inkhundla

            # -- write ----------------------------------------------------
            if merged:
                if not any(statuses[ea] == STATUS_OK for ea in eas):
                    log("  ! No data for any EA in this inkhundla - no file written.")
                else:
                    folder = os.path.join(output_folder, *[safe_name(p) for p in parts[:-1]])
                    os.makedirs(folder, exist_ok=True)
                    filename = f"{safe_name(ink)}.xlsx"
                    rel = os.path.join(*[safe_name(p) for p in parts[:-1]], filename)
                    ea_results = [(ea, statuses[ea], ea_rows[ea]) for ea in eas]
                    sources = {ea: (plan[ea] or "") for ea in eas}
                    try:
                        total_rows, with_data = write_inkhundla_workbook(
                            labeled_headers, ea_results, os.path.join(folder, filename),
                            ink, sources=sources)
                        result["written"] += 1
                        log(f"  OK  {rel}  ({with_data} of {len(eas)} EAs, {total_rows} rows)")
                    except PermissionError:
                        log(f"  !! Could not save {rel} - is it open in Excel? "
                            f"Close it and run again.")
                        result["not_saved"] += 1
                        for ea in eas:
                            if statuses[ea] == STATUS_OK:
                                statuses[ea] = STATUS_NOT_SAVED
                done += len(eas)
                progress(done, total_eas)
            else:
                base = os.path.join(output_folder, safe_path(parts))
                for idx, ea in enumerate(eas):
                    if cancelled():
                        result["cancelled"] = True
                        processed = eas[:idx]
                        break
                    rows = ea_rows[ea]
                    if rows:
                        ea_folder = os.path.join(base, ea)
                        os.makedirs(ea_folder, exist_ok=True)
                        rel = os.path.join(safe_path(parts), ea, f"{ea}.xlsx")
                        try:
                            write_ea_workbook(labeled_headers, rows,
                                              os.path.join(ea_folder, f"{ea}.xlsx"), ea)
                            result["written"] += 1
                            log(f"  OK  {rel}  ({len(rows)} rows, {plan[ea]})")
                        except PermissionError:
                            log(f"  !! Could not save {rel} - is it open in Excel?")
                            result["not_saved"] += 1
                            statuses[ea] = STATUS_NOT_SAVED
                    done += 1
                    progress(done, total_eas)

            # -- tally + report rows --------------------------------------
            for ea in processed:
                src = plan[ea]
                if src == SRC_PHC:
                    result["from_phc"] += 1
                elif src == SRC_COMBINED:
                    result["combined"] += 1
                elif src in (SRC_AGRIC, SRC_AGRIC_REPLACED):
                    result["from_agric"] += 1
                    if src == SRC_AGRIC_REPLACED:
                        result["replaced"] += 1
                elif statuses[ea] == STATUS_MISSING_BOTH:
                    result["missing"] += 1
                elif statuses[ea] == STATUS_MOVED:
                    result["moved"] += 1
                else:
                    result["empty"] += 1
                if src in (SRC_COMBINED, SRC_AGRIC_REPLACED):
                    result["phc_dropped"] += dropped[ea]
                result["duplicates"] += dups_here.get(ea, 0)
                records.append((region, ink, int(ea), src or "",
                                phc_counts.get(int(ea), 0), agric_counts.get(int(ea), 0),
                                dropped[ea],
                                len(ea_rows[ea]) if statuses[ea] == STATUS_OK else 0,
                                dups_here.get(ea, 0), statuses[ea]))
            if result["cancelled"]:
                break

        if result["cancelled"]:
            log("\n** Cancelled by user **")

        if records:
            report = os.path.join(output_folder, SOURCE_REPORT_NAME)
            try:
                write_source_report(records, report, dup_records)
                result["report"] = report
                log(f"\nSource report: {SOURCE_REPORT_NAME}  ({len(records)} EAs listed, "
                    f"{len(dup_records)} possible duplicate(s) to check)")
            except PermissionError:
                log(f"\n!! Could not save {SOURCE_REPORT_NAME} - is it open in Excel?")
    finally:
        phc_conn.close()
        agric_conn.close()
    return result


# ----------------------------------------------------------------------------
# REGION MODE: one Excel file for a whole region
#
# <output folder>/<Region>_ALL_EAs.xlsx holds every household in the region
# on one data sheet (same columns as the other tabs, in inkhundla -> EA
# order), plus:
#   "Inkhundla Summary" - per inkhundla: EAs in the lookup, EAs with data, rows
#   "EA Summary"        - every EA: inkhundla, rows, status (and source)
# EAs found in the data whose code starts with the region's digit but that
# are not in the built-in lookup are included too, under NOT IN LOOKUP, so
# nothing in the region is left out.
#
# Optionally the second file is added, using the same COMBINE / REPLACE rule
# as the two-file tab; every row then gets a DATA SOURCE column and the
# file gets a "Check possible duplicates" sheet.
#
# Rows are streamed (write-only workbook), so a whole region does not have
# to fit in memory. A sheet holds at most 1,048,576 rows; if a region ever
# has more, the data continues on "<Region> (2)".
# ----------------------------------------------------------------------------
REGION_FILE_SUFFIX = "_ALL_EAs.xlsx"
NOT_IN_LOOKUP_LABEL = "NOT IN LOOKUP"
STATUS_NOT_IN_LOOKUP = "OK - EA NOT IN LOOKUP"
EXCEL_MAX_DATA_ROWS = 1048575          # + 1 header row = Excel's sheet limit
REGION_CHUNK = 150                     # EAs fetched per step


def region_ea_plan(region, available_sets):
    """
    [(inkhundla, ea), ...] for the whole region: every lookup EA in lookup
    order, then any EA found in the data files that starts with the region's
    code but isn't in the lookup.
    """
    code = str(REGION_CODES[region])
    plan = [(ink, ea) for ink, (_code, eas) in LOOKUP[region].items() for ea in eas]
    extra = sorted({ea for found in available_sets for ea in found
                    if ea.startswith(code) and ea not in EA_INDEX})
    plan += [(NOT_IN_LOOKUP_LABEL, ea) for ea in extra]
    return plan, extra


class _RegionDataSheets:
    """Writes data rows, starting a new sheet when Excel's row limit is reached."""

    def __init__(self, wb, title, headers, widths):
        self.wb, self.title, self.headers, self.widths = wb, title, headers, widths
        self.sheets = 0
        self.ws = None
        self.in_sheet = 0
        self.total = 0

    def _new_sheet(self):
        if self.ws is not None and self.in_sheet:
            self.ws.auto_filter.ref = f"A1:{get_column_letter(len(self.headers))}{self.in_sheet + 1}"
        self.sheets += 1
        name = self.title if self.sheets == 1 else f"{self.title[:26]} ({self.sheets})"
        self.ws = self.wb.create_sheet(title=safe_sheet_title(name))
        for idx, width in enumerate(self.widths, start=1):
            self.ws.column_dimensions[get_column_letter(idx)].width = width
        self.ws.freeze_panes = "A2"
        self.ws.append(_header_row(self.ws, self.headers))
        self.in_sheet = 0

    def append(self, row):
        if self.ws is None or self.in_sheet >= EXCEL_MAX_DATA_ROWS:
            self._new_sheet()
        self.ws.append(row)
        self.in_sheet += 1
        self.total += 1

    def close(self):
        if self.ws is not None and self.in_sheet:
            self.ws.auto_filter.ref = f"A1:{get_column_letter(len(self.headers))}{self.in_sheet + 1}"


def _widths_from(headers, rows):
    widths = [min(len(str(h)), 30) for h in headers]
    for row in rows[:2000]:
        for idx, value in enumerate(row):
            length = len(str(value)) if value is not None else 0
            if length > widths[idx]:
                widths[idx] = length
    return [min(w + 2, 50) for w in widths]


def _add_region_summaries(wb, ink_stats, ea_headers, ea_lines, total_rows):
    """'Inkhundla Summary' and 'EA Summary' sheets of a region workbook."""
    ks = wb.create_sheet(title="Inkhundla Summary")
    for letter, width in zip("ABCD", (24, 16, 16, 12)):
        ks.column_dimensions[letter].width = width
    ks.freeze_panes = "A2"
    ks.append(_header_row(ks, ["INKHUNDLA", "EAs LISTED", "EAs WITH DATA", "ROWS"]))
    for ink, (n_eas, n_data, n_rows) in ink_stats.items():
        ks.append([ink, n_eas, n_data, n_rows])
    ks.append([])
    bold_cells = []
    for value in ("TOTAL", sum(v[0] for v in ink_stats.values()),
                  sum(v[1] for v in ink_stats.values()), total_rows):
        cell = WriteOnlyCell(ks, value=value)
        cell.font = Font(bold=True)
        bold_cells.append(cell)
    ks.append(bold_cells)

    es = wb.create_sheet(title="EA Summary")
    for letter, width in zip("ABCDEF", (24, 12, 10, 26, 22, 12)):
        es.column_dimensions[letter].width = width
    es.freeze_panes = "A2"
    es.append(_header_row(es, ea_headers))
    for line in ea_lines:
        es.append(line)
    es.auto_filter.ref = f"A1:{get_column_letter(len(ea_headers))}{len(ea_lines) + 1}"


def run_region_extraction(source, output_folder, regions, log, progress, cancelled,
                          agric_source=None, ea_rule=EA_RULE_COMBINE):
    """
    Region worker: one workbook per region in `regions` (names as in LOOKUP).
    With `agric_source`, `source` is the main file and the second file is
    combined in (see the main + second file note above for the rules).
    Returns a dict of counts for the end-of-run message.
    """
    os.makedirs(output_folder, exist_ok=True)
    with_agric = bool(agric_source)
    combine = ea_rule != EA_RULE_REPLACE
    result = {"written": [], "rows": 0, "eas_with_data": 0, "eas_no_data": 0,
              "not_in_lookup": 0, "duplicates": 0, "not_saved": 0, "cancelled": False}

    conn, raw_headers = open_checked_source(source, "PHC" if with_agric else "source", log)
    aconn = None
    try:
        if with_agric:
            aconn, a_headers = open_checked_source(agric_source, "AGRIC", log)
            if a_headers != raw_headers:
                raise SourceFileError("The PHC and AGRIC files returned different columns - "
                                      "they don't seem to share a dictionary.")
        headers = [COLUMN_LABELS.get(c.lower(), c) for c in raw_headers]
        if with_agric:
            headers.append(DATA_SOURCE_HEADER)
        cur = conn.cursor()
        acur = aconn.cursor() if aconn else None

        avail = available_eas(conn)
        a_avail = available_eas(aconn) if aconn else set()
        agric_ids = agric_case_ids(aconn) if aconn else set()
        if with_agric:
            log("EA in both files: " + (
                "COMBINE household by household." if combine else "REPLACE the whole EA."))

        plans = {r: region_ea_plan(r, (avail, a_avail)) for r in regions}
        total = sum(len(plan) for plan, _x in plans.values())
        done = 0
        progress(0, total)

        for region in regions:
            if cancelled():
                result["cancelled"] = True
                break
            plan, extra = plans[region]
            log(f"\n=== {region}: {len(plan) - len(extra)} EA(s) in lookup"
                + (f" + {len(extra)} found in the data but not in the lookup" if extra else "")
                + " ===")

            wb = Workbook(write_only=True)
            data = None
            ea_lines, dup_records = [], []
            ink_stats = {}                       # ink -> [EAs, EAs with data, rows]

            for start in range(0, len(plan), REGION_CHUNK):
                if cancelled():
                    result["cancelled"] = True
                    break
                chunk = plan[start:start + REGION_CHUNK]
                ints = [int(ea) for _ink, ea in chunk]
                if with_agric:
                    p_counts = count_rows_by_ea(cur, ints)
                    a_counts = count_rows_by_ea(acur, ints)
                    need_a = [i for i in ints if a_counts.get(i)]
                    need_p = [i for i in ints if p_counts.get(i)
                              and (combine or not a_counts.get(i))]
                    a_cases = fetch_cases_by_ea(acur, need_a, cancelled=cancelled) if need_a else {}
                    p_cases = fetch_cases_by_ea(cur, need_p, cancelled=cancelled) if need_p else {}
                else:
                    wanted = [int(ea) for _ink, ea in chunk if ea in avail]
                    rows_by_ea = fetch_rows_by_ea(cur, wanted, cancelled=cancelled)[0] \
                        if wanted else {}
                if cancelled():
                    result["cancelled"] = True
                    break

                for ink, ea in chunk:
                    src, n_dups = "", 0
                    if with_agric:
                        src, rows, _dropped, found = combine_ea(
                            p_counts.get(int(ea), 0), a_counts.get(int(ea), 0),
                            p_cases.get(int(ea), []), a_cases.get(int(ea), []), agric_ids)
                        src = src or ""
                        n_dups = len(found)
                        dup_records.extend(dup_record(region, ink, ea, *f) for f in found)
                    else:
                        rows = rows_by_ea.get(int(ea), [])

                    in_any = ea in avail or ea in a_avail
                    if rows:
                        status = STATUS_NOT_IN_LOOKUP if ink == NOT_IN_LOOKUP_LABEL else STATUS_OK
                    elif not in_any:
                        status = STATUS_MISSING_BOTH if with_agric else STATUS_MISSING
                    else:
                        status = STATUS_EMPTY

                    if rows and data is None:
                        data = _RegionDataSheets(wb, region, headers, _widths_from(headers, rows))
                    for row in rows:
                        data.append(row)

                    stats = ink_stats.setdefault(ink, [0, 0, 0])
                    stats[0] += 1
                    stats[1] += 1 if rows else 0
                    stats[2] += len(rows)
                    line = [ink, int(ea), len(rows), status]
                    if with_agric:
                        line += [src, n_dups]
                    ea_lines.append(line)

                done += len(chunk)
                progress(done, total)

            if result["cancelled"]:
                break                              # nothing half-written is saved

            if data is None:
                log("  ! No data for any EA in this region - no file written.")
                continue
            data.close()

            ea_headers = ["INKHUNDLA", "EA", "ROWS", "STATUS"]
            if with_agric:
                ea_headers += ["SOURCE", "POSSIBLE DUPLICATES"]
            _add_region_summaries(wb, ink_stats, ea_headers, ea_lines, data.total)

            if with_agric:
                _write_dup_sheet(wb, dup_records)

            filename = f"{safe_name(region)}{REGION_FILE_SUFFIX}"
            dest = os.path.join(output_folder, filename)
            try:
                wb.save(dest)
            except PermissionError:
                log(f"  !! Could not save {filename} - is it open in Excel? Close it and run again.")
                result["not_saved"] += 1
                continue

            with_data = sum(1 for line in ea_lines if line[2])
            no_data = len(ea_lines) - with_data
            result["written"].append(dest)
            result["rows"] += data.total
            result["eas_with_data"] += with_data
            result["eas_no_data"] += no_data
            result["not_in_lookup"] += sum(1 for line in ea_lines if line[3] == STATUS_NOT_IN_LOOKUP)
            result["duplicates"] += len(dup_records)
            sheets = f", data on {data.sheets} sheets" if data.sheets > 1 else ""
            log(f"  OK  {filename}  ({with_data} EAs with data, {no_data} without, "
                f"{data.total:,} rows{sheets})")
            if extra:
                _log_ea_list(log, "found in the data but not in the lookup (included under "
                                  f"'{NOT_IN_LOOKUP_LABEL}')", extra)
            if dup_records:
                log(f"  {len(dup_records)} possible duplicate household(s) - see the "
                    f"'Check possible duplicates' sheet.")

        if result["cancelled"]:
            log("\n** Cancelled by user - the region being worked on was not saved **")
    finally:
        conn.close()
        if aconn is not None:
            aconn.close()
    return result


# ----------------------------------------------------------------------------
# SPREADSHEET SOURCE MODE: split an Excel / CSV file instead of a .csdb
#
# Source: .xlsx / .xlsm / .xlsb (needs pyxlsb) / .csv / .txt / .tsv - for
# example the CSV that CSPro Export writes from the listing .csdb. One sheet
# is read; the header row and the EA column are found automatically (and can
# be changed in the window).
#
# Values are tidied the way the CSDB tabs give them: padding spaces trimmed,
# whole numbers / decimals turned into numbers (but text with a leading zero,
# like a phone number, is kept as text). Column names can be renamed to the
# same "VAR: LABEL" headers the CSDB tabs use.
#
# Layouts (same as the CSDB tabs):
#   per EA        <output>/[<Region>/]<Inkhundla>/<EA>/<EA>.xlsx
#   per inkhundla <output>/[<Region>/]<Inkhundla>.xlsx   (+ EA Summary)
#   per region    <output>/<Region>_ALL_EAs.xlsx         (+ Inkhundla / EA Summary)
# EAs not in the built-in lookup go under _NOT_IN_LOOKUP_. Rows with no
# usable EA code are listed in the report, not dropped silently.
#
# Big files: rows are first copied into a temporary SQLite file (deleted at
# the end), so a 400 MB CSV never has to fit in memory.
# ----------------------------------------------------------------------------
SHEET_FILETYPES = [("Excel or CSV", "*.xlsx *.xlsm *.xlsb *.csv *.txt *.tsv"),
                   ("Excel", "*.xlsx *.xlsm *.xlsb"),
                   ("CSV / text", "*.csv *.txt *.tsv"),
                   ("All files", "*.*")]
CSV_EXTS = (".csv", ".txt", ".tsv")
SPLIT_PER_EA, SPLIT_PER_INK, SPLIT_PER_REGION = "per_ea", "per_ink", "per_region"
SPLIT_REPORT_NAME = "_SPREADSHEET_SPLIT_REPORT.xlsx"
SPLIT_REPORT_HEADERS = ["REGION", "INKHUNDLA", "EA", "ROWS", "STATUS", "FILE"]
EA_HEADER_NAMES = {"EA", "EA_NUMBER", "EA_NUM", "EANUM", "EANUMBER", "EA_CODE", "EACODE",
                   "NEW_EA_NUM", "NEW_EA", "EA_NO", "EA: EA NUMBER"}

csv.field_size_limit(min(sys.maxsize, 2 ** 31 - 1))


class SplitCancelled(Exception):
    pass


class _CountingRaw(io.RawIOBase):
    """Counts bytes read, so a CSV read can report how far through the file it is."""

    def __init__(self, f):
        self.f, self.pos = f, 0

    def readable(self):
        return True

    def readinto(self, b):
        n = self.f.readinto(b)
        self.pos += n or 0
        return n


def _is_csv(path):
    return os.path.splitext(path)[1].lower() in CSV_EXTS


def _csv_format(path):
    """(encoding, delimiter) of a CSV/text file, from its first 256 KB."""
    with open(path, "rb") as f:
        raw = f.read(256 * 1024)
    encoding = "utf-8-sig"
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError as exc:
        if exc.start >= len(raw) - 4:          # sample ended mid-character
            text = raw[:exc.start].decode("utf-8-sig")
        else:
            encoding = "cp1252"
            text = raw.decode("cp1252", errors="replace")
    try:
        delimiter = csv.Sniffer().sniff(text[:65536], delimiters=",;\t|").delimiter
    except csv.Error:
        delimiter = "\t" if path.lower().endswith(".tsv") else ","
    return encoding, delimiter


def spreadsheet_sheets(path):
    """Sheet names of an Excel file ([] for CSV)."""
    ext = os.path.splitext(path)[1].lower()
    if _is_csv(path):
        return []
    if ext == ".xls":
        raise SourceFileError("Old .xls files can't be read - open it in Excel and save it as "
                              ".xlsx or .csv first.")
    if ext == ".xlsb":
        try:
            from pyxlsb import open_workbook
        except ImportError:
            raise SourceFileError("Reading .xlsb files needs the pyxlsb package:\n\n"
                                  "    pip install pyxlsb\n\nor save the file as .xlsx or .csv.")
        with open_workbook(path) as wb:
            return list(wb.sheets)
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:
        raise SourceFileError(f"Can't open this file as an Excel workbook:\n{path}\n\n{exc}")
    names = wb.sheetnames
    wb.close()
    return names


def iter_spreadsheet(path, sheet=None, progress_cb=None):
    """Yields every row of the sheet (or CSV) as a list of raw values."""
    ext = os.path.splitext(path)[1].lower()
    if _is_csv(path):
        encoding, delimiter = _csv_format(path)
        size = os.path.getsize(path) or 1
        with open(path, "rb") as fb:
            counter = _CountingRaw(fb)
            text = io.TextIOWrapper(io.BufferedReader(counter, 1 << 20), encoding=encoding,
                                    errors="replace", newline="")
            for i, row in enumerate(csv.reader(text, delimiter=delimiter)):
                if progress_cb and i % 20000 == 0:
                    progress_cb(counter.pos / size)
                yield row
        return
    if ext == ".xlsb":
        spreadsheet_sheets(path)                   # friendly error if pyxlsb is missing
        from pyxlsb import open_workbook
        with open_workbook(path) as wb:
            with wb.get_sheet(sheet or 1) as ws:
                for row in ws.rows():
                    yield [cell.v for cell in row]
        return
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[sheet] if sheet else wb.worksheets[0]
        total = ws.max_row or 0
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if progress_cb and total and i % 20000 == 0:
                progress_cb(i / total)
            yield list(row)
    finally:
        wb.close()


_INT_TEXT = re.compile(r"-?(?:0|[1-9]\d{0,14})$")
_DEC_TEXT = re.compile(r"-?(?:0|[1-9]\d{0,14})\.\d{1,15}$")


def clean_value(value):
    """Trim padding; turn numeric text into numbers (keeping leading-zero text as text)."""
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return None
        if _INT_TEXT.match(text):
            return int(text)
        if _DEC_TEXT.match(text):
            return float(text)
        return text
    if isinstance(value, float) and value.is_integer() and abs(value) < 1e15:
        return int(value)
    return value


def _filled(row):
    return sum(1 for v in row if v is not None and str(v).strip() != "")


def guess_ea_column(names, body):
    """Index (into names) of the column that best looks like the EA code, or None."""
    best, best_score = None, 0.0
    for idx, name in enumerate(names):
        values = [row[idx] for row in body if idx < len(row) and _filled([row[idx]])]
        if not values:
            continue
        codes = [normalise_ea(v) for v in values]
        in_lookup = sum(1 for c in codes if c and c in EA_INDEX) / len(values)
        nine = sum(1 for c, v in zip(codes, values)
                   if c and c[0] in "1234" and len(str(v).strip().split(".")[0]) == 9) / len(values)
        upper = str(name).strip().upper()
        bonus = 1.0 if upper in EA_HEADER_NAMES else (
            0.3 if "EA" in re.split(r"[^A-Z]+", upper) else 0.0)
        score = in_lookup + 0.5 * nine + bonus
        if (in_lookup >= 0.5 or nine >= 0.8 or bonus >= 1.0) and score > best_score:
            best, best_score = idx, score
    return best


def inspect_spreadsheet(path, sheet=None, header_row=None, sample=3000):
    """
    Look at the top of the sheet. Returns a dict:
      header_row - 1-based row number of the column names
      columns    - [(position in the raw row, column name), ...]; empty columns
                   with no name (e.g. the trailing commas of a CSPro export) are left out
      ea_index   - index into columns of the guessed EA column (or None)
      ea_share   - share of sample rows whose EA value is a known EA code
    """
    head = []
    rows = iter_spreadsheet(path, sheet)
    try:
        for row in rows:
            head.append(row)
            if len(head) >= 30 + sample:
                break
    finally:
        rows.close()
    if not any(_filled(r) for r in head):
        raise SourceFileError("This file (or sheet) is empty.")
    if header_row is None:
        widest = max(_filled(r) for r in head[:30])
        need = max(1, min(3, widest), widest * 0.5)
        header_row = next(i for i, r in enumerate(head[:30], start=1) if _filled(r) >= need)
    if header_row > len(head):
        raise SourceFileError(f"The sheet has fewer than {header_row} rows.")
    raw_names = head[header_row - 1]
    body = [r for r in head[header_row:] if _filled(r)][:sample]
    width = max([len(raw_names)] + [len(r) for r in body])

    columns, seen = [], set()
    for pos in range(width):
        name = raw_names[pos] if pos < len(raw_names) else None
        name = str(name).strip() if name is not None else ""
        if not name:
            if not any(pos < len(r) and _filled([r[pos]]) for r in body):
                continue                                   # nameless and empty: skip
            name = f"COLUMN_{pos + 1}"
        base, n = name, 2
        while name.upper() in seen:
            name, n = f"{base}_{n}", n + 1
        seen.add(name.upper())
        columns.append((pos, name))

    names = [n for _p, n in columns]
    picked = [[r[p] if p < len(r) else None for p, _n in columns] for r in body]
    ea_index = guess_ea_column(names, picked)
    share = 0.0
    if ea_index is not None and picked:
        share = sum(1 for r in picked if normalise_ea(r[ea_index]) in EA_INDEX) / len(picked)
    return {"header_row": header_row, "columns": columns, "ea_index": ea_index,
            "ea_share": share, "sample_rows": len(body)}


def run_spreadsheet_split(path, sheet, header_row, ea_column, output_folder, layout,
                          with_region, rename, selected_eas, log, progress, cancelled,
                          multi=None):
    """
    Split one sheet / CSV into Excel files by EA, inkhundla or region.
    ea_column: the column name (as listed by inspect_spreadsheet).
    selected_eas: set of 9-digit EA codes to keep, or None for every EA in the file.
    multi: instead of a spreadsheet, read CSDB files -
           {"sources": [(label, path), ...], "rule": ..., "only": {label: set}}.
           path / sheet / header_row / ea_column are then not used.
    Returns a dict of counts for the end-of-run message.
    """
    os.makedirs(output_folder, exist_ok=True)
    result = {"rows": 0, "files": 0, "eas": 0, "not_in_lookup": 0, "no_ea_rows": 0,
              "missing": 0, "not_saved": 0, "skipped": 0, "cancelled": False, "report": None,
              "sources": {}, "duplicates": 0}
    ms = None
    if multi:
        ms = MultiSource(multi["sources"], multi["rule"], log, multi.get("only"))
        names = list(ms.raw_headers)
        headers = ([COLUMN_LABELS.get(n.lower(), n) for n in names] if rename else list(names)) \
            + [DATA_SOURCE_HEADER]
        info = columns = ea_pos = positions = None
    else:
        info = inspect_spreadsheet(path, sheet, header_row)
        columns = info["columns"]
        names = [n for _p, n in columns]
        if ea_column not in names:
            raise SourceFileError(f"Column '{ea_column}' is not in the header row of this sheet.")
        ea_pos = names.index(ea_column)
        positions = [p for p, _n in columns]
        headers = [COLUMN_LABELS.get(n.lower(), n) for n in names] if rename else list(names)
    source_lines, multi_dups = [], []

    tmpdir = tempfile.mkdtemp(prefix="csdb_split_")
    db = sqlite3.connect(os.path.join(tmpdir, "rows.db"))
    try:
        db.execute("PRAGMA journal_mode = OFF")
        db.execute("PRAGMA synchronous = OFF")
        db.execute("CREATE TABLE r (ea TEXT, seq INTEGER, data BLOB)")

        # -- 1. read the source into the temporary file -----------------------
        progress(0, 1000)
        batch, n_rows, started = [], 0, time.time()
        if ms is not None:
            ms.describe(log)
            wanted = sorted(selected_eas) if selected_eas is not None else sorted(ms.all_eas())
            if selected_eas is not None:
                outside = len(ms.all_eas() - set(selected_eas))
                if outside:
                    log(f"   {outside} EA(s) in the files are outside the ticked tinkhundla - left out.")
            log(f"Reading {len(wanted)} EA(s) from the CSDB file(s)...")
            for start in range(0, len(wanted), REGION_CHUNK):
                if cancelled():
                    raise SplitCancelled
                chunk = wanted[start:start + REGION_CHUNK]
                res = ms.resolve(chunk, cancelled=cancelled)
                for ea in chunk:
                    r = res[ea]
                    multi_found = [lab for lab in ms.labels if r["counts"][lab]]
                    if len(multi_found) > 1:
                        log(f"  ** {ea}  " + ", ".join(f"{lab} {r['counts'][lab]}"
                                                       for lab in multi_found)
                            + f"  -> {r['source']}, {len(r['rows'])} rows")
                    if r["source"]:
                        result["sources"][r["source"]] = result["sources"].get(r["source"], 0) + 1
                        hit = EA_INDEX.get(ea, ("", NOT_IN_LOOKUP_LABEL, 0))
                        source_lines.append([hit[0], hit[1], int(ea), r["source"]]
                                            + [r["counts"][lab] for lab in ms.labels]
                                            + [r["dropped"], len(r["rows"]), len(r["dups"])])
                        multi_dups.extend(multi_dup_record(hit[0], hit[1], ea, *d) for d in r["dups"])
                    for row in r["rows"]:
                        batch.append((ea, n_rows, pickle.dumps(list(row), protocol=4)))
                        n_rows += 1
                if batch:
                    db.executemany("INSERT INTO r VALUES (?, ?, ?)", batch)
                    batch.clear()
                progress(int(500 * min(start + REGION_CHUNK, len(wanted)) / max(len(wanted), 1)),
                         1000)
            result["duplicates"] = len(multi_dups)
            rows = iter(())
        else:
            log(f"Reading {os.path.basename(path)}" + (f"  [sheet: {sheet}]" if sheet else "")
                + f" - header on row {info['header_row']}, {len(columns)} columns, "
                  f"EA column '{ea_column}'.")
            rows = iter_spreadsheet(path, sheet,
                                    progress_cb=lambda f: progress(int(f * 500), 1000))
        try:
            for i, row in enumerate(rows):
                if i < info["header_row"]:
                    continue
                values = [clean_value(row[p]) if p < len(row) else None for p in positions]
                if all(v is None for v in values):
                    continue
                ea = normalise_ea(values[ea_pos]) or ""
                if selected_eas is not None and ea not in selected_eas:
                    result["skipped"] += 1
                    continue
                if ea:
                    values[ea_pos] = int(ea)
                batch.append((ea, n_rows, pickle.dumps(values, protocol=4)))
                n_rows += 1
                if len(batch) >= 5000:
                    db.executemany("INSERT INTO r VALUES (?, ?, ?)", batch)
                    batch.clear()
                    if cancelled():
                        raise SplitCancelled
                    if n_rows % 100000 == 0:
                        log(f"   {n_rows:,} rows read...")
        finally:
            if hasattr(rows, "close"):
                rows.close()
        if batch:
            db.executemany("INSERT INTO r VALUES (?, ?, ?)", batch)
        db.execute("CREATE INDEX r_ea ON r (ea, seq)")
        db.commit()
        log(f"   {n_rows:,} rows read in {time.time() - started:,.0f} s"
            + (f" ({result['skipped']:,} rows outside the ticked tinkhundla left out)"
               if result["skipped"] else "") + ".")
        progress(500, 1000)

        counts = dict(db.execute("SELECT ea, COUNT(*) FROM r GROUP BY ea"))
        result["no_ea_rows"] = counts.pop("", 0)
        found = sorted(counts)
        result["eas"] = len(found)
        result["not_in_lookup"] = sum(1 for ea in found if ea not in EA_INDEX)

        def rows_of(ea):
            return [pickle.loads(b) for (b,) in
                    db.execute("SELECT data FROM r WHERE ea = ? ORDER BY seq", (ea,))]

        # lookup EAs to report on: ticked tinkhundla, or every inkhundla the file touches
        if selected_eas is not None:
            scope = sorted(selected_eas)
        elif layout == SPLIT_PER_REGION:               # whole regions: list every EA in them
            touched = {EA_INDEX[ea][0] for ea in found if ea in EA_INDEX}
            scope = [ea for region in LOOKUP if region in touched
                     for _ink, (_code, eas) in LOOKUP[region].items() for ea in eas]
        else:
            touched = {EA_INDEX[ea][:2] for ea in found if ea in EA_INDEX}
            scope = [ea for (region, ink) in sorted(touched)
                     for ea in LOOKUP[region][ink][1]]
        scope_set = set(scope)
        result["missing"] = sum(1 for ea in scope if ea not in counts)

        records = []
        steps = max(1, len(found) + 1)
        done = [0]

        def tick(n=1):
            done[0] += n
            progress(500 + int(500 * min(done[0], steps) / steps), 1000)

        def check():
            if cancelled():
                raise SplitCancelled

        unmatched = [ea for ea in found if ea not in EA_INDEX]

        # -- 2a. one file per EA ---------------------------------------------
        if layout == SPLIT_PER_EA:
            for ea in found:
                check()
                hit = EA_INDEX.get(ea)
                parts = ((hit[0], hit[1]) if with_region else (hit[1],)) if hit \
                    else (UNMATCHED_FOLDER,)
                folder = os.path.join(output_folder, safe_path(parts), ea)
                os.makedirs(folder, exist_ok=True)
                rel = os.path.join(safe_path(parts), ea, f"{ea}.xlsx")
                data = rows_of(ea)
                status = STATUS_OK if hit else STATUS_NOT_IN_LOOKUP
                try:
                    write_ea_workbook(headers, data, os.path.join(folder, f"{ea}.xlsx"), ea)
                    result["files"] += 1
                except PermissionError:
                    log(f"  !! Could not save {rel} - is it open in Excel?")
                    result["not_saved"] += 1
                    status = STATUS_NOT_SAVED
                result["rows"] += len(data)
                records.append((hit[0] if hit else "", hit[1] if hit else NOT_IN_LOOKUP_LABEL,
                                int(ea), len(data), status, rel))
                tick()
            for ea in scope:
                if ea not in counts:
                    region, ink, _code = EA_INDEX.get(ea, ("", NOT_IN_LOOKUP_LABEL, 0))
                    records.append((region, ink, int(ea), 0, STATUS_MISSING, ""))
            log(f"  {result['files']} EA file(s) written.")

        # -- 2b. one file per inkhundla --------------------------------------
        elif layout == SPLIT_PER_INK:
            buckets = {}
            for ea in scope:
                if ea in EA_INDEX:
                    region, ink, _code = EA_INDEX[ea]
                    buckets.setdefault((region, ink), []).append(ea)
            for ea in found:
                if ea in EA_INDEX and ea not in scope_set:      # file EA outside the scope
                    region, ink, _code = EA_INDEX[ea]
                    buckets.setdefault((region, ink), []).append(ea)
            jobs = [((region, ink), sorted(eas)) for (region, ink), eas in sorted(buckets.items())]
            if unmatched:
                jobs.append(((None, UNMATCHED_FOLDER), unmatched))
            for (region, ink), eas in jobs:
                check()
                ea_results = []
                for ea in eas:
                    data = rows_of(ea) if ea in counts else []
                    status = STATUS_OK if data else STATUS_MISSING
                    if data and ea not in EA_INDEX:
                        status = STATUS_NOT_IN_LOOKUP
                    ea_results.append((ea, status, data))
                n_with = sum(1 for _e, _s, d in ea_results if d)
                if not n_with:
                    for ea, status, _d in ea_results:
                        records.append((region or "", ink, int(ea), 0, status, ""))
                    continue
                folder = os.path.join(output_folder, safe_name(region)) \
                    if with_region and region else output_folder
                os.makedirs(folder, exist_ok=True)
                filename = f"{safe_name(ink)}.xlsx"
                rel = os.path.join(safe_name(region), filename) if with_region and region \
                    else filename
                try:
                    total_rows, with_data = write_inkhundla_workbook(
                        headers, ea_results, os.path.join(folder, filename), ink)
                    result["files"] += 1
                    result["rows"] += total_rows
                    log(f"  OK  {rel}  ({with_data} of {len(eas)} EAs, {total_rows:,} rows)")
                except PermissionError:
                    log(f"  !! Could not save {rel} - is it open in Excel?")
                    result["not_saved"] += 1
                    rel = "NOT SAVED"
                for ea, status, data in ea_results:
                    records.append((region or "", ink, int(ea), len(data), status,
                                    rel if data else ""))
                tick(n_with)

        # -- 2c. one file per region -----------------------------------------
        else:
            by_region = {}
            for ea in sorted(scope_set | set(found)):
                if ea in EA_INDEX:
                    region, ink, _code = EA_INDEX[ea]
                elif ea[:1] in "1234":
                    region = next(r for r, c in REGION_CODES.items() if str(c) == ea[0])
                    ink = NOT_IN_LOOKUP_LABEL
                else:
                    region, ink = None, NOT_IN_LOOKUP_LABEL
                by_region.setdefault(region, []).append((ink, ea))
            region_order = [r for r in LOOKUP if r in by_region] + \
                           ([None] if None in by_region else [])
            for region in region_order:
                check()
                # lookup order within the region, then EAs not in the lookup
                order = {ea: i for i, (ink, (_c, eas)) in enumerate(
                    LOOKUP.get(region, {}).items()) for ea in eas}
                plan = sorted(by_region[region],
                              key=lambda x: (x[0] == NOT_IN_LOOKUP_LABEL,
                                             order.get(x[1], 10 ** 6), x[1]))
                title = region or "NOT IN LOOKUP"
                filename = f"{safe_name(region)}{REGION_FILE_SUFFIX}" if region \
                    else f"{UNMATCHED_FOLDER}.xlsx"
                wb = Workbook(write_only=True)
                data_sheets = None
                ink_stats, ea_lines = {}, []
                for ink, ea in plan:
                    check()
                    data = rows_of(ea) if ea in counts else []
                    if data and data_sheets is None:
                        data_sheets = _RegionDataSheets(wb, title, headers,
                                                        _widths_from(headers, data))
                    for row in data:
                        data_sheets.append(row)
                    if data:
                        status = STATUS_NOT_IN_LOOKUP if ink == NOT_IN_LOOKUP_LABEL else STATUS_OK
                        tick()
                    else:
                        status = STATUS_MISSING
                    stats = ink_stats.setdefault(ink, [0, 0, 0])
                    stats[0] += 1
                    stats[1] += 1 if data else 0
                    stats[2] += len(data)
                    ea_lines.append([ink, int(ea), len(data), status])
                if data_sheets is None:
                    for ink, ea_code, _n, status in ea_lines:
                        records.append((region or "", ink, ea_code, 0, status, ""))
                    continue
                data_sheets.close()
                _add_region_summaries(wb, ink_stats, ["INKHUNDLA", "EA", "ROWS", "STATUS"],
                                      ea_lines, data_sheets.total)
                try:
                    wb.save(os.path.join(output_folder, filename))
                    result["files"] += 1
                    result["rows"] += data_sheets.total
                    with_data = sum(1 for line in ea_lines if line[2])
                    log(f"  OK  {filename}  ({with_data} of {len(ea_lines)} EAs, "
                        f"{data_sheets.total:,} rows)")
                except PermissionError:
                    log(f"  !! Could not save {filename} - is it open in Excel?")
                    result["not_saved"] += 1
                    filename = "NOT SAVED"
                for ink, ea_code, n, status in ea_lines:
                    records.append((region or "", ink, ea_code, n, status, filename if n else ""))

        if unmatched:
            _log_ea_list(log, f"are not in the built-in lookup (put under "
                              f"'{UNMATCHED_FOLDER}' / '{NOT_IN_LOOKUP_LABEL}')", unmatched)
        missing = [ea for ea in scope if ea not in counts]
        if len(missing) > 40:
            log(f"  ! {len(missing)} EA(s) in the lookup have no rows in the file "
                f"(listed in the report as '{STATUS_MISSING}').")
        elif missing:
            _log_ea_list(log, "in the lookup have no rows in the file", missing)
        if result["no_ea_rows"]:
            log(f"  ! {result['no_ea_rows']:,} row(s) have no usable EA code - they are on the "
                f"'Rows without EA' sheet of the report.")

        # -- 3. report -------------------------------------------------------
        report = os.path.join(output_folder, SPLIT_REPORT_NAME)
        try:
            wb = Workbook(write_only=True)
            ws = wb.create_sheet(title="EAs")
            for letter, width in zip("ABCDEF", (12, 22, 12, 10, 26, 50)):
                ws.column_dimensions[letter].width = width
            ws.freeze_panes = "A2"
            ws.append(_header_row(ws, SPLIT_REPORT_HEADERS))
            records.sort(key=lambda r: (r[0] == "", r[0], r[1], r[2]))
            for rec in records:
                ws.append(list(rec))
            if records:
                ws.auto_filter.ref = f"A1:F{len(records) + 1}"
            if result["no_ea_rows"]:
                ns = _RegionDataSheets(wb, "Rows without EA", headers, _widths_from(headers, []))
                for (b,) in db.execute("SELECT data FROM r WHERE ea = '' ORDER BY seq"):
                    ns.append(pickle.loads(b))
                ns.close()
            if ms is not None:
                src_headers = multi_report_headers(ms.labels)[:-1]
                ss = wb.create_sheet(title="Source per EA")
                for idx, width in enumerate([12, 22, 12, 34] + [16] * len(ms.labels) + [16, 13, 13],
                                            start=1):
                    ss.column_dimensions[get_column_letter(idx)].width = width
                ss.freeze_panes = "A2"
                ss.append(_header_row(ss, src_headers))
                for line in sorted(source_lines, key=lambda l: (l[0] == "", l[0], l[1], l[2])):
                    ss.append(line)
                if source_lines:
                    ss.auto_filter.ref = (f"A1:{get_column_letter(len(src_headers))}"
                                          f"{len(source_lines) + 1}")
                _write_dup_sheet(wb, multi_dups, MULTI_DUP_HEADERS)
            wb.save(report)
            result["report"] = report
            log(f"\nReport: {SPLIT_REPORT_NAME}")
        except PermissionError:
            log(f"\n!! Could not save {SPLIT_REPORT_NAME} - is it open in Excel?")
        progress(1000, 1000)
    except SplitCancelled:
        result["cancelled"] = True
        log("\n** Cancelled by user - files already written are kept **")
    finally:
        db.close()
        shutil.rmtree(tmpdir, ignore_errors=True)
        if ms is not None:
            ms.close()
    return result


# ----------------------------------------------------------------------------
# MERGE CSDB MODE: main file + second file -> one new .csdb
#
# Same rules as the main + second file Excel mode, but applied to the data file
# itself: the output is a copy of the main file into which every second-file case
# (in the EAs that have non-deleted second-file cases) is copied. Which main-file cases
# make way for them depends on the rule:
#   COMBINE (default) - only main-file cases for the same household (same case ID,
#       or same EA + homestead + household number + name) are removed;
#       every other main-file household in the EA stays.
#   REPLACE - every main-file case in the EA is removed (whole-EA replacement).
# EAs only in the second file are added; EAs only in the main file are left exactly as they were.
#
# Neither source file is written to. The work is done on a temporary copy
# that only takes the output name once everything has been verified.
#
# A .csdb is a SQLite file: "cases" at the top, then "level-1" and one table
# per dictionary record hanging off it, plus notes / vector_clock. Rather
# than hard-code that list, the table tree is discovered from the file
# (declared foreign keys, plus CSPro's "<table>-id" column naming), so a
# dictionary change doesn't need a code change here.
#
# "level-1-id" and the record ids are plain row numbers, so the same number
# means different rows in the two files. Every second-file row is therefore given
# a new id (old id + a per-table offset) and the columns pointing at it are
# shifted by the same amount.
# ----------------------------------------------------------------------------
MERGE_SUFFIX = "_PHC_AGRIC_MERGED.csdb"
MERGE_REPORT_SUFFIX = "_MERGE_REPORT.xlsx"
MERGE_REPORT_HEADERS = ["REGION", "INKHUNDLA", "EA", "ACTION",
                        "PHC CASES BEFORE", "PHC CASES KEPT", "PHC CASES REMOVED",
                        "AGRIC CASES ADDED", "CASES IN MERGED FILE",
                        "POSSIBLE DUPLICATES", "NOTE"]
ACT_REPLACED = "REPLACED PHC WITH AGRIC"
ACT_COMBINED = "COMBINED (PHC KEPT + AGRIC ADDED)"
ACT_ADDED = "ADDED (EA NOT IN PHC)"
ACT_SAME_ID = "PHC CASE REMOVED (SAME CASE ID IN AGRIC)"


class MergeCancelled(Exception):
    """Raised inside merge_csdb when the user presses Cancel."""


def _q(name):
    """Quote a table/column name for SQL ("level-1", "case-id", ...)."""
    return '"' + str(name).replace('"', '""') + '"'


def _merge_plan(conn, db, label):
    """
    Work out, for one database (db = 'main' or 'agric'), which tables hold
    case data and how they hang off "cases".

    Returns a dict:
      columns  {table: [column, ...]}
      pk       {table: integer primary-key column, or None}
      links    {table: [(column, parent table, parent column), ...]}
      order    [cases, then every table reachable from it, parents first]
      primary  {table: the link used to select its rows}
    """
    tables = sorted(r[0] for r in conn.execute(
        f"SELECT name FROM {db}.sqlite_master "
        f"WHERE type = 'table' AND name NOT LIKE 'sqlite_%'"))
    by_lower = {t.lower(): t for t in tables}
    if "cases" not in by_lower:
        raise SourceFileError(f"The {label} file has no 'cases' table - it is not a CSPro .csdb.")

    columns, pk, any_pk = {}, {}, {}
    for t in tables:
        info = conn.execute(f"PRAGMA {db}.table_info({_q(t)})").fetchall()
        columns[t] = [r[1] for r in info]
        pks = [r for r in info if r[5]]
        any_pk[t] = pks[0][1] if len(pks) == 1 else None
        pk[t] = any_pk[t] if any_pk[t] and "INT" in (pks[0][2] or "").upper() else None

    root = by_lower["cases"]
    need = {"id", "key", "deleted"}
    if not need <= {c.lower() for c in columns[root]}:
        raise SourceFileError(f"The 'cases' table in the {label} file is missing "
                              f"id / key / deleted - it is not a CSPro .csdb.")

    links = {}
    for t in tables:
        found = []
        fk_rows = conn.execute(f"PRAGMA {db}.foreign_key_list({_q(t)})").fetchall()
        composite = {r[0] for r in fk_rows if r[1] > 0}
        for r in fk_rows:
            if r[0] in composite:
                continue
            parent = by_lower.get(str(r[2]).lower())
            target = r[4] or (any_pk.get(parent) if parent else None)
            if parent and target and parent != t:
                found.append((r[3], parent, target))
        declared = {f[0].lower() for f in found}
        dict_table = any(c.lower().endswith("-id") for c in columns[t])
        for col in columns[t]:
            low = col.lower()
            if low in declared or t == root:
                continue
            # CSPro's own columns use hyphens ("case-id", "level-1-id"), which
            # a dictionary item name can never contain - so these can't be
            # confused with data columns.
            if low == "case-id" or (low == "case_id" and not dict_table):
                found.append((col, root, "id"))
            elif low.endswith("-id"):
                parent = by_lower.get(low[:-3])
                if parent and parent != t:
                    match = [c for c in columns[parent] if c.lower() == low]
                    if match:
                        found.append((col, parent, match[0]))
        links[t] = found

    order, primary, pos = [root], {}, 0
    while pos < len(order):
        parent = order[pos]
        pos += 1
        for t in tables:
            if t in primary or t == root:
                continue
            for link in links[t]:
                if link[1] == parent:
                    primary[t] = link
                    order.append(t)
                    break
    return {"columns": columns, "pk": pk, "links": links, "order": order,
            "primary": primary, "root": root, "tables": by_lower}


def _selection(conn, db, prefix, plan, root_where):
    """
    Given a WHERE clause that picks rows of "cases", build the WHERE clause
    that picks the matching rows of every table below it. The id sets needed
    on the way down are stored in TEMP tables named <prefix>_<n>.
    Returns {table: where_sql}.
    """
    where = {plan["root"]: root_where}
    sets = {}

    def set_for(table, col):
        if (table, col) not in sets:
            name = f"{prefix}_{len(sets)}"
            conn.execute(f"DROP TABLE IF EXISTS temp.{name}")
            conn.execute(f"CREATE TEMP TABLE {name} (v PRIMARY KEY) WITHOUT ROWID")
            conn.execute(
                f"INSERT OR IGNORE INTO temp.{name} "
                f"SELECT {_q(col)} FROM {db}.{_q(table)} "
                f"WHERE ({where[table]}) AND {_q(col)} IS NOT NULL")
            sets[(table, col)] = name
        return sets[(table, col)]

    for t in plan["order"][1:]:
        col, parent, pcol = plan["primary"][t]
        where[t] = f"{_q(col)} IN (SELECT v FROM temp.{set_for(parent, pcol)})"
    return where


def _has_index_on(conn, table, col):
    for row in conn.execute(f"PRAGMA main.index_list({_q(table)})").fetchall():
        info = conn.execute(f"PRAGMA main.index_info({_q(row[1])})").fetchall()
        if info and info[0][2] and info[0][2].lower() == col.lower():
            return True
    return False


def write_merge_report(records, table_counts, dest, dup_records=(), relabel=None):
    rl = relabel or (lambda v: v)
    wb = Workbook(write_only=True)
    ws = wb.create_sheet(title="Merged EAs")
    for letter, width in zip("ABCDEFGHIJK", (12, 22, 12, 40, 12, 12, 12, 12, 13, 13, 46)):
        ws.column_dimensions[letter].width = width
    ws.freeze_panes = "A2"
    ws.append(_header_row(ws, [rl(h) for h in MERGE_REPORT_HEADERS]))
    for rec in records:
        ws.append([rl(v) for v in rec])
    if records:
        ws.auto_filter.ref = f"A1:K{len(records) + 1}"
    _write_dup_sheet(wb, dup_records, [rl(h) for h in DUP_HEADERS])

    ts = wb.create_sheet(title="Rows per table")
    for letter, width in zip("ABC", (30, 20, 20)):
        ts.column_dimensions[letter].width = width
    ts.freeze_panes = "A2"
    ts.append(_header_row(ts, [rl("TABLE"), rl("PHC ROWS REMOVED"), rl("AGRIC ROWS ADDED")]))
    for rec in table_counts:
        ts.append(list(rec))
    wb.save(dest)


def make_relabeller(label="AGRIC", base_label="PHC"):
    """
    merge_csdb's messages and report call its two inputs "main-file" and "second-file".
    When the same engine merges a different pair (e.g. the main + second file result
    with the Restickering file) this renames them in every message, report
    header and report cell. Returns None when nothing needs renaming.
    """
    if label == "AGRIC" and base_label == "PHC":
        return None

    def rl(value):
        if not isinstance(value, str):
            return value
        text = re.sub(r"\bAGRIC\b", "\x00", value)
        text = re.sub(r"\bPHC\b", base_label, text)
        return text.replace("\x00", label)
    return rl


def merge_csdb(phc_source, agric_source, dest, log, progress, cancelled,
               ea_rule=EA_RULE_COMBINE, only_eas=None, label="AGRIC", base_label="PHC",
               report_path=None):
    """
    See _merge_csdb_core. Extra options (all default to the original behaviour):
      only_eas    - set of 9-digit EA codes: take ONLY these EAs from the second
                    file and ignore everything else in it
      label / base_label - names used for the two files in messages and report
      report_path - where to save the merge report
    """
    rl = make_relabeller(label, base_label)
    use_log = (lambda text: log(rl(text))) if rl else log
    try:
        return _merge_csdb_core(phc_source, agric_source, dest, use_log, progress, cancelled,
                                ea_rule, only_eas, rl, report_path)
    except SourceFileError as exc:
        if rl:
            raise SourceFileError(rl(str(exc))) from None
        raise


def _merge_csdb_core(phc_source, agric_source, dest, log, progress, cancelled,
                     ea_rule=EA_RULE_COMBINE, only_eas=None, relabel=None, report_path=None):
    """
    Build `dest`: a copy of the main-file .csdb with the second-file cases merged in -
    household by household (EA_RULE_COMBINE) or whole EA (EA_RULE_REPLACE).
    Returns a dict of counts for the end-of-run message.
    Raises SourceFileError (bad/mismatched files) or MergeCancelled.
    """
    combine = ea_rule != EA_RULE_REPLACE
    result = {"eas": 0, "replaced": 0, "added": 0, "combined": 0, "phc_kept": 0,
              "duplicates": 0, "cases_removed": 0,
              "cases_added": 0, "same_id": 0, "fewer": 0, "report": None,
              "dest": dest}
    tmp = dest + ".merging"
    side_files = (tmp, tmp + "-journal", tmp + "-wal", tmp + "-shm")
    for path in side_files:
        if os.path.exists(path):
            os.remove(path)

    def check_cancel():
        if cancelled():
            raise MergeCancelled()

    out = None
    finished = False
    try:
        # -- 1. copy the main file ------------------------------------------
        log("Step 1 of 5 - copying the PHC file (the original is not touched)...")
        src = sqlite3.connect(phc_source)
        out = sqlite3.connect(tmp, isolation_level=None)
        try:
            src.execute("PRAGMA query_only = ON")

            def copy_progress(_status, remaining, total):
                check_cancel()
                progress(int(50 * (total - remaining) / max(total, 1)), 100)

            src.backup(out, pages=4096, progress=copy_progress)
        except sqlite3.DatabaseError as exc:
            raise SourceFileError(f"The PHC file can't be read as a CSDB:\n{phc_source}\n\n"
                                  f"SQLite says: {exc}")
        finally:
            src.close()
        check_cancel()

        out.execute("PRAGMA journal_mode = DELETE")
        out.execute("PRAGMA synchronous = OFF")      # it's a temp file until verified
        out.execute("PRAGMA temp_store = MEMORY")
        try:
            out.create_function("hh_key", 1, household_key, deterministic=True)
        except (TypeError, sqlite3.NotSupportedError):
            out.create_function("hh_key", 1, household_key)
        try:
            out.execute("ATTACH DATABASE ? AS agric", (agric_source,))
            out.execute("SELECT count(*) FROM agric.sqlite_master").fetchone()
        except sqlite3.DatabaseError as exc:
            raise SourceFileError(f"The AGRIC file can't be read as a CSDB:\n{agric_source}\n\n"
                                  f"SQLite says: {exc}")
        # lets Cancel interrupt a long-running SQL statement
        out.set_progress_handler(lambda: 1 if cancelled() else 0, 200000)

        # -- 2. check the two files have the same structure ----------------
        log("Step 2 of 5 - checking both files use the same dictionary...")
        plan = _merge_plan(out, "main", "PHC")
        plan_a = _merge_plan(out, "agric", "AGRIC")
        problems = []
        a_tables = {t.lower() for t in plan_a["order"]}
        m_tables = {t.lower() for t in plan["order"]}
        for t in sorted(m_tables ^ a_tables):
            problems.append(f"table '{t}' is only in the "
                            f"{'PHC' if t in m_tables else 'AGRIC'} file")
        for t in plan["order"]:
            ta = plan_a["tables"].get(t.lower())
            if t.lower() not in a_tables or ta is None:
                continue
            cm = sorted(c.lower() for c in plan["columns"][t])
            ca = sorted(c.lower() for c in plan_a["columns"][ta])
            if cm != ca:
                diff = sorted(set(cm) ^ set(ca))
                problems.append(f"table '{t}' has different columns ({', '.join(diff[:6])}"
                                f"{', ...' if len(diff) > 6 else ''})")
        if problems:
            raise SourceFileError(
                "The PHC and AGRIC files don't have the same structure, so they can't be "
                "merged safely. Both servers must use the same CSPro dictionary.\n\n- "
                + "\n- ".join(problems[:12]))
        root = plan["root"]
        log(f"  OK - {len(plan['order'])} case tables: {', '.join(plan['order'])}")

        # -- 3. which EAs, and what is in them -----------------------------
        log("Step 3 of 5 - finding the EAs in the AGRIC file...")
        log("  EA in both files: " + (
            "COMBINE household by household - PHC households the AGRIC file doesn't have "
            "are kept." if combine else
            "REPLACE the whole EA - every PHC case in it is removed."))
        out.execute("CREATE TEMP TABLE merge_eas (ea PRIMARY KEY) WITHOUT ROWID")
        out.execute("INSERT OR IGNORE INTO temp.merge_eas "
                    "SELECT DISTINCT substr(key, 1, 9) FROM agric.cases "
                    "WHERE deleted = 0 AND key IS NOT NULL AND substr(key, 1, 9) <> ''")
        if only_eas is not None:
            in_file = [r[0] for r in out.execute("SELECT ea FROM temp.merge_eas")]
            out.execute("CREATE TEMP TABLE keep_eas (ea PRIMARY KEY) WITHOUT ROWID")
            out.executemany("INSERT OR IGNORE INTO temp.keep_eas VALUES (?)",
                            [(ea,) for ea in only_eas])
            out.execute("DELETE FROM temp.merge_eas WHERE ea NOT IN (SELECT ea FROM temp.keep_eas)")
            ignored = sorted(set(in_file) - set(only_eas))
            absent = sorted(set(only_eas) - set(in_file))
            log(f"  EA filter: only {len(only_eas)} chosen EA(s) are taken from the AGRIC file.")
            if ignored:
                log(f"  {len(ignored)} other EA(s) in the AGRIC file are IGNORED:")
                for start in range(0, len(ignored), 8):
                    log("      " + "  ".join(ignored[start:start + 8]))
            if absent:
                log(f"  ! {len(absent)} chosen EA(s) have no cases in the AGRIC file:")
                for start in range(0, len(absent), 8):
                    log("      " + "  ".join(absent[start:start + 8]))
        n_eas = out.execute("SELECT count(*) FROM temp.merge_eas").fetchone()[0]
        if not n_eas:
            raise SourceFileError("The AGRIC file has no (non-deleted) cases"
                                  + (" in the chosen EAs" if only_eas is not None else "")
                                  + " - there is nothing to merge.")
        in_eas = "substr(key, 1, 9) IN (SELECT ea FROM temp.merge_eas)"
        out.execute("CREATE TEMP TABLE merge_ids (v PRIMARY KEY) WITHOUT ROWID")
        out.execute(f"INSERT OR IGNORE INTO temp.merge_ids "
                    f"SELECT id FROM agric.cases WHERE {in_eas}")

        # the second-file version of a case also replaces a main-file case with the same
        # case id, even if the main file has it filed under a different EA
        if combine:
            # ...and, in a shared EA, a main-file case for the same household
            # (same EA + homestead + household number + name)
            out.execute("CREATE TEMP TABLE agric_hh (k PRIMARY KEY) WITHOUT ROWID")
            out.execute("INSERT OR IGNORE INTO temp.agric_hh SELECT hh_key(key) FROM agric.cases "
                        "WHERE deleted = 0 AND id IN (SELECT v FROM temp.merge_ids)")
            del_root = (f"(id IN (SELECT v FROM temp.merge_ids) OR ({in_eas} AND "
                        f"hh_key(key) IN (SELECT k FROM temp.agric_hh)))")
        else:
            del_root = f"({in_eas} OR id IN (SELECT v FROM temp.merge_ids))"

        def stats(sql):
            return {ea: (live, dead) for ea, live, dead in out.execute(sql)}

        phc_all = stats(f"SELECT substr(key, 1, 9), SUM(deleted = 0), SUM(deleted <> 0) "
                        f"FROM main.cases WHERE {in_eas} GROUP BY 1")
        phc_del = stats(f"SELECT substr(key, 1, 9), SUM(deleted = 0), SUM(deleted <> 0) "
                        f"FROM main.cases WHERE {del_root} GROUP BY 1")
        agric_stats = stats(f"SELECT substr(key, 1, 9), SUM(deleted = 0), SUM(deleted <> 0) "
                            f"FROM agric.cases WHERE {in_eas} GROUP BY 1")

        # main-file households kept next to second-file ones that may be the same household
        dups, dup_records = {}, []
        if combine:
            kept_keys, agric_keys = {}, {}
            for ea, k in out.execute(f"SELECT substr(key, 1, 9), key FROM main.cases "
                                     f"WHERE {in_eas} AND deleted = 0 AND NOT {del_root}"):
                kept_keys.setdefault(ea, []).append(k)
            for ea, k in out.execute(f"SELECT substr(key, 1, 9), key FROM agric.cases "
                                     f"WHERE {in_eas} AND deleted = 0"):
                agric_keys.setdefault(ea, []).append(k)
            for ea in sorted(kept_keys):
                found = find_possible_duplicates(kept_keys[ea], agric_keys.get(ea, []))
                if found:
                    region, ink = (EA_INDEX.get(ea) or ("", "", 0))[:2]
                    dups[ea] = len(found)
                    dup_records.extend(dup_record(region, ink, ea, *f) for f in found)

        records = []
        for ea in sorted(agric_stats):
            a_live, a_dead = agric_stats[ea]
            p_live, p_dead = phc_all.get(ea, (0, 0))
            r_live, r_dead = phc_del.get(ea, (0, 0))
            k_live = p_live - r_live
            region, ink = (EA_INDEX.get(ea) or ("", "", 0))[:2]
            notes = []
            if not (p_live or p_dead):
                action = ACT_ADDED
                result["added"] += 1
                log(f"  ++ {ea}  AGRIC {a_live} cases added (EA not in the PHC file)")
            elif k_live:
                action = ACT_COMBINED
                result["combined"] += 1
                result["phc_kept"] += k_live
                same = f", {r_live} PHC replaced by the same household in AGRIC" if r_live else ""
                flag = f"   <-- {dups[ea]} possible duplicate(s), check!" if dups.get(ea) else ""
                log(f"  ++ {ea}  PHC {k_live} kept + AGRIC {a_live} = {k_live + a_live} "
                    f"cases{same}{flag}")
                if dups.get(ea):
                    notes.append(f"{dups[ea]} possible duplicate(s) - see the "
                                 f"'Check possible duplicates' sheet")
            else:
                action = ACT_REPLACED
                result["replaced"] += 1
                flag = ""
                if a_live < p_live:
                    flag = "   <-- AGRIC has FEWER cases than PHC, check!"
                    notes.append("AGRIC has fewer cases than PHC - check")
                    result["fewer"] += 1
                why = "  (every PHC household is also in AGRIC)" if combine and p_live else ""
                log(f"  << {ea}  AGRIC {a_live} cases replaces PHC {p_live} cases{why}{flag}")
            if not region:
                notes.append("EA not in the built-in lookup")
            if a_dead:
                notes.append(f"plus {a_dead} deleted case(s) carried over from AGRIC")
            if r_dead:
                notes.append(f"plus {r_dead} deleted PHC case(s) removed")
            records.append((region, ink, int(ea) if ea.isdigit() else ea, action,
                            p_live, k_live, r_live, a_live, k_live + a_live,
                            dups.get(ea, 0), "; ".join(notes)))
        for ea in sorted(set(phc_del) - set(agric_stats)):
            p_live, p_dead = phc_del[ea]
            region, ink = (EA_INDEX.get(ea) or ("", "", 0))[:2]
            result["same_id"] += p_live + p_dead
            log(f"  !! {ea}  {p_live + p_dead} PHC case(s) removed: the same case ID is in the "
                f"AGRIC file under another EA")
            records.append((region, ink, int(ea) if str(ea).isdigit() else ea, ACT_SAME_ID,
                            p_live, "", p_live, 0, "", "",
                            "AGRIC has this case under a different EA"))
        result["eas"] = n_eas
        result["duplicates"] = len(dup_records)
        log(f"  {n_eas} EA(s) in the AGRIC file: {result['combined']} combined with PHC, "
            f"{result['replaced']} replace the PHC version, {result['added']} are new.")
        if dup_records:
            log(f"  {len(dup_records)} possible duplicate household(s) to check - see the report.")
        check_cancel()

        # -- 4. swap the cases ---------------------------------------------
        log("Step 4 of 5 - replacing the cases...")
        ensure_indexes(out)
        for t in plan["order"][1:]:
            col = plan["primary"][t][0]
            if not _has_index_on(out, t, col):
                name = re.sub(r"\W", "_", f"idx_{t}_{col}")
                out.execute(f"CREATE INDEX IF NOT EXISTS {_q(name)} ON {_q(t)} ({_q(col)})")
        progress(55, 100)

        out.execute("BEGIN IMMEDIATE")
        where_a = _selection(out, "agric", "a", plan, "id IN (SELECT v FROM temp.merge_ids)")
        where_d = _selection(out, "main", "d", plan, del_root)

        # new ids for the second-file rows: old id + offset, clear of every main-file id
        offset = {}
        for t in plan["order"]:
            pk = plan["pk"][t]
            if not pk:
                continue
            top = out.execute(f"SELECT MAX({_q(pk)}) FROM main.{_q(t)}").fetchone()[0] or 0
            low = out.execute(f"SELECT MIN({_q(pk)}) FROM agric.{_q(t)} "
                              f"WHERE {where_a[t]}").fetchone()[0]
            if low is not None:
                offset[t] = int(top) - int(low) + 1
        order_shift = None
        root_cols = {c.lower(): c for c in plan["columns"][root]}
        if "file_order" in root_cols:
            top = out.execute("SELECT MAX(file_order) FROM main.cases").fetchone()[0] or 0
            low = out.execute(f"SELECT MIN(file_order) FROM agric.cases "
                              f"WHERE {where_a[root]}").fetchone()[0]
            if low is not None:
                order_shift = int(top) - int(low) + 2

        # one new file revision for everything brought in from the second file
        new_rev = None
        if "last_modified_revision" in root_cols and "file_revisions" in plan["tables"]:
            try:
                top, device = out.execute(
                    "SELECT MAX(id), (SELECT device_id FROM main.file_revisions "
                    "ORDER BY id DESC LIMIT 1) FROM main.file_revisions").fetchone()
                new_rev = int(top or 0) + 1
                out.execute("INSERT INTO main.file_revisions (id, device_id, timestamp) "
                            "VALUES (?, ?, ?)", (new_rev, device or "csdb-merge", int(time.time())))
            except sqlite3.OperationalError as exc:
                if cancelled():
                    raise
                new_rev = None
                log(f"  (file_revisions not updated: {exc})")

        # rows in other tables that the second-file rows point at (e.g. photos /
        # binary data) - copy the ones the main file doesn't have yet
        for t in plan["order"]:
            for col, parent, pcol in plan["links"][t]:
                if parent in plan["order"] or parent.lower() == "file_revisions":
                    continue
                pa = plan_a["tables"].get(parent.lower())
                cols = plan["columns"][parent]
                if not pa or sorted(c.lower() for c in cols) != \
                        sorted(c.lower() for c in plan_a["columns"][pa]):
                    log(f"  ! table '{parent}' differs between the files - its rows were NOT copied")
                    continue
                collist = ", ".join(_q(c) for c in cols)
                n = out.execute(
                    f"INSERT OR IGNORE INTO main.{_q(parent)} ({collist}) "
                    f"SELECT {collist} FROM agric.{_q(parent)} WHERE {_q(pcol)} IN "
                    f"(SELECT {_q(col)} FROM agric.{_q(t)} WHERE {where_a[t]})").rowcount
                if n:
                    log(f"  + {n} row(s) copied into '{parent}' (referenced by '{t}')")
                if plan["pk"].get(parent) == pcol:
                    log(f"  ! '{parent}' is numbered per file - check any '{t}'.{col} "
                        f"values in the merged EAs")

        steps = 2 * len(plan["order"])
        done = 0
        removed = {}
        for t in reversed(plan["order"]):                 # children first
            removed[t] = out.execute(f"DELETE FROM main.{_q(t)} WHERE {where_d[t]}").rowcount
            done += 1
            progress(55 + int(40 * done / steps), 100)

        added = {}
        for t in plan["order"]:                           # parents first
            exprs = []
            for c in plan["columns"][t]:
                e = _q(c)
                if c == plan["pk"][t] and t in offset:
                    e = f"{e} + {offset[t]}"
                elif t == root and c.lower() == "file_order" and order_shift is not None:
                    e = f"{e} + {order_shift}"
                elif t == root and c.lower() == "last_modified_revision" and new_rev is not None:
                    e = str(new_rev)
                else:
                    for col, parent, pcol in plan["links"][t]:
                        if col == c and parent in offset and plan["pk"][parent] == pcol:
                            e = f"{e} + {offset[parent]}"
                            break
                exprs.append(e)
            collist = ", ".join(_q(c) for c in plan["columns"][t])
            added[t] = out.execute(
                f"INSERT INTO main.{_q(t)} ({collist}) "
                f"SELECT {', '.join(exprs)} FROM agric.{_q(t)} WHERE {where_a[t]}").rowcount
            done += 1
            progress(55 + int(40 * done / steps), 100)

        # -- 5. verify before anything is kept -----------------------------
        log("Step 5 of 5 - verifying the merged file...")
        where_v = _selection(out, "main", "v", plan, "id IN (SELECT v FROM temp.merge_ids)")
        bad = []
        for t in plan["order"]:
            reachable = out.execute(
                f"SELECT count(*) FROM main.{_q(t)} WHERE {where_v[t]}").fetchone()[0]
            if reachable != added[t]:
                bad.append(f"{t}: {added[t]} rows copied but {reachable} linked to the merged cases")
        if combine:
            left = out.execute(
                f"SELECT count(*) FROM main.cases WHERE {in_eas} "
                f"AND id NOT IN (SELECT v FROM temp.merge_ids) "
                f"AND hh_key(key) IN (SELECT k FROM temp.agric_hh)").fetchone()[0]
            if left:
                bad.append(f"{left} PHC case(s) for households that AGRIC has are still present")
            kept_now = out.execute(
                f"SELECT count(*) FROM main.cases WHERE {in_eas} "
                f"AND id NOT IN (SELECT v FROM temp.merge_ids)").fetchone()[0]
            kept_expected = sum(sum(phc_all[ea]) - sum(phc_del.get(ea, (0, 0)))
                                for ea in phc_all)
            if kept_now != kept_expected:
                bad.append(f"{kept_now} PHC case(s) kept in the merged EAs, "
                           f"but {kept_expected} should have been")
        else:
            left = out.execute(
                f"SELECT count(*) FROM main.cases WHERE {in_eas} "
                f"AND id NOT IN (SELECT v FROM temp.merge_ids)").fetchone()[0]
            if left:
                bad.append(f"{left} PHC case(s) still present in the merged EAs")
        if bad:
            raise SourceFileError("The merged file failed verification, so it was NOT saved:\n\n- "
                                  + "\n- ".join(bad))
        out.execute("COMMIT")
        out.set_progress_handler(None, 0)
        out.execute("DETACH DATABASE agric")
        out.close()
        out = None

        table_counts = [(t, removed[t], added[t]) for t in plan["order"]]
        for t, n_del, n_add in table_counts:
            log(f"  {t:<22} {n_del:>9} PHC rows removed   {n_add:>9} AGRIC rows added")
        result["cases_removed"] = removed[root]
        result["cases_added"] = added[root]

        try:
            os.replace(tmp, dest)
        except OSError as exc:
            raise SourceFileError(f"The merge worked, but the output file could not be written:\n"
                                  f"{dest}\n\n{exc}\n\nIf that file is open in CSPro or another "
                                  f"program, close it and run again.")
        finished = True
        progress(100, 100)

        report = report_path or (os.path.splitext(dest)[0] + MERGE_REPORT_SUFFIX)
        try:
            write_merge_report(records, table_counts, report, dup_records, relabel)
            result["report"] = report
            log(f"\nMerge report: {os.path.basename(report)}")
        except PermissionError:
            log(f"\n!! Could not save {os.path.basename(report)} - is it open in Excel?")
        return result
    except sqlite3.OperationalError as exc:
        if cancelled():
            raise MergeCancelled()
        raise SourceFileError(f"SQLite error while merging:\n{exc}")
    except sqlite3.DatabaseError as exc:
        raise SourceFileError(f"The files could not be merged:\n{exc}\n\n"
                              f"Nothing was saved and the source files are unchanged.")
    finally:
        if out is not None:
            try:
                out.close()
            except sqlite3.Error:
                pass
        if not finished:
            for path in side_files:
                try:
                    if os.path.exists(path):
                        os.remove(path)
                except OSError:
                    pass


# ----------------------------------------------------------------------------
# THREE-FILE MERGE: main + second file + RESTICKERING
#
# Some listing cases ended up on the Restickering server (a supervisor's
# tablet was still pointed at it). Those cases are main-file listing data, so they
# have to go back in with the rest. This runs the same verified merge twice:
#
#   pass 1:  main-file  + second-file          -> temporary file   (skipped if no second file)
#   pass 2:  that + RESTICKERING   -> the merged file you asked for
#
# Same COMBINE / REPLACE rule in both passes. For the same household, the
# file merged LAST wins, so Restickering beats second-file beats main-file. The
# Restickering file can be limited to chosen EAs, so real restickering
# work (or other teams' data) on that server is never pulled in. The
# temporary file is always deleted; a report is written for each pass.
# ----------------------------------------------------------------------------
RESTICKER_LABEL = "RESTICKERING"
MERGE_REPORT_1_SUFFIX = "_MERGE_REPORT_1_PHC_AGRIC.xlsx"
MERGE_REPORT_2_SUFFIX = "_MERGE_REPORT_2_RESTICKERING.xlsx"


def merge_three_csdb(phc_source, agric_source, resticker_source, dest, log, progress,
                     cancelled, ea_rule=EA_RULE_COMBINE, resticker_eas=None):
    """
    agric_source may be None (then it is main-file + Restickering only).
    resticker_eas: set of EA codes to take from the Restickering file, or None for all.
    Returns {"pass1": result or None, "pass2": result, "dest": dest}.
    """
    stem = os.path.splitext(dest)[0]
    step1 = stem + "_STEP1_TEMP.csdb"
    out = {"pass1": None, "pass2": None, "dest": dest}

    def half(offset):
        return lambda done, total: progress(offset + int(50 * done / max(total, 1)), 100)

    ok = False
    try:
        try:
            diffs = compare_structure(phc_source, resticker_source)
        except sqlite3.Error:
            diffs = []
        if diffs:
            log("!! WARNING - the RESTICKERING file's tables differ from the PHC file:")
            for d in diffs[:8]:
                log(f"     {d}")
            log("   If these are case tables the merge will stop in pass "
                f"{'2' if agric_source else '1'} with nothing saved.\n")
        if agric_source:
            log("=" * 70)
            log("PASS 1 of 2 - PHC + AGRIC")
            log("=" * 70)
            out["pass1"] = merge_csdb(phc_source, agric_source, step1, log, half(0), cancelled,
                                      ea_rule, report_path=stem + MERGE_REPORT_1_SUFFIX)
            base, base_label, offset = step1, "PHC+AGRIC", 50
            log("")
            log("=" * 70)
            log("PASS 2 of 2 - (PHC + AGRIC) + RESTICKERING")
            log("=" * 70)
        else:
            base, base_label, offset = phc_source, "PHC", 0
            log("PHC + RESTICKERING (no AGRIC file given)")
        report2 = stem + (MERGE_REPORT_2_SUFFIX if agric_source
                          else "_MERGE_REPORT_RESTICKERING.xlsx")
        prog2 = half(offset) if agric_source else progress
        out["pass2"] = merge_csdb(base, resticker_source, dest, log, prog2, cancelled, ea_rule,
                                  only_eas=resticker_eas, label=RESTICKER_LABEL,
                                  base_label=base_label, report_path=report2)
        progress(100, 100)
        ok = True
        return out
    finally:
        leftovers = [step1, step1 + ".merging", step1 + "-journal"]
        if not ok:      # no final file -> don't leave a pass-1 report that looks finished
            leftovers.append(stem + MERGE_REPORT_1_SUFFIX)
        for path in leftovers:
            try:
                if os.path.exists(path):
                    os.remove(path)
            except OSError:
                pass


def _table_columns(path):
    """{table: set of column names} (lower case) - opened read-only."""
    try:
        from pathlib import Path
        conn = sqlite3.connect(Path(path).resolve().as_uri() + "?mode=ro", uri=True)
    except (sqlite3.Error, ValueError):
        conn = sqlite3.connect(path)
    try:
        tables = [r[0] for r in conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'")]
        return {t.lower(): {r[1].lower() for r in conn.execute(f"PRAGMA table_info({_q(t)})")}
                for t in tables}
    finally:
        conn.close()


def scan_csdb_eas(path):
    """
    Read-only look inside a CSDB: {ea: (live cases, deleted cases)}.
    Raises SourceFileError if it isn't a CSDB.
    """
    try:
        from pathlib import Path
        conn = sqlite3.connect(Path(path).resolve().as_uri() + "?mode=ro", uri=True)
    except (sqlite3.Error, ValueError):
        conn = sqlite3.connect(path)
    try:
        rows = conn.execute("SELECT substr(key, 1, 9), SUM(deleted = 0), SUM(deleted <> 0) "
                            "FROM cases WHERE key IS NOT NULL GROUP BY 1").fetchall()
    except sqlite3.DatabaseError as exc:
        raise SourceFileError(f"Can't read this file as a CSDB:\n{path}\n\nSQLite says: {exc}")
    finally:
        conn.close()
    return {ea: (live or 0, dead or 0) for ea, live, dead in rows if ea}


def compare_structure(base_path, other_path):
    """List of differences in tables / columns between two CSDBs ([] = same)."""
    a, b = _table_columns(base_path), _table_columns(other_path)
    diffs = []
    for t in sorted(set(a) | set(b)):
        if t not in b:
            diffs.append(f"table '{t}' is missing")
        elif t not in a:
            diffs.append(f"extra table '{t}'")
        elif a[t] != b[t]:
            cols = sorted(a[t] ^ b[t])
            diffs.append(f"table '{t}' columns differ: {', '.join(cols[:6])}"
                         + (", ..." if len(cols) > 6 else ""))
    return diffs


# ----------------------------------------------------------------------------
# MULTI-SOURCE (main + second file + RESTICKERING) - used by tabs 7 and 8
#
# Up to three CSDBs, in this order: main-file, second-file, RESTICKERING (the last two
# optional in tab 7; tab 8 needs main-file + at least one other). For an EA that is
# in more than one file, the rule decides what is used:
#
#   MOST CASES (default) - the whole EA comes from the file with the most
#       live cases for it (tie: main-file, then second-file, then RESTICKERING).
#   COMBINE - household by household, files layered in order: a later file
#       wins for the same household (same case ID, or same EA + homestead +
#       household number + name); every other household is kept.
#   REPLACE - the whole EA comes from the LAST file that has it.
#
# The RESTICKERING file can be limited to chosen EAs, so real restickering
# work on that server is never pulled in. Every row gets a DATA SOURCE column.
# ----------------------------------------------------------------------------
EA_RULE_MOST = "most"
MULTI_LABELS = ("PHC", "AGRIC", RESTICKER_LABEL)
STATUS_MISSING_ALL = "NOT IN ANY FILE"
MULTI_DUP_HEADERS = [h.replace("PHC ", "EARLIER FILE ").replace("AGRIC ", "LATER FILE ")
                     for h in DUP_HEADERS]
RULE_NAMES = {EA_RULE_MOST: "MOST CASES - the whole EA from the file with the most cases",
              EA_RULE_COMBINE: "COMBINE households - a later file wins for the same household",
              EA_RULE_REPLACE: "REPLACE - the whole EA from the last file that has it"}


def case_ids(conn, only_eas=None):
    """Every case ID (deleted or not) in the EAs that have live cases [and are in only_eas]."""
    ids = set()
    for cid, ea in conn.execute(
            "SELECT id, substr(key, 1, 9) FROM cases WHERE substr(key, 1, 9) IN "
            "(SELECT DISTINCT substr(key, 1, 9) FROM cases WHERE deleted = 0)"):
        if only_eas is None or ea in only_eas:
            ids.add(cid)
    return ids


class MultiSource:
    """
    sources: [(label, path), ...] in layering order (main-file first).
    only:    {label: set of EA codes} - EAs outside the set are ignored for that file.
    """

    def __init__(self, sources, rule, log, only=None):
        self.labels = [lab for lab, _p in sources]
        self.rule = rule
        self.only = only or {}
        self.conns, self.curs = {}, {}
        headers = None
        try:
            for lab, path in sources:
                conn, h = open_checked_source(path, lab, log)
                self.conns[lab] = conn
                self.curs[lab] = conn.cursor()
                if headers is None:
                    headers = h
                elif h != headers:
                    raise SourceFileError(f"The {self.labels[0]} and {lab} files returned different "
                                          f"columns - they don't seem to share a dictionary.")
        except Exception:
            self.close()
            raise
        self.raw_headers = headers
        self.avail = {}
        for lab in self.labels:
            found = available_eas(self.conns[lab])
            if lab in self.only:
                found &= set(self.only[lab])
            self.avail[lab] = found
        # case IDs of the later files (for COMBINE: a case moved to another EA)
        self.ids = {lab: case_ids(self.conns[lab], self.only.get(lab))
                    for lab in self.labels[1:]} if rule == EA_RULE_COMBINE else {}

    def close(self):
        for conn in self.conns.values():
            try:
                conn.close()
            except sqlite3.Error:
                pass
        self.conns = {}

    def all_eas(self):
        return set().union(*self.avail.values()) if self.avail else set()

    def describe(self, log):
        for lab in self.labels:
            extra = f"  (limited to {len(self.only[lab])} chosen EA(s))" if lab in self.only else ""
            log(f"{lab + ':':<14}{len(self.avail[lab])} EA(s) with cases{extra}")
        log("EA in more than one file: " + RULE_NAMES.get(self.rule, self.rule))

    def resolve(self, eas, cancelled=None):
        """
        {ea: {"source", "rows", "counts", "dropped", "dups"}} for the given EA codes.
        rows already carry DATA SOURCE as their last value. dups are
        (reason, earlier key, later key) tuples (COMBINE only).
        """
        ints = [int(ea) for ea in eas]
        counts = {}
        for lab in self.labels:
            c = count_rows_by_ea(self.curs[lab], ints)
            if lab in self.only:
                c = {k: v for k, v in c.items() if str(k).zfill(9) in self.only[lab]}
            counts[lab] = c

        winner = {}
        for ea in eas:
            have = [lab for lab in self.labels if counts[lab].get(int(ea))]
            if not have:
                winner[ea] = []
            elif self.rule == EA_RULE_MOST:
                best = max(have, key=lambda lab: (counts[lab][int(ea)], -self.labels.index(lab)))
                winner[ea] = [best]
            elif self.rule == EA_RULE_REPLACE:
                winner[ea] = [have[-1]]
            else:
                winner[ea] = have

        need = {lab: [int(ea) for ea in eas if lab in winner[ea]] for lab in self.labels}
        cases = {lab: (fetch_cases_by_ea(self.curs[lab], need[lab], cancelled=cancelled)
                       if need[lab] else {}) for lab in self.labels}

        out = {}
        for ea in eas:
            i = int(ea)
            have = [lab for lab in self.labels if counts[lab].get(i)]
            used = winner[ea]
            dups, dropped = [], 0
            if self.rule == EA_RULE_COMBINE:
                kept = []                       # (label, cid, key, row)
                for idx, lab in enumerate(self.labels):
                    layer = cases[lab].get(i, [])
                    if idx and (layer or self.ids.get(lab)):
                        ids = self.ids.get(lab, set())
                        keys = {household_key(k) for _c, k, _r in layer}
                        survivors = [item for item in kept
                                     if not (item[1] in ids or (layer and household_key(item[2]) in keys))]
                        dropped += len(kept) - len(survivors)
                        if layer and survivors:
                            origin = {item[2]: item[0] for item in survivors}
                            for reason, k_old, k_new in find_possible_duplicates(
                                    [item[2] for item in survivors], [k for _c, k, _r in layer]):
                                dups.append((f"{reason}  [{origin[k_old]} vs {lab}]", k_old, k_new))
                        kept = survivors
                    kept += [(lab, c, k, r) for c, k, r in layer]
                rows = [tuple(r) + (lab,) for lab, _c, _k, r in kept]
                contributors = [lab for lab in self.labels if any(item[0] == lab for item in kept)]
                if len(contributors) > 1:
                    rows.sort(key=_household_order)
                source = " + ".join(contributors)
                if source and len(have) > len(contributors):
                    source += f" (replaced {', '.join(l for l in have if l not in contributors)})"
            else:
                lab = used[0] if used else None
                rows = [tuple(r) + (lab,) for _c, _k, r in cases[lab].get(i, [])] if lab else []
                source = lab or ""
                if lab and len(have) > 1:
                    others = [l for l in have if l != lab]
                    source += (" (most cases)" if self.rule == EA_RULE_MOST
                               else f" (replaced {', '.join(others)})")
            out[ea] = {"source": source, "rows": rows,
                       "counts": {lab: counts[lab].get(i, 0) for lab in self.labels},
                       "dropped": dropped, "dups": dups}
        return out


def multi_dup_record(region, ink, ea, reason, k_old, k_new):
    return dup_record(region, ink, ea, reason, k_old, k_new)


def multi_report_headers(labels):
    return (["REGION", "INKHUNDLA", "EA", "SOURCE USED"]
            + [f"{lab} CASES" for lab in labels]
            + ["ROWS DROPPED (SAME HOUSEHOLD)", "ROWS WRITTEN", "POSSIBLE DUPLICATES", "STATUS"])


def write_multi_report(records, labels, dest, dup_records=()):
    headers = multi_report_headers(labels)
    wb = Workbook(write_only=True)
    ws = wb.create_sheet(title="Source per EA")
    for idx, width in enumerate([12, 22, 12, 34] + [16] * len(labels) + [16, 13, 13, 30], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = "A2"
    ws.append(_header_row(ws, headers))
    for rec in records:
        ws.append(list(rec))
    if records:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(records) + 1}"
    _write_dup_sheet(wb, dup_records, MULTI_DUP_HEADERS)
    wb.save(dest)


def multi_report_name(labels):
    return "_SOURCE_REPORT_" + "_".join(labels) + ".xlsx"


def run_multi_extraction(sources, output_folder, inkhundlas, merged, with_region, rule,
                         log, progress, cancelled, only=None):
    """
    Tab 8 with a RESTICKERING file and/or the MOST CASES rule.
    Same folders and files as run_combined_extraction; rows get DATA SOURCE.
    """
    os.makedirs(output_folder, exist_ok=True)
    result = {"written": 0, "sources": {}, "duplicates": 0, "missing": 0, "empty": 0,
              "dropped": 0, "not_saved": 0, "cancelled": False, "report": None}
    records, dup_records = [], []
    ms = MultiSource(sources, rule, log, only)
    try:
        ms.describe(log)
        labels = ms.labels
        headers = [COLUMN_LABELS.get(c.lower(), c) for c in ms.raw_headers] + [DATA_SOURCE_HEADER]

        selected = {ea for _r, _i, eas in inkhundlas for ea in eas}
        for lab in labels[1:]:
            outside = sorted(ms.avail[lab] - selected)
            if outside:
                inks = {EA_INDEX[ea][:2] for ea in outside if ea in EA_INDEX}
                log(f"NOTE: the {lab} file also has {len(outside)} EA(s) you did NOT tick "
                    f"({len(inks)} other inkhundla) - not extracted this run.")

        total = sum(len(eas) for _r, _i, eas in inkhundlas)
        done = 0
        progress(0, total)
        for region, ink, eas in inkhundlas:
            if cancelled():
                result["cancelled"] = True
                break
            log(f"\n=== {region} / {ink}: {len(eas)} EA(s) in lookup ===")
            res = ms.resolve(eas, cancelled=cancelled)
            if cancelled():
                result["cancelled"] = True
                break

            statuses = {}
            for ea in eas:
                r = res[ea]
                if r["rows"]:
                    statuses[ea] = STATUS_OK
                elif any(ea in ms.avail[lab] for lab in labels):
                    statuses[ea] = STATUS_EMPTY
                else:
                    statuses[ea] = STATUS_MISSING_ALL
                multi = [lab for lab in labels if r["counts"][lab]]
                if len(multi) > 1:
                    flag = f"   <-- {len(r['dups'])} possible duplicate(s), check!" if r["dups"] else ""
                    log(f"  ** {ea}  " + ", ".join(f"{lab} {r['counts'][lab]}" for lab in multi)
                        + f"  -> {r['source']}, {len(r['rows'])} rows{flag}")
                dup_records.extend(multi_dup_record(region, ink, ea, *d) for d in r["dups"])
            for status, title in ((STATUS_MISSING_ALL, "not in any file"),
                                  (STATUS_EMPTY, "with cases but no data rows")):
                listed = [ea for ea in eas if statuses[ea] == status]
                if listed:
                    _log_ea_list(log, title, listed)

            parts = (region, ink) if with_region else (ink,)
            processed = list(eas)
            if merged:
                if not any(statuses[ea] == STATUS_OK for ea in eas):
                    log("  ! No data for any EA in this inkhundla - no file written.")
                else:
                    folder = os.path.join(output_folder, *[safe_name(p) for p in parts[:-1]])
                    os.makedirs(folder, exist_ok=True)
                    filename = f"{safe_name(ink)}.xlsx"
                    rel = os.path.join(*[safe_name(p) for p in parts[:-1]], filename)
                    ea_results = [(ea, statuses[ea], res[ea]["rows"]) for ea in eas]
                    try:
                        total_rows, with_data = write_inkhundla_workbook(
                            headers, ea_results, os.path.join(folder, filename), ink,
                            sources={ea: res[ea]["source"] for ea in eas})
                        result["written"] += 1
                        log(f"  OK  {rel}  ({with_data} of {len(eas)} EAs, {total_rows} rows)")
                    except PermissionError:
                        log(f"  !! Could not save {rel} - is it open in Excel? Close it and run again.")
                        result["not_saved"] += 1
                        for ea in eas:
                            if statuses[ea] == STATUS_OK:
                                statuses[ea] = STATUS_NOT_SAVED
                done += len(eas)
                progress(done, total)
            else:
                base = os.path.join(output_folder, safe_path(parts))
                for idx, ea in enumerate(eas):
                    if cancelled():
                        result["cancelled"] = True
                        processed = eas[:idx]
                        break
                    rows = res[ea]["rows"]
                    if rows:
                        ea_folder = os.path.join(base, ea)
                        os.makedirs(ea_folder, exist_ok=True)
                        rel = os.path.join(safe_path(parts), ea, f"{ea}.xlsx")
                        try:
                            write_ea_workbook(headers, rows, os.path.join(ea_folder, f"{ea}.xlsx"), ea)
                            result["written"] += 1
                            log(f"  OK  {rel}  ({len(rows)} rows, {res[ea]['source']})")
                        except PermissionError:
                            log(f"  !! Could not save {rel} - is it open in Excel?")
                            result["not_saved"] += 1
                            statuses[ea] = STATUS_NOT_SAVED
                    done += 1
                    progress(done, total)

            for ea in processed:
                r = res[ea]
                if r["source"]:
                    result["sources"][r["source"]] = result["sources"].get(r["source"], 0) + 1
                elif statuses[ea] == STATUS_MISSING_ALL:
                    result["missing"] += 1
                else:
                    result["empty"] += 1
                result["dropped"] += r["dropped"]
                result["duplicates"] += len(r["dups"])
                records.append((region, ink, int(ea), r["source"],
                                *[r["counts"][lab] for lab in labels], r["dropped"],
                                len(r["rows"]) if statuses[ea] == STATUS_OK else 0,
                                len(r["dups"]), statuses[ea]))
            if result["cancelled"]:
                break

        if result["cancelled"]:
            log("\n** Cancelled by user **")
        if records:
            name = multi_report_name(labels)
            report = os.path.join(output_folder, name)
            try:
                write_multi_report(records, labels, report, dup_records)
                result["report"] = report
                log(f"\nSource report: {name}  ({len(records)} EAs listed, "
                    f"{len(dup_records)} possible duplicate(s) to check)")
            except PermissionError:
                log(f"\n!! Could not save {name} - is it open in Excel?")
    finally:
        ms.close()
    return result


# ----------------------------------------------------------------------------
# GUI
# ----------------------------------------------------------------------------
class InkhundlaPicker(ttk.Frame):
    """
    Region dropdown + scrollable tick-box list of tinkhundla, with its own
    set of ticks. Ticks are kept when you switch region, so one run can mix
    tinkhundla from different regions. `self.bottom` is a frame the owning
    tab can put its own options into; the selection count sits on its right.
    """

    def __init__(self, parent, hint):
        super().__init__(parent)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)

        self.region_var = tk.StringVar()
        self.vars = {(region, ink): tk.BooleanVar(value=False)
                     for region, inks in LOOKUP.items() for ink in inks}

        top = ttk.Frame(self)
        top.grid(row=0, column=0, sticky="ew", pady=(10, 4))
        ttk.Label(top, text="Region:").pack(side="left")
        combo = ttk.Combobox(top, textvariable=self.region_var, state="readonly",
                             width=24, values=list(LOOKUP.keys()))
        combo.pack(side="left", padx=8)
        combo.bind("<<ComboboxSelected>>", lambda e: self.render())
        ttk.Button(top, text="Tick all in region", command=lambda: self.set_region(True)
                   ).pack(side="left", padx=4)
        ttk.Button(top, text="Untick region", command=lambda: self.set_region(False)
                   ).pack(side="left", padx=4)
        ttk.Button(top, text="Tick ALL regions", command=self.tick_all
                   ).pack(side="left", padx=(12, 4))
        ttk.Button(top, text="Clear ALL", command=self.clear_all
                   ).pack(side="left", padx=4)

        if hint:
            ttk.Label(self, text=hint, foreground="#555555").grid(row=1, column=0, sticky="w")

        holder = ttk.Frame(self)
        holder.grid(row=2, column=0, sticky="nsew", pady=6)
        holder.rowconfigure(0, weight=1)
        holder.columnconfigure(0, weight=1)
        # small requested height: the list scrolls, and the Log below keeps its space
        self.canvas = tk.Canvas(holder, highlightthickness=0, height=120)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        vbar = ttk.Scrollbar(holder, orient="vertical", command=self.canvas.yview)
        vbar.grid(row=0, column=1, sticky="ns")
        self.canvas.configure(yscrollcommand=vbar.set)
        self.box_frame = ttk.Frame(self.canvas)
        window = self.canvas.create_window((0, 0), window=self.box_frame, anchor="nw")
        self.box_frame.bind(
            "<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind(
            "<Configure>", lambda e: self.canvas.itemconfig(window, width=e.width))

        self.bottom = ttk.Frame(self)
        self.bottom.grid(row=3, column=0, sticky="ew", pady=(0, 8))
        self.count_label = ttk.Label(self.bottom, text="Nothing selected")
        self.count_label.pack(side="right")

        if LOOKUP:
            self.region_var.set(list(LOOKUP.keys())[0])
        self.render()

    def render(self):
        for child in self.box_frame.winfo_children():
            child.destroy()
        region = self.region_var.get()
        if region not in LOOKUP:
            return
        cols = 3
        for i, (ink, (code, eas)) in enumerate(LOOKUP[region].items()):
            ttk.Checkbutton(
                self.box_frame,
                text=f"{ink}  [{code}]  -  {len(eas)} EAs",
                variable=self.vars[(region, ink)],
                command=self.update_count,
            ).grid(row=i // cols, column=i % cols, sticky="w", padx=6, pady=3)
        for c in range(cols):
            self.box_frame.columnconfigure(c, weight=1)
        self.canvas.yview_moveto(0)
        self.update_count()

    def set_region(self, value):
        region = self.region_var.get()
        for ink in LOOKUP.get(region, {}):
            self.vars[(region, ink)].set(value)
        self.update_count()

    def clear_all(self):
        for var in self.vars.values():
            var.set(False)
        self.update_count()

    def tick_all(self):
        for var in self.vars.values():
            var.set(True)
        self.update_count()

    def selected(self):
        """[(region, inkhundla, [eas]), ...] across every region, in lookup order."""
        return [(region, ink, eas)
                for region, inks in LOOKUP.items()
                for ink, (code, eas) in inks.items()
                if self.vars[(region, ink)].get()]

    def update_count(self):
        chosen = self.selected()
        region = self.region_var.get()
        here = sum(1 for r, _i, _e in chosen if r == region)
        total_eas = sum(len(e) for _r, _i, e in chosen)
        self.count_label.config(
            text=f"{here} ticked in {region}   |   TOTAL: {len(chosen)} inkhundla, {total_eas} EAs")


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("CSDB -> EXCEL Extractor")
        # fits a 768-pixel-high laptop screen; maximise the window for more room
        self.geometry("940x720")
        self.minsize(800, 600)

        self.source_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.ealist_var = tk.StringVar()
        self.sorted_list_var = tk.StringVar()
        self.single_ea_var = tk.StringVar()
        self.region_var = tk.StringVar()
        self.group_var = tk.BooleanVar(value=True)
        self.with_region_var = tk.BooleanVar(value=False)
        self.keep_unmatched_var = tk.BooleanVar(value=True)
        self.merged_region_var = tk.BooleanVar(value=False)
        self.phc_source_var = tk.StringVar()
        self.agric_source_var = tk.StringVar()
        self.combo_mode_var = tk.StringVar(value="per_ea")
        self.combo_region_var = tk.BooleanVar(value=False)
        self.merge_out_var = tk.StringVar()
        self.merge_use_var = tk.BooleanVar(value=True)
        self.resticker_on_var = tk.BooleanVar(value=False)
        self.resticker_var = tk.StringVar()
        self.resticker_eas_var = tk.StringVar()
        self._resticker_scan_eas = []
        self.ea_rule_var = tk.StringVar(value=EA_RULE_COMBINE)
        self.multi_rule_var = tk.StringVar(value=EA_RULE_MOST)     # tabs 7 + 8
        self.sheet_src_var = tk.StringVar(value="file")            # tab 7: file / csdb
        self._rs_extra = []                                        # restickering widgets, tabs 7 + 8
        self._rule_hints = []
        self.region_tick_vars = {r: tk.BooleanVar(value=False) for r in LOOKUP}
        self.region_agric_var = tk.BooleanVar(value=False)
        self.sheet_path_var = tk.StringVar()
        self.sheet_name_var = tk.StringVar()
        self.sheet_header_var = tk.StringVar(value="1")
        self.sheet_ea_var = tk.StringVar()
        self.sheet_info_var = tk.StringVar(value="Pick an Excel or CSV file.")
        self.sheet_scope_var = tk.StringVar(value="all")
        self.sheet_layout_var = tk.StringVar(value=SPLIT_PER_EA)
        self.sheet_region_var = tk.BooleanVar(value=False)
        self.sheet_rename_var = tk.BooleanVar(value=True)
        self.status_var = tk.StringVar(value="Ready.")

        # one BooleanVar per (region, inkhundla) - ticks survive region switches
        self.ink_vars = {}
        for region, inks in LOOKUP.items():
            for ink in inks:
                self.ink_vars[(region, ink)] = tk.BooleanVar(value=False)

        self.msg_queue = queue.Queue()
        self.worker = None
        self.cancel_flag = threading.Event()

        self._build_ui()
        self.after(100, self._drain_queue)

    # -- layout ------------------------------------------------------------
    def _build_ui(self):
        pad = {"padx": 8, "pady": 4}

        common = ttk.LabelFrame(self, text="Common settings")
        common.pack(fill="x", padx=10, pady=(10, 4))
        common.columnconfigure(1, weight=1)

        self.source_label = ttk.Label(common, text="1. Source CSDB file:")
        self.source_label.grid(row=0, column=0, sticky="w", **pad)
        self.source_entry = ttk.Entry(common, textvariable=self.source_var)
        self.source_entry.grid(row=0, column=1, sticky="ew", **pad)
        self.source_btn = ttk.Button(common, text="Browse...", command=self.pick_source)
        self.source_btn.grid(row=0, column=2, **pad)

        ttk.Label(common, text="2. Output folder:").grid(row=1, column=0, sticky="w", **pad)
        ttk.Entry(common, textvariable=self.output_var).grid(row=1, column=1, sticky="ew", **pad)
        ttk.Button(common, text="Browse...", command=self.pick_output).grid(row=1, column=2, **pad)

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=10, pady=4)

        self.tab_single = ttk.Frame(self.nb)
        self.tab_batch = ttk.Frame(self.nb)
        self.tab_list = ttk.Frame(self.nb)
        self.tab_sorted = ttk.Frame(self.nb)
        self.tab_merged = ttk.Frame(self.nb)
        self.tab_region = ttk.Frame(self.nb)
        self.tab_sheet = ttk.Frame(self.nb)
        self.tab_combined = ttk.Frame(self.nb)
        self.nb.add(self.tab_single, text=" Single EA ")
        self.nb.add(self.tab_batch, text=" Batch (Inkhundla) ")
        self.nb.add(self.tab_list, text=" Batch + EA List ")
        self.nb.add(self.tab_sorted, text=" EA List -> Inkhundla ")
        self.nb.add(self.tab_merged, text=" Merged (Inkhundla) ")
        self.nb.add(self.tab_region, text=" Region (one file) ")
        self.nb.add(self.tab_sheet, text=" Excel / CSV source ")
        self.nb.add(self.tab_combined, text=" PHC + Agric ")
        self.tab_csdbmerge = ttk.Frame(self.nb)
        self.nb.add(self.tab_csdbmerge, text=" Merge CSDB (PHC + Agric) ")

        self._build_single_tab()
        self._build_batch_tab()
        self._build_list_tab()
        self._build_sorted_tab()
        self._build_merged_tab()
        self._build_region_tab()
        self._build_sheet_tab()
        self._build_combined_tab()
        self._build_csdbmerge_tab()
        self.nb.bind("<<NotebookTabChanged>>", self._on_tab_changed)

        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=10, pady=(4, 0))
        self.run_btn = ttk.Button(bar, text="RUN EXTRACTION", command=self.start_extraction)
        self.run_btn.pack(side="left")
        self.cancel_btn = ttk.Button(bar, text="Cancel", command=self.cancel_extraction,
                                     state="disabled")
        self.cancel_btn.pack(side="left", padx=6)
        ttk.Button(bar, text="Open output folder", command=self.open_output).pack(side="left", padx=6)
        self.progress = ttk.Progressbar(bar, mode="determinate", length=260)
        self.progress.pack(side="right")

        logframe = ttk.LabelFrame(self, text="Log")
        logframe.pack(fill="both", expand=True, padx=10, pady=8)
        self.log_text = tk.Text(logframe, height=4, wrap="none")
        scroll = ttk.Scrollbar(logframe, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scroll.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        status = ttk.Label(self, textvariable=self.status_var, relief="sunken", anchor="w")
        status.pack(fill="x", side="bottom")

        # Pack order = priority when the window is short (e.g. a 768-pixel laptop
        # screen): the status line, Log and RUN buttons always keep their space and
        # the tabs take what is left, so the RUN button can never be pushed off-screen.
        for widget in (self.nb, bar, logframe, status):
            widget.pack_forget()
        status.pack(fill="x", side="bottom")
        logframe.pack(side="bottom", fill="both", expand=True, padx=10, pady=(4, 6))
        bar.pack(side="bottom", fill="x", padx=10, pady=(4, 0))
        self.nb.pack(fill="both", expand=True, padx=10, pady=4)

        total_eas = sum(len(v[1]) for inks in LOOKUP.values() for v in inks.values())
        total_ink = sum(len(inks) for inks in LOOKUP.values())
        self.status_var.set(
            f"Lookup built in: {len(LOOKUP)} regions, {total_ink} tinkhundla, {total_eas} EAs.")

    def _build_single_tab(self):
        f = self.tab_single
        ttk.Label(f, text="Enter one EA code (9 digits), then press RUN EXTRACTION."
                  ).grid(row=0, column=0, columnspan=3, sticky="w", padx=8, pady=(12, 2))
        ttk.Label(f, text="EA code:").grid(row=1, column=0, sticky="w", padx=8, pady=6)
        ttk.Entry(f, textvariable=self.single_ea_var, width=20, font=("Consolas", 12)).grid(
            row=1, column=1, sticky="w", padx=8, pady=6)
        ttk.Label(f, text="e.g. 101100010").grid(row=1, column=2, sticky="w")
        ttk.Label(
            f,
            text="Shorter codes are padded with leading zeros automatically.\n"
                 "Output goes to:  <output folder>/<EA>/<EA>.xlsx",
            foreground="#555555", justify="left"
        ).grid(row=2, column=0, columnspan=3, sticky="w", padx=8, pady=(10, 0))

    def _build_batch_tab(self):
        f = self.tab_batch
        f.columnconfigure(0, weight=1)
        f.rowconfigure(2, weight=1)

        top = ttk.Frame(f)
        top.grid(row=0, column=0, sticky="ew", padx=8, pady=(10, 4))
        ttk.Label(top, text="Region:").pack(side="left")
        self.region_combo = ttk.Combobox(top, textvariable=self.region_var, state="readonly",
                                         width=24, values=list(LOOKUP.keys()))
        self.region_combo.pack(side="left", padx=8)
        self.region_combo.bind("<<ComboboxSelected>>", lambda e: self.render_inkhundlas())
        ttk.Button(top, text="Tick all in region", command=lambda: self.set_region_ticks(True)
                   ).pack(side="left", padx=4)
        ttk.Button(top, text="Untick region", command=lambda: self.set_region_ticks(False)
                   ).pack(side="left", padx=4)
        ttk.Button(top, text="Clear ALL regions", command=self.clear_all_ticks
                   ).pack(side="left", padx=12)

        ttk.Label(f, text="Tick every inkhundla you want. Ticks are kept when you switch region, "
                          "so you can mix tinkhundla from different regions in one run.",
                  foreground="#555555").grid(row=1, column=0, sticky="w", padx=8)

        # scrollable checkbox area
        holder = ttk.Frame(f)
        holder.grid(row=2, column=0, sticky="nsew", padx=8, pady=6)
        holder.rowconfigure(0, weight=1)
        holder.columnconfigure(0, weight=1)
        self.canvas = tk.Canvas(holder, highlightthickness=0)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        vbar = ttk.Scrollbar(holder, orient="vertical", command=self.canvas.yview)
        vbar.grid(row=0, column=1, sticky="ns")
        self.canvas.configure(yscrollcommand=vbar.set)
        self.ink_frame = ttk.Frame(self.canvas)
        self.canvas_window = self.canvas.create_window((0, 0), window=self.ink_frame, anchor="nw")
        self.ink_frame.bind(
            "<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind(
            "<Configure>", lambda e: self.canvas.itemconfig(self.canvas_window, width=e.width))
        self.canvas.bind_all("<MouseWheel>", self._on_wheel)
        self.canvas.bind_all("<Button-4>", self._on_wheel)
        self.canvas.bind_all("<Button-5>", self._on_wheel)

        bottom = ttk.Frame(f)
        bottom.grid(row=3, column=0, sticky="ew", padx=8, pady=(0, 8))
        ttk.Checkbutton(bottom, text="Put each inkhundla's EAs in its own folder",
                        variable=self.group_var).pack(side="left")
        self.batch_count = ttk.Label(bottom, text="Nothing selected")
        self.batch_count.pack(side="right")

        if LOOKUP:
            self.region_var.set(list(LOOKUP.keys())[0])
        self.render_inkhundlas()

    def _build_list_tab(self):
        f = self.tab_list
        f.columnconfigure(1, weight=1)
        f.rowconfigure(2, weight=1)
        ttk.Label(f, text="Select a text file with one EA code per line (the original mode)."
                  ).grid(row=0, column=0, columnspan=3, sticky="w", padx=8, pady=(12, 2))
        ttk.Label(f, text="EA list file:").grid(row=1, column=0, sticky="w", padx=8, pady=6)
        ttk.Entry(f, textvariable=self.ealist_var).grid(row=1, column=1, sticky="ew", padx=8, pady=6)
        ttk.Button(f, text="Browse...", command=self.pick_ealist).grid(row=1, column=2, padx=8)
        self.list_preview = tk.Text(f, height=10, wrap="none")
        self.list_preview.grid(row=2, column=0, columnspan=3, sticky="nsew", padx=8, pady=(8, 8))

    def _build_sorted_tab(self):
        f = self.tab_sorted
        f.columnconfigure(1, weight=1)
        f.rowconfigure(4, weight=1)

        ttk.Label(f, text="Same text file as the previous tab, but every EA is filed under the "
                          "inkhundla it belongs to, using the built-in lookup."
                  ).grid(row=0, column=0, columnspan=3, sticky="w", padx=8, pady=(12, 2))

        ttk.Label(f, text="EA list file:").grid(row=1, column=0, sticky="w", padx=8, pady=6)
        ttk.Entry(f, textvariable=self.sorted_list_var).grid(
            row=1, column=1, sticky="ew", padx=8, pady=6)
        ttk.Button(f, text="Browse...", command=self.pick_sorted_list).grid(row=1, column=2, padx=8)

        opts = ttk.Frame(f)
        opts.grid(row=2, column=0, columnspan=3, sticky="w", padx=8, pady=(0, 4))
        ttk.Checkbutton(opts, text="Add a Region folder above the Inkhundla folder",
                        variable=self.with_region_var,
                        command=self.preview_sorted_list).pack(side="left")
        ttk.Checkbutton(opts, text=f"Send EAs missing from the lookup to '{UNMATCHED_FOLDER}'",
                        variable=self.keep_unmatched_var,
                        command=self.preview_sorted_list).pack(side="left", padx=16)

        self.sorted_hint = ttk.Label(f, text="Output:  <output folder>/<Inkhundla>/<EA>/<EA>.xlsx",
                                     foreground="#555555")
        self.sorted_hint.grid(row=3, column=0, columnspan=3, sticky="w", padx=8, pady=(0, 4))

        self.sorted_preview = tk.Text(f, height=12, wrap="none")
        self.sorted_preview.grid(row=4, column=0, columnspan=3, sticky="nsew", padx=8, pady=(4, 8))

    def _build_merged_tab(self):
        f = self.tab_merged
        f.columnconfigure(0, weight=1)
        f.rowconfigure(1, weight=1)

        ttk.Label(f, text="Each ticked inkhundla becomes ONE Excel file: every EA's rows on one "
                          "sheet, plus an 'EA Summary' sheet.", wraplength=840, justify="left"
                  ).grid(row=0, column=0, sticky="w", padx=8, pady=(12, 0))

        self.merged_picker = InkhundlaPicker(
            f, hint="Ticks here are separate from the Batch (Inkhundla) tab, and are kept "
                    "when you switch region.")
        self.merged_picker.grid(row=1, column=0, sticky="nsew", padx=8)

        ttk.Checkbutton(self.merged_picker.bottom, text="Put each file in a Region folder",
                        variable=self.merged_region_var,
                        command=self._update_merged_hint).pack(side="left")

        self.merged_hint = ttk.Label(f, foreground="#555555")
        self.merged_hint.grid(row=2, column=0, sticky="w", padx=8, pady=(0, 6))
        self._update_merged_hint()

    def _update_merged_hint(self):
        self.merged_hint.config(
            text="Output:  <output folder>/<Region>/<Inkhundla>.xlsx"
            if self.merged_region_var.get()
            else "Output:  <output folder>/<Inkhundla>.xlsx      e.g.  North Area 1.xlsx")

    def _build_region_tab(self):
        f = self.tab_region
        f.columnconfigure(1, weight=1)

        ttk.Label(f, text="Each ticked region becomes ONE Excel file with every household in the "
                          "region on one sheet (inkhundla by inkhundla, EA by EA), plus an "
                          "'Inkhundla Summary' and an 'EA Summary' sheet. Uses the Source CSDB above.",
                  wraplength=840, justify="left"
                  ).grid(row=0, column=0, columnspan=3, sticky="w", padx=8, pady=(12, 6))

        box = ttk.LabelFrame(f, text=" Regions ")
        box.grid(row=1, column=0, columnspan=3, sticky="ew", padx=8, pady=4)
        for region, var in self.region_tick_vars.items():
            n_eas = sum(len(eas) for _code, eas in LOOKUP[region].values())
            ttk.Checkbutton(box, text=f"{region} ({n_eas} EAs)",
                            variable=var).pack(side="left", padx=(8, 10), pady=6)
        ttk.Button(box, text="All", width=6,
                   command=lambda: [v.set(True) for v in self.region_tick_vars.values()]
                   ).pack(side="right", padx=4)
        ttk.Button(box, text="None", width=6,
                   command=lambda: [v.set(False) for v in self.region_tick_vars.values()]
                   ).pack(side="right", padx=4)

        ttk.Checkbutton(f, text="Also add the AGRIC file - the Source CSDB above is "
                                "then used as the PHC file", variable=self.region_agric_var,
                        command=self._region_agric_state
                        ).grid(row=2, column=0, columnspan=3, sticky="w", padx=8, pady=(8, 2))
        self.region_agric_label = ttk.Label(f, text="AGRIC CSDB:")
        self.region_agric_label.grid(row=3, column=0, sticky="w", padx=(28, 8), pady=2)
        self.region_agric_entry = ttk.Entry(f, textvariable=self.agric_source_var)
        self.region_agric_entry.grid(row=3, column=1, sticky="ew", padx=8, pady=2)
        self.region_agric_btn = ttk.Button(f, text="Browse...", command=lambda: self.pick_csdb(
            self.agric_source_var, "Select the AGRIC CSDB"))
        self.region_agric_btn.grid(row=3, column=2, padx=8, pady=2)
        self.region_rule_box = self._build_rule_choice(f)
        self.region_rule_box.grid(row=4, column=0, columnspan=3, sticky="ew", padx=(28, 8),
                                  pady=(4, 2))
        self._region_agric_state()

        ttk.Label(f, foreground="#555555",
                  text=f"Output:  <output folder>/<Region>{REGION_FILE_SUFFIX}      "
                       f"e.g.  North{REGION_FILE_SUFFIX}"
                  ).grid(row=5, column=0, columnspan=3, sticky="w", padx=8, pady=(8, 6))

    def _region_agric_state(self):
        state = "normal" if self.region_agric_var.get() else "disabled"
        for widget in (self.region_agric_label, self.region_agric_entry, self.region_agric_btn):
            widget.config(state=state)

        def walk(widget):
            for child in widget.winfo_children():
                try:
                    child.config(state=state)
                except tk.TclError:
                    pass
                walk(child)
        walk(self.region_rule_box)

    def _collect_region(self, source, output):
        """Validate the Region tab. Returns worker args, or None."""
        regions = [r for r, var in self.region_tick_vars.items() if var.get()]
        if not regions:
            messagebox.showwarning("Region", "Tick at least one region.")
            return None
        agric = None
        if self.region_agric_var.get():
            agric = self.agric_source_var.get().strip()
            if not agric or not os.path.isfile(agric):
                messagebox.showwarning("Region", "Select a valid AGRIC CSDB file, or untick "
                                                 "'Also add the AGRIC file'.")
                return None
            try:
                same = os.path.samefile(source, agric)
            except OSError:
                same = os.path.normcase(os.path.abspath(source)) == \
                    os.path.normcase(os.path.abspath(agric))
            if same:
                messagebox.showwarning("Region", "The Source CSDB and the AGRIC file are the same "
                                                 "file. Pick the file from each server.")
                return None
        clash = [r for r in regions
                 if os.path.exists(os.path.join(output, f"{safe_name(r)}{REGION_FILE_SUFFIX}"))]
        if clash and not messagebox.askyesno(
                "Region", "These files already exist and will be replaced:\n\n"
                + "\n".join(f"{safe_name(r)}{REGION_FILE_SUFFIX}" for r in clash)
                + "\n\nContinue?"):
            return None
        return (source, output, regions, agric, self.ea_rule_var.get())

    def _build_sheet_tab(self):
        f = self.tab_sheet
        f.columnconfigure(0, weight=1)
        f.rowconfigure(3, weight=1)

        kind = ttk.Frame(f)
        kind.grid(row=1, column=0, sticky="w", padx=8, pady=(6, 2))
        ttk.Label(kind, text="Split per EA / inkhundla / region.   Source:").pack(side="left")
        ttk.Radiobutton(kind, text="Excel / CSV file", value="file", variable=self.sheet_src_var,
                        command=self._sheet_source_mode).pack(side="left", padx=(8, 4))
        ttk.Radiobutton(kind, text="CSDB files (PHC + AGRIC + RESTICKERING)", value="csdb",
                        variable=self.sheet_src_var, command=self._sheet_source_mode
                        ).pack(side="left", padx=4)

        # -- Excel / CSV file --------------------------------------------
        self.sheet_file_box = ttk.LabelFrame(f, text=" Excel / CSV file ")
        fb = self.sheet_file_box
        fb.columnconfigure(1, weight=1)
        ttk.Label(fb, text="Excel / CSV file:").grid(row=0, column=0, sticky="w", padx=6, pady=2)
        ttk.Entry(fb, textvariable=self.sheet_path_var).grid(row=0, column=1, sticky="ew", padx=6, pady=2)
        ttk.Button(fb, text="Browse...", command=self.pick_sheet_file).grid(row=0, column=2, padx=6, pady=2)
        line = ttk.Frame(fb)
        line.grid(row=1, column=0, columnspan=3, sticky="w", padx=6, pady=2)
        ttk.Label(line, text="Sheet:").pack(side="left")
        self.sheet_combo = ttk.Combobox(line, textvariable=self.sheet_name_var, state="disabled",
                                        width=16)
        self.sheet_combo.pack(side="left", padx=(4, 14))
        self.sheet_combo.bind("<<ComboboxSelected>>", lambda e: self.read_sheet_columns(auto=True))
        ttk.Label(line, text="Header row:").pack(side="left")
        ttk.Spinbox(line, from_=1, to=100, width=5, textvariable=self.sheet_header_var
                    ).pack(side="left", padx=(4, 14))
        ttk.Label(line, text="EA column:").pack(side="left")
        self.sheet_ea_combo = ttk.Combobox(line, textvariable=self.sheet_ea_var, state="readonly",
                                           width=22)
        self.sheet_ea_combo.pack(side="left", padx=(4, 14))
        ttk.Button(line, text="Read columns", command=lambda: self.read_sheet_columns(auto=False)
                   ).pack(side="left")
        ttk.Label(fb, textvariable=self.sheet_info_var, foreground="#1F4E79"
                  ).grid(row=2, column=0, columnspan=3, sticky="w", padx=6, pady=(2, 4))

        # -- CSDB files ----------------------------------------------------
        self.sheet_csdb_box = self._build_sources_box(f, "optional")

        which = ttk.LabelFrame(f, text=" Which EAs ")
        which.grid(row=3, column=0, sticky="nsew", padx=8, pady=2)
        which.columnconfigure(0, weight=1)
        which.rowconfigure(1, weight=1)
        top = ttk.Frame(which)
        top.grid(row=0, column=0, sticky="w", padx=6, pady=(4, 0))
        self.sheet_all_radio = ttk.Radiobutton(top, text="Every EA in the file", value="all",
                                               variable=self.sheet_scope_var)
        self.sheet_all_radio.pack(side="left")
        ttk.Radiobutton(top, text="Only the tinkhundla ticked below", value="ticked",
                        variable=self.sheet_scope_var).pack(side="left", padx=16)
        self.sheet_picker = InkhundlaPicker(which, hint="")
        self.sheet_picker.grid(row=1, column=0, sticky="nsew", padx=6)

        opts = ttk.Frame(f)
        opts.grid(row=4, column=0, sticky="w", padx=8, pady=(4, 0))
        ttk.Label(opts, text="Output:").pack(side="left")
        for text, value in (("One file per EA", SPLIT_PER_EA),
                            ("One file per inkhundla", SPLIT_PER_INK),
                            ("One file per region", SPLIT_PER_REGION)):
            ttk.Radiobutton(opts, text=text, value=value, variable=self.sheet_layout_var,
                            command=self._update_sheet_hint).pack(side="left", padx=(8, 4))
        ttk.Checkbutton(opts, text="Region folder on top", variable=self.sheet_region_var,
                        command=self._update_sheet_hint).pack(side="left", padx=(14, 0))
        last = ttk.Frame(f)
        last.grid(row=5, column=0, sticky="ew", padx=8, pady=(2, 6))
        ttk.Checkbutton(last, text="Rename columns to 'VAR: LABEL'", variable=self.sheet_rename_var
                        ).pack(side="left")
        self.sheet_hint = ttk.Label(last, foreground="#555555")
        self.sheet_hint.pack(side="left", padx=(16, 0))
        self._update_sheet_hint()
        self._sheet_source_mode()

    def _sheet_source_mode(self):
        """Show the Excel / CSV fields or the CSDB fields, whichever is chosen."""
        csdb = self.sheet_src_var.get() == "csdb"
        if csdb:
            self.sheet_file_box.grid_remove()
            self.sheet_csdb_box.grid(row=2, column=0, sticky="ew", padx=8, pady=2)
            self.sheet_all_radio.config(text="Every EA in the CSDB files")
            if not self.phc_source_var.get().strip() and self.source_var.get().strip():
                self.phc_source_var.set(self.source_var.get().strip())
        else:
            self.sheet_csdb_box.grid_remove()
            self.sheet_file_box.grid(row=2, column=0, sticky="ew", padx=8, pady=2)
            self.sheet_all_radio.config(text="Every EA in the file")

    def _update_sheet_hint(self):
        region = "<Region>/" if self.sheet_region_var.get() else ""
        layout = self.sheet_layout_var.get()
        if layout == SPLIT_PER_REGION:
            text = f"<output folder>/<Region>{REGION_FILE_SUFFIX}"
        elif layout == SPLIT_PER_INK:
            text = f"<output folder>/{region}<Inkhundla>.xlsx"
        else:
            text = f"<output folder>/{region}<Inkhundla>/<EA>/<EA>.xlsx"
        self.sheet_hint.config(text=f"Output:  {text}      + {SPLIT_REPORT_NAME}")

    def pick_sheet_file(self):
        path = filedialog.askopenfilename(title="Select the Excel or CSV file",
                                          filetypes=SHEET_FILETYPES)
        if path:
            self.sheet_path_var.set(path)
            self.sheet_name_var.set("")
            self.read_sheet_columns(auto=True)

    def read_sheet_columns(self, auto=True):
        """Find the sheets, header row and EA column - in the background (big files are slow)."""
        path = self.sheet_path_var.get().strip()
        if not path or not os.path.isfile(path):
            self.sheet_info_var.set("Pick an Excel or CSV file.")
            return
        header = None
        if not auto:
            try:
                header = max(1, int(self.sheet_header_var.get()))
            except ValueError:
                header = None
        sheet = self.sheet_name_var.get().strip() or None
        self.sheet_info_var.set("Reading the file's columns...")

        def work():
            try:
                sheets = spreadsheet_sheets(path)
                use = sheet if sheet in sheets else (sheets[0] if sheets else None)
                info = inspect_spreadsheet(path, use, header)
                self.msg_queue.put(("sheet_info", (path, sheets, use, info)))
            except SourceFileError as exc:
                self.msg_queue.put(("sheet_error", str(exc)))
            except Exception as exc:
                self.msg_queue.put(("sheet_error", f"Could not read the file: {exc}"))

        threading.Thread(target=work, daemon=True).start()

    def _show_sheet_info(self, payload):
        path, sheets, sheet, info = payload
        if path != self.sheet_path_var.get().strip():
            return                                    # a different file was picked meanwhile
        self.sheet_combo.config(values=sheets, state="readonly" if sheets else "disabled")
        self.sheet_name_var.set(sheet or "")
        self.sheet_header_var.set(str(info["header_row"]))
        names = [n for _p, n in info["columns"]]
        self.sheet_ea_combo.config(values=names)
        if info["ea_index"] is not None:
            self.sheet_ea_var.set(names[info["ea_index"]])
            found = (f"EA column: '{names[info['ea_index']]}' - {info['ea_share']:.0%} of the first "
                     f"{info['sample_rows']:,} rows are EA codes in the lookup.")
        else:
            self.sheet_ea_var.set("")
            found = "No EA column found - pick it from the 'EA column' list."
        self.sheet_info_var.set(f"{len(names)} columns, header on row {info['header_row']}.  {found}")

    def _collect_sheet(self, output):
        """Validate the Excel / CSV tab. Returns worker args, or None."""
        title = "Excel / CSV source"
        if self.sheet_src_var.get() == "csdb":
            if not output:
                messagebox.showwarning("Output", "Select an output folder.")
                return None
            selected = None
            if self.sheet_scope_var.get() == "ticked":
                chosen = self.sheet_picker.selected()
                if not chosen:
                    messagebox.showwarning(title, "Tick at least one inkhundla, or choose "
                                                  "'Every EA in the CSDB files'.")
                    return None
                selected = {ea for _r, _i, eas in chosen for ea in eas}
            got = self._collect_sources(title, need_second=False)
            if not got:
                return None
            sources, only = got
            multi = {"sources": sources, "rule": self.multi_rule_var.get(), "only": only}
            return (None, None, 1, None, output, self.sheet_layout_var.get(),
                    self.sheet_region_var.get(), self.sheet_rename_var.get(), selected, multi)
        path = self.sheet_path_var.get().strip()
        if not path or not os.path.isfile(path):
            messagebox.showwarning(title, "Select the Excel or CSV file to split.")
            return None
        ea_col = self.sheet_ea_var.get().strip()
        if not ea_col:
            messagebox.showwarning(title, "Choose the EA column (press 'Read columns' first).")
            return None
        if not output:
            messagebox.showwarning("Output", "Select an output folder.")
            return None
        try:
            header = max(1, int(self.sheet_header_var.get()))
        except ValueError:
            messagebox.showwarning(title, "The header row must be a number.")
            return None
        selected = None
        if self.sheet_scope_var.get() == "ticked":
            chosen = self.sheet_picker.selected()
            if not chosen:
                messagebox.showwarning(title, "Tick at least one inkhundla, or choose "
                                              "'Every EA in the file'.")
                return None
            selected = {ea for _r, _i, eas in chosen for ea in eas}
        return (path, self.sheet_name_var.get().strip() or None, header, ea_col, output,
                self.sheet_layout_var.get(), self.sheet_region_var.get(),
                self.sheet_rename_var.get(), selected)

    def _build_rule_choice(self, parent):
        """The 'EA in both files' choice - shared by the two two-file tabs."""
        box = ttk.LabelFrame(parent, text=" When an EA is in BOTH files ")
        ttk.Radiobutton(
            box, value=EA_RULE_COMBINE, variable=self.ea_rule_var,
            text="Combine households (recommended) - keep the PHC households AGRIC doesn't have"
        ).pack(anchor="w", padx=8, pady=(4, 0))
        ttk.Label(
            box, foreground="#555555",
            text="      AGRIC wins for the same household: same case ID, or same homestead no. + "
                 "household no. + name.\n      Households that might be duplicates are listed "
                 "in the report for you to check."
        ).pack(anchor="w", padx=8)
        ttk.Radiobutton(
            box, value=EA_RULE_REPLACE, variable=self.ea_rule_var,
            text="Replace the whole EA with AGRIC (drops every PHC household in that EA)"
        ).pack(anchor="w", padx=8, pady=(2, 6))
        return box

    def _build_sources_box(self, parent, agric_note):
        """main + second file + optional RESTICKERING CSDBs and the multi-file rule (tabs 7 and 8).
        The fields are shared with each other and with the Merge CSDB tab."""
        box = ttk.LabelFrame(parent, text=" Source CSDB files ")
        box.columnconfigure(1, weight=1)
        ttk.Label(box, text="PHC CSDB (main server):").grid(row=0, column=0, sticky="w", padx=6, pady=2)
        ttk.Entry(box, textvariable=self.phc_source_var).grid(row=0, column=1, sticky="ew", padx=6, pady=2)
        ttk.Button(box, text="Browse...", command=lambda: self.pick_csdb(
            self.phc_source_var, "Select the PHC CSDB (main server)")
                   ).grid(row=0, column=2, padx=(6, 2), pady=2)

        ttk.Label(box, text=f"AGRIC CSDB ({agric_note}):").grid(row=1, column=0, sticky="w", padx=6, pady=2)
        ttk.Entry(box, textvariable=self.agric_source_var).grid(row=1, column=1, sticky="ew", padx=6, pady=2)
        ttk.Button(box, text="Browse...", command=lambda: self.pick_csdb(
            self.agric_source_var, "Select the AGRIC CSDB")
                   ).grid(row=1, column=2, padx=(6, 2), pady=2)
        ttk.Button(box, text="Clear", width=6, command=lambda: self.agric_source_var.set("")
                   ).grid(row=1, column=3, padx=(2, 6), pady=2)

        ttk.Checkbutton(box, variable=self.resticker_on_var, command=self._resticker_state,
                        text="RESTICKERING CSDB:").grid(row=2, column=0, sticky="w", padx=(2, 6), pady=2)
        rsf = ttk.Frame(box)
        rsf.grid(row=2, column=1, columnspan=3, sticky="ew", padx=(6, 6), pady=2)
        rsf.columnconfigure(0, weight=3)
        rsf.columnconfigure(3, weight=2)
        ent = ttk.Entry(rsf, textvariable=self.resticker_var)
        ent.grid(row=0, column=0, sticky="ew")
        btn = ttk.Button(rsf, text="Browse...", command=lambda: self.pick_csdb(
            self.resticker_var, "Select the RESTICKERING CSDB"))
        btn.grid(row=0, column=1, padx=(6, 10))
        lab2 = ttk.Label(rsf, text="only EAs (blank = all):")
        lab2.grid(row=0, column=2, sticky="w")
        ent2 = ttk.Entry(rsf, textvariable=self.resticker_eas_var)
        ent2.grid(row=0, column=3, sticky="ew", padx=(4, 4))
        load = ttk.Button(rsf, text=".txt...", width=6, command=self.load_resticker_eas)
        load.grid(row=0, column=4)
        self._rs_extra += [ent, btn, lab2, ent2, load]

        rule = ttk.Frame(box)
        rule.grid(row=3, column=0, columnspan=4, sticky="w", padx=6, pady=(4, 6))
        ttk.Label(rule, text="EA in more than one file:").pack(side="left")
        for text, value in (("Most cases", EA_RULE_MOST), ("Combine households", EA_RULE_COMBINE),
                            ("Replace whole EA", EA_RULE_REPLACE)):
            ttk.Radiobutton(rule, text=text, value=value, variable=self.multi_rule_var,
                            command=self._update_rule_hints).pack(side="left", padx=(10, 0))
        rule_hint = ttk.Label(rule, foreground="#1F4E79")
        rule_hint.pack(side="left", padx=(12, 0))
        self._rule_hints.append(rule_hint)
        self._update_rule_hints()
        self._resticker_state()
        return box

    def _update_rule_hints(self):
        """Short reminder of the chosen rule; the full wording is written to the Log on RUN."""
        text = {
            EA_RULE_MOST: "= whole EA from the file with most cases",
            EA_RULE_COMBINE: "= later file wins per household",
            EA_RULE_REPLACE: "= whole EA from the last file",
        }.get(self.multi_rule_var.get(), "")
        for label in self._rule_hints:
            label.config(text=text)

    def _collect_sources(self, title, need_second):
        """Validate the shared main-file / second-file / RESTICKERING fields.
        Returns (sources, only) or None."""
        phc = self.phc_source_var.get().strip()
        agric = self.agric_source_var.get().strip()
        rs = self.resticker_var.get().strip() if self.resticker_on_var.get() else ""
        if not phc or not os.path.isfile(phc):
            messagebox.showwarning(title, "Select a valid PHC CSDB file (main server).")
            return None
        if agric and not os.path.isfile(agric):
            messagebox.showwarning(title, "The AGRIC file doesn't exist. Fix it, or press Clear.")
            return None
        if self.resticker_on_var.get() and (not rs or not os.path.isfile(rs)):
            messagebox.showwarning(title, "Select a valid RESTICKERING CSDB file, or untick "
                                          "'Also use the RESTICKERING CSDB'.")
            return None
        if need_second and not agric and not rs:
            messagebox.showwarning(title, "Select the AGRIC CSDB, or tick 'Also use the "
                                          "RESTICKERING CSDB' - this tab needs at least two files.")
            return None

        def same(a, b):
            try:
                return os.path.samefile(a, b)
            except OSError:
                return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))

        named = [(n, p) for n, p in (("PHC", phc), ("AGRIC", agric), (RESTICKER_LABEL, rs)) if p]
        for i, (n1, p1) in enumerate(named):
            for n2, p2 in named[i + 1:]:
                if same(p1, p2):
                    messagebox.showwarning(title, f"The {n1} and {n2} fields point to the same file.\n"
                                                  f"Pick the file from each server.")
                    return None
        only = {}
        if rs:
            text = self.resticker_eas_var.get().strip()
            if text:
                eas = self.parse_ea_text(text)
                if not eas:
                    messagebox.showwarning(title, "'Only these EAs' has no valid EA codes. "
                                                  "Fix it, or leave it blank for every EA.")
                    return None
                only[RESTICKER_LABEL] = set(eas)
            elif not messagebox.askyesno(
                    title, "'Only these EAs' is blank, so EVERY EA in the Restickering file is "
                           "used - including any real restickering work on that server.\n\n"
                           "Continue with every EA?"):
                return None
        return named, only

    def _build_combined_tab(self):
        f = self.tab_combined
        f.columnconfigure(0, weight=1)
        f.rowconfigure(2, weight=1)

        srcbox = self._build_sources_box(f, "second server")
        srcbox.config(text=" PHC + AGRIC and/or RESTICKERING - EAs in one file come from that file; "
                           "every row gets a DATA SOURCE column ")
        srcbox.grid(row=1, column=0, sticky="ew", padx=8, pady=(6, 2))

        self.combo_picker = InkhundlaPicker(f, hint="")
        self.combo_picker.grid(row=2, column=0, sticky="nsew", padx=8)

        opts = ttk.Frame(f)
        opts.grid(row=3, column=0, sticky="w", padx=8)
        ttk.Label(opts, text="Output:").pack(side="left")
        ttk.Radiobutton(opts, text="One file per EA", value="per_ea",
                        variable=self.combo_mode_var, command=self._update_combo_hint
                        ).pack(side="left", padx=(8, 4))
        ttk.Radiobutton(opts, text="One merged file per inkhundla", value="merged",
                        variable=self.combo_mode_var, command=self._update_combo_hint
                        ).pack(side="left", padx=4)
        ttk.Checkbutton(opts, text="Region folder on top", variable=self.combo_region_var,
                        command=self._update_combo_hint).pack(side="left", padx=(16, 0))

        self.combo_hint = ttk.Label(f, foreground="#555555")
        self.combo_hint.grid(row=4, column=0, sticky="w", padx=8, pady=(2, 6))
        self._update_combo_hint()

    def _update_combo_hint(self):
        region = "<Region>/" if self.combo_region_var.get() else ""
        if self.combo_mode_var.get() == "merged":
            layout = f"<output folder>/{region}<Inkhundla>.xlsx"
        else:
            layout = f"<output folder>/{region}<Inkhundla>/<EA>/<EA>.xlsx"
        self.combo_hint.config(text=f"Output:  {layout}      + a _SOURCE_REPORT_....xlsx")

    def _build_csdbmerge_tab(self):
        f = self.tab_csdbmerge
        f.columnconfigure(1, weight=1)

        ttk.Label(f, text="Makes ONE new CSDB: a copy of the PHC file with the AGRIC (and optional "
                          "RESTICKERING) cases merged in.",
                  wraplength=860, justify="left"
                  ).grid(row=0, column=0, columnspan=3, sticky="w", padx=8, pady=(8, 4))

        ttk.Label(f, text="PHC CSDB (main server):").grid(row=1, column=0, sticky="w", padx=8, pady=2)
        ttk.Entry(f, textvariable=self.phc_source_var).grid(row=1, column=1, sticky="ew", padx=8, pady=2)
        ttk.Button(f, text="Browse...", command=self.pick_merge_phc
                   ).grid(row=1, column=2, padx=8, pady=2)

        ttk.Label(f, text="AGRIC CSDB:").grid(row=2, column=0, sticky="w", padx=8, pady=2)
        ttk.Entry(f, textvariable=self.agric_source_var).grid(row=2, column=1, sticky="ew", padx=8, pady=2)
        ttk.Button(f, text="Browse...", command=lambda: self.pick_csdb(
            self.agric_source_var, "Select the AGRIC CSDB")
                   ).grid(row=2, column=2, padx=8, pady=2)

        # the essential fields first, so a short screen only hides the optional extras
        ttk.Label(f, text="Save merged CSDB as:").grid(row=3, column=0, sticky="w", padx=8, pady=(6, 2))
        ttk.Entry(f, textvariable=self.merge_out_var).grid(
            row=3, column=1, sticky="ew", padx=8, pady=(6, 2))
        ttk.Button(f, text="Save as...", command=self.pick_merge_out
                   ).grid(row=3, column=2, padx=8, pady=(6, 2))

        self._build_rule_choice(f).grid(row=4, column=0, columnspan=3, sticky="ew",
                                        padx=8, pady=(4, 2))

        ttk.Checkbutton(f, text="When done, use the merged file as the Source CSDB for the other tabs",
                        variable=self.merge_use_var
                        ).grid(row=5, column=0, columnspan=3, sticky="w", padx=8, pady=(4, 2))

        self._build_resticker_box(f).grid(row=6, column=0, columnspan=3, sticky="ew",
                                          padx=8, pady=(4, 2))

        ttk.Label(
            f,
            text="- The PHC, AGRIC and Restickering files themselves are not changed.\n"
                 "- The PHC / AGRIC / RESTICKERING fields are shared with tabs 7 and 8; the "
                 "'EA in both files' choice here is shared with the Region tab.\n"
                 f"- A report is saved next to the merged file:  <name>{MERGE_REPORT_SUFFIX}  "
                 "(one per pass when Restickering is added).\n"
                 "- Use the merged file for extraction / export. Don't put it back on a CSWeb "
                 "server to sync from.",
            foreground="#555555", justify="left", wraplength=840
        ).grid(row=7, column=0, columnspan=3, sticky="w", padx=8, pady=(8, 6))

    def _build_resticker_box(self, parent):
        """Optional third file: listing cases that were synced to the Restickering server."""
        box = ttk.LabelFrame(parent, text=" Third file (optional) ")
        box.columnconfigure(1, weight=1)
        ttk.Checkbutton(
            box, variable=self.resticker_on_var, command=self._resticker_state,
            text="Also merge the RESTICKERING CSDB (listing cases a tablet sent to the "
                 "Restickering server)"
        ).grid(row=0, column=0, columnspan=4, sticky="w", padx=6, pady=(4, 2))

        self._rs_widgets = []
        lab = ttk.Label(box, text="RESTICKERING CSDB:")
        lab.grid(row=1, column=0, sticky="w", padx=(24, 6), pady=2)
        ent = ttk.Entry(box, textvariable=self.resticker_var)
        ent.grid(row=1, column=1, sticky="ew", padx=6, pady=2)
        btn = ttk.Button(box, text="Browse...", command=self.pick_resticker)
        btn.grid(row=1, column=2, padx=(6, 2), pady=2)
        scan = ttk.Button(box, text="Scan file", command=self.scan_resticker)
        scan.grid(row=1, column=3, padx=(2, 6), pady=2)

        lab2 = ttk.Label(box, text="Only these EAs:")
        lab2.grid(row=2, column=0, sticky="w", padx=(24, 6), pady=2)
        ent2 = ttk.Entry(box, textvariable=self.resticker_eas_var)
        ent2.grid(row=2, column=1, sticky="ew", padx=6, pady=2)
        load = ttk.Button(box, text="Load .txt...", command=self.load_resticker_eas)
        load.grid(row=2, column=2, padx=(6, 2), pady=2)
        use = ttk.Button(box, text="Use scanned", command=self.use_scanned_eas)
        use.grid(row=2, column=3, padx=(2, 6), pady=2)
        hint = ttk.Label(box, foreground="#555555", justify="left", wraplength=860,
                         text="Blank = every EA. Merged last, so Restickering wins for the same "
                              "household. AGRIC may be left blank.")
        hint.grid(row=3, column=0, columnspan=4, sticky="w", padx=(24, 6), pady=(2, 2))
        self.resticker_scan_box = tk.Text(box, height=4, wrap="none")
        self.resticker_scan_box.grid(row=4, column=0, columnspan=4, sticky="ew",
                                     padx=(24, 6), pady=(2, 6))
        self._rs_widgets = [lab, ent, btn, scan, lab2, ent2, load, use, hint,
                            self.resticker_scan_box]
        self._resticker_state()
        return box

    def _resticker_state(self):
        state = "normal" if self.resticker_on_var.get() else "disabled"
        for w in list(getattr(self, "_rs_widgets", [])) + list(getattr(self, "_rs_extra", [])):
            try:
                w.config(state=state)
            except tk.TclError:
                pass

    def pick_resticker(self):
        self.pick_csdb(self.resticker_var, "Select the RESTICKERING CSDB")
        if self.resticker_var.get().strip():
            self.scan_resticker()

    @staticmethod
    def parse_ea_text(text):
        """EA codes from free text: spaces, commas, semicolons or new lines between them."""
        out = []
        for token in re.split(r"[^0-9]+", text or ""):
            ea = normalise_ea(token)
            if ea and ea not in out:
                out.append(ea)
        return out

    def load_resticker_eas(self):
        path = filedialog.askopenfilename(
            title="EAs to take from the Restickering file (one per line)",
            filetypes=[("Text Files", "*.txt"), ("All Files", "*.*")])
        if path:
            self.resticker_eas_var.set(" ".join(self.read_ealist(path)))

    def use_scanned_eas(self):
        if not self._resticker_scan_eas:
            messagebox.showinfo("Restickering", "Press 'Scan file' first.")
            return
        self.resticker_eas_var.set(" ".join(self._resticker_scan_eas))

    def scan_resticker(self):
        """Look inside the Restickering file (read-only) before merging anything."""
        path = self.resticker_var.get().strip()
        if not path or not os.path.isfile(path):
            messagebox.showwarning("Restickering", "Select the Restickering CSDB first.")
            return
        phc = self.phc_source_var.get().strip()
        agric = self.agric_source_var.get().strip()
        box = self.resticker_scan_box
        box.config(state="normal")
        box.delete("1.0", "end")
        box.insert("end", "Scanning (read-only)...")

        def work():
            try:
                found = scan_csdb_eas(path)
                phc_eas = scan_csdb_eas(phc) if phc and os.path.isfile(phc) else {}
                agric_eas = scan_csdb_eas(agric) if agric and os.path.isfile(agric) else {}
                diffs = compare_structure(phc, path) if phc and os.path.isfile(phc) else None
                self.msg_queue.put(("resticker_scan", (path, found, phc_eas, agric_eas, diffs)))
            except SourceFileError as exc:
                self.msg_queue.put(("resticker_scan_error", str(exc)))
            except Exception as exc:
                self.msg_queue.put(("resticker_scan_error", f"Could not scan the file: {exc}"))

        threading.Thread(target=work, daemon=True).start()

    def _show_resticker_scan(self, payload):
        path, found, phc_eas, agric_eas, diffs = payload
        box = self.resticker_scan_box
        box.config(state="normal")
        box.delete("1.0", "end")
        live = {ea: v for ea, v in found.items() if v[0]}
        self._resticker_scan_eas = sorted(live)
        box.insert("end", f"{len(live)} EA(s) with live cases, "
                          f"{sum(v[0] for v in live.values())} case(s) in total.\n")
        if diffs is None:
            box.insert("end", "(pick the PHC file to also check the dictionary matches)\n")
        elif diffs:
            box.insert("end", "!! STRUCTURE DIFFERS FROM THE PHC FILE - the merge will refuse it "
                              "(different CSPro dictionary?):\n")
            for d in diffs[:8]:
                box.insert("end", f"     {d}\n")
        else:
            box.insert("end", "Same tables / columns as the PHC file - OK to merge.\n")
        box.insert("end", "\nEA         CASES  INKHUNDLA                  ALREADY IN\n")
        for ea in sorted(live):
            hit = EA_INDEX.get(ea)
            where = f"{hit[0]} / {hit[1]}" if hit else "NOT IN LOOKUP"
            also = []
            if phc_eas.get(ea, (0, 0))[0]:
                also.append(f"PHC {phc_eas[ea][0]}")
            if agric_eas.get(ea, (0, 0))[0]:
                also.append(f"AGRIC {agric_eas[ea][0]}")
            box.insert("end", f"{ea}  {live[ea][0]:>5}  {where[:26]:<26} "
                              f"{', '.join(also) or '-'}\n")
        box.see("1.0")
        if not self.resticker_on_var.get():
            box.config(state="disabled")

    def _default_merge_out(self):
        """Suggest an output name once a main file is known and the field is empty."""
        phc = self.phc_source_var.get().strip()
        if not phc or self.merge_out_var.get().strip():
            return
        folder = self.output_var.get().strip() or os.path.dirname(phc)
        stem = os.path.splitext(os.path.basename(phc))[0]
        self.merge_out_var.set(os.path.join(folder, stem + MERGE_SUFFIX))

    def pick_merge_phc(self):
        self.pick_csdb(self.phc_source_var, "Select the PHC CSDB (main server)")
        self._default_merge_out()

    def pick_merge_out(self):
        current = self.merge_out_var.get().strip()
        path = filedialog.asksaveasfilename(
            title="Save the merged CSDB as",
            defaultextension=".csdb",
            initialdir=os.path.dirname(current) if current else None,
            initialfile=os.path.basename(current) if current else "PHC_AGRIC_MERGED.csdb",
            filetypes=[("CSPro Data Files", "*.csdb"), ("All Files", "*.*")])
        if path:
            self.merge_out_var.set(path)

    def _on_tab_changed(self, _event=None):
        """The shared Source CSDB isn't used by the two two-file tabs - grey it out there."""
        current = self.nb.select()
        merging = current == str(self.tab_csdbmerge)
        combined = current == str(self.tab_combined) or merging
        state = "disabled" if combined or current == str(self.tab_sheet) else "normal"
        for widget in (self.source_label, self.source_entry, self.source_btn):
            widget.config(state=state)
        if (combined or (current == str(self.tab_sheet) and self.sheet_src_var.get() == "csdb")) \
                and not self.phc_source_var.get().strip() and self.source_var.get().strip():
            self.phc_source_var.set(self.source_var.get().strip())
        if merging:
            self._default_merge_out()
        if hasattr(self, "run_btn"):
            self.run_btn.config(text="RUN MERGE" if merging else "RUN EXTRACTION")

    def _on_wheel(self, event):
        current = self.nb.select()
        if current == str(self.tab_batch):
            canvas = self.canvas
        elif current == str(self.tab_merged):
            canvas = self.merged_picker.canvas
        elif current == str(self.tab_combined):
            canvas = self.combo_picker.canvas
        elif current == str(self.tab_sheet):
            canvas = self.sheet_picker.canvas
        else:
            return
        if getattr(event, "num", None) == 4:
            canvas.yview_scroll(-1, "units")
        elif getattr(event, "num", None) == 5:
            canvas.yview_scroll(1, "units")
        else:
            canvas.yview_scroll(int(-event.delta / 120), "units")

    # -- inkhundla checkboxes ---------------------------------------------
    def render_inkhundlas(self):
        for child in self.ink_frame.winfo_children():
            child.destroy()
        region = self.region_var.get()
        if region not in LOOKUP:
            return
        cols = 3
        for i, (ink, (code, eas)) in enumerate(LOOKUP[region].items()):
            cb = ttk.Checkbutton(
                self.ink_frame,
                text=f"{ink}  [{code}]  -  {len(eas)} EAs",
                variable=self.ink_vars[(region, ink)],
                command=self.update_batch_count)
            cb.grid(row=i // cols, column=i % cols, sticky="w", padx=6, pady=3)
        for c in range(cols):
            self.ink_frame.columnconfigure(c, weight=1)
        self.canvas.yview_moveto(0)
        self.update_batch_count()

    def set_region_ticks(self, value):
        region = self.region_var.get()
        for ink in LOOKUP.get(region, {}):
            self.ink_vars[(region, ink)].set(value)
        self.update_batch_count()

    def clear_all_ticks(self):
        for var in self.ink_vars.values():
            var.set(False)
        self.update_batch_count()

    def selected_inkhundlas(self):
        """[(region, inkhundla, [eas]), ...] across every region."""
        out = []
        for region, inks in LOOKUP.items():
            for ink, (code, eas) in inks.items():
                if self.ink_vars[(region, ink)].get():
                    out.append((region, ink, eas))
        return out

    def update_batch_count(self):
        chosen = self.selected_inkhundlas()
        region = self.region_var.get()
        here = sum(1 for r, i, e in chosen if r == region)
        total_eas = sum(len(e) for r, i, e in chosen)
        self.batch_count.config(
            text=f"{here} ticked in {region}   |   TOTAL: {len(chosen)} inkhundla, {total_eas} EAs")

    # -- pickers -----------------------------------------------------------
    def pick_source(self):
        path = filedialog.askopenfilename(
            title="Select the Source CSDB File",
            filetypes=[("CSPro Data Files", "*.csdb"),
                       ("SQLite Files", "*.db *.sqlite"),
                       ("All Files", "*.*")])
        if path:
            self.source_var.set(path)

    def pick_csdb(self, var, title):
        path = filedialog.askopenfilename(
            title=title,
            filetypes=[("CSPro Data Files", "*.csdb"),
                       ("SQLite Files", "*.db *.sqlite"),
                       ("All Files", "*.*")])
        if path:
            var.set(path)

    def pick_output(self):
        path = filedialog.askdirectory(title="Select the Output Folder")
        if path:
            self.output_var.set(path)

    def pick_ealist(self):
        path = filedialog.askopenfilename(
            title="Select EA List Text File (ea_list.txt)",
            filetypes=[("Text Files", "*.txt"), ("All Files", "*.*")])
        if path:
            self.ealist_var.set(path)
            self.preview_ealist()

    def open_output(self):
        folder = self.output_var.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("Output folder", "Pick a valid output folder first.")
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(folder)
            elif sys.platform == "darwin":
                os.system(f'open "{folder}"')
            else:
                os.system(f'xdg-open "{folder}"')
        except Exception as exc:
            messagebox.showerror("Output folder", str(exc))

    # -- ea list -----------------------------------------------------------
    def preview_ealist(self):
        path = self.ealist_var.get().strip()
        self.list_preview.delete("1.0", "end")
        if not path or not os.path.isfile(path):
            return
        eas = self.read_ealist(path)
        self.list_preview.insert("end", f"{len(eas)} EA code(s) in file:\n\n")
        self.list_preview.insert("end", "\n".join(eas))

    def pick_sorted_list(self):
        path = filedialog.askopenfilename(
            title="Select EA List Text File (ea_list.txt)",
            filetypes=[("Text Files", "*.txt"), ("All Files", "*.*")])
        if path:
            self.sorted_list_var.set(path)
            self.preview_sorted_list()

    def preview_sorted_list(self):
        self.sorted_hint.config(
            text="Output:  <output folder>/<Region>/<Inkhundla>/<EA>/<EA>.xlsx"
            if self.with_region_var.get()
            else "Output:  <output folder>/<Inkhundla>/<EA>/<EA>.xlsx")

        box = self.sorted_preview
        box.delete("1.0", "end")
        path = self.sorted_list_var.get().strip()
        if not path or not os.path.isfile(path):
            return

        eas = self.read_ealist(path)
        jobs, unmatched = group_by_inkhundla(
            eas, self.with_region_var.get(), self.keep_unmatched_var.get())

        matched = len(eas) - len(unmatched)
        box.insert("end", f"{len(eas)} EA code(s) read from the file.\n")
        box.insert("end", f"{matched} matched the lookup, sorted into "
                          f"{len([j for j in jobs if j[0][-1] != UNMATCHED_FOLDER])} inkhundla:\n\n")
        for parts, group in jobs:
            if parts[-1] == UNMATCHED_FOLDER:
                continue
            box.insert("end", f"  {os.path.join(*parts)}   -   {len(group)} EA(s)\n")
        if unmatched:
            where = (f"filed under {UNMATCHED_FOLDER}"
                     if self.keep_unmatched_var.get() else "SKIPPED")
            box.insert("end", f"\n  {len(unmatched)} EA(s) not in the lookup ({where}):\n")
            for ea in unmatched:
                box.insert("end", f"      {ea}\n")

    @staticmethod
    def read_ealist(path):
        with open(path, "r", encoding="utf-8-sig", errors="replace") as fh:
            out = []
            for line in fh:
                ea = normalise_ea(line)
                if ea:
                    out.append(ea)
        return out

    # -- run ---------------------------------------------------------------
    def collect_jobs(self):
        """Return a list of (subfolder_or_None, [ea, ...]) for the active tab."""
        tab = self.nb.index(self.nb.select())

        if tab == 0:
            ea = normalise_ea(self.single_ea_var.get())
            if not ea:
                messagebox.showwarning("Single EA", "Type a numeric EA code first.")
                return None
            return [(None, [ea])]

        if tab == 1:
            chosen = self.selected_inkhundlas()
            if not chosen:
                messagebox.showwarning("Batch", "Tick at least one inkhundla.")
                return None
            if self.group_var.get():
                return [(ink, list(eas)) for region, ink, eas in chosen]
            merged = sorted({ea for r, i, eas in chosen for ea in eas})
            return [(None, merged)]

        if tab == 2:
            path = self.ealist_var.get().strip()
            if not path or not os.path.isfile(path):
                messagebox.showwarning("EA list", "Select a valid EA list text file first.")
                return None
            eas = self.read_ealist(path)
            if not eas:
                messagebox.showwarning("EA list", "No usable EA codes were found in that file.")
                return None
            return [(None, eas)]

        # tab 3 - EA list sorted into inkhundla folders
        path = self.sorted_list_var.get().strip()
        if not path or not os.path.isfile(path):
            messagebox.showwarning("EA list", "Select a valid EA list text file first.")
            return None
        eas = self.read_ealist(path)
        if not eas:
            messagebox.showwarning("EA list", "No usable EA codes were found in that file.")
            return None
        jobs, unmatched = group_by_inkhundla(
            eas, self.with_region_var.get(), self.keep_unmatched_var.get())
        if not jobs:
            messagebox.showwarning(
                "EA list", "None of those EAs are in the built-in lookup.")
            return None
        if unmatched and not self.keep_unmatched_var.get():
            messagebox.showinfo(
                "EA list",
                f"{len(unmatched)} EA(s) are not in the lookup and will be skipped.")
        return jobs

    def _collect_combined(self, output):
        """Validate the two-file tab. Returns worker args, or None."""
        title = "PHC + Agric"
        if not output:
            messagebox.showwarning("Output", "Select an output folder.")
            return None
        chosen = self.combo_picker.selected()
        if not chosen:
            messagebox.showwarning(title, "Tick at least one inkhundla.")
            return None
        got = self._collect_sources(title, need_second=True)
        if not got:
            return None
        sources, only = got
        rule = self.multi_rule_var.get()
        merged = self.combo_mode_var.get() == "merged"
        if len(sources) == 2 and sources[1][0] == "AGRIC" and rule != EA_RULE_MOST:
            # the original two-file engine, unchanged
            return (sources[0][1], sources[1][1], output, chosen, merged,
                    self.combo_region_var.get(), rule)
        return ("multi", sources, output, chosen, merged, self.combo_region_var.get(), rule, only)

    def _collect_csdbmerge(self):
        """Validate the Merge CSDB tab. Returns worker args, or None."""
        title = "Merge CSDB"
        phc = self.phc_source_var.get().strip()
        agric = self.agric_source_var.get().strip()
        dest = self.merge_out_var.get().strip()
        if not phc or not os.path.isfile(phc):
            messagebox.showwarning(title, "Select a valid PHC CSDB file (main server).")
            return None
        resticker = self.resticker_var.get().strip() if self.resticker_on_var.get() else ""
        if self.resticker_on_var.get():
            if not resticker or not os.path.isfile(resticker):
                messagebox.showwarning(title, "Select a valid RESTICKERING CSDB file, or untick "
                                              "'Also merge the RESTICKERING CSDB'.")
                return None
            if agric and not os.path.isfile(agric):
                messagebox.showwarning(title, "The AGRIC file doesn't exist. Fix it, or clear the "
                                              "field to merge PHC + Restickering only.")
                return None
        elif not agric or not os.path.isfile(agric):
            messagebox.showwarning(title, "Select a valid AGRIC CSDB file.")
            return None
        if not dest:
            messagebox.showwarning(title, "Choose where to save the merged CSDB.")
            return None
        if not os.path.splitext(dest)[1]:
            dest += ".csdb"
            self.merge_out_var.set(dest)

        def same(a, b):
            try:
                return os.path.samefile(a, b)
            except OSError:
                return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))

        named = [("PHC", phc), ("AGRIC", agric), ("RESTICKERING", resticker)]
        named = [(n, p) for n, p in named if p]
        for i, (n1, p1) in enumerate(named):
            for n2, p2 in named[i + 1:]:
                if same(p1, p2):
                    messagebox.showwarning(title, f"The {n1} and {n2} fields point to the same "
                                                  f"file.\nPick the file from each server.")
                    return None
        if any(same(dest, p) for _n, p in named):
            messagebox.showwarning(title, "The merged file must be a NEW file - it can't have the "
                                          "same name as one of the source files.")
            return None
        if os.path.exists(dest) and not messagebox.askyesno(
                title, f"This file already exists:\n{dest}\n\nReplace it?"):
            return None
        if resticker:
            only = None
            text = self.resticker_eas_var.get().strip()
            if text:
                only = self.parse_ea_text(text)
                if not only:
                    messagebox.showwarning(title, "'Only these EAs' has no valid EA codes. "
                                                  "Fix it, or leave it blank for every EA.")
                    return None
            elif not messagebox.askyesno(
                    title, "'Only these EAs' is blank, so EVERY EA in the Restickering file will "
                           "be merged - including any real restickering work on that server.\n\n"
                           "Continue with every EA?"):
                return None
            return ("three", phc, agric or None, resticker, dest, self.ea_rule_var.get(),
                    set(only) if only else None)
        return (phc, agric, dest, self.ea_rule_var.get())

    def start_extraction(self):
        if self.worker and self.worker.is_alive():
            return
        output = self.output_var.get().strip()

        if self.nb.select() == str(self.tab_csdbmerge):
            args = self._collect_csdbmerge()
            if not args:
                return
            if args[0] == "three":
                self._launch(self._three_merge_worker, args[1:], os.path.dirname(args[4]) or ".")
            else:
                self._launch(self._csdbmerge_worker, args, os.path.dirname(args[2]) or ".")
            return

        if self.nb.select() == str(self.tab_sheet):
            args = self._collect_sheet(output)
            if not args:
                return
            self._launch(self._sheet_worker, args, output)
            return

        if self.nb.select() == str(self.tab_combined):
            args = self._collect_combined(output)
            if not args:
                return
            if args[0] == "multi":
                self._launch(self._multi_worker, args[1:], output)
            else:
                self._launch(self._combined_worker, args, output)
            return

        source = self.source_var.get().strip()
        if not source or not os.path.isfile(source):
            messagebox.showwarning("Source", "Select a valid source CSDB file.")
            return
        if not output:
            messagebox.showwarning("Output", "Select an output folder.")
            return

        if self.nb.select() == str(self.tab_region):
            args = self._collect_region(source, output)
            if not args:
                return
            self._launch(self._region_worker, args, output)
            return

        if self.nb.select() == str(self.tab_merged):
            chosen = self.merged_picker.selected()
            if not chosen:
                messagebox.showwarning("Merged", "Tick at least one inkhundla.")
                return
            target = self._merged_worker
            args = (source, output, chosen, self.merged_region_var.get())
        else:
            jobs = self.collect_jobs()
            if not jobs:
                return
            target = self._worker
            args = (source, output, jobs)

        self._launch(target, args, output)

    def _launch(self, target, args, output):
        os.makedirs(output, exist_ok=True)
        self.log_text.delete("1.0", "end")
        self.cancel_flag.clear()
        self.run_btn.config(state="disabled")
        self.cancel_btn.config(state="normal")

        self.worker = threading.Thread(target=target, args=args, daemon=True)
        self.worker.start()

    def cancel_extraction(self):
        self.cancel_flag.set()
        self.status_var.set("Cancelling...")

    def _worker(self, source, output, jobs):
        def log(text):
            self.msg_queue.put(("log", text))

        def progress(done, total):
            self.msg_queue.put(("progress", (done, total)))

        try:
            total_created, total_missing, total_empty = [], [], []
            for subfolder, eas in jobs:
                if self.cancel_flag.is_set():
                    break
                header = safe_path(subfolder) or "EAs"
                log(f"\n=== {header}: {len(eas)} EA(s) requested ===")
                created, missing, empty = run_extraction(
                    source, output, eas, subfolder, log, progress,
                    self.cancel_flag.is_set)
                total_created += created
                total_missing += missing
                total_empty += empty

            log(f"\nDONE. {len(total_created)} EA workbook(s) created in:\n{output}")
            self.msg_queue.put(("done", (len(total_created), len(total_missing),
                                         len(total_empty), output)))
        except Exception:
            self.msg_queue.put(("error", traceback.format_exc()))

    def _merged_worker(self, source, output, chosen, with_region):
        def log(text):
            self.msg_queue.put(("log", text))

        def progress(done, total):
            self.msg_queue.put(("progress", (done, total)))

        try:
            total_eas = sum(len(eas) for _r, _i, eas in chosen)
            log(f"Merging {len(chosen)} inkhundla ({total_eas} EAs in lookup) - "
                f"one file per inkhundla.")
            written, missing, empty = run_merged_extraction(
                source, output, chosen, with_region, log, progress, self.cancel_flag.is_set)
            log(f"\nDONE. {len(written)} inkhundla file(s) created in:\n{output}")
            self.msg_queue.put(("done", (len(written), len(missing), len(empty), output,
                                         "inkhundla file")))
        except Exception:
            self.msg_queue.put(("error", traceback.format_exc()))

    def _sheet_worker(self, path, sheet, header, ea_col, output, layout, with_region, rename,
                      selected, multi=None):
        def log(text):
            self.msg_queue.put(("log", text))

        def progress(done, total):
            self.msg_queue.put(("progress", (done, total)))

        try:
            noun = {SPLIT_PER_EA: "EA file", SPLIT_PER_INK: "inkhundla file",
                    SPLIT_PER_REGION: "region file"}[layout]
            if multi:
                log("CSDB SOURCE: " + ", ".join(lab for lab, _p in multi["sources"]))
                for lab, p in multi["sources"]:
                    log(f"  {lab + ':':<14}{p}")
                log("")
            else:
                log(f"EXCEL / CSV SOURCE: {path}")
            res = run_spreadsheet_split(path, sheet, header, ea_col, output, layout, with_region,
                                        rename, selected, log, progress, self.cancel_flag.is_set,
                                        multi=multi)
            log(f"\nDONE. {res['files']} {noun}(s) created in:\n{output}")
            lines = [f"Created {res['files']} {noun}(s)."]
            if res["cancelled"]:
                lines[0] += "  (run was cancelled)"
            lines.append(f"\nRows written:  {res['rows']:,}")
            lines.append(f"EAs in the file:  {res['eas']}")
            if multi and res["sources"]:
                lines.append("\nWhere the EAs came from:")
                for src, n in sorted(res["sources"].items(), key=lambda kv: -kv[1]):
                    lines.append(f"   {n:>5}  {src}")
                if res["duplicates"]:
                    lines.append(f"{res['duplicates']} possible duplicate household(s) - see the "
                                 f"report.")
            if res["not_in_lookup"]:
                lines.append(f"\n{res['not_in_lookup']} EA(s) are not in the built-in lookup - "
                             f"put under '{UNMATCHED_FOLDER}'.")
            if res["no_ea_rows"]:
                lines.append(f"{res['no_ea_rows']:,} row(s) have no usable EA code - see the "
                             f"'Rows without EA' sheet of the report.")
            if res["missing"]:
                lines.append(f"{res['missing']} EA(s) in the lookup have no rows in the file "
                             f"(listed in the report).")
            if res["not_saved"]:
                lines.append(f"\n{res['not_saved']} file(s) could NOT be saved - close them in "
                             f"Excel and run again.")
            if res["report"]:
                lines.append(f"\nReport: {SPLIT_REPORT_NAME}")
            lines.append(f"\nOutput folder:\n{output}")
            self.msg_queue.put(("finished", (f"Finished. {res['files']} {noun}(s) created.", lines)))
        except SourceFileError as exc:
            self.msg_queue.put(("error", str(exc)))
        except Exception:
            self.msg_queue.put(("error", traceback.format_exc()))

    def _region_worker(self, source, output, regions, agric, ea_rule):
        def log(text):
            self.msg_queue.put(("log", text))

        def progress(done, total):
            self.msg_queue.put(("progress", (done, total)))

        try:
            log(f"REGION: {', '.join(regions)} - one file per region.")
            log(f"{'PHC' if agric else 'Source'}: {source}")
            if agric:
                log(f"AGRIC: {agric}")
            res = run_region_extraction(source, output, regions, log, progress,
                                        self.cancel_flag.is_set, agric, ea_rule)
            n = len(res["written"])
            log(f"\nDONE. {n} region file(s) created in:\n{output}")
            lines = [f"Created {n} region file(s)."]
            if res["cancelled"]:
                lines[0] += "  (run was cancelled)"
            for path in res["written"]:
                lines.append(f"   {os.path.basename(path)}")
            lines.append(f"\nRows (households) written:  {res['rows']:,}")
            lines.append(f"EAs with data:  {res['eas_with_data']}")
            if res["eas_no_data"]:
                lines.append(f"EAs with no data:  {res['eas_no_data']}  (listed on the "
                             f"'EA Summary' sheet)")
            if res["not_in_lookup"]:
                lines.append(f"\n{res['not_in_lookup']} EA(s) with data are not in the built-in "
                             f"lookup - included under '{NOT_IN_LOOKUP_LABEL}'.")
            if res["duplicates"]:
                lines.append(f"\n{res['duplicates']} possible duplicate household(s) to check - "
                             f"see the 'Check possible duplicates' sheet.")
            if res["not_saved"]:
                lines.append(f"\n{res['not_saved']} file(s) could NOT be saved - close them in "
                             f"Excel and run again.")
            lines.append(f"\nOutput folder:\n{output}")
            self.msg_queue.put(("finished", (f"Finished. {n} region file(s) created.", lines)))
        except SourceFileError as exc:
            self.msg_queue.put(("error", str(exc)))
        except Exception:
            self.msg_queue.put(("error", traceback.format_exc()))

    def _combined_worker(self, phc, agric, output, chosen, merged, with_region, ea_rule):
        def log(text):
            self.msg_queue.put(("log", text))

        def progress(done, total):
            self.msg_queue.put(("progress", (done, total)))

        try:
            total_eas = sum(len(eas) for _r, _i, eas in chosen)
            log(f"PHC + AGRIC: {len(chosen)} inkhundla, {total_eas} EAs in lookup - "
                f"{'one merged file per inkhundla' if merged else 'one file per EA'}.")
            log(f"PHC:   {phc}\nAGRIC: {agric}\n")
            res = run_combined_extraction(phc, agric, output, chosen, merged, with_region,
                                          log, progress, self.cancel_flag.is_set, ea_rule)

            noun = "inkhundla file" if merged else "EA workbook"
            log(f"\nDONE. {res['written']} {noun}(s) created in:\n{output}")
            lines = [f"Created {res['written']} {noun}(s)."]
            if res["cancelled"]:
                lines[0] += "  (run was cancelled)"
            lines.append(f"\nEAs from PHC:    {res['from_phc']}")
            lines.append(f"EAs from AGRIC:  {res['from_agric']}   "
                         f"({res['replaced']} of them replaced the PHC version)")
            lines.append(f"EAs combined (PHC + AGRIC households):  {res['combined']}")
            if res["phc_dropped"]:
                lines.append(f"PHC rows left out because AGRIC has them:  {res['phc_dropped']}")
            if res["duplicates"]:
                lines.append(f"\n{res['duplicates']} possible duplicate household(s) to check - "
                             f"see the 'Check possible duplicates' sheet in the source report.")
            if res["moved"]:
                lines.append(f"{res['moved']} EA(s) had PHC cases that AGRIC holds under "
                             f"another EA (see log).")
            if res["missing"]:
                lines.append(f"\n{res['missing']} EA(s) not found in either file (see log).")
            if res["empty"]:
                lines.append(f"{res['empty']} EA(s) had cases but no data rows (see log).")
            if res["not_saved"]:
                lines.append(f"\n{res['not_saved']} file(s) could NOT be saved - close them in "
                             f"Excel and run again.")
            if res["report"]:
                lines.append(f"\nWhich EA came from where: {SOURCE_REPORT_NAME}")
            lines.append(f"\nOutput folder:\n{output}")
            self.msg_queue.put(("finished", (f"Finished. {res['written']} {noun}(s) created.",
                                             lines)))
        except SourceFileError as exc:
            self.msg_queue.put(("error", str(exc)))
        except Exception:
            self.msg_queue.put(("error", traceback.format_exc()))

    def _multi_worker(self, sources, output, chosen, merged, with_region, rule, only):
        def log(text):
            self.msg_queue.put(("log", text))

        def progress(done, total):
            self.msg_queue.put(("progress", (done, total)))

        try:
            names = " + ".join(lab for lab, _p in sources)
            total_eas = sum(len(eas) for _r, _i, eas in chosen)
            log(f"{names}: {len(chosen)} inkhundla, {total_eas} EAs in lookup - "
                f"{'one merged file per inkhundla' if merged else 'one file per EA'}.")
            for lab, p in sources:
                log(f"{lab + ':':<14}{p}")
            log("")
            res = run_multi_extraction(sources, output, chosen, merged, with_region, rule,
                                       log, progress, self.cancel_flag.is_set, only)
            noun = "inkhundla file" if merged else "EA workbook"
            log(f"\nDONE. {res['written']} {noun}(s) created in:\n{output}")
            lines = [f"Created {res['written']} {noun}(s) from {names}."]
            if res["cancelled"]:
                lines[0] += "  (run was cancelled)"
            if res["sources"]:
                lines.append("\nWhere the EAs came from:")
                for src, n in sorted(res["sources"].items(), key=lambda kv: -kv[1]):
                    lines.append(f"   {n:>5}  {src}")
            if res["dropped"]:
                lines.append(f"\nRows left out because a later file has the same household:  "
                             f"{res['dropped']}")
            if res["duplicates"]:
                lines.append(f"\n{res['duplicates']} possible duplicate household(s) to check - "
                             f"see the 'Check possible duplicates' sheet in the source report.")
            if res["missing"]:
                lines.append(f"\n{res['missing']} EA(s) not found in any file (see log).")
            if res["empty"]:
                lines.append(f"{res['empty']} EA(s) had cases but no data rows (see log).")
            if res["not_saved"]:
                lines.append(f"\n{res['not_saved']} file(s) could NOT be saved - close them in "
                             f"Excel and run again.")
            if res["report"]:
                lines.append(f"\nWhich EA came from where: {os.path.basename(res['report'])}")
            lines.append(f"\nOutput folder:\n{output}")
            self.msg_queue.put(("finished", (f"Finished. {res['written']} {noun}(s) created.",
                                             lines)))
        except SourceFileError as exc:
            self.msg_queue.put(("error", str(exc)))
        except Exception:
            self.msg_queue.put(("error", traceback.format_exc()))

    def _three_merge_worker(self, phc, agric, resticker, dest, ea_rule, only_eas):
        def log(text):
            self.msg_queue.put(("log", text))

        def progress(done, total):
            self.msg_queue.put(("progress", (done, total)))

        try:
            log(f"MERGE CSDB - {'3' if agric else '2'} FILES\nPHC:          {phc}")
            if agric:
                log(f"AGRIC:        {agric}")
            log(f"RESTICKERING: {resticker}")
            log("              " + (f"only {len(only_eas)} chosen EA(s)" if only_eas
                                    else "every EA in the file"))
            log(f"Output:       {dest}\n")
            res = merge_three_csdb(phc, agric, resticker, dest, log, progress,
                                   self.cancel_flag.is_set, ea_rule, only_eas)
            p1, p2 = res["pass1"], res["pass2"]
            log(f"\nDONE. Merged CSDB saved as:\n{dest}")
            lines = [f"Merged CSDB created from {'3' if agric else '2'} files."]
            if p1:
                lines += ["\nPASS 1 - AGRIC into PHC",
                          f"   EAs: {p1['eas']}  ({p1['combined']} combined, {p1['replaced']} "
                          f"replaced, {p1['added']} new)",
                          f"   cases removed {p1['cases_removed']},  added {p1['cases_added']}"]
            lines += [f"\n{'PASS 2 - ' if p1 else ''}RESTICKERING into "
                      f"{'PHC + AGRIC' if p1 else 'PHC'}",
                      f"   EAs: {p2['eas']}  ({p2['combined']} combined, {p2['replaced']} "
                      f"replaced, {p2['added']} new)",
                      f"   cases removed {p2['cases_removed']},  added {p2['cases_added']}"]
            dups = (p1["duplicates"] if p1 else 0) + p2["duplicates"]
            fewer = (p1["fewer"] if p1 else 0) + p2["fewer"]
            if fewer:
                lines.append(f"\n{fewer} EA(s) have FEWER cases in the newer file - check them "
                             f"(see log / reports).")
            if dups:
                lines.append(f"\n{dups} possible duplicate household(s) to check - see the "
                             f"'Check possible duplicates' sheet in the report(s).")
            reports = [os.path.basename(r["report"]) for r in (p1, p2) if r and r["report"]]
            if reports:
                lines.append("\nReports:\n   " + "\n   ".join(reports))
            lines.append(f"\nMerged file:\n{dest}")
            if self.merge_use_var.get():
                self.msg_queue.put(("set_source", dest))
                lines.append("\nIt is now set as the Source CSDB for the other tabs.")
            self.msg_queue.put(("finished", ("Finished. Merged CSDB created.", lines)))
        except MergeCancelled:
            log("\n** Cancelled by user - no merged file was saved **")
            self.msg_queue.put(("finished", ("Cancelled.", ["Merge cancelled.",
                                                            "\nNo merged file was saved."])))
        except SourceFileError as exc:
            self.msg_queue.put(("error", str(exc)))
        except Exception:
            self.msg_queue.put(("error", traceback.format_exc()))

    def _csdbmerge_worker(self, phc, agric, dest, ea_rule):
        def log(text):
            self.msg_queue.put(("log", text))

        def progress(done, total):
            self.msg_queue.put(("progress", (done, total)))

        try:
            log(f"MERGE CSDB\nPHC:    {phc}\nAGRIC:  {agric}\nOutput: {dest}\n")
            res = merge_csdb(phc, agric, dest, log, progress, self.cancel_flag.is_set, ea_rule)
            log(f"\nDONE. Merged CSDB saved as:\n{dest}")
            lines = ["Merged CSDB created.",
                     f"\nEAs in the AGRIC file:  {res['eas']}",
                     f"   combined with PHC (PHC households kept):  {res['combined']}",
                     f"   replaced the PHC version:  {res['replaced']}",
                     f"   new (not in PHC):  {res['added']}",
                     f"\nPHC cases kept in combined EAs:  {res['phc_kept']}",
                     f"\nPHC cases removed:   {res['cases_removed']}",
                     f"AGRIC cases added:   {res['cases_added']}"]
            if res["fewer"]:
                lines.append(f"\n{res['fewer']} EA(s) have FEWER cases in AGRIC than in PHC - "
                             f"check them (see log / report).")
            if res["duplicates"]:
                lines.append(f"\n{res['duplicates']} possible duplicate household(s) to check - "
                             f"see the 'Check possible duplicates' sheet in the report.")
            if res["same_id"]:
                lines.append(f"\n{res['same_id']} PHC case(s) under other EAs were removed because "
                             f"AGRIC has the same case ID (see log).")
            if res["report"]:
                lines.append(f"\nReport: {os.path.basename(res['report'])}")
            lines.append(f"\nMerged file:\n{dest}")
            if self.merge_use_var.get():
                self.msg_queue.put(("set_source", dest))
                lines.append("\nIt is now set as the Source CSDB for the other tabs.")
            self.msg_queue.put(("finished", ("Finished. Merged CSDB created.", lines)))
        except MergeCancelled:
            log("\n** Cancelled by user - no merged file was saved **")
            self.msg_queue.put(("finished", ("Cancelled.", ["Merge cancelled.",
                                                            "\nNo merged file was saved."])))
        except SourceFileError as exc:
            self.msg_queue.put(("error", str(exc)))
        except Exception:
            self.msg_queue.put(("error", traceback.format_exc()))

    def _drain_queue(self):
        try:
            while True:
                kind, payload = self.msg_queue.get_nowait()
                if kind == "log":
                    self.log_text.insert("end", str(payload) + "\n")
                    self.log_text.see("end")
                elif kind == "progress":
                    done, total = payload
                    self.progress.config(maximum=max(total, 1), value=done)
                    self.status_var.set(f"Working... {done}/{total}")
                elif kind == "resticker_scan":
                    self._show_resticker_scan(payload)
                elif kind == "resticker_scan_error":
                    box = self.resticker_scan_box
                    box.config(state="normal")
                    box.delete("1.0", "end")
                    box.insert("end", payload)
                    messagebox.showwarning("Restickering", payload)
                elif kind == "set_source":
                    self.source_var.set(payload)
                elif kind == "sheet_info":
                    self._show_sheet_info(payload)
                elif kind == "sheet_error":
                    self.sheet_info_var.set(payload.splitlines()[0][:160])
                    messagebox.showwarning("Excel / CSV source", payload)
                elif kind == "done":
                    created, missing, empty, output = payload[:4]
                    noun = payload[4] if len(payload) > 4 else "EA workbook"
                    self.run_btn.config(state="normal")
                    self.cancel_btn.config(state="disabled")
                    self.status_var.set(f"Finished. {created} {noun}(s) created.")
                    lines = [f"Extracted {created} {noun}(s)."]
                    if missing:
                        lines.append(f"{missing} EA(s) not found in the source file (see log).")
                    if empty:
                        lines.append(f"{empty} EA(s) had no data rows (see log).")
                    lines.append(f"\nOutput folder:\n{output}")
                    messagebox.showinfo("CSDB -> EXCEL - Done", "\n".join(lines))
                elif kind == "finished":
                    status_text, lines = payload
                    self.run_btn.config(state="normal")
                    self.cancel_btn.config(state="disabled")
                    self.status_var.set(status_text)
                    messagebox.showinfo("CSDB -> EXCEL - Done", "\n".join(lines))
                elif kind == "error":
                    self.run_btn.config(state="normal")
                    self.cancel_btn.config(state="disabled")
                    self.status_var.set("Failed.")
                    self.log_text.insert("end", "\n" + str(payload))
                    self.log_text.see("end")
                    messagebox.showerror("Extraction failed", str(payload)[-1500:])
        except queue.Empty:
            pass
        self.after(100, self._drain_queue)


if __name__ == "__main__":
    App().mainloop()
