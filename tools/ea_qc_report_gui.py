r"""
EA-LEVEL QC REPORT GENERATOR WITH GUI
=====================================
Choose the source folder once, then use one of three tabs:
  1. EA List File        - report on the EAs listed in a .txt file
  2. Select Tinkhundla   - tick tinkhundla (one sub-tab per region) and report on their EAs
  3. All EAs in Folder   - report on every EA file found, no list or selection needed

EA files (<EA number>.xlsx) are found anywhere in the source folder or its subfolders, e.g.
  <source>\<EA>.xlsx    <source>\<EA>\<EA>.xlsx    <source>\<Inkhundla>\<EA>\<EA>.xlsx

The built-in lookup (EA -> inkhundla -> region, rural/urban) is
embedded at the bottom of this file, so no external lookup file is needed.

Output workbook layout:
  MAIN        - every reported EA, grouped by inkhundla
  SUMMARY     - one row per inkhundla, linked by formula to each inkhundla sheet
  <INKHUNDLA> - one QC report sheet per inkhundla, EAs serialised from 1
"""

import os
import sys
import queue
import hashlib
from datetime import datetime
import threading
import pandas as pd
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.hyperlink import Hyperlink

# --- REPORT HEADER TEXT ---
# Title becomes "<REGION> <REPORT_TITLE_SUFFIX>",
# "<REGION A> & <REGION B> <REPORT_TITLE_SUFFIX>" for a mix, or "NATIONAL ..." for all regions.
REPORT_TITLE_SUFFIX = "QC REPORT"

MAIN_SHEET_NAME    = "MAIN"
SUMMARY_SHEET_NAME = "SUMMARY"
DEFAULT_REGION_TAB = 4          # tab shown first when the window opens (region code)

FACILITY_CODES = {
    3:  "School/ Training centre [03]",
    4:  "Church [04]",
    6:  "Health Centre [06]",
    7:  "Dip tank [07]",
    10: "NCP [10]",
}

column_label_aliases = {
    "ea":                         ["EA: EA NUMBER", "EA NUMBER", "EA"],
    "hl10_2":                     ["HL10_2: HOMESTEAD NUMBER", "HL10_2", "hl10_2"],
    "hl11_1":                     ["HL11_1: HOUSEHOLD NUMBER", "HL11_1", "hl11_1"],
    "name_or_owner_of_structure": ["NAME OR OWNER OF STRUCTURE", "NAME_OR_OWNER_OF_STRUCTURE"],
    "inkhu":                      ["INKHU: INKHUNDLA NAME", "INKHUNDLA NAME", "INKHU"],
    "hl04":                       ["HL04: STRUCTURE TYPE", "HL04", "hl04"],
}

def normalize_header(s):
    if s is None: return ""
    s = str(s)
    s = (s.replace("\u2019", "'").replace("\u2018", "'")
          .replace("\u201C", '"').replace("\u201D", '"'))
    return " ".join(s.split()).strip().upper()

label_to_short = {}
for short, aliases in column_label_aliases.items():
    for alias in aliases:
        label_to_short[normalize_header(alias)] = short

def is_missing(val):
    if pd.isna(val): return True
    return str(val).strip() == "" or str(val).strip().lower() == "none"

def analyse_ea(xlsx_path):
    df = pd.read_excel(xlsx_path, dtype=object)

    rename_map = {col: label_to_short[normalize_header(col)]
                  for col in df.columns if normalize_header(col) in label_to_short}
    df = df.rename(columns=rename_map)

    for col in ["hl10_2", "hl11_1", "hl04", "inkhu"]:
        if col not in df.columns: df[col] = None

    hs = pd.to_numeric(df["hl10_2"], errors="coerce")
    hh = pd.to_numeric(df["hl11_1"], errors="coerce")
    st = pd.to_numeric(df["hl04"],   errors="coerce")

    residential_mask = (hs >= 1) & (hs <= 800)
    last_hs   = int(hs[residential_mask].max()) if residential_mask.any() else 0
    actual_hs = int(hs[residential_mask].dropna().nunique())
    
    households = int(residential_mask.sum())
    
    nonres_mask = (hs >= 801) & (hs <= 1999)
    structures  = int(nonres_mask.sum())
    
    total_cases = households + structures

    facility_counts = {label: int((st == code).sum()) for code, label in FACILITY_CODES.items()}

    inkhu_name = ""
    for v in df["inkhu"]:
        if not is_missing(v):
            inkhu_name = str(v).strip()
            break

    return {
        "inkhundla": inkhu_name, "last_homestead": last_hs, "actual_homesteads": actual_hs,
        "households": households, "structures": structures, "total_cases": total_cases,
        "facilities": facility_counts,
    }


# =============================================================================
# EMBEDDED LOOKUP  (parsed from the raw block at the bottom of this file)
# =============================================================================
def _parse_lookup(raw):
    """Returns ({ea: (inkhundla_code, rural_urban 1|2)}, {inkhundla_code: [ea, ...]})."""
    ea_lookup, eas_by_inkhu = {}, {}
    for line in raw.strip().splitlines():
        line = line.strip()
        if not line or line.startswith("#"): continue
        code_s, ru, eas = line.split("|", 2)
        code = int(code_s)
        ru_code = 2 if ru.strip().upper() == "U" else 1          # 1 Rural, 2 Urban
        for ea in eas.split():
            ea_lookup[ea] = (code, ru_code)
            eas_by_inkhu.setdefault(code, []).append(ea)
    for code in eas_by_inkhu: eas_by_inkhu[code].sort()
    return ea_lookup, eas_by_inkhu

def build_report_title(region_codes):
    names = [REGIONS[c].upper() for c in sorted(region_codes)]
    if not names: return REPORT_TITLE_SUFFIX
    prefix = "NATIONAL" if len(names) == len(REGIONS) else " & ".join(names)
    return f"{prefix} {REPORT_TITLE_SUFFIX}"

def _same_name(a, b):
    return normalize_header(a).replace("'", "") == normalize_header(b).replace("'", "")


# =============================================================================
# STYLES (shared by every sheet)
# =============================================================================
thin   = Side(border_style="thin", color="000000")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

title_font  = Font(bold=True, size=14, color="FFFFFF", name="Arial")
title_fill  = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
header_font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
header_fill = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
subhdr_font = Font(bold=True, color="FFFFFF", name="Arial", size=9)
subhdr_fill = PatternFill("solid", start_color="4472C4", end_color="4472C4")
inkhu_font  = Font(bold=True, name="Arial", size=10)
inkhu_fill  = PatternFill("solid", start_color="DDEBF7", end_color="DDEBF7")
link_font   = Font(bold=True, name="Arial", size=10, color="0563C1", underline="single")
body_font   = Font(name="Arial", size=10)
total_font  = Font(bold=True, name="Arial", size=11)
total_fill  = PatternFill("solid", start_color="FFE699", end_color="FFE699")
centre_wrap = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Report-sheet columns holding numbers that get a SUM in the TOTAL row (G..P)
SUM_COLS = ["G", "H", "I", "J", "K", "L", "M", "N", "O", "P"]

# Summary column -> report-sheet column it pulls from (the report's TOTAL row)
SUMMARY_LINKS = [
    ("D", "H"),   # Actual Homesteads
    ("E", "I"),   # No. of Households
    ("F", "J"),   # Structures
    ("G", "K"),   # Total Cases
    ("H", "L"),   # School/ Training centre [03]
    ("I", "M"),   # Church [04]
    ("J", "N"),   # Health Centre [06]
    ("K", "O"),   # Dip tank [07]
    ("L", "P"),   # NCP [10]
]


# =============================================================================
# SHEET HELPERS
# =============================================================================
def safe_sheet_name(name, used):
    """Excel sheet names: max 31 chars, no []:*?/\\ , unique (case-insensitive)."""
    clean = "".join("_" if ch in '[]:*?/\\' else ch for ch in str(name)).strip().strip("'")
    clean = clean[:31] or "INKHUNDLA"
    candidate, n = clean, 2
    while candidate.upper() in used:
        suffix = f" ({n})"
        candidate = clean[:31 - len(suffix)] + suffix
        n += 1
    used.add(candidate.upper())
    return candidate

def sheet_ref(sheet_name):
    """Quoted sheet reference for cross-sheet formulas, e.g. 'O''BRIEN AREA'!"""
    return "'" + sheet_name.replace("'", "''") + "'!"

def setup_print(ws, last_col_letter):
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth  = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:3"
    ws.print_area = f"A1:{last_col_letter}{ws.max_row}"


def write_qc_sheet(ws, title, groups):
    """
    Writes one full QC report (title, 2-row header, EA rows, TOTAL row) onto ws.
    Used for MAIN (all groups) and for each inkhundla sheet (one group).
    groups: list of {"name", "total_in_lookup", "eas": [(ea, metrics), ...]}
    Returns (first_data_row, last_data_row, total_row).
    """
    ws.merge_cells("A1:U1")
    cell = ws.cell(row=1, column=1, value=title)
    cell.font = title_font; cell.fill = title_fill; cell.alignment = centre_wrap

    headers_r2 = [
        "Serial Number", "INKHUNDLA", None, "EA Number", None, None,
        "No. of Homesteads", None, "No. of Households", "Structures", "Total Cases",
        "No. of Socioeconomic facilities [HL4]", None, None, None, None,
        "GPS Placement of households and socioeconomic structures(1 Satisfactory, 2 Not satisfactory)",
        "Status ( 1=work in progress, 2= Fully completed)", "Comments",
        "Number of omitted Geographic coverage structures", "Can digitizer work on it or not?",
    ]
    for col_idx, val in enumerate(headers_r2, start=1):
        if val is not None:
            c = ws.cell(row=2, column=col_idx, value=val)
            c.font = header_font; c.fill = header_fill; c.alignment = centre_wrap; c.border = border

    ws.merge_cells("B2:C2"); ws.merge_cells("D2:F2"); ws.merge_cells("G2:H2"); ws.merge_cells("L2:P2")
    for col_idx in [1, 9, 10, 11, 17, 18, 19, 20, 21]:
        ws.merge_cells(start_row=2, start_column=col_idx, end_row=3, end_column=col_idx)
        c = ws.cell(row=2, column=col_idx)
        c.font = header_font; c.fill = header_fill; c.alignment = centre_wrap; c.border = border

    headers_r3 = [
        None, None, None, "EA Number", "Rural/Urban (1 Rural, 2 Urban)",
        "Geographical coverage (1 Satisfactory, 2 Not satisfactory)",
        "Last Homestead No in the EA", "Actual Homesteads", None, None, None,
        "School/ Training centre [03]", "Church [04]", "Health Centre [06]", "Dip tank [07]", "NCP [10]",
        None, None, None, None, None,
    ]
    for col_idx, val in enumerate(headers_r3, start=1):
        if val is not None:
            c = ws.cell(row=3, column=col_idx, value=val)
            c.font = subhdr_font; c.fill = subhdr_fill; c.alignment = centre_wrap; c.border = border

    first_data_row = 4
    current_row = first_data_row
    serial_overall = 1
    for group in groups:
        ea_list = group["eas"]
        # "LUBULI : 25/29" = EAs in this report / EAs the inkhundla has in the lookup
        inkhu_label = f"{group['name']} : {len(ea_list)}/{group['total_in_lookup']}"
        for idx_in_group, (ea, metrics) in enumerate(ea_list, start=1):
            row_vals = [
                serial_overall, inkhu_label if idx_in_group == 1 else None, idx_in_group, int(ea) if ea.isdigit() else ea,
                metrics.get("rural_urban"), None, metrics["last_homestead"], metrics["actual_homesteads"], metrics["households"],
                metrics["structures"], metrics["total_cases"], metrics["facilities"]["School/ Training centre [03]"],
                metrics["facilities"]["Church [04]"], metrics["facilities"]["Health Centre [06]"],
                metrics["facilities"]["Dip tank [07]"], metrics["facilities"]["NCP [10]"], None, None, None, None, None,
            ]
            for col_idx, val in enumerate(row_vals, start=1):
                c = ws.cell(row=current_row, column=col_idx, value=val)
                c.alignment = centre_wrap; c.border = border; c.font = body_font
                if col_idx == 2 and idx_in_group == 1:
                    c.font = inkhu_font; c.fill = inkhu_fill
            current_row += 1; serial_overall += 1
    last_data_row = current_row - 1
    total_row = current_row

    # TOTAL row: live SUM formulas so the totals follow any correction made in the sheet
    for col_idx in range(1, 22):
        c = ws.cell(row=total_row, column=col_idx)
        c.font = total_font; c.fill = total_fill; c.alignment = centre_wrap; c.border = border
    ws.cell(row=total_row, column=1, value="TOTAL")
    for col_letter in SUM_COLS:
        ws[f"{col_letter}{total_row}"] = f"=SUM({col_letter}{first_data_row}:{col_letter}{last_data_row})"

    widths = {"A": 8, "B": 18, "C": 6, "D": 14, "E": 12, "F": 16, "G": 14, "H": 14, "I": 14, "J": 12, "K": 12,
              "L": 14, "M": 12, "N": 14, "O": 12, "P": 10, "Q": 22, "R": 22, "S": 28, "T": 16, "U": 14}
    for col_letter, w in widths.items(): ws.column_dimensions[col_letter].width = w

    ws.row_dimensions[1].height = 26; ws.row_dimensions[2].height = 50; ws.row_dimensions[3].height = 80
    ws.freeze_panes = "A4"
    setup_print(ws, "U")

    return first_data_row, last_data_row, total_row


def write_summary_sheet(ws, title, sheet_info):
    """
    One row per inkhundla. Every number is a formula pointing at that inkhundla
    sheet's TOTAL row, so edits in an inkhundla sheet flow straight through.
    sheet_info: list of (inkhu_name, sheet_name, first_row, last_row, total_row)
    """
    ws.merge_cells("A1:L1")
    c = ws.cell(row=1, column=1, value=f"{title} - SUMMARY BY INKHUNDLA")
    c.font = title_font; c.fill = title_fill; c.alignment = centre_wrap

    headers_r2 = ["Serial Number", "INKHUNDLA", "No. of EAs", "Actual Homesteads", "No. of Households",
                  "Structures", "Total Cases", "No. of Socioeconomic facilities [HL4]"]
    for col_idx, val in enumerate(headers_r2, start=1):
        c = ws.cell(row=2, column=col_idx, value=val)
        c.font = header_font; c.fill = header_fill; c.alignment = centre_wrap; c.border = border
    for col_idx in range(1, 8):
        ws.merge_cells(start_row=2, start_column=col_idx, end_row=3, end_column=col_idx)
    ws.merge_cells("H2:L2")

    for col_idx, label in enumerate(FACILITY_CODES.values(), start=8):
        c = ws.cell(row=3, column=col_idx, value=label)
        c.font = subhdr_font; c.fill = subhdr_fill; c.alignment = centre_wrap; c.border = border
    for col_idx in range(1, 13):                     # borders on merged header cells too
        ws.cell(row=2, column=col_idx).border = border
        ws.cell(row=3, column=col_idx).border = border

    first_row = 4
    row = first_row
    for serial, (inkhu_name, sheet_name, f_row, l_row, t_row) in enumerate(sheet_info, start=1):
        ref = sheet_ref(sheet_name)
        ws.cell(row=row, column=1, value=serial)
        name_cell = ws.cell(row=row, column=2, value=inkhu_name)
        # internal jump to that inkhundla sheet (location= keeps it inside the workbook)
        name_cell.hyperlink = Hyperlink(ref=name_cell.coordinate, location=f"{ref}A1",
                                        display=inkhu_name)
        ws.cell(row=row, column=3, value=f"=COUNTA({ref}D{f_row}:D{l_row})")
        for sum_col, src_col in SUMMARY_LINKS:
            ws[f"{sum_col}{row}"] = f"={ref}{src_col}{t_row}"
        for col_idx in range(1, 13):
            c = ws.cell(row=row, column=col_idx)
            c.alignment = centre_wrap; c.border = border; c.font = body_font
        name_cell.font = link_font; name_cell.fill = inkhu_fill
        row += 1
    last_row = row - 1

    for col_idx in range(1, 13):
        c = ws.cell(row=row, column=col_idx)
        c.font = total_font; c.fill = total_fill; c.alignment = centre_wrap; c.border = border
    ws.cell(row=row, column=1, value="TOTAL")
    ws.cell(row=row, column=2, value=f"{len(sheet_info)} Tinkhundla")
    for col_letter in ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L"]:
        ws[f"{col_letter}{row}"] = f"=SUM({col_letter}{first_row}:{col_letter}{last_row})"

    widths = {"A": 8, "B": 24, "C": 10, "D": 14, "E": 14, "F": 12, "G": 12,
              "H": 14, "I": 12, "J": 14, "K": 12, "L": 10}
    for col_letter, w in widths.items(): ws.column_dimensions[col_letter].width = w
    ws.row_dimensions[1].height = 26; ws.row_dimensions[2].height = 40; ws.row_dimensions[3].height = 60
    ws.freeze_panes = "A4"
    setup_print(ws, "L")


def write_report(groups, output_file, title):
    wb = Workbook()

    # Sheet order: MAIN, SUMMARY, then one sheet per inkhundla
    ws_main = wb.active
    ws_main.title = MAIN_SHEET_NAME
    ws_summary = wb.create_sheet(SUMMARY_SHEET_NAME)

    # 1) MAIN - every EA, all selected tinkhundla together
    write_qc_sheet(ws_main, title, groups)

    # 2) One QC report sheet per inkhundla
    used_names = {MAIN_SHEET_NAME.upper(), SUMMARY_SHEET_NAME.upper()}
    sheet_info = []
    for group in groups:
        sheet_name = safe_sheet_name(group["name"], used_names)
        ws = wb.create_sheet(sheet_name)
        f_row, l_row, t_row = write_qc_sheet(ws, f"{title} - {group['name']} INKHUNDLA", [group])
        sheet_info.append((group["name"], sheet_name, f_row, l_row, t_row))
        print(f"  • Sheet '{sheet_name}': {len(group['eas'])} EAs")

    # 3) SUMMARY - one row per inkhundla, linked to the sheets above
    write_summary_sheet(ws_summary, title, sheet_info)

    wb.save(output_file)
    n_eas = sum(len(g["eas"]) for g in groups)
    print(f"\n✓ Report saved: {output_file}")
    print(f"  Sheets: {MAIN_SHEET_NAME}, {SUMMARY_SHEET_NAME} + {len(sheet_info)} inkhundla sheets ({n_eas} EAs)")


# =============================================================================
# REPORT PIPELINE - three ways of choosing EAs, one shared build/write step
# =============================================================================
NOT_IN_LOOKUP = "NOT IN LOOKUP"


def _print_wrapped(prefix, items, per_line=6):
    for i in range(0, len(items), per_line):
        print(prefix + ", ".join(items[i:i + per_line]))

def _is_ea_number(text):
    return text.isdigit() and len(text) == 9

def _file_md5(path, chunk=1 << 20):
    h = hashlib.md5()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(chunk), b""): h.update(block)
    return h.hexdigest()

def index_source_files(source_root):
    r"""
    Searches the source folder AND every folder below it (any depth) for Excel files
    named with a 9-digit EA number. Any of these layouts work, and can be mixed:
        <source>\449200001.xlsx
        <source>\449200001\449200001.xlsx
        <source>\Dvokodvweni\457600010\457600010.xlsx
        <source>\Dvokodvweni\457600010.xlsx
    Other .xlsx files (saved reports, flagged outputs, ...) are ignored and listed.

    When one EA is found more than once:
        identical copies  -> one is used (the copy in a folder named after the EA is preferred)
        different content -> the most recently modified file is used, all copies are listed
    Returns a dict:
        files        {ea: path}                  one file per EA
        location     {ea: "(root)" or top-level folder name}
        duplicates   {ea: {"paths": [chosen, other, ...], "identical": bool}}
        ignored      [relative paths of .xlsx files that are not named as an EA]
        empty_tops   [top-level folders with no EA files anywhere inside]
        n_folders    number of folders searched
    """
    candidates, ignored, top_has_ea, n_folders = {}, [], {}, 0
    for dirpath, dirnames, filenames in os.walk(source_root):
        dirnames.sort()
        n_folders += 1
        rel_dir = os.path.relpath(dirpath, source_root)
        top = "(root)" if rel_dir == "." else rel_dir.split(os.sep)[0]
        top_has_ea.setdefault(top, False)
        for fname in sorted(filenames):
            stem, ext = os.path.splitext(fname)
            if ext.lower() != ".xlsx" or fname.startswith("~$"):      # not Excel / Excel lock file
                continue
            full = os.path.join(dirpath, fname)
            if _is_ea_number(stem.strip()):
                candidates.setdefault(stem.strip(), []).append((full, top))
                top_has_ea[top] = True
            else:
                ignored.append(os.path.relpath(full, source_root))

    def rank(item):          # newest first; on a tie prefer the copy inside a folder named after the EA
        path, _ = item
        in_ea_folder = os.path.basename(os.path.dirname(path)).strip() == os.path.splitext(os.path.basename(path))[0].strip()
        return (-os.path.getmtime(path), 0 if in_ea_folder else 1, len(path))

    files, location, duplicates = {}, {}, {}
    for ea, items in candidates.items():
        if len(items) > 1:
            items = sorted(items, key=rank)
            identical = len({_file_md5(p) for p, _ in items}) == 1
            duplicates[ea] = {"paths": [p for p, _ in items], "identical": identical}
        files[ea], location[ea] = items[0]
    empty_tops = sorted(t for t, has in top_has_ea.items() if not has and t != "(root)")
    return {"files": files, "location": location, "duplicates": duplicates,
            "ignored": ignored, "empty_tops": empty_tops, "n_folders": n_folders}

def _print_layout(idx, eas=None):
    """Where the files were found, counted per top-level folder."""
    eas = set(idx["files"]) if eas is None else set(eas)
    counts = {}
    for ea in eas: counts[idx["location"][ea]] = counts.get(idx["location"][ea], 0) + 1
    order = (["(root)"] if "(root)" in counts else []) + sorted(t for t in counts if t != "(root)")
    print("   Found in:")
    _print_wrapped("     ", [f"{'root folder' if t == '(root)' else t}: {counts[t]}" for t in order], per_line=4)

def _print_duplicates(idx, source_root, eas=None):
    dups = {ea: d for ea, d in idx["duplicates"].items() if eas is None or ea in eas}
    if not dups: return
    same = sorted(ea for ea, d in dups.items() if d["identical"])
    diff = sorted(ea for ea, d in dups.items() if not d["identical"])
    rel = lambda p: os.path.relpath(p, source_root)
    if same:
        print(f"\nℹ {len(same)} EA(s) have IDENTICAL copies in more than one place - one copy used "
              f"(the extra copies can be deleted):")
        for ea in same[:3]:
            print(f"   e.g. {ea}: " + "  |  ".join(rel(p) for p in dups[ea]["paths"]))
        if len(same) > 3: print(f"   ... and {len(same) - 3} more")
    if diff:
        print(f"\n⚠ {len(diff)} EA(s) have copies with DIFFERENT content - the newest is used, check these:")
        for ea in diff:
            paths = dups[ea]["paths"]
            print(f"   {ea}: USING   {rel(paths[0])}  ({datetime.fromtimestamp(os.path.getmtime(paths[0])):%Y-%m-%d %H:%M})")
            for p in paths[1:]:
                print(f"   {' ' * len(ea)}  ignored {rel(p)}  ({datetime.fromtimestamp(os.path.getmtime(p)):%Y-%m-%d %H:%M})")


def build_and_write(ea_items, output_file):
    """
    ea_items: [(ea, xlsx_path)] - files known to exist.
    Groups EAs by inkhundla using the embedded lookup (EAs not in the lookup go to
    a NOT IN LOOKUP group at the end), analyses each file and writes the workbook.
    Returns the number of EAs written.
    """
    by_code = {}
    for ea, path in ea_items:
        code = EA_LOOKUP[ea][0] if ea in EA_LOOKUP else None
        by_code.setdefault(code, []).append((ea, path))
    order = sorted(c for c in by_code if c is not None) + ([None] if None in by_code else [])

    groups = []
    for code in order:
        items = sorted(by_code[code])
        if code is None:
            name, region_code, total = NOT_IN_LOOKUP, None, len(items)
            print(f"\n{NOT_IN_LOOKUP}: {len(items)} EA(s) - grouped at the end of the report")
        else:
            name, region_code = TINKHUNDLA[code]
            total = len(EAS_BY_INKHU.get(code, []))
            print(f"\n{name.upper()} ({REGIONS[region_code]}): {len(items)} of {total} EAs")

        ea_rows = []
        for ea, xlsx_path in items:
            try:
                metrics = analyse_ea(xlsx_path)
            except Exception as exc:
                print(f"   ⚠ Could not analyse {ea}: {exc}")
                continue
            metrics["rural_urban"] = EA_LOOKUP[ea][1] if ea in EA_LOOKUP else None
            if code is not None and metrics["inkhundla"] and not _same_name(metrics["inkhundla"], name):
                print(f"   ⚠ {ea}: field INKHU is '{metrics['inkhundla']}' but lookup says '{name}' (lookup used)")
            ea_rows.append((ea, metrics))
            print(f"   ✓ {ea}: HMSTs={metrics['actual_homesteads']}  HHs={metrics['households']}  "
                  f"Structures={metrics['structures']}  Cases={metrics['total_cases']}")

        if ea_rows:
            groups.append({"code": code, "name": name.upper(), "region": region_code,
                           "total_in_lookup": total, "eas": ea_rows})
        else:
            print(f"   ⚠ No EAs processed for {name} - no sheet created")

    if not groups:
        print("\nNo EAs processed — nothing to write.")
        return 0

    title = build_report_title({g["region"] for g in groups if g["region"] is not None})
    print(f"\nWriting workbook: {title} ({len(groups)} tinkhundla)...")
    write_report(groups, output_file, title)
    return sum(len(g["eas"]) for g in groups)


def report_from_ea_list(source_root, ea_list_file, output_file):
    """TAB 1 - report on exactly the EAs listed in the text file."""
    with open(ea_list_file, "r") as f:
        target_eas = list(dict.fromkeys(line.strip() for line in f if line.strip()))   # de-duplicated, order kept
    print(f"Loaded {len(target_eas)} EAs from {os.path.basename(ea_list_file)}")

    idx = index_source_files(source_root)
    found   = [(ea, idx["files"][ea]) for ea in target_eas if ea in idx["files"]]
    missing = [ea for ea in target_eas if ea not in idx["files"]]
    not_in_lookup = [ea for ea in target_eas if ea not in EA_LOOKUP]

    print(f"{len(found)} of them have a file")
    if found: _print_layout(idx, [ea for ea, _ in found])
    if missing:
        print(f"\n⚠ {len(missing)} listed EA(s) have no <EA>.xlsx anywhere in the source folder or its subfolders:")
        _print_wrapped("   ", missing)
    _print_duplicates(idx, source_root, set(target_eas))
    if not_in_lookup:
        print(f"\n⚠ {len(not_in_lookup)} listed EA(s) are not in the PHC lookup: {', '.join(not_in_lookup)}")
    return build_and_write(found, output_file)


def report_from_tinkhundla(source_root, selected_codes, output_file):
    """TAB 2 - report on every EA (per the lookup) of the ticked tinkhundla."""
    idx = index_source_files(source_root)
    found = []
    print("Coverage - EA files found in the source folder and its subfolders:")
    for code in sorted(selected_codes):
        name, region_code = TINKHUNDLA[code]
        eas = EAS_BY_INKHU.get(code, [])
        have = [ea for ea in eas if ea in idx["files"]]
        have_set = set(have)
        missing = [ea for ea in eas if ea not in have_set]
        print(f"  {name.upper()} ({REGIONS[region_code]}): {len(have)} of {len(eas)}"
              + ("   ⚠ none found - no sheet" if not have else ""))
        if have and missing:
            _print_wrapped("     missing: ", missing)
        found.extend((ea, idx["files"][ea]) for ea in have)
    if found: _print_layout(idx, [ea for ea, _ in found])
    _print_duplicates(idx, source_root, {ea for ea, _ in found})
    return build_and_write(found, output_file)


def report_from_folder(source_root, output_file):
    """TAB 3 - report on every EA file found in the source folder (no list, no selection)."""
    idx = index_source_files(source_root)
    found = sorted(idx["files"].items())
    print(f"Searched {idx['n_folders']} folder(s) - found {len(found)} EA file(s)")
    if found: _print_layout(idx)
    if idx["ignored"]:
        print(f"\nℹ {len(idx['ignored'])} other .xlsx file(s) ignored (name is not a 9-digit EA number):")
        for p in idx["ignored"][:15]: print(f"   {p}")
        if len(idx["ignored"]) > 15: print(f"   ... and {len(idx['ignored']) - 15} more")
    if idx["empty_tops"]:
        print(f"\nℹ {len(idx['empty_tops'])} top-level folder(s) contain no EA files: {', '.join(idx['empty_tops'])}")
    _print_duplicates(idx, source_root)
    return build_and_write(found, output_file)


# =============================================================================
# GUI
# =============================================================================
class _QueueWriter:
    """Sends print() output to the GUI log (and still to the console if there is one)."""
    def __init__(self, q, original):
        self.q, self.original = q, original
    def write(self, text):
        if text:
            self.q.put(("log", text))
            if self.original is not None:
                try: self.original.write(text)
                except Exception: pass
    def flush(self):
        if self.original is not None:
            try: self.original.flush()
            except Exception: pass


def _report_filename(region_codes, tag=""):
    if not region_codes: return f"QC_REPORT{tag}.xlsx"
    prefix = build_report_title(region_codes).split(" QC")[0].replace(" & ", "_").replace(" ", "_")
    return f"{prefix}_QC_REPORT{tag}.xlsx"


class QCReportApp:
    def __init__(self, root):
        self.root = root
        root.title("EA QC Report Generator")
        root.geometry("880x800")
        root.minsize(780, 680)

        self.q = queue.Queue()
        self.gen_buttons = []
        self.last_dir = None
        self.inkhu_vars = {}                     # inkhundla code -> BooleanVar
        self.region_tabs = {}                    # region code -> sub-tab frame
        self.source_var = tk.StringVar()
        self.ealist_var = tk.StringVar()
        self.count_var  = tk.StringVar()
        self.scan_var   = tk.StringVar(value="Select a source folder, then press Scan folder.")

        pad = {"padx": 8, "pady": 4}

        # ---- Shared: source folder (used by all three tabs) -----------------
        src = ttk.LabelFrame(root, text=" Source folder (searched together with all its subfolders) - used by every tab ")
        src.pack(fill="x", **pad)
        src.columnconfigure(0, weight=1)
        ttk.Entry(src, textvariable=self.source_var).grid(row=0, column=0, sticky="ew", **pad)
        ttk.Button(src, text="Browse...", command=self._pick_source).grid(row=0, column=1, **pad)
        self.source_var.trace_add("write", lambda *_: self.scan_var.set("Source folder changed - press Scan folder."))

        # ---- Function tabs --------------------------------------------------
        self.main_nb = ttk.Notebook(root)
        self.main_nb.pack(fill="x", **pad)
        self.tab_list   = ttk.Frame(self.main_nb, padding=10)
        self.tab_inkhu  = ttk.Frame(self.main_nb, padding=10)
        self.tab_folder = ttk.Frame(self.main_nb, padding=10)
        self.main_nb.add(self.tab_list,   text="  1. EA List File  ")
        self.main_nb.add(self.tab_inkhu,  text="  2. Select Tinkhundla  ")
        self.main_nb.add(self.tab_folder, text="  3. All EAs in Folder  ")
        self._build_tab_list(self.tab_list)
        self._build_tab_inkhu(self.tab_inkhu)
        self._build_tab_folder(self.tab_folder)
        self.main_nb.bind("<<NotebookTabChanged>>", self._on_tab_changed)

        # ---- Shared: log + close -------------------------------------------
        logf = ttk.LabelFrame(root, text=" Log ")
        logf.pack(fill="both", expand=True, **pad)
        self.log = scrolledtext.ScrolledText(logf, height=12, font=("Consolas", 9), state="disabled")
        self.log.pack(fill="both", expand=True, padx=6, pady=6)
        bar = ttk.Frame(root); bar.pack(fill="x", padx=8, pady=(0, 8))
        ttk.Button(bar, text="Clear log", command=self._clear_log).pack(side="left")
        ttk.Button(bar, text="Close", command=root.destroy).pack(side="right")

        self._refresh_counts()
        self.root.after(100, self._poll_queue)

    # ---- tab builders -------------------------------------------------------
    def _describe(self, parent, text):
        ttk.Label(parent, text=text, wraplength=780, justify="left").pack(anchor="w", pady=(0, 8))

    def _gen_button(self, parent, command):
        btn = ttk.Button(parent, text="Generate Report", command=command)
        btn.pack(anchor="w", pady=(8, 0))
        self.gen_buttons.append(btn)

    def _build_tab_list(self, tab):
        self._describe(tab, "Report on exactly the EAs listed in a text file (one EA number per line). "
                            "EAs are grouped by inkhundla using the built-in PHC lookup.")
        row = ttk.Frame(tab); row.pack(fill="x")
        row.columnconfigure(1, weight=1)
        ttk.Label(row, text="EA list (.txt):").grid(row=0, column=0, sticky="w", padx=(0, 6))
        ttk.Entry(row, textvariable=self.ealist_var).grid(row=0, column=1, sticky="ew")
        ttk.Button(row, text="Browse...", command=self._pick_ealist).grid(row=0, column=2, padx=6)
        self._gen_button(tab, self._run_ea_list)

    def _build_tab_inkhu(self, tab):
        self._describe(tab, "Tick the tinkhundla to report on, in one or more regions. Every EA the lookup "
                            "lists for a ticked inkhundla is looked for in the source folder.")
        self.region_nb = ttk.Notebook(tab)
        self.region_nb.pack(fill="x")
        for region_code, region_name in REGIONS.items():
            sub = ttk.Frame(self.region_nb, padding=8)
            self.region_nb.add(sub, text=region_name)
            self.region_tabs[region_code] = sub

            bar = ttk.Frame(sub); bar.grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 6))
            ttk.Button(bar, text="Select all",
                       command=lambda rc=region_code: self._set_region(rc, True)).pack(side="left")
            ttk.Button(bar, text="Clear",
                       command=lambda rc=region_code: self._set_region(rc, False)).pack(side="left", padx=6)

            codes = [c for c, (_, rc) in TINKHUNDLA.items() if rc == region_code]
            for i, code in enumerate(codes):
                var = tk.BooleanVar(value=False)
                var.trace_add("write", lambda *_: self._refresh_counts())
                self.inkhu_vars[code] = var
                ttk.Checkbutton(sub, text=f"{TINKHUNDLA[code][0]}  ({len(EAS_BY_INKHU.get(code, []))} EAs)",
                                variable=var).grid(row=1 + i // 3, column=i % 3, sticky="w", padx=6, pady=2)
            for col in range(3): sub.columnconfigure(col, weight=1)
        if DEFAULT_REGION_TAB in self.region_tabs:
            self.region_nb.select(self.region_tabs[DEFAULT_REGION_TAB])

        bottom = ttk.Frame(tab); bottom.pack(fill="x", pady=(6, 0))
        ttk.Label(bottom, textvariable=self.count_var, font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Button(bottom, text="Clear all regions", command=self._clear_all).pack(side="right")
        self._gen_button(tab, self._run_tinkhundla)

    def _build_tab_folder(self, tab):
        self._describe(tab, "Report on every EA file in the source folder - no EA list and no selection needed. "
                            "Searches the folder and ALL its subfolders (e.g. Inkhundla\\EA\\EA.xlsx) for files "
                            "named with a 9-digit EA number.")
        ttk.Button(tab, text="Scan folder", command=self._scan_preview).pack(anchor="w")
        ttk.Label(tab, textvariable=self.scan_var, justify="left",
                  font=("Consolas", 9)).pack(anchor="w", pady=(8, 0))
        self._gen_button(tab, self._run_folder)

    # ---- selection helpers (tab 2) -----------------------------------------
    def _selected_codes(self):
        return [code for code, var in self.inkhu_vars.items() if var.get()]

    def _set_region(self, region_code, value):
        for code, (_, rc) in TINKHUNDLA.items():
            if rc == region_code: self.inkhu_vars[code].set(value)

    def _clear_all(self):
        for var in self.inkhu_vars.values(): var.set(False)

    def _refresh_counts(self):
        selected = set(self._selected_codes())
        for region_code, sub in self.region_tabs.items():
            codes = [c for c, (_, rc) in TINKHUNDLA.items() if rc == region_code]
            n = len(selected.intersection(codes))
            self.region_nb.tab(sub, text=REGIONS[region_code] + (f"  ({n}/{len(codes)})" if n else ""))
        n_eas = sum(len(EAS_BY_INKHU.get(c, [])) for c in selected)
        self.count_var.set(f"Selected: {len(selected)} tinkhundla  |  {n_eas} EAs in lookup")

    # ---- scan preview (tab 3) ----------------------------------------------
    def _on_tab_changed(self, _event=None):
        if self.main_nb.select() == str(self.tab_folder) and os.path.isdir(self.source_var.get().strip()):
            self._scan_preview()

    def _scan_preview(self):
        source = self.source_var.get().strip()
        if not source or not os.path.isdir(source):
            self.scan_var.set("Select a valid source folder first."); return None
        idx = index_source_files(source)
        found = idx["files"]
        per_region, inkhu_seen, unknown = {}, {}, 0
        for ea in found:
            if ea in EA_LOOKUP:
                rc = TINKHUNDLA[EA_LOOKUP[ea][0]][1]
                per_region[rc] = per_region.get(rc, 0) + 1
                inkhu_seen.setdefault(rc, set()).add(EA_LOOKUP[ea][0])
            else:
                unknown += 1
        n_root = sum(1 for loc in idx["location"].values() if loc == "(root)")
        lines = [f"EA files found:        {len(found)}   ({n_root} in root folder, {len(found) - n_root} in subfolders"
                 f" - {idx['n_folders']} folders searched)"]
        for rc in sorted(per_region):
            lines.append(f"  {REGIONS[rc]:<12} {per_region[rc]:>5} EAs in {len(inkhu_seen[rc])} tinkhundla")
        if unknown: lines.append(f"  {'Not in lookup':<12} {unknown:>5} EAs")
        if idx["duplicates"]:
            n_same = sum(1 for d in idx["duplicates"].values() if d["identical"])
            n_diff = len(idx["duplicates"]) - n_same
            lines.append(f"EAs found 2+ times:    {len(idx['duplicates'])}   ({n_same} identical copies, "
                         f"{n_diff} with DIFFERENT content - details in the log)")
        lines.append(f"Other .xlsx ignored:   {len(idx['ignored'])}   (name is not a 9-digit EA number)")
        if idx["empty_tops"]:
            lines.append(f"Folders with no EAs:   {len(idx['empty_tops'])}   ({', '.join(idx['empty_tops'][:5])}"
                         f"{' ...' if len(idx['empty_tops']) > 5 else ''})")
        self.scan_var.set("\n".join(lines))
        return set(per_region)

    # ---- file pickers -------------------------------------------------------
    def _pick_source(self):
        path = filedialog.askdirectory(title="Select the Source Folder (subfolders are searched too)")
        if path:
            self.source_var.set(path)
            if self.main_nb.select() == str(self.tab_folder): self._scan_preview()

    def _pick_ealist(self):
        path = filedialog.askopenfilename(title="Select EA List Text File",
                                          filetypes=[("Text Files", "*.txt"), ("All Files", "*.*")])
        if path: self.ealist_var.set(path)

    def _ask_output(self, suggested):
        path = filedialog.asksaveasfilename(title="Save EXCEL Report As...", defaultextension=".xlsx",
                                            initialfile=suggested,
                                            initialdir=self.last_dir or self.source_var.get() or None,
                                            filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")])
        if path: self.last_dir = os.path.dirname(path)
        return path

    def _check_source(self):
        source = self.source_var.get().strip()
        if not source or not os.path.isdir(source):
            messagebox.showwarning("Source folder", "Select a valid source folder (top of the window).")
            return None
        return source

    # ---- the three Generate buttons ----------------------------------------
    def _run_ea_list(self):
        source = self._check_source()
        if not source: return
        ealist = self.ealist_var.get().strip()
        if not ealist or not os.path.isfile(ealist):
            messagebox.showwarning("EA list", "Select the EA list .txt file."); return
        with open(ealist, "r") as f:
            regions = {TINKHUNDLA[EA_LOOKUP[l.strip()][0]][1] for l in f if l.strip() in EA_LOOKUP}
        output = self._ask_output(_report_filename(regions))
        if output: self._start_job(report_from_ea_list, (source, ealist, output), "EA list")

    def _run_tinkhundla(self):
        source = self._check_source()
        if not source: return
        codes = self._selected_codes()
        if not codes:
            messagebox.showwarning("No tinkhundla", "Tick at least one inkhundla in the region tabs."); return
        output = self._ask_output(_report_filename({TINKHUNDLA[c][1] for c in codes}))
        if output: self._start_job(report_from_tinkhundla, (source, codes, output), "Selected tinkhundla")

    def _run_folder(self):
        source = self._check_source()
        if not source: return
        regions = self._scan_preview() or set()
        output = self._ask_output(_report_filename(regions, "_ALL_FOLDER"))
        if output: self._start_job(report_from_folder, (source, output), "All EAs in folder")

    # ---- background run -----------------------------------------------------
    def _start_job(self, func, args, label):
        self._clear_log()
        for b in self.gen_buttons: b.configure(state="disabled")
        threading.Thread(target=self._worker, args=(func, args, label), daemon=True).start()

    def _worker(self, func, args, label):
        output = args[-1]
        original = sys.stdout
        sys.stdout = _QueueWriter(self.q, original)
        try:
            print(f"=== {label} report ===\n")
            n = func(*args)
            self.q.put(("done", (output, n)))
        except PermissionError:
            self.q.put(("error", f"Could not save:\n{output}\n\nIs the file open in Excel? Close it and try again."))
        except Exception as exc:
            self.q.put(("error", f"{type(exc).__name__}: {exc}"))
        finally:
            sys.stdout = original

    def _clear_log(self):
        self.log.configure(state="normal"); self.log.delete("1.0", "end"); self.log.configure(state="disabled")

    def _poll_queue(self):
        try:
            while True:
                kind, payload = self.q.get_nowait()
                if kind == "log":
                    self.log.configure(state="normal")
                    self.log.insert("end", payload); self.log.see("end")
                    self.log.configure(state="disabled")
                    continue
                for b in self.gen_buttons: b.configure(state="normal")
                if kind == "done":
                    output, n = payload
                    if n == 0:
                        messagebox.showwarning("Nothing written", "No EA files were found for this report.\nSee the log.")
                    elif messagebox.askyesno("Report saved", f"{n} EAs written to:\n{output}\n\nOpen it now?"):
                        try: os.startfile(output)                       # Windows
                        except AttributeError: pass
                elif kind == "error":
                    messagebox.showerror("Error", payload)
        except queue.Empty:
            pass
        self.root.after(100, self._poll_queue)


def main():
    root = tk.Tk()
    QCReportApp(root)
    root.mainloop()

# =============================================================================
# EMBEDDED LOOKUP DATA
# To update: edit the lines below
# (add/remove EA numbers on the right inkhundla line) - no other code changes needed.
# =============================================================================
# EXAMPLE lookup - made-up regions, areas and EA codes. Replace with your own.
REGIONS = {
    1: "North",
    2: "Central",
    3: "South",
    4: "East",
}

# INKHUNDLA_CODE: (INKHUNDLA_NAME, REGION_CODE)
TINKHUNDLA = {
    1: ('North Area 1', 1),
    2: ('North Area 2', 1),
    3: ('Central Area 1', 2),
    4: ('Central Area 2', 2),
    5: ('South Area 1', 3),
    6: ('South Area 2', 3),
    7: ('East Area 1', 4),
    8: ('East Area 2', 4),
}

# One line per inkhundla / area type, up to 10 EAs per line.
# Format:  INKHUNDLA_CODE | R (Rural) or U (Urban) | EA numbers separated by spaces
_EA_LOOKUP_RAW = """
01|R|101100000 101100010 101100020 101100030 101100040
02|U|102100000 102100010 102100020 102100030 102100040
03|R|203100000 203100010 203100020 203100030 203100040
04|U|204100000 204100010 204100020 204100030 204100040
05|R|305100000 305100010 305100020 305100030 305100040
06|U|306100000 306100010 306100020 306100030 306100040
07|R|407100000 407100010 407100020 407100030 407100040
08|U|408100000 408100010 408100020 408100030 408100040
"""

EA_LOOKUP, EAS_BY_INKHU = _parse_lookup(_EA_LOOKUP_RAW)

if __name__ == "__main__":
    main()
