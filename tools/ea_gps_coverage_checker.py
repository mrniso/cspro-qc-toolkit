"""
EA GPS Coverage Checker
======================
Census listing quality checks with a point-and-click interface.

Double-click this file (or run: python ea_gps_coverage_checker.py) and:
  1. Browse to your Listing file (.xlsx or .csv)
  2. Browse to the EA boundary (.geojson)
  3. Browse to the Open Buildings file (.csv or .csv.gz) - optional
  4. Adjust thresholds if needed, click RUN CHECKS
  5. Open the map / reports with the buttons at the bottom

Checks performed:
  - Missing / invalid coordinates
  - GPS accuracy above threshold (<5m rule)
  - AUTO vs MANUAL coordinate mismatch (locked-copy tampering)
  - Points outside the EA boundary (with tolerance buffer)
  - Duplicate locations across different homesteads
  - Buildings with no field point nearby (possible MISSED structures),
    prioritized HIGH / MEDIUM / LOW by size and isolation
  - Field points with no building nearby (possible off-premises capture)

Requirements (install once):
  pip install geopandas shapely folium pandas openpyxl
"""

import os
import sys
import json
import threading
import traceback
import webbrowser

import pandas as pd
import geopandas as gpd
import folium

# ======================================================================
#  CORE CHECKING LOGIC (no GUI dependencies - also importable/testable)
# ======================================================================


# ======================================================================
#  REGION LOCK
# ======================================================================
#  The first digit of an EA code identifies the region:
#     e.g. 1, 2, 3, 4 = the four regions
#
#  Set REGION_LOCK below to the region this copy of the tool is licensed
#  for. Set it to None to disable the lock (national / HQ use).
#
#  ERROR 001 - boundary (.geojson) EA code is outside the allowed region
#  ERROR 002 - Open Buildings file is not the allowed region's file
# ======================================================================

REGION_LOCK = None       # lock disabled - all regions allowed

REGION_NAMES = {1: "NORTH", 2: "CENTRAL", 3: "SOUTH", 4: "EAST"}   # example names


class RegionLockError(Exception):
    """Raised when a file belongs to a region this copy is not licensed for."""


def region_of_code(ea_code):
    """First digit of the EA code -> region number, or None if not numeric."""
    s = "".join(ch for ch in str(ea_code) if ch.isdigit())
    return int(s[0]) if s else None


def allowed_region_name():
    return REGION_NAMES.get(REGION_LOCK, "UNRESTRICTED")


def check_geojson_region(ea_path):
    """ERROR 001 - boundary EA code outside the licensed region."""
    if REGION_LOCK is None:
        return
    code = os.path.splitext(os.path.basename(ea_path))[0]
    reg = region_of_code(code)
    if reg is None or reg != REGION_LOCK:
        raise RegionLockError("ERROR 001")


def check_buildings_region(buildings_path):
    """ERROR 002 - Open Buildings file is not <Region>.gz for this copy."""
    if REGION_LOCK is None or not buildings_path:
        return
    fname = os.path.basename(buildings_path)
    stem = os.path.splitext(fname)[0].upper()
    if stem != allowed_region_name() or not fname.lower().endswith(".gz"):
        raise RegionLockError("ERROR 002")


def find_col(df, *needles, avoid=()):
    for c in df.columns:
        cu = str(c).upper()
        if all(n in cu for n in needles) and not any(a in cu for a in avoid):
            return c
    return None


def auto_detect_coord_cols(df):
    """Handles CSPro listing headers like 'HL03A1: GPS AUTO LATITUDE'
    as well as generic lat/lon column names."""
    lat = (find_col(df, "AUTO", "LATITUDE")
           or find_col(df, "LATITUDE", avoid=("MANUAL",))
           or find_col(df, "GPS", "LAT", avoid=("MANUAL",))
           or next((c for c in df.columns if str(c).lower().strip()
                    in ("lat", "y", "gps_lat", "gpslatitude")), None))
    lon = (find_col(df, "AUTO", "LONGITUDE")
           or find_col(df, "LONGITUDE", avoid=("MANUAL",))
           or find_col(df, "GPS", "LON", avoid=("MANUAL",))
           or next((c for c in df.columns if str(c).lower().strip()
                    in ("lon", "lng", "long", "x", "gps_lon")), None))
    return lat, lon


def load_points(path, log):
    if path.lower().endswith((".xlsx", ".xls", ".xlsm")):
        df = pd.read_excel(path)
    else:
        df = pd.read_csv(path)
    lat_col, lon_col = auto_detect_coord_cols(df)
    if lat_col is None or lon_col is None:
        raise ValueError(
            "Could not detect latitude/longitude columns.\n"
            f"Columns found: {list(df.columns)}")
    log(f"Coordinate columns: {lat_col} / {lon_col}")
    df["_lat"] = pd.to_numeric(df[lat_col], errors="coerce")
    df["_lon"] = pd.to_numeric(df[lon_col], errors="coerce")
    return df


def load_buildings(path, min_conf, ea_bounds, log):
    """Reads Open Buildings CSV/CSV.GZ in chunks, keeping only rows near
    the EA. Also accepts GeoJSON/GPKG/SHP footprint files."""
    if path.lower().endswith((".geojson", ".json", ".gpkg", ".shp")):
        gdf = gpd.read_file(path)
        if gdf.crs is None:
            gdf = gdf.set_crs("EPSG:4326")
        return gdf.to_crs("EPSG:4326")
    keep = []
    pad = 0.005  # ~500m around EA bounding box
    minx, miny, maxx, maxy = ea_bounds
    n_read = 0
    for chunk in pd.read_csv(path, chunksize=200_000):
        n_read += len(chunk)
        if "confidence" in chunk.columns:
            chunk = chunk[chunk["confidence"] >= min_conf]
        if {"latitude", "longitude"} <= set(chunk.columns):
            chunk = chunk[chunk["latitude"].between(miny - pad, maxy + pad)
                          & chunk["longitude"].between(minx - pad, maxx + pad)]
        if len(chunk):
            keep.append(chunk)
        try:
            log(f"  ...scanned {n_read:,} building rows", replace=True)
        except TypeError:
            log(f"  ...scanned {n_read:,} building rows")
    if not keep:
        log("WARNING: no buildings found near this EA in the file - "
            "is it the right tile?")
        return gpd.GeoDataFrame(geometry=[], crs="EPSG:4326")
    df = pd.concat(keep, ignore_index=True)
    if "geometry" in df.columns:
        from shapely import wkt
        geom = df["geometry"].apply(wkt.loads)
        return gpd.GeoDataFrame(df, geometry=geom, crs="EPSG:4326")
    return gpd.GeoDataFrame(
        df, geometry=gpd.points_from_xy(df["longitude"], df["latitude"]),
        crs="EPSG:4326")



def write_kml(report, missed, ea, out_path, title, lat_key="_lat", lon_key="_lon",
              attr_cols=None):
    """Google Earth KML: OK listing points (with full attribute table) and
    missed structures. Flagged points are NOT exported."""
    import html as _html

    def esc(s):
        return _html.escape(str(s), quote=True)

    def clean(v):
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return ""
        s = str(v).strip()
        return "" if s.lower() in ("nan", "nat", "none") else s

    flag_cols = [c for c in report.columns if c.startswith("flag_")]
    hs = find_col(report, "HOMESTEAD")
    hh = find_col(report, "HL11_1") or find_col(report, "HOUSEHOLD")

    # attribute columns = everything from the original spreadsheet
    if attr_cols is None:
        drop = set(flag_cols) | {"any_flag", lat_key, lon_key,
                                 "dist_outside_ea_m", "nearest_building_m"}
        attr_cols = [c for c in report.columns if c not in drop]

    K = ['<?xml version="1.0" encoding="UTF-8"?>',
         '<kml xmlns="http://www.opengis.net/kml/2.2"><Document>',
         f'<name>{esc(title)}</name>']
    styles = {
        "ok":     ("ff00aa00", "http://maps.google.com/mapfiles/kml/paddle/grn-circle.png"),
        "unc":    ("ff0000ff", "http://maps.google.com/mapfiles/kml/paddle/red-stars.png"),
        "outside": ("ff00a5ff", "http://maps.google.com/mapfiles/kml/paddle/orange-diamond.png"),
        "wrongea": ("ffff00ff", "http://maps.google.com/mapfiles/kml/paddle/purple-blank.png"),
    }
    for sid, (col, icon) in styles.items():
        K.append(f'<Style id="{sid}"><IconStyle><color>{col}</color><scale>0.9</scale>'
                 f'<Icon><href>{icon}</href></Icon></IconStyle>'
                 f'<LabelStyle><scale>0.7</scale></LabelStyle></Style>')
    K.append('<Style id="bnd"><LineStyle><color>ffff4400</color><width>3</width></LineStyle>'
             '<PolyStyle><fill>0</fill></PolyStyle></Style>')

    # ---- schema so Google Earth shows a real attribute table ----
    K.append('<Schema name="listing" id="listing">')
    for c in attr_cols:
        K.append(f'<SimpleField type="string" name="{esc(c)}">'
                 f'<displayName>{esc(c)}</displayName></SimpleField>')
    K.append('</Schema>')

    K.append('<Folder><name>EA boundary</name>')
    for geom in ea.geometry:
        polys = [geom] if geom.geom_type == "Polygon" else list(geom.geoms)
        for poly in polys:
            coords = " ".join(f"{x},{y},0" for x, y in poly.exterior.coords)
            K.append('<Placemark><styleUrl>#bnd</styleUrl><Polygon><outerBoundaryIs>'
                     f'<LinearRing><coordinates>{coords}</coordinates></LinearRing>'
                     '</outerBoundaryIs></Polygon></Placemark>')
    K.append('</Folder>')

    # ---- OK points: everything that isn't outside the EA or on the wrong
    # EA number. Accuracy / auto-manual-mismatch / duplicate flags no
    # longer split a point out - it's still a real captured structure and
    # gets the same uniform green placemark as any other OK point. ----
    mapped = report[report[lat_key].notna() & report[lon_key].notna()]
    excl = pd.Series(False, index=mapped.index)
    if "flag_outside_ea" in mapped.columns:
        excl = excl | mapped["flag_outside_ea"]
    if "flag_wrong_ea" in mapped.columns:
        excl = excl | mapped["flag_wrong_ea"]
    ok = mapped[~excl]

    K.append(f'<Folder><name>OK listing points ({len(ok)})</name>')
    for _, row in ok.iterrows():
        bits = []
        if hs and clean(row.get(hs)):
            bits.append(f"HS {clean(row[hs])}")
        if hh and clean(row.get(hh)):
            bits.append(f"HH {clean(row[hh])}")
        nm = " / ".join(bits) if bits else f"Row {row.name}"

        data = []
        for c in attr_cols:
            v = clean(row.get(c))
            if v:
                data.append(f'<SimpleData name="{esc(c)}">{esc(v)}</SimpleData>')
        K.append(
            f'<Placemark><name>{esc(nm)}</name><styleUrl>#ok</styleUrl>'
            f'<ExtendedData><SchemaData schemaUrl="#listing">'
            + "".join(data) +
            '</SchemaData></ExtendedData>'
            f'<Point><coordinates>{row[lon_key]},{row[lat_key]},0</coordinates>'
            '</Point></Placemark>')
    K.append('</Folder>')

    # ---- helper: placemark with the full attribute table ----
    def attr_placemark(row, style, extra_note=""):
        bits = []
        if hs and clean(row.get(hs)):
            bits.append(f"HS {clean(row[hs])}")
        if hh and clean(row.get(hh)):
            bits.append(f"HH {clean(row[hh])}")
        nm = " / ".join(bits) if bits else f"Row {row.name}"
        if extra_note:
            nm = f"{nm} [{extra_note}]"
        data = []
        for c in attr_cols:
            v = clean(row.get(c))
            if v:
                data.append(f'<SimpleData name="{esc(c)}">{esc(v)}</SimpleData>')
        return (f'<Placemark><name>{esc(nm)}</name><styleUrl>#{style}</styleUrl>'
                f'<ExtendedData><SchemaData schemaUrl="#listing">'
                + "".join(data) +
                '</SchemaData></ExtendedData>'
                f'<Point><coordinates>{row[lon_key]},{row[lat_key]},0</coordinates>'
                '</Point></Placemark>')

    # ---- points that fall outside the EA boundary ----
    if "flag_outside_ea" in mapped.columns:
        outside = mapped[mapped["flag_outside_ea"]]
        if len(outside):
            K.append(f'<Folder><name>OUTSIDE EA BOUNDARY ({len(outside)})</name>')
            for _, row in outside.iterrows():
                d = clean(row.get("dist_outside_ea_m"))
                note = f"{d}m outside" if d else "outside EA"
                sus = clean(row.get("suspected_ea_code"))
                if sus:
                    note += f" - inside EA {sus}, possible wrong EA entered"
                K.append(attr_placemark(row, "outside", note))
            K.append('</Folder>')

    # ---- records carrying a different EA number ----
    if "flag_wrong_ea" in mapped.columns:
        wrong = mapped[mapped["flag_wrong_ea"]]
        if len(wrong):
            ea_col = find_col(mapped, "EA NUMBER") or find_col(mapped, "EA:")
            K.append(f'<Folder><name>WRONG EA NUMBER ({len(wrong)})</name>')
            for _, row in wrong.iterrows():
                rec = clean(row.get(ea_col)) if ea_col else ""
                K.append(attr_placemark(row, "wrongea",
                                        f"EA {rec}" if rec else "wrong EA"))
            K.append('</Folder>')

    # ---- uncaptured structures (flat, no priority tiers) ----
    if missed is not None and len(missed):
        K.append(f'<Folder><name>UNCAPTURED STRUCTURES ({len(missed)})</name>')
        for _, row in missed.iterrows():
            area = row.get("area_in_meters", "")
            npm = row.get("nearest_point_m", "")
            pc = row.get("full_plus_code", "")
            d = (f"Area: {area} m2<br/>Nearest field point: {npm} m<br/>"
                 f"Plus code: {pc}")
            nm = "No GPS"
            K.append(f'<Placemark><name>{esc(nm)}</name><styleUrl>#unc</styleUrl>'
                     f'<description><![CDATA[{d}]]></description>'
                     f'<Point><coordinates>{row["lon"]},{row["lat"]},0</coordinates>'
                     '</Point></Placemark>')
        K.append('</Folder>')

    K.append('</Document></kml>')
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(K))
    return out_path


def detect_enum_col(df):
    """Enumerator NAME column (falls back to any enumerator/interviewer/lister column)."""
    return (find_col(df, "ENUMERATOR", "NAME") or find_col(df, "ENUMERATOR")
            or find_col(df, "INTERVIEWER") or find_col(df, "LISTER"))


def _id_str(v):
    s = str(v).strip()
    return s[:-2] if s.endswith(".0") else s


def _enum_values(report, enum_col):
    if not enum_col:
        return pd.Series("UNKNOWN", index=report.index)
    s = report[enum_col].astype(str).str.strip()
    return s.where(~s.str.lower().isin(["", "nan", "nat", "none"]), "UNKNOWN")


def build_issues(report, code, enum_col, missed):
    """One row per (error case, enumerator). Duplicates: one row per homestead."""
    enums = _enum_values(report, enum_col)
    hs_col = find_col(report, "HOMESTEAD")
    hh_col = find_col(report, "HL11_1") or find_col(report, "HOUSEHOLD")
    rows = []

    def add(err, enum, count, recs):
        rows.append({"EA": code, "Enumerator": enum, "Error type": err,
                     "Count": count, "Records": recs})

    def who(i):
        bits = []
        if hs_col and pd.notna(report.at[i, hs_col]) and str(report.at[i, hs_col]).strip():
            bits.append(f"HS {_id_str(report.at[i, hs_col])}")
        if hh_col and pd.notna(report.at[i, hh_col]) and str(report.at[i, hh_col]).strip():
            bits.append(f"HH {_id_str(report.at[i, hh_col])}")
        return " / ".join(bits) if bits else f"row {i}"

    cases = [("flag_missing_coords", "Missing/invalid coordinates"),
             ("flag_poor_accuracy", "GPS accuracy above threshold"),
             ("flag_auto_manual_mismatch", "Auto vs manual GPS mismatch"),
             ("flag_wrong_ea", "Wrong EA number on record"),
             ("flag_outside_ea", "Outside EA boundary"),
             ("flag_ea_swap_suspected", "Outside EA - likely belongs to another EA"),
             ("flag_no_building_nearby", "No building near field point")]
    for col, label in cases:
        if col not in report.columns:
            continue
        mask = report[col]
        if col == "flag_outside_ea" and "flag_ea_swap_suspected" in report.columns:
            mask = mask & ~report["flag_ea_swap_suspected"]
        sel = enums[mask]
        for en in sorted(sel.unique()):
            idx = sel[sel == en].index
            recs = []
            for i in idx:
                r = who(i)
                if col == "flag_ea_swap_suspected":
                    r += f" -> EA {report.at[i, 'suspected_ea_code']}"
                recs.append(r)
            add(label, en, len(idx), "; ".join(recs))

    if "duplicate_households" in report.columns:
        for i in report.index[report["duplicate_households"] != ""]:
            if hs_col and pd.notna(report.at[i, hs_col]):
                members = report.index[report["flag_duplicate_location"]
                                       & (report[hs_col] == report.at[i, hs_col])]
            else:
                members = [i]
            add("Duplicate location", "; ".join(sorted(set(enums[members]))),
                len(members), report.at[i, "duplicate_households"])

    if missed is not None and len(missed):
        vc = missed["priority"].value_counts() if "priority" in missed else {}
        det = ", ".join(f"{k} {int(vc.get(k, 0))}" for k in ("HIGH", "MEDIUM", "LOW"))
        add("Possible missed structures", "; ".join(sorted(set(enums))),
            len(missed), det)
    return rows


def run_checks(points_path, ea_path, buildings_path, out_dir, prefix,
               buffer_m=10, dup_dist=3, match_dist=15,
               max_accuracy=5.0, min_confidence=0.70, log=print,
               buildings_gdf=None, all_ea_gdf=None):
    results = {}
    have_buildings = bool(buildings_path) or (buildings_gdf is not None)

    # ---------------- region lock ----------------
    check_geojson_region(ea_path)
    if buildings_path:
        check_buildings_region(buildings_path)

    # ---------------- load ----------------
    log("Loading listing file...")
    df = load_points(points_path, log)
    original_columns = [c for c in df.columns if c not in ("_lat", "_lon")]
    log(f"Records: {len(df)}")

    ea = gpd.read_file(ea_path)
    if ea.crs is None:
        ea = ea.set_crs("EPSG:4326")
    ea = ea.to_crs("EPSG:4326")
    ea_union = ea.union_all() if hasattr(ea, "union_all") else ea.unary_union
    centroid = ea_union.centroid
    utm_zone = int((centroid.x + 180) / 6) + 1
    epsg = 32700 + utm_zone if centroid.y < 0 else 32600 + utm_zone
    metric_crs = f"EPSG:{epsg}"
    ea_metric = gpd.GeoSeries([ea_union], crs="EPSG:4326").to_crs(metric_crs).iloc[0]

    # ---------------- check 1: missing coords ----------------
    df["flag_missing_coords"] = (
        df["_lat"].isna() | df["_lon"].isna()
        | ((df["_lat"] == 0) & (df["_lon"] == 0))
        | (df["_lat"].abs() > 90) | (df["_lon"].abs() > 180))

    # ---------------- check 1b: accuracy ----------------
    acc_col = find_col(df, "AUTO", "ACCURACY") or find_col(df, "ACCURACY", avoid=("MANUAL",))
    if acc_col:
        df["flag_poor_accuracy"] = pd.to_numeric(df[acc_col], errors="coerce") > max_accuracy
        log(f"Accuracy column: {acc_col} (threshold {max_accuracy}m)")

    # ---------------- check 1c: auto vs manual ----------------
    lat_man = find_col(df, "MANUAL", "LATITUDE")
    lon_man = find_col(df, "MANUAL", "LONGITUDE")
    if lat_man and lon_man:
        mlat = pd.to_numeric(df[lat_man], errors="coerce")
        mlon = pd.to_numeric(df[lon_man], errors="coerce")
        df["flag_auto_manual_mismatch"] = (
            ((df["_lat"] - mlat).abs() > 1e-6) | ((df["_lon"] - mlon).abs() > 1e-6)
        ) & df["_lat"].notna() & mlat.notna()

    # ---------------- check 1d: wrong EA number in the record ----------------
    ea_code_expected = os.path.splitext(os.path.basename(ea_path))[0].strip()
    ea_col = find_col(df, "EA NUMBER") or find_col(df, "EA:")
    if ea_col and ea_code_expected:
        rec_ea = df[ea_col].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
        df["flag_wrong_ea"] = (rec_ea != str(ea_code_expected)) & rec_ea.ne("nan")
        log(f"EA number column: {ea_col} (expected {ea_code_expected})")

    valid = df[~df["flag_missing_coords"]].copy()
    pts = gpd.GeoDataFrame(
        valid, geometry=gpd.points_from_xy(valid["_lon"], valid["_lat"]),
        crs="EPSG:4326")
    pts_m = pts.to_crs(metric_crs)

    # ---------------- check 2: outside EA ----------------
    ea_buffered = ea_metric.buffer(buffer_m)
    pts["dist_outside_ea_m"] = pts_m.geometry.apply(
        lambda g: 0.0 if ea_metric.contains(g) else round(g.distance(ea_metric), 1))
    pts["flag_outside_ea"] = ~pts_m.within(ea_buffered)

    # ---------------- check 2b: possible EA-number swap ----------------
    # A point outside its own EA's boundary might not be GPS drift at all -
    # if it lands cleanly inside a *different* EA's polygon, the enumerator
    # likely captured it correctly but entered/was assigned the wrong EA
    # number. Only possible in batch mode, where every EA's boundary is
    # available for comparison.
    pts["suspected_ea_code"] = ""
    pts["flag_ea_swap_suspected"] = False
    if all_ea_gdf is not None and len(all_ea_gdf) and pts["flag_outside_ea"].any():
        from shapely.strtree import STRtree
        others = all_ea_gdf[all_ea_gdf["ea_code"] != str(ea_code_expected)]
        others = others.to_crs(metric_crs).reset_index(drop=True)
        if len(others):
            other_tree = STRtree(list(others.geometry))
            other_codes = others["ea_code"].tolist()
            out_idx = pts.index[pts["flag_outside_ea"]]
            for idx in out_idx:
                geom = pts_m.geometry.loc[idx]
                owner = ""
                for cand in other_tree.query(geom):
                    if others.geometry.iloc[int(cand)].contains(geom):
                        owner = other_codes[int(cand)]
                        break
                if owner:
                    pts.loc[idx, "suspected_ea_code"] = owner
                    pts.loc[idx, "flag_ea_swap_suspected"] = True

    # ---------------- check 3: duplicates (homestead-aware) ----------------
    pts["flag_duplicate_location"] = False
    pts["duplicate_households"] = ""
    hs_col = find_col(pts, "HOMESTEAD")
    hh_col = find_col(pts, "HL11_1") or find_col(pts, "HOUSEHOLD")
    hs = pts[hs_col] if hs_col else pd.Series([None] * len(pts), index=pts.index)
    if hs_col:
        log(f"Duplicate check ignores same-homestead pairs ({hs_col})")
    from shapely.strtree import STRtree
    geoms = list(pts_m.geometry)
    hvals = list(hs)
    if geoms:
        tree = STRtree(geoms)
        dup_idx = set()
        partners = {}
        for i, g in enumerate(geoms):
            for j in tree.query(g.buffer(dup_dist)):
                j = int(j)
                if j == i or geoms[j].distance(g) > dup_dist:
                    continue
                same = (hvals[i] is not None and not pd.isna(hvals[i])
                        and hvals[i] == hvals[j])
                if not same:
                    dup_idx.add(i); dup_idx.add(j)
                    partners.setdefault(i, set()).add(j)
                    partners.setdefault(j, set()).add(i)
        pts.iloc[list(dup_idx), pts.columns.get_loc("flag_duplicate_location")] = True

        # One text per homestead, written on ONE row only (its first duplicate row)
        def _hs_key(k):
            v = hvals[k]
            return v if (hs_col and v is not None and not pd.isna(v)) else f"row{pts.index[k]}"

        def _hs_lab(k):
            v = hvals[k]
            return f"HS {_id_str(v)}" if (hs_col and v is not None and not pd.isna(v)) \
                else f"row {pts.index[k]}"

        def _hh_lab(k):
            return _id_str(pts.iloc[k][hh_col]) if hh_col and pd.notna(pts.iloc[k][hh_col]) \
                else f"row {pts.index[k]}"

        groups = {}
        for k in sorted(dup_idx):
            groups.setdefault(_hs_key(k), []).append(k)
        dcol = pts.columns.get_loc("duplicate_households")
        for key, members in groups.items():
            hhs = sorted({_hh_lab(k) for k in members})
            others = sorted({f"{_hs_lab(o)} (HH {_hh_lab(o)})"
                             for k in members for o in partners.get(k, ())
                             if _hs_key(o) != key})
            text = (f"{_hs_lab(members[0])}: HH {', '.join(hhs)} duplicated with "
                    + "; ".join(others))
            pts.iloc[members[0], dcol] = text

    # ---------------- check 4: buildings ----------------
    missed = None
    if have_buildings:
        if buildings_gdf is not None:
            bld = buildings_gdf
        else:
            log("Loading buildings file (large files take a few minutes)...")
            bld = load_buildings(buildings_path, min_confidence, ea.total_bounds, log)
        bld = bld[bld.intersects(ea_union)].copy()
        log(f"Buildings inside EA (conf>={min_confidence}): {len(bld)}")
        bld_m = bld.to_crs(metric_crs)

        pt_geoms = geoms
        pt_tree = STRtree(pt_geoms) if pt_geoms else None

        def nearest_pt(geom):
            if pt_tree is None:
                return float("inf")
            cand = pt_tree.query(geom.buffer(match_dist * 3))
            if len(cand) == 0:
                return float("inf")
            return min(pt_geoms[int(c)].distance(geom) for c in cand)

        bld_m["nearest_point_m"] = bld_m.geometry.apply(nearest_pt)
        bld["nearest_point_m"] = bld_m["nearest_point_m"].round(1)
        bld["flag_no_field_point"] = bld_m["nearest_point_m"] > match_dist
        missed = bld[bld["flag_no_field_point"]].copy()

        def priority(r):
            far = (pd.isna(r["nearest_point_m"])
                   or r["nearest_point_m"] == float("inf")
                   or r["nearest_point_m"] > match_dist * 2)
            big = r.get("area_in_meters", 0) >= 25
            if far and big:
                return "HIGH"
            if far or big:
                return "MEDIUM"
            return "LOW"
        if len(missed):
            missed["priority"] = missed.apply(priority, axis=1)
            cen = missed.to_crs(metric_crs).geometry.centroid.to_crs("EPSG:4326")
            missed["lat"] = [round(q.y, 6) for q in cen]
            missed["lon"] = [round(q.x, 6) for q in cen]

        b_geoms = list(bld_m.geometry)
        b_tree = STRtree(b_geoms) if b_geoms else None

        def nearest_b(geom):
            if b_tree is None:
                return float("inf")
            cand = b_tree.query(geom.buffer(match_dist * 3))
            if len(cand) == 0:
                return float("inf")
            return min(b_geoms[int(c)].distance(geom) for c in cand)

        pts["nearest_building_m"] = [round(nearest_b(g), 1) for g in pt_geoms]
        pts["flag_no_building_nearby"] = pts["nearest_building_m"] > match_dist

    # ---------------- merge + write report ----------------
    flag_cols = [c for c in pts.columns
                 if (c.startswith("flag_") or c.startswith("dist_")
                     or c.startswith("nearest_") or c.startswith("suspected_")
                     or c == "duplicate_households")
                 and c not in df.columns]
    report = df.merge(pts[flag_cols], left_index=True, right_index=True, how="left")
    for c in [c for c in report.columns if c.startswith("flag_")]:
        report[c] = report[c].fillna(False).astype(bool)
    if "suspected_ea_code" in report.columns:
        report["suspected_ea_code"] = report["suspected_ea_code"].fillna("")
    if "duplicate_households" in report.columns:
        report["duplicate_households"] = report["duplicate_households"].fillna("")
    report["any_flag"] = report[[c for c in report.columns
                                 if c.startswith("flag_")]].any(axis=1)

    p = os.path.join(out_dir, f"{prefix}_" if prefix else "")
    out = report.drop(columns=["_lat", "_lon"])
    out.to_csv(p + "flags_report.csv", index=False)
    try:
        out.to_excel(p + "flags_report.xlsx", index=False)
    except Exception:
        pass
    results["report"] = p + "flags_report.xlsx"

    # records with no usable GPS - cannot be mapped, listed for field follow-up
    uncap = report[report["flag_missing_coords"]]
    if len(uncap):
        uncap.drop(columns=["_lat", "_lon"]).to_csv(
            p + "uncaptured_coordinates.csv", index=False)
        results["uncaptured"] = p + "uncaptured_coordinates.csv"

    if have_buildings and missed is not None and len(missed):
        order = {"HIGH": 0, "MEDIUM": 1, "LOW": 2}
        msort = missed.sort_values(
            ["priority", "area_in_meters"] if "area_in_meters" in missed else ["priority"],
            ascending=[True, False] if "area_in_meters" in missed else [True],
            key=lambda s: s.map(order) if s.name == "priority" else s)
        msort.drop(columns="geometry").to_csv(p + "missed_buildings.csv", index=False)
        results["missed"] = p + "missed_buildings.csv"

    # ---------------- summary + counts ----------------
    log("")
    log("========== SUMMARY ==========")
    log(f"Total records:               {len(df)}")
    log(f"Missing/invalid coords:      {int(report['flag_missing_coords'].sum())}")
    counts = {"records": len(df),
              "uncaptured_coords": int(report["flag_missing_coords"].sum()),
              "missing_coords": int(report["flag_missing_coords"].sum()),
              "outside_ea": int(report["flag_outside_ea"].sum()),
              "duplicates": int(report["flag_duplicate_location"].sum())}
    if "flag_wrong_ea" in report:
        counts["wrong_ea_number"] = int(report["flag_wrong_ea"].sum())
        log(f"Wrong EA number on record:   {counts['wrong_ea_number']}")
    if "flag_poor_accuracy" in report:
        counts["poor_accuracy"] = int(report["flag_poor_accuracy"].sum())
        log(f"Accuracy > {max_accuracy}m:            {counts['poor_accuracy']}")
    if "flag_auto_manual_mismatch" in report:
        counts["auto_manual_mismatch"] = int(report["flag_auto_manual_mismatch"].sum())
        log(f"Auto/manual GPS mismatch:    {counts['auto_manual_mismatch']}")
    log(f"Outside EA (>{buffer_m}m buffer):    {counts['outside_ea']}")
    if "flag_ea_swap_suspected" in report:
        counts["outside_ea_likely_wrong_ea"] = int(report["flag_ea_swap_suspected"].sum())
        log(f"  ...of which inside a different EA: {counts['outside_ea_likely_wrong_ea']}")
        if counts["outside_ea_likely_wrong_ea"]:
            vc = report.loc[report["flag_ea_swap_suspected"],
                            "suspected_ea_code"].value_counts()
            counts["outside_ea_suspected_codes"] = "; ".join(
                f"{code} ({n})" for code, n in vc.items())
            log(f"      suspected EA(s): {counts['outside_ea_suspected_codes']}")

            hs_id_col = find_col(report, "HOMESTEAD")
            hh_id_col = find_col(report, "HL11_1") or find_col(report, "HOUSEHOLD")

            def _clean_id(v):
                s = str(v).strip()
                return s[:-2] if s.endswith(".0") else s

            labels = []
            swap_list = []
            for _, row in report.loc[report["flag_ea_swap_suspected"]].iterrows():
                bits = []
                if hs_id_col and pd.notna(row.get(hs_id_col)) and str(row.get(hs_id_col)).strip():
                    bits.append(f"HS {_clean_id(row[hs_id_col])}")
                if hh_id_col and pd.notna(row.get(hh_id_col)) and str(row.get(hh_id_col)).strip():
                    bits.append(f"HH {_clean_id(row[hh_id_col])}")
                who = " / ".join(bits) if bits else f"row {row.name}"
                labels.append(f"{who} -> EA {row['suspected_ea_code']}")
                swap_list.append((f"{who} -> EA {row['suspected_ea_code']}",
                                  str(row["suspected_ea_code"])))
            results["swap_list"] = swap_list
            counts["outside_ea_suspected_records"] = "; ".join(labels)
            log(f"      records: {counts['outside_ea_suspected_records']}")
        else:
            counts["outside_ea_suspected_codes"] = ""
            counts["outside_ea_suspected_records"] = ""
    log(f"Duplicate locations:         {counts['duplicates']}")
    if have_buildings:
        counts["points_no_building"] = int(report["flag_no_building_nearby"].sum())
        counts["missed_total"] = len(missed) if missed is not None else 0
        log(f"Points w/o building <{match_dist}m:    {counts['points_no_building']}")
        log(f"Possible MISSED structures:  {counts['missed_total']}")
        if missed is not None and len(missed):
            vc = missed["priority"].value_counts()
            counts["missed_HIGH"] = int(vc.get("HIGH", 0))
            counts["missed_MEDIUM"] = int(vc.get("MEDIUM", 0))
            counts["missed_LOW"] = int(vc.get("LOW", 0))
            log(f"   HIGH: {counts['missed_HIGH']}   MEDIUM: {counts['missed_MEDIUM']}"
                f"   LOW: {counts['missed_LOW']}")
    enum_col = detect_enum_col(df)
    if enum_col:
        log(f"Enumerator column: {enum_col}")
    else:
        log("WARNING: no enumerator column found in listing - enumerator = UNKNOWN")
    counts["enumerators"] = "; ".join(sorted(set(_enum_values(report, enum_col))))
    results["counts"] = counts
    issues = build_issues(report, prefix or ea_code_expected, enum_col,
                          missed if have_buildings else None)
    results["issues"] = issues
    pd.DataFrame(issues, columns=["EA", "Enumerator", "Error type", "Count", "Records"]
                 ).to_csv(p + "error_summary.csv", index=False)

    # ---------------- KML for Google Earth ----------------
    try:
        kml_path = p + "google_earth.kml"
        orig_cols = [c for c in original_columns if c in report.columns]
        write_kml(report, missed if have_buildings else None, ea, kml_path,
                  title=(prefix or "EA") + " - GPS check",
                  attr_cols=orig_cols)
        results["kml"] = kml_path
        log("KML for Google Earth written.")
    except Exception as e:
        log(f"KML export skipped: {e}")

    # ---------------- map ----------------
    log("Building map...")
    m = folium.Map(location=[centroid.y, centroid.x], zoom_start=16, tiles=None)
    folium.TileLayer("OpenStreetMap", name="Streets").add_to(m)
    folium.TileLayer(
        tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
        attr="Esri World Imagery", name="Satellite").add_to(m)
    folium.GeoJson(ea, name="EA boundary",
                   style_function=lambda x: {"color": "#0044ff", "weight": 3,
                                             "fill": False}).add_to(m)
    ok_grp = folium.FeatureGroup(name="OK points")
    fl_grp = folium.FeatureGroup(name="Flagged points")
    fcols = [c for c in pts.columns if c.startswith("flag_")]
    for _, r in pts.iterrows():
        flagged = any(bool(r.get(c, False)) for c in fcols)
        reasons = ", ".join(c.replace("flag_", "") for c in fcols if r.get(c, False))
        if r.get("suspected_ea_code"):
            reasons += f" (likely belongs to EA {r['suspected_ea_code']})"
        folium.CircleMarker(
            [r.geometry.y, r.geometry.x], radius=5,
            color="red" if flagged else "green", fill=True, fill_opacity=0.8,
            popup=folium.Popup(f"Row {r.name}<br>{reasons or 'OK'}", max_width=250)
        ).add_to(fl_grp if flagged else ok_grp)
    ok_grp.add_to(m); fl_grp.add_to(m)

    if have_buildings and missed is not None and len(missed):
        colors = {"HIGH": "#ff2d00", "MEDIUM": "orange", "LOW": "#ffd000"}
        for prio in ["HIGH", "MEDIUM", "LOW"]:
            grp = folium.FeatureGroup(name=f"Missed structures - {prio}")
            for _, r in missed[missed["priority"] == prio].iterrows():
                area = r.get("area_in_meters", "?")
                npm = r.get("nearest_point_m", "?")
                folium.GeoJson(
                    r.geometry.__geo_interface__,
                    style_function=(lambda x, c=colors[prio]:
                                    {"color": c, "weight": 2, "fillColor": c,
                                     "fillOpacity": 0.45}),
                    tooltip=f"{prio} | {area} m2 | nearest point {npm} m"
                ).add_to(grp)
            grp.add_to(m)

    folium.LayerControl().add_to(m)
    map_path = p + "ea_check_map.html"
    m.save(map_path)
    results["map"] = map_path
    log(f"Done. Outputs in: {out_dir}")
    return results


# ======================================================================
#  BATCH MODE
# ======================================================================

LISTING_EXTS = (".xlsx", ".xlsm", ".xls", ".csv")
BOUNDARY_EXTS = (".geojson", ".json")

# Files this tool writes itself - never treat them as listing inputs, even if
# the output folder sits inside the listings folder tree.
OUTPUT_MARKERS = ("flags_report", "error_summary", "uncaptured_coordinates",
                  "missed_buildings", "batch_summary", "batch_error_cases")


def _norm(path):
    return os.path.normcase(os.path.abspath(path))


def walk_files(folder, exts, skip_dirs=()):
    """RECURSIVE search: yield (stem, full_path) for every file with one of
    `exts` anywhere under `folder`, no matter how many sub-folders deep.
    Folders in `skip_dirs` (e.g. the output folder) are not entered."""
    skip = {_norm(d) for d in skip_dirs if d}
    for dirpath, dirnames, filenames in os.walk(folder):
        # prune excluded / hidden folders so os.walk never descends into them
        dirnames[:] = sorted(
            d for d in dirnames
            if not d.startswith(".")
            and _norm(os.path.join(dirpath, d)) not in skip)
        for fn in sorted(filenames):
            stem, ext = os.path.splitext(fn)
            if ext.lower() in exts:
                yield stem.strip(), os.path.join(dirpath, fn)


def find_pairs(listings_folder, boundaries_folder, exclude_dirs=(), log=None):
    """Pair listing files with boundary files by EA code = filename stem.
    BOTH folders are searched recursively - files can sit any number of
    sub-folders deep. Returns (pairs, listings_without_boundary,
    boundaries_without_listing)."""
    listings, boundaries = {}, {}
    dup_l, dup_b = {}, {}

    for stem, path in walk_files(listings_folder, LISTING_EXTS, exclude_dirs):
        fn = os.path.basename(path)
        if fn.startswith("~$"):      # Excel temp/lock file of an open workbook
            continue
        if any(m in fn.lower() for m in OUTPUT_MARKERS):
            continue
        if stem in listings:
            dup_l.setdefault(stem, [listings[stem]]).append(path)
            continue
        listings[stem] = path

    for stem, path in walk_files(boundaries_folder, BOUNDARY_EXTS, exclude_dirs):
        if stem in boundaries:
            dup_b.setdefault(stem, [boundaries[stem]]).append(path)
            continue
        boundaries[stem] = path

    if log:
        log(f"Found {len(listings)} listing file(s) and {len(boundaries)} "
            f"boundary file(s) (all sub-folders searched)")
        for kind, dups in (("listing", dup_l), ("boundary", dup_b)):
            for stem, paths in sorted(dups.items()):
                log(f"WARNING: EA {stem} has {len(paths)} {kind} files - "
                    f"using the first: {paths[0]}")
                for extra in paths[1:]:
                    log(f"         ignored: {extra}")

    pairs = {c: (listings[c], boundaries[c]) for c in listings if c in boundaries}
    no_b = sorted(set(listings) - set(pairs))
    no_l = sorted(set(boundaries) - set(pairs))
    return pairs, no_b, no_l


def read_ea_list(txt_path):
    """One EA code per line; commas/semicolons/spaces also accepted.
    Lines starting with # are comments."""
    codes = []
    with open(txt_path, encoding="utf-8-sig") as f:
        for line in f:
            line = line.split("#")[0]
            for tok in line.replace(",", " ").replace(";", " ").split():
                codes.append(tok.strip())
    return [c for c in codes if c]


def run_batch(listings_folder, boundaries_folder, out_root, buildings_path,
              codes=None, log=print, **kw):
    """Process many EAs. Loads the buildings file ONCE for the combined
    extent of all selected EAs, then reuses it per EA."""
    if buildings_path:
        check_buildings_region(buildings_path)
    log("Searching listings and boundaries folders (including all sub-folders)...")
    pairs, no_b, no_l = find_pairs(listings_folder, boundaries_folder,
                                   exclude_dirs=(out_root,), log=log)
    if not pairs:
        raise ValueError("No matching listing+boundary pairs found. Files in "
                         "the two folders (or any of their sub-folders) must "
                         "share the same name, e.g. 216100010.xlsx somewhere "
                         "under the listings folder and 216100010.geojson "
                         "somewhere under the boundaries folder.")
    if no_b:
        log(f"NOTE: {len(no_b)} listing file(s) with no matching boundary: "
            + ", ".join(no_b[:10]) + ("..." if len(no_b) > 10 else ""))
    if no_l:
        log(f"NOTE: {len(no_l)} boundary file(s) with no matching listing: "
            + ", ".join(no_l[:10]) + ("..." if len(no_l) > 10 else ""))

    if codes is not None:
        missing = [c for c in codes if c not in pairs]
        if missing:
            log(f"WARNING: {len(missing)} EA code(s) from the text file not "
                f"found in the batch folder: {', '.join(missing[:15])}"
                + ("..." if len(missing) > 15 else ""))
        selected = {c: pairs[c] for c in codes if c in pairs}
        if not selected:
            raise ValueError("None of the EA codes in the text file matched "
                             "files in the batch folder.")
    else:
        selected = dict(sorted(pairs.items()))

    if REGION_LOCK is not None:
        wrong = {c: v for c, v in selected.items()
                 if region_of_code(c) != REGION_LOCK}
        if wrong:
            log("ERROR 001")
            selected = {c: v for c, v in selected.items() if c not in wrong}
        if not selected:
            raise RegionLockError("ERROR 001")

    log(f"EAs to process: {len(selected)}")
    os.makedirs(out_root, exist_ok=True)

    # Load every EA boundary once - used for (a) the combined extent for the
    # buildings file, and (b) the neighbor-EA "possible EA swap" check, which
    # needs every other EA's polygon available for comparison.
    log("Loading EA boundaries...")
    ea_records, bounds = [], []
    for code, (pts_f, ea_f) in selected.items():
        g = gpd.read_file(ea_f)
        if g.crs is None:
            g = g.set_crs("EPSG:4326")
        g = g.to_crs("EPSG:4326")
        union = g.union_all() if hasattr(g, "union_all") else g.unary_union
        ea_records.append({"ea_code": code, "geometry": union})
        bounds.append(g.total_bounds)
    all_ea_gdf = gpd.GeoDataFrame(ea_records, crs="EPSG:4326")

    bld_all = None
    if buildings_path:
        log("Loading buildings file once for all selected EAs...")
        import numpy as np
        b = np.array(bounds)
        combined = (b[:, 0].min(), b[:, 1].min(), b[:, 2].max(), b[:, 3].max())
        bld_all = load_buildings(buildings_path,
                                 kw.get("min_confidence", 0.70), combined, log)
        log(f"Buildings kept near selected EAs: {len(bld_all):,}")

    rows = []
    long_rows = []
    ok, failed = 0, 0
    for i, (code, (pts_f, ea_f)) in enumerate(selected.items(), 1):
        log("")
        log(f"===== [{i}/{len(selected)}] EA {code} =====")
        ea_out = os.path.join(out_root, code)
        os.makedirs(ea_out, exist_ok=True)
        try:
            res = run_checks(pts_f, ea_f, buildings_path, ea_out, code,
                             log=log, buildings_gdf=bld_all,
                             all_ea_gdf=all_ea_gdf, **kw)
            row = {"EA": code, "status": "OK"}
            row.update(res.get("counts", {}))
            row["Enumerator"] = row.pop("enumerators", "")
            row["_swaps"] = res.get("swap_list", [])
            rows.append(row)
            for r in res.get("issues", []):
                long_rows.append({**r, "status": "OK"})
            if not res.get("issues"):
                long_rows.append({"EA": code, "Enumerator": row["Enumerator"],
                                  "Error type": "No errors", "Count": 0,
                                  "Records": "", "status": "OK"})
            ok += 1
        except Exception as e:
            log(f"EA {code} FAILED: {e}")
            rows.append({"EA": code, "status": f"FAILED: {e}"})
            long_rows.append({"EA": code, "Enumerator": "", "Error type": "FAILED",
                              "Count": "", "Records": str(e), "status": "FAILED"})
            failed += 1

    # Detailed list: one error case per row (kept as a separate file)
    cases = pd.DataFrame(long_rows, columns=["EA", "Enumerator", "Error type",
                                             "Count", "Records", "status"])
    cases.to_csv(os.path.join(out_root, "batch_error_cases.csv"), index=False)

    # MAIN summary: one row per EA. Every suspected wrong-EA record gets its OWN
    # row, with the enumerator of the EA it appears to belong to in the next column.
    enum_map = {r["EA"]: r.get("Enumerator", "") for r in rows}
    out_rows = []
    for r in rows:
        swaps = r.pop("_swaps", [])
        if not swaps:
            out_rows.append(r)
            continue
        for k, (label, tcode) in enumerate(swaps):
            nr = dict(r) if k == 0 else {"EA": r["EA"], "Enumerator": r.get("Enumerator", ""),
                                         "status": r.get("status", "")}
            nr["outside_ea_suspected_codes"] = tcode
            nr["outside_ea_suspected_records"] = label
            nr["suspected_ea_enumerator"] = enum_map.get(tcode, "")
            out_rows.append(nr)
    for r in rows:
        r.pop("_swaps", None)
    summary = pd.DataFrame(out_rows)
    if "Enumerator" in summary.columns:
        summary.insert(1, "Enumerator", summary.pop("Enumerator"))
    if "suspected_ea_enumerator" in summary.columns:
        col = summary.pop("suspected_ea_enumerator")
        pos = (list(summary.columns).index("outside_ea_suspected_records") + 1
               if "outside_ea_suspected_records" in summary.columns
               else len(summary.columns))
        summary.insert(pos, "suspected_ea_enumerator", col)
    for c in summary.columns:           # whole-number columns: 20 not 20.0
        if pd.api.types.is_float_dtype(summary[c]):
            nn = summary[c].dropna()
            if (nn % 1 == 0).all():
                summary[c] = summary[c].astype("Int64")
    sum_csv = os.path.join(out_root, "batch_summary.csv")
    summary.to_csv(sum_csv, index=False)
    try:
        summary.to_excel(os.path.join(out_root, "batch_summary.xlsx"), index=False)
    except Exception:
        pass

    log("")
    log("========== BATCH COMPLETE ==========")
    log(f"Processed OK: {ok}   Failed: {failed}")
    log(f"Summary table: {sum_csv}")
    return {"folder": out_root, "summary": sum_csv}


# ======================================================================
#  GUI
# ======================================================================

def launch_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    CFG = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                       "ea_checker_settings.json")

    def load_cfg():
        try:
            return json.load(open(CFG))
        except Exception:
            return {}

    def save_cfg(d):
        try:
            json.dump(d, open(CFG, "w"))
        except Exception:
            pass

    cfg = load_cfg()

    root = tk.Tk()
    lock_txt = (f"{allowed_region_name()} REGION" if REGION_LOCK is not None
                else "UNRESTRICTED")
    root.title(f"EA GPS Coverage Checker - Census Listing  [{lock_txt}]")
    root.geometry("820x700")
    root.minsize(720, 600)

    frm = ttk.Frame(root, padding=10)
    frm.pack(fill="both", expand=True)
    frm.columnconfigure(0, weight=1)

    # ---------------- helper to build a file/folder picker row ----------------
    def picker(parent, row, label, key, kind="file", types=None, must=True):
        parent.columnconfigure(1, weight=1)
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=3)
        var = tk.StringVar(value=cfg.get(key, ""))
        ttk.Entry(parent, textvariable=var).grid(row=row, column=1,
                                                 sticky="ew", padx=6, pady=3)

        def browse():
            if kind == "folder":
                f = filedialog.askdirectory(title=label)
            else:
                f = filedialog.askopenfilename(title=label,
                                               filetypes=types or [("All", "*.*")])
            if f:
                var.set(f)
        ttk.Button(parent, text="Browse...", command=browse).grid(
            row=row, column=2, pady=3)
        return var

    # ---------------- tabs ----------------
    banner = tk.Label(
        frm, anchor="w", padx=8, pady=4,
        text=(f"  Licensed region: {allowed_region_name()}  "
           #   f"(EA codes starting with {REGION_LOCK})"
              if REGION_LOCK is not None
              else "  Unrestricted copy - all regions allowed"),
        bg=("#123d1f" if REGION_LOCK is not None else "#3d3312"),
        fg="#d9f7d9", font=("Segoe UI", 9, "bold"))
    banner.grid(row=0, column=0, sticky="ew", pady=(0, 6))

    nb = ttk.Notebook(frm)
    nb.grid(row=1, column=0, sticky="ew")

    tab1 = ttk.Frame(nb, padding=8)
    tab2 = ttk.Frame(nb, padding=8)
    tab3 = ttk.Frame(nb, padding=8)
    nb.add(tab1, text=" Single EA ")
    nb.add(tab2, text=" Batch Folder (all EAs) ")
    nb.add(tab3, text=" Batch + EA List ")

    # Tab 1: single EA
    v_points = picker(tab1, 0, "Listing file (.xlsx / .csv):", "points",
                      types=[("Listing", "*.xlsx *.xls *.csv"), ("All", "*.*")])
    v_ea = picker(tab1, 1, "EA boundary (.geojson):", "ea",
                  types=[("GeoJSON", "*.geojson *.json"), ("All", "*.*")])
    ttk.Label(tab1, foreground="#555",
              text="Outputs are saved next to the listing file."
              ).grid(row=2, column=0, columnspan=3, sticky="w")

    # Tab 2: batch all
    v_lfolder2 = picker(tab2, 0, "Listings folder (.xlsx / .csv):",
                        "listings_folder", kind="folder")
    v_gfolder2 = picker(tab2, 1, "Boundaries folder (.geojson):",
                        "boundaries_folder", kind="folder")
    v_out2 = picker(tab2, 2, "Output folder:", "out_folder", kind="folder")
    ttk.Label(tab2, foreground="#555", justify="left", text=(
        "Files are paired by EA code in the name: 216100010.xlsx in the "
        "listings folder\nmatches 216100010.geojson in the boundaries folder. "
        "All sub-folders are searched (any depth).\nEvery matched EA is "
        "processed; each gets its own subfolder in the output folder,\nplus "
        "a batch_summary table."
        )).grid(row=3, column=0, columnspan=3, sticky="w")

    # Tab 3: batch with EA list
    v_lfolder3 = picker(tab3, 0, "Listings folder (.xlsx / .csv):",
                        "listings_folder3", kind="folder")
    v_gfolder3 = picker(tab3, 1, "Boundaries folder (.geojson):",
                        "boundaries_folder3", kind="folder")
    v_out3 = picker(tab3, 2, "Output folder:", "out_folder3", kind="folder")
    v_list3 = picker(tab3, 3, "EA list text file (.txt):", "ea_list",
                     types=[("Text", "*.txt"), ("All", "*.*")])
    ttk.Label(tab3, foreground="#555", justify="left", text=(
        "The text file selects WHICH EAs to run: one EA code per line "
        "(commas also fine, # for comments).\nCodes must match the file "
        "names, e.g. a line '216100010' picks 216100010.xlsx + "
        "216100010.geojson.\nAll sub-folders of both folders are searched "
        "(any depth)."
        )).grid(row=4, column=0, columnspan=3, sticky="w")

    # ---------------- shared: buildings + thresholds ----------------
    shared = ttk.LabelFrame(frm, text="Shared settings (all tabs)", padding=8)
    shared.grid(row=2, column=0, sticky="ew", pady=(8, 2))
    bld_label = ("Open Buildings file (" + REGION_NAMES[REGION_LOCK].title()
                 + ".gz)  [optional]:") if REGION_LOCK is not None else \
                "Open Buildings (.csv / .gz)  [optional]:"
    v_bld = picker(shared, 0, bld_label, "buildings",
                   types=[("Buildings", "*.gz *.csv *.geojson"), ("All", "*.*")],
                   must=False)

    setf = ttk.Frame(shared)
    setf.grid(row=1, column=0, columnspan=3, sticky="w", pady=(6, 0))
    svars = {}
    for i, (lab, key, dv) in enumerate([
            ("Match dist (m)", "match_dist", 15),
            ("EA buffer (m)", "buffer", 10),
            ("Duplicate dist (m)", "dup_dist", 3),
            ("Max accuracy (m)", "max_accuracy", 5),
            ("Min confidence", "min_confidence", 0.70)]):
        ttk.Label(setf, text=lab).grid(row=0, column=i * 2, padx=(6, 2))
        v = tk.StringVar(value=str(cfg.get(key, dv)))
        ttk.Entry(setf, textvariable=v, width=6).grid(row=0, column=i * 2 + 1)
        svars[key] = v
    ttk.Label(shared, foreground="#555", text=(
        "Tip: rural EAs -> Match dist 25-30 (homestead clusters);  "
        "dense/urban EAs -> 10-15.")).grid(row=2, column=0, columnspan=3,
                                           sticky="w", pady=(4, 0))

    # ---------------- run button + log ----------------
    run_btn = ttk.Button(frm, text="RUN CHECKS")
    run_btn.grid(row=3, column=0, pady=6, sticky="ew")

    logbox = tk.Text(frm, height=16, wrap="word", state="disabled",
                     bg="#111", fg="#9fe89f", font=("Consolas", 9))
    logbox.grid(row=4, column=0, sticky="nsew", pady=4)
    frm.rowconfigure(4, weight=1)

    last_replace = {"on": False}

    def log(msg, replace=False):
        def _do():
            logbox.configure(state="normal")
            if replace and last_replace["on"]:
                logbox.delete("end-2l", "end-1l")
            logbox.insert("end", str(msg) + "\n")
            logbox.see("end")
            logbox.configure(state="disabled")
            last_replace["on"] = replace
        root.after(0, _do)

    # ---------------- results buttons ----------------
    btnf = ttk.Frame(frm)
    btnf.grid(row=5, column=0, sticky="ew")
    results = {}

    def sys_open(pth):
        if not pth or not os.path.exists(pth):
            return
        try:
            os.startfile(os.path.abspath(pth))
        except AttributeError:
            webbrowser.open("file://" + os.path.abspath(pth))

    buttons = {}
    for key, label in [("map", "Open Map"), ("report", "Open Flags Report"),
                       ("missed", "Open Missed Buildings"),
                       ("kml", "Open in Google Earth"),
                       ("folder", "Open Output Folder"),
                       ("summary", "Open Batch Summary")]:
        b = ttk.Button(btnf, text=label, state="disabled",
                       command=lambda k=key: sys_open(results.get(k)))
        b.pack(side="left", padx=3, pady=4)
        buttons[key] = b

    def set_buttons():
        for k, b in buttons.items():
            b.configure(state="normal" if k in results else "disabled")

    # ---------------- run logic ----------------
    def get_thresholds():
        return dict(match_dist=float(svars["match_dist"].get()),
                    buffer_m=float(svars["buffer"].get()),
                    dup_dist=float(svars["dup_dist"].get()),
                    max_accuracy=float(svars["max_accuracy"].get()),
                    min_confidence=float(svars["min_confidence"].get()))

    def run_clicked():
        tab = nb.index(nb.select())
        bld = v_bld.get().strip() or None
        if bld and not os.path.exists(bld):
            messagebox.showerror("Missing file", "Buildings file not found.")
            return
        try:
            kw = get_thresholds()
        except ValueError:
            messagebox.showerror("Bad threshold", "Thresholds must be numbers.")
            return

        job = None
        if tab == 0:
            pts, ea = v_points.get().strip(), v_ea.get().strip()
            if not os.path.isfile(pts):
                messagebox.showerror("Missing file", "Select a valid listing file.")
                return
            if not os.path.isfile(ea):
                messagebox.showerror("Missing file", "Select a valid boundary file.")
                return
            prefix = os.path.splitext(os.path.basename(pts))[0]
            out_dir = os.path.dirname(os.path.abspath(pts))

            def job():
                res = run_checks(pts, ea, bld, out_dir, prefix, log=log, **kw)
                res["folder"] = out_dir
                return res
        else:
            vl = v_lfolder2 if tab == 1 else v_lfolder3
            vg = v_gfolder2 if tab == 1 else v_gfolder3
            vout = v_out2 if tab == 1 else v_out3
            lfold, gfold = vl.get().strip(), vg.get().strip()
            out_root = vout.get().strip()
            if not os.path.isdir(lfold):
                messagebox.showerror("Missing folder",
                                     "Select a valid listings folder.")
                return
            if not os.path.isdir(gfold):
                messagebox.showerror("Missing folder",
                                     "Select a valid boundaries folder.")
                return
            if not out_root:
                messagebox.showerror("Missing folder", "Select an output folder.")
                return
            codes = None
            if tab == 2:
                lst = v_list3.get().strip()
                if not os.path.isfile(lst):
                    messagebox.showerror("Missing file", "Select the EA list text file.")
                    return
                codes = read_ea_list(lst)
                if not codes:
                    messagebox.showerror("Empty list", "The EA list file has no codes.")
                    return

            def job():
                return run_batch(lfold, gfold, out_root, bld, codes=codes,
                                 log=log, **kw)

        save_cfg({"points": v_points.get(), "ea": v_ea.get(),
                  "buildings": v_bld.get(),
                  "listings_folder": v_lfolder2.get(),
                  "boundaries_folder": v_gfolder2.get(),
                  "out_folder": v_out2.get(),
                  "listings_folder3": v_lfolder3.get(),
                  "boundaries_folder3": v_gfolder3.get(),
                  "out_folder3": v_out3.get(), "ea_list": v_list3.get(),
                  **{k: v.get() for k, v in svars.items()}})

        run_btn.configure(state="disabled")
        results.clear()
        set_buttons()
        logbox.configure(state="normal")
        logbox.delete("1.0", "end")
        logbox.configure(state="disabled")

        def work():
            try:
                res = job()
                results.update(res)
            except RegionLockError as e:
                log(str(e))
                root.after(0, lambda: messagebox.showerror(
                    "Region lock", str(e)))
            except Exception:
                log("ERROR:\n" + traceback.format_exc())
            root.after(0, lambda: (run_btn.configure(state="normal"),
                                   set_buttons()))

        threading.Thread(target=work, daemon=True).start()

    run_btn.configure(command=run_clicked)
    root.mainloop()


if __name__ == "__main__":
    if "--nogui" in sys.argv:
        a = [x for x in sys.argv[1:] if x != "--nogui"]
        run_checks(a[0], a[1], a[2] if len(a) > 2 else None,
                   os.getcwd(), os.path.splitext(os.path.basename(a[0]))[0])
    elif "--batch" in sys.argv:
        # headless batch: --batch listings_dir boundaries_dir out_dir [buildings]
        a = [x for x in sys.argv[1:] if x != "--batch"]
        run_batch(a[0], a[1], a[2], a[3] if len(a) > 3 else None)
    else:
        launch_gui()
