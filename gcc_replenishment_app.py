"""
GCC Replenishment Engine - Multi-Node (production)
==================================================
Reads the five source extracts (DEPTH, RMS, SALE, SOH, WMS) straight out of
the reporting system, allocates stock from multiple source warehouses using a
country-level warehouse priority grid, and exports an Oracle-ready transfer
plan.

Run with:   streamlit run gcc_replenishment_app.py

requirements.txt:
    streamlit
    pandas
    numpy
    openpyxl
"""

import gc
import hashlib
import hmac
import secrets as _pysecrets
import os
import re
import shutil
import tempfile
import json
import math
import time
import traceback
from io import BytesIO

import numpy as np
import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import Font

# ---------------------------------------------------------------------------
# BUSINESS CONSTANTS
# ---------------------------------------------------------------------------
# Pack size is NOT a fixed 12. Every option's real pack size comes from the
# WMS "Pack Ratio" column. FALLBACK_PACK_SIZE is used only if a pack row
# somehow arrives without a ratio, which should not happen in practice.
FALLBACK_PACK_SIZE = 12
# Inventory reserve. Held back from the working pool, never released within a
# run - it stays in the warehouse and reappears in the next day's WMS
# snapshot. Only JAFZA carries a reserve by default; every other warehouse
# allocates from its full available quantity.
RESERVE_WH_CODE = "242211"      # JAFZA WH
DEFAULT_RESERVE_PCT = 10        # % held back at RESERVE_WH_CODE when enabled
DEFAULT_RESERVE_ON = True

# Replenishment mode. "Pack Available Qty" in the WMS extract is always in
# EACHES for both pack and loose rows (for a pack row, "Available Qty" holds
# the number of packs and Pack Ratio the units per pack). Pack quantities must
# ship as whole packs of that item's own Pack Ratio, which is not always 12.
MODE_LOOSE, MODE_PACK = "Loose", "Pack"

# ---------------------------------------------------------------------------
# RUN TYPE
#
# REPLENISHMENT tops up stores that are already trading an option.
# CONNECTION places an option into a store for the FIRST time: the store has a
# target in the DEPTH file but no stock, nothing inbound and no sales history.
# The two are mutually exclusive - a line is either a top-up or a first
# placement, never both - so the platform runs one or the other.
# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# REGIONAL CONSOLIDATION
#
# Saudi Arabia and Qatar have their own distribution centres. When their stores
# are served by a warehouse outside the region - JAFZA or DIP - the stock does
# not travel store by store: it moves in bulk to the regional DC first, which
# then breaks it down locally.
#
# The transfer plan therefore rolls those lines up: one line per option per
# source warehouse, addressed to the regional DC, carrying the summed quantity
# for every store in that market. The audit trail is untouched and still shows
# the store-by-store working behind each roll-up.
# ---------------------------------------------------------------------------
CONSOLIDATE_TO = {"Saudi Arabia": "22748", "Qatar": "170001"}
CONSOLIDATE_FROM = {"242211", "44324"}          # JAFZA WH, DIP WH
CONSOLIDATE_ON = True

RUN_REPLENISHMENT = "Fashion Replenishment"
RUN_CONNECTION = "Connections"
RUN_BASICS = "Basics Replenishment"
# Width = a full Fashion run, then new options pushed into stores that carry
# fewer healthy options in a category than their Option Plan asks for.
RUN_WIDTH = "Width Replenishment"
# Widget keys are kept short and stable so the CSS that joins each tab to its
# card does not depend on the display name.
RUN_KEYS = {RUN_REPLENISHMENT: "fashion", RUN_CONNECTION: "conn",
            RUN_BASICS: "basics", RUN_WIDTH: "width"}
DEFAULT_RUN_TYPE = RUN_REPLENISHMENT
# Run types that perform the Fashion depth refill (Width runs it first).
FASHION_RUNS = (RUN_REPLENISHMENT, RUN_WIDTH)

# Refill Type labels in the audit trail of a Width run.
REFILL_DEPTH = "Fashion - depth refill"
REFILL_WIDTH = "Width - new option"

# How a connection run shares limited stock across the stores that need it:
#   ROUND ROBIN - one pack to every store in turn, then a second pack to those
#                 still short, and so on. Spreads breadth first: as many stores
#                 as possible get the option, even if none get full depth.
#   UPFRONT     - the first store gets its full target, then the next, until
#                 the stock runs out. Depth first: fewer stores, fully stocked.
CONN_ROUND_ROBIN = "Round robin - one pack per store, then repeat"
CONN_UPFRONT = "Upfront - full target per store, in order"
DEFAULT_CONN_METHOD = CONN_ROUND_ROBIN

CONN_BASIS = "Connection - first placement (DEPTH target)"
DEFAULT_MODE = MODE_PACK

# Warehouses in the eligibility grid, keyed by WMS "Loc Key".
GRID_WH = {
    "44324":  "DIP WH",
    "22748":  "KSA WH",
    "170001": "QAT WH",
    "242211": "JAFZA WH",
}

# WAREHOUSE-REGION ELIGIBILITY & PRIORITY (1 = tried first, absent = ineligible)
WH_REGION_PRIORITY = {
    "44324":  {"Oman": 1, "United Arab Emirates": 1},
    "22748":  {"Saudi Arabia": 1},
    "170001": {"Qatar": 1},
    "242211": {"Kuwait": 1, "Qatar": 2, "Bahrain": 1,
               "Oman": 2, "Saudi Arabia": 2, "United Arab Emirates": 2},
}

# Pack rounding threshold (% of a pack at which a remainder rounds up)
DEFAULT_PACK_THRESHOLD_PCT = {
    "Kuwait": 30, "Qatar": 30, "Bahrain": 30,
    "Oman": 50, "Saudi Arabia": 50, "United Arab Emirates": 50,
}
FALLBACK_THRESHOLD_PCT = 50

# Fallback Target Stock used when an Option + Store combination has no row in
# the DEPTH file. Without this the combination cannot be sized and is skipped
# entirely, so this is what brings those stores into the run.
DEFAULT_TARGET_STOCK = {
    "Kuwait": 24, "Qatar": 24, "Bahrain": 24,
    "Oman": 24, "Saudi Arabia": 24, "United Arab Emirates": 24,
}
FALLBACK_TARGET_STOCK = 24

# ---------------------------------------------------------------------------
# DYNAMIC TARGET STOCK (rate of sale, banded)
#
#   ROS         = lifetime Net Sales Qty / days since First Received (per store)
#   Cover Weeks = (SOH + in-transit) / ROS / 7   -> weeks the store holds
#
# Cover weeks are then read against a per-country band:
#
#   0  ..  Increase Up To      -> running short      -> raise the target
#          (between the two)   -> about right        -> leave the target alone
#   Decrease From .. Stop From -> over-stocked       -> cut the target
#   Stop From and above        -> heavily over-stocked -> do not replenish
#
# Defaults: the increase threshold carries each market's LEAD TIME, because a
# market that waits 8 days for delivery must reorder while it still holds more
# cover than one that waits 1 day. The upper thresholds are uniform - excess is
# excess wherever it sits.
# ---------------------------------------------------------------------------
COVER_BANDS = {
    # country: (increase up to, decrease from, stop from, increase %, decrease %)
    "United Arab Emirates": (6, 16, 25, 30, 30),   # lead 1 day
    "Oman":                 (6, 16, 25, 30, 30),   # lead 3 days
    "Qatar":                (7, 16, 25, 30, 30),   # lead 5 days
    "Saudi Arabia":         (7, 16, 25, 30, 30),   # lead 7 days
    "Bahrain":              (7, 16, 25, 30, 30),   # lead 8 days
    "Kuwait":               (7, 16, 25, 30, 30),   # lead 8 days
}
BAND_COLS = ["Increase Up To (wks)", "Decrease From (wks)", "Stop From (wks)",
             "Increase %", "Decrease %"]

# TRUSTABLE RATE-OF-SALE WINDOW
# Below the minimum there is too little trading history for the rate to mean
# anything; above the maximum a lifetime average no longer describes how the
# option is selling now. Outside the window the target is used exactly as
# supplied, with no adjustment.
DEFAULT_MIN_ROS = 0.0

# Days of sales a SALE extract is assumed to cover, until the user says otherwise.
DEFAULT_SALE_DAYS = 15
DEFAULT_ROS_MIN_DAYS = 14
DEFAULT_ROS_MAX_DAYS = 95

ROS_ADJUST_ON = True

TARGET_BASIS_DEPTH    = "Actual as per DEPTH file"
TARGET_BASIS_DEFAULT  = "Default (no ROS and no DEPTH target)"
TARGET_BASIS_UP       = "Increased by {pct:.0f}% - low cover ({wks:.0f} wks)"
TARGET_BASIS_KEEP     = "Maintained - cover in range ({wks:.0f} wks)"
TARGET_BASIS_DOWN     = "Reduced by {pct:.0f}% - high cover ({wks:.0f} wks)"
TARGET_BASIS_STOP     = "Not replenished - cover too high ({wks:.0f} wks)"
TARGET_BASIS_NEGSOH   = "Not adjusted - negative stock on hand (data issue)"
TARGET_BASIS_WINDOW   = "Not adjusted - outside the {lo:.0f}-{hi:.0f} day rate window"


# Only these columns are pulled from each workbook - reading all 44/56 columns
# of a 55 MB extract is the single biggest avoidable cost.
FILE_SPECS = {
    "DEPTH": {
        # Option + Store Code identifies a DEPTH file in either layout: the
        # original "New Depth" export and the "Max Cap" sheet used by the
        # Basics module. Verified unique against every other extract.
        "signature": {"Option", "Store Code"},
        "header_row": 3,                       # two blank rows precede the header
        "cols": ["OPTION", "Store code", "New Depth"],
        # Read when present, ignored when absent, so existing DEPTH files keep
        # working. Used only by the Connection module, to decide which store is
        # served first when stock is short.
        "optional": ["Allocation Rank"],
    },
    "RMS": {
        "signature": {"Open Order Qty", "From Loc Key"},
        "header_row": 1,
        "cols": ["From Loc Key", "To Loc Key", "To Loc Type", "Option", "Open Order Qty",
                 "Pack Indicator"],
    },
    "SALE": {
        # Identified on "Net Sales Qty" + "Location" rather than "Location
        # Code": exports vary between "Location Code" and "Loc Key" for the
        # store, but every SALE layout carries the store NAME as "Location".
        # Verified unique - no other extract has both of these in one row.
        "signature": {"Net Sales Qty", "Location"},
        "header_row": 1,
        "cols": ["Country", "Location Code", "Location", "Item Style Code",
                 "Item Color", "Net Sales Qty"],
    },
    "WMS": {
        "signature": {"Pack Available Qty", "Loc Key"},
        "header_row": 1,
        "cols": ["Country", "Loc Key", "Location", "Option", "Pack Available Qty",
                 "Uda Product Type", "Item Key", "Pack Indicator", "Pack Ratio"],
    },
    # SOH is a wide pivot and is handled by its own reader.
    "SOH": {"signature": {"Pack PhysicalQty", "option"}, "header_row": 4, "cols": None},
    # Width Replenishment's Option Plan: how many options each store should
    # carry per Budget Category. Normally the "Option Plan Target" sheet of the
    # DEPTH workbook (read alongside it); a separate .xlsx/.csv is also accepted.
    # Never used to IDENTIFY an upload as such when it also matches another
    # kind - see identify_file.
    "OPLAN": {"signature": {"Budget Category", "Option Plan"}, "header_row": 1,
              "cols": ["Budget Category", "Store code", "Option Plan"]},
}
# Kinds a whole upload can be recognised as on its own (OPLAN is checked last).
PRIMARY_KINDS = ("DEPTH", "RMS", "SALE", "WMS", "SOH")


# Bump whenever a READER changes shape (not just FILE_SPECS), otherwise the
# cached frames from the previous reader keep being served.
READER_VERSION = "width-oplan-v9"

# Credit shown on the sign-in page and in the footer of every page, and written
# into the downloaded transfer plan's file properties (never into its cells).
CREDIT_LINE = "A product by R&B, developed by Kelvin Y & Dhaval G"
CREDIT_AUTHORS = "Kelvin Y & Dhaval G"
APP_RELEASE = "21 Dec 2026"


def soh_used(soh, in_transit):
    """
    Store stock used in every need calculation (Fashion, Width, Basics).

    A negative SOH is kept as it is when stock is in transit to the store (from
    the RMS or the SOH file): the shortfall is real, and the incoming units
    will first cover it. With nothing in transit it is read as 0.
        SOH -14, in transit 24  ->  -14   (store will hold 10 once received)
        SOH -14, in transit 0   ->    0
    """
    soh = pd.to_numeric(soh, errors="coerce").fillna(0)
    it = pd.to_numeric(in_transit, errors="coerce").fillna(0)
    return soh.where((soh >= 0) | (it > 0), 0.0)


def _spec_fingerprint():
    """
    Hash of the file-reading specs. This is passed into the cached loader so
    that changing which columns are pulled AUTOMATICALLY invalidates the
    cache. Without it, st.cache_data keys only on the uploaded bytes and the
    loader's own source - so a change to FILE_SPECS (a module-level global)
    would silently keep serving frames parsed under the OLD column list.
    """
    payload = json.dumps(
        {k: {"cols": v["cols"], "header_row": v["header_row"],
             "signature": sorted(v["signature"])}
         for k, v in FILE_SPECS.items()},
        sort_keys=True) + "|" + READER_VERSION
    return hashlib.md5(payload.encode()).hexdigest()[:12]


SPEC_VERSION = _spec_fingerprint()


def build_country_priority():
    out = {}
    for wh, regions in WH_REGION_PRIORITY.items():
        for country, rank in regions.items():
            out.setdefault(country, []).append((rank, wh))
    return {c: [wh for _, wh in sorted(v)] for c, v in out.items()}


COUNTRY_PRIORITY = build_country_priority()

# Colour palette cycled for warehouses added at run time
WH_PALETTE = ["#2F6FED", "#0EA5A0", "#E0A008", "#8B5CF6", "#E05252",
              "#0891B2", "#DB2777", "#65A30D"]


def routing_rows_from(priority_map, countries):
    """Matrix rows: one per country, one column per warehouse code."""
    rows = []
    for c in countries:
        row = {"Country": c}
        chain = priority_map.get(c, [])
        for code in sorted({w for ch in priority_map.values() for w in ch}):
            row[code] = (chain.index(code) + 1) if code in chain else None
        rows.append(row)
    return rows


def priority_from_matrix(df, wh_codes):
    """
    Turn the edited matrix back into {country: [codes ranked]}. A blank cell
    means the warehouse is not eligible for that country. Ties are broken by
    the warehouse's column order so the result is always deterministic.
    """
    out = {}
    for _, r in df.iterrows():
        country = str(r["Country"]).strip()
        ranked = []
        for pos, code in enumerate(wh_codes):
            v = pd.to_numeric(r.get(code), errors="coerce")
            if pd.notna(v) and v > 0:
                ranked.append((float(v), pos, code))
        if ranked:
            out[country] = [c for _, _, c in sorted(ranked)]
    return out

def _S(s):
    """
    Normalise a key column to text.

    Excel stores a store code like 11313 as a NUMBER, so openpyxl hands back
    11313.0 and str() gives "11313.0" - which then fails to match the same
    store written as text elsewhere. Any value that is only digits followed by
    a decimal point and zeros is reduced to the integer form, so DEPTH, SOH,
    WMS and RMS keys line up whatever their cell format.
    """
    out = s.astype(str).str.strip()
    return out.str.replace(r"^(\d+)\.0*$", r"\1", regex=True)


# ---------------------------------------------------------------------------
# ROUNDING
# ---------------------------------------------------------------------------
def round_to_pack(qty, pack_size=FALLBACK_PACK_SIZE, threshold_pct=FALLBACK_THRESHOLD_PCT) -> int:
    """Scalar form. Remainder at/above pack_size x threshold rounds up."""
    if pd.isna(qty) or qty <= 0:
        return 0
    r = qty % pack_size
    if r == 0:
        return int(qty)
    return int(qty - r) if r < pack_size * threshold_pct / 100.0 else int(qty - r + pack_size)


def round_to_pack_vec(qty, threshold_pct, pack_size):
    """
    Vectorised rounding. pack_size is PER ROW - each option is rounded to its
    own pack size taken from the WMS Pack Ratio, not to a fixed 12. A pack
    size of 1 means eaches, i.e. no rounding at all (loose replenishment).
    """
    q = np.asarray(qty, dtype=float)
    t = np.asarray(threshold_pct, dtype=float)
    p = np.maximum(np.asarray(pack_size, dtype=float), 1.0)
    r = np.mod(q, p)
    cut = p * t / 100.0
    rounded = np.where(r == 0, q, np.where(r < cut, q - r, q - r + p))
    return np.where(q > 0, rounded, 0).astype(np.int64)


# ---------------------------------------------------------------------------
# FILE INTAKE
# ---------------------------------------------------------------------------
def _is_csvlike(name):
    return str(name).lower().endswith((".csv", ".tsv", ".txt"))


def _seek0(src):
    """No-op for a path; rewinds a file-like object."""
    if hasattr(src, "seek"):
        src.seek(0)
    return src


def _norm(v):
    """
    Normalise a header cell for matching: case, spacing, underscores and
    punctuation are all ignored. 'Net Sales Qty', 'net_sales_qty' and
    'NET SALES QTY ' all collapse to 'netsalesqty'.
    """
    if v is None:
        return ""
    return re.sub(r"[^a-z0-9]", "", str(v).strip().lower())


# Accepted spellings per canonical field. An EXACT normalised match on the
# canonical name always wins; these aliases are only tried when the canonical
# name is absent. Deliberately conservative - a wrong column silently
# producing a plausible plan is far worse than a clear error. In particular
# 'Available Qty' is NOT an alias for 'Pack Available Qty' (one is packs, the
# other eaches) and 'Net Sales Amt' is never treated as a quantity.
FIELD_ALIASES = {
    "OPTION": {"option", "optioncode", "optionid"},
    "Option": {"option", "optioncode", "optionid"},
    "option": {"option", "optioncode", "optionid"},
    "Store code": {"storecode", "storecodes", "storeno", "storenumber",
                   "storeid", "loccode", "locationcd"},
    # NOTE: bare "dept"/"depth" are deliberately NOT aliases - SOH carries a
    # "Dept" (department) column and would be misread as a DEPTH file.
    "Allocation Rank": {"allocationrank", "allocationranking", "allocrank",
                        "allocationpriority", "storerank", "storepriority",
                        "priority", "rank", "ranking"},
    "New Depth": {"newdepth", "newdept", "targetstock", "targetdepth",
                  "maxcap", "maxcapacity", "cap"},
    "From Loc Key": {"fromlockey", "fromlocationkey", "fromloc", "fromlocation",
                     "sourcelockey", "sourcelocation"},
    "To Loc Key": {"tolockey", "tolocationkey", "toloc", "tolocation",
                   "destlockey", "destinationlocation"},
    "To Loc Type": {"toloctype", "tolocationtype", "destlocationtype"},
    "Open Order Qty": {"openorderqty", "openorderquantity", "openqty",
                       "openorder"},
    "Pack Indicator": {"packindicator", "packind", "ispack", "packflag"},
    "Pack Ratio": {"packratio", "packsize", "packqty", "unitsperpack"},
    "Country": {"country", "countryname", "countrydesc"},
    "Location Code": {"locationcode", "loccode", "storecode", "locationcd",
                      "locationkey", "lockey", "storecodes", "storeno",
                      "storenumber", "storeid"},
    "Location": {"location", "locationname", "storename", "locname"},
    "Item Style Code": {"itemstylecode", "stylecode", "style"},
    "Item Color": {"itemcolor", "itemcolour", "color", "colour", "clr"},
    "Net Sales Qty": {"netsalesqty", "netsalesquantity", "netsaleqty",
                      "netsoldqty", "totalsoldqty", "soldqty"},
    "Loc Key": {"lockey", "locationkey", "warehousecode", "whcode",
                "warehousekey"},
    "Pack Available Qty": {"packavailableqty", "packavailqty",
                           "packavailablequantity"},
    "Uda Product Type": {"udaproducttype", "producttype"},
    "Item Key": {"itemkey", "itembarcode", "barcode"},
    "Pack InTransit Qty": {"packintransitqty", "packintransitquantity",
                          "packintransit"},
    "Pack PhysicalQty": {"packphysicalqty", "packphysicalquantity",
                         "physicalqty"},
    "Budget Category": {"budgetcategory", "budgetcat", "budgetcategoryname"},
    "Option Plan": {"optionplan", "optionplantarget", "optionplantargets",
                    "targetoptions", "widthtarget", "optiontarget"},
}

SCAN_ROWS = 25        # how deep to hunt for a header row
SCAN_SHEETS = 8       # how many worksheets to consider


def _alias_set(field):
    return FIELD_ALIASES.get(field, set()) | {_norm(field)}


def _resolve_columns(header_cells, wanted):
    """
    Map canonical field names to column positions in a header row.
    Returns (colmap, missing). Exact normalised matches are taken first so an
    alias can never displace a column that is genuinely present.
    """
    norm = [_norm(c) for c in header_cells]
    taken, colmap = set(), {}

    for field in wanted:                       # pass 1 - exact
        target = _norm(field)
        for i, n in enumerate(norm):
            if n and n == target and i not in taken:
                colmap[field] = i
                taken.add(i)
                break

    for field in wanted:                       # pass 2 - accepted aliases
        if field in colmap:
            continue
        opts = _alias_set(field)
        for i, n in enumerate(norm):
            if n and n in opts and i not in taken:
                colmap[field] = i
                taken.add(i)
                break

    return colmap, [f for f in wanted if f not in colmap]


def _score_header(cells, kind):
    """How many of this file kind's required columns a candidate row resolves."""
    colmap, _ = _resolve_columns(cells, FILE_SPECS[kind]["cols"] or [])
    return len(colmap)


def _signature_ok(cells, kind):
    """
    Signature match for file identification - EXACT normalised names only.
    Aliases are used to locate columns once the file kind is known, but never
    to decide the kind: a loose alias could otherwise make one extract
    masquerade as another.
    """
    norm = {_norm(c) for c in cells if c is not None}
    return {_norm(f) for f in FILE_SPECS[kind]["signature"]} <= norm


def _xlsx_rows(path, sheet=None, max_row=SCAN_ROWS):
    wb = load_workbook(path, read_only=True)
    try:
        ws = wb[sheet] if sheet else wb[wb.sheetnames[0]]
        return [list(r) for r in ws.iter_rows(max_row=max_row, values_only=True)]
    finally:
        wb.close()


def _optional_cols(kind):
    return FILE_SPECS[kind].get("optional", [])


def locate_xlsx_table(path, kind):
    """
    Find where this file kind's table actually starts: which worksheet, which
    header row, and which column holds each field. Nothing about position is
    assumed - the header may sit on any row of any sheet, and the columns may
    be in any order.
    Returns (sheet_name, header_row_index, colmap).
    """
    spec = FILE_SPECS[kind]
    wanted = spec["cols"] or []
    wb = load_workbook(path, read_only=True)
    sheets = list(wb.sheetnames)[:SCAN_SHEETS]
    wb.close()

    best = None
    for sheet in sheets:
        rows = _xlsx_rows(path, sheet)
        for r, cells in enumerate(rows):
            if not any(c is not None for c in cells):
                continue
            colmap, missing = _resolve_columns(cells, wanted)
            if missing:
                continue
            score = len(colmap)
            if best is None or score > best[0]:
                best = (score, sheet, r, colmap)
            break                       # first complete header on this sheet wins
    if best is None:
        # Nothing complete - report the closest attempt so the message is useful
        detail = ""
        for sheet in sheets:
            for cells in _xlsx_rows(path, sheet):
                colmap, missing = _resolve_columns(cells, wanted)
                if colmap and missing:
                    detail = (f" Closest match on sheet '{sheet}' was missing: "
                              f"{', '.join(missing)}.")
                    break
            if detail:
                break
        raise ValueError(
            f"{kind}: could not find a header row containing the required "
            f"columns ({', '.join(wanted)}) in the first {SCAN_ROWS} rows of "
            f"the first {len(sheets)} sheet(s).{detail}")
    return best[1], best[2], best[3]


def identify_file(buf, name=""):
    """
    Work out which of the five extracts this is, by looking for its signature
    columns anywhere in the opening rows of any sheet - not at a fixed
    position.
    """
    if _is_csvlike(name):
        try:
            head = _csv_head(buf, nrows=SCAN_ROWS)
        except Exception:
            return None
        # An Option Plan file is only recognised when nothing else matches, so
        # a DEPTH workbook carrying an Option Plan sheet is still read as DEPTH.
        for kinds in (PRIMARY_KINDS, ("OPLAN",)):
            hits = []
            for kind in kinds:
                for i in range(len(head)):
                    if _signature_ok(list(head.iloc[i]), kind):
                        hits.append((_score_header(list(head.iloc[i]), kind), kind))
                        break
            if hits:
                return max(hits)[1]
        return None
    try:
        wb = load_workbook(buf, read_only=True)
        sheets = list(wb.sheetnames)[:SCAN_SHEETS]
        wb.close()
        for kinds in (PRIMARY_KINDS, ("OPLAN",)):
            hits = []
            for kind in kinds:
                for sheet in sheets:
                    found = False
                    for cells in _xlsx_rows(buf, sheet):
                        if _signature_ok(cells, kind):
                            hits.append((_score_header(cells, kind), kind))
                            found = True
                            break
                    if found:
                        break
            if hits:
                return max(hits)[1]
        return None
    except Exception:
        return None


def read_flat(buf, kind):
    """Read the needed columns from a flat sheet, wherever they happen to sit."""
    sheet, hdr_row, colmap = locate_xlsx_table(buf, kind)
    cols = list(FILE_SPECS[kind]["cols"])
    # Optional columns are located against the same header row and included
    # only if actually present.
    hdr_cells = _xlsx_rows(buf, sheet, max_row=hdr_row + 1)[hdr_row]
    opt_map, _ = _resolve_columns(hdr_cells, _optional_cols(kind))
    for c, idx in opt_map.items():
        if c not in colmap:
            colmap[c] = idx
            cols.append(c)
    wb = load_workbook(buf, read_only=True)
    try:
        ws = wb[sheet]
        it = ws.iter_rows(values_only=True)
        for _ in range(hdr_row + 1):
            next(it)
        ii = [colmap[c] for c in cols]
        width = max(ii) + 1
        rows = [tuple(r[i] if i < len(r) else None for i in ii)
                for r in it if len(r) >= 1]
    finally:
        wb.close()
    return pd.DataFrame(rows, columns=cols)


def _csv_head(src, nrows=SCAN_ROWS):
    _seek0(src)
    return pd.read_csv(src, header=None, nrows=nrows, dtype=str,
                       sep=None, engine="python", on_bad_lines="skip")


def _find_csv_header(src, kind):
    """Locate the header row and column positions in a delimited file."""
    head = _csv_head(src)
    wanted = FILE_SPECS[kind]["cols"] or []
    for i in range(len(head)):
        cells = [None if pd.isna(c) else c for c in head.iloc[i]]
        colmap, missing = _resolve_columns(cells, wanted)
        if not missing:
            return i, colmap
    raise ValueError(
        f"{kind}: could not find a header row containing the required columns "
        f"({', '.join(wanted)}) in the first {SCAN_ROWS} rows.")


def read_flat_csv(src, kind):
    """Same resilient column location, for a delimited text file."""
    hdr, colmap = _find_csv_header(src, kind)
    cols = list(FILE_SPECS[kind]["cols"])
    head = _csv_head(src)
    opt_map, _ = _resolve_columns([None if pd.isna(c) else c
                                   for c in head.iloc[hdr]], _optional_cols(kind))
    for c, idx in opt_map.items():
        if c not in colmap:
            colmap[c] = idx
            cols.append(c)
    _seek0(src)
    df = pd.read_csv(src, skiprows=hdr, sep=None, engine="python",
                     dtype=str, on_bad_lines="skip", header=0)
    out = pd.DataFrame({c: df.iloc[:, colmap[c]] for c in cols})
    return out.reset_index(drop=True)


def _locate_soh_blocks(rows):
    """
    Work out the shape of the SOH crosstab without assuming it has exactly
    four header rows. Finds the metric header row (the one carrying both
    'option' and 'Pack PhysicalQty'), treats the rows above it as the
    per-store metadata band, and derives the item-attribute columns from the
    leading columns where that band is empty.
    Returns (hdr_idx, opt_col, blocks).
    """
    hdr_idx = None
    for i, cells in enumerate(rows[:SCAN_ROWS]):
        norm = {_norm(c) for c in cells if c is not None}
        if {"option", "packphysicalqty"} <= norm:
            hdr_idx = i
            break
    if hdr_idx is None:
        raise ValueError(
            "SOH: could not find the header row carrying both 'option' and "
            f"'Pack PhysicalQty' in the first {SCAN_ROWS} rows.")

    hdr = rows[hdr_idx]
    meta = rows[:hdr_idx]
    if not meta:
        raise ValueError(
            "SOH: found the metric header row but no store metadata rows above "
            "it - this does not look like the wide per-store export.")

    opt_col = next(i for i, c in enumerate(hdr) if _norm(c) == "option")

    n = len(hdr)
    code_row = meta[-1]                                  # most specific = store code

    # Identify the COUNTRY row by content, never by position. Exports vary in
    # how many banner/summary rows sit above the store metadata, and anchoring
    # to meta[0] silently picked up a numeric totals row when one was added.
    known = {_norm(c) for c in COUNTRY_PRIORITY}

    def _country_score(row):
        vals = [v for v in row if v is not None]
        if not vals:
            return 0.0
        return sum(1 for v in vals if _norm(v) in known) / len(vals)

    scored = [(_country_score(r), i) for i, r in enumerate(meta)]
    best_score, best_i = max(scored)
    ctry_row = meta[best_i] if best_score >= 0.5 else meta[0]

    # Store name = the lowest metadata row that is neither the country row nor
    # the code row.
    name_candidates = [i for i in range(len(meta))
                       if i != best_i and i != len(meta) - 1]
    name_row = meta[name_candidates[-1]] if name_candidates else meta[-1]

    def cell(row, i):
        return row[i] if i < len(row) else None

    attr_end = 0
    while attr_end < n and all(cell(m, attr_end) is None for m in meta):
        attr_end += 1

    blocks, j = [], attr_end
    while j < n:
        code, start = cell(code_row, j), j
        while j < n and cell(code_row, j) == code:
            j += 1
        metrics = {_norm(hdr[k]): k for k in range(start, min(j, len(hdr)))}
        if "packphysicalqty" in metrics:
            # Net sales and first-received drive the rate-of-sale calculation.
            # Both are optional: an older SOH export without them still works,
            # the engine simply falls back to the DEPTH target.
            blocks.append((cell(ctry_row, start), cell(name_row, start), code,
                           metrics["packphysicalqty"],
                           metrics.get("netsalesqty"),
                           metrics.get("firstrecieveddatestore",
                                       metrics.get("firstreceiveddatestore")),
                           metrics.get("packintransitqty")))
    if not blocks:
        raise ValueError(
            "SOH: found the header row but no per-store 'Pack PhysicalQty' "
            "columns beneath the store metadata.")
    return hdr_idx, opt_col, blocks


SOH_ATTRS = {"budgetcategory": "Budget Category",
             "itemcolor": "Item Colour",
             "seasdesc": "Seas Desc"}


def _soh_attr_cols(hdr, upto):
    """Locate the item-attribute columns that sit left of the store blocks."""
    out = {}
    for i, c in enumerate(hdr[:upto]):
        k = _norm(c)
        if k in SOH_ATTRS and SOH_ATTRS[k] not in out:
            out[SOH_ATTRS[k]] = i
    return out


def read_soh_pivot(buf):
    """SOH wide crosstab (xlsx), with its shape detected rather than assumed."""
    head = _xlsx_rows(buf, None, max_row=SCAN_ROWS)
    hdr_idx, opt_col, blocks = _locate_soh_blocks(head)
    attr_cols = _soh_attr_cols(head[hdr_idx], blocks[0][3])

    wb = load_workbook(buf, read_only=True)
    recs = []
    try:
        ws = wb[wb.sheetnames[0]]
        it = ws.iter_rows(values_only=True)
        for _ in range(hdr_idx + 1):
            next(it)
        for r in it:
            if opt_col >= len(r):
                continue
            opt = r[opt_col]
            if opt is None:
                continue
            attrs = tuple(r[i] if i < len(r) else None for i in attr_cols.values())
            kept = False
            for country, store_name, code, ci, ci_s, ci_d, ci_t in blocks:
                q = r[ci] if ci < len(r) else None
                sold = r[ci_s] if ci_s is not None and ci_s < len(r) else None
                frd = r[ci_d] if ci_d is not None and ci_d < len(r) else None
                itq = r[ci_t] if ci_t is not None and ci_t < len(r) else None
                if q or sold or frd or itq:
                    recs.append((opt, code, store_name, country, q, sold, frd, itq)
                                + attrs)
                    kept = True
            # An option no store has ever held still belongs to its colour
            # group, so Basics can send it. One attribute-only row with a blank
            # store records that; every other module ignores blank-store rows.
            if not kept:
                recs.append((opt, "", "", "", None, None, None, None) + attrs)
    finally:
        wb.close()
    return pd.DataFrame(recs, columns=["Option", "Store code", "Location",
                                       "Country", "SOH", "NetSalesQty",
                                       "FirstReceived", "SOHInTransit"]
                                      + list(attr_cols))


def read_soh_pivot_csv(buf):
    """SOH wide crosstab from a delimited text file."""
    _seek0(buf)
    raw = pd.read_csv(buf, header=None, sep=None, engine="python",
                      dtype=str, on_bad_lines="skip")
    if len(raw) < 3:
        raise ValueError("SOH file has too few rows to be the wide pivot export.")
    grid = [[None if pd.isna(v) else v for v in raw.iloc[i]]
            for i in range(min(len(raw), SCAN_ROWS))]
    hdr_idx, opt_col, blocks = _locate_soh_blocks(grid)

    # Item attributes the Basics module groups on - read exactly as the Excel
    # reader does, so a CSV SOH behaves identically.
    attr_cols = _soh_attr_cols(grid[hdr_idx], blocks[0][3])
    ok = lambda v: v is not None and str(v) not in ("nan", "")

    recs = []
    for row in raw.iloc[hdr_idx + 1:].itertuples(index=False):
        opt = row[opt_col] if opt_col < len(row) else None
        if opt is None or (isinstance(opt, float) and pd.isna(opt)):
            continue
        attrs = tuple(row[i] if i < len(row) else None for i in attr_cols.values())
        kept = False
        for country, store_name, code, ci, ci_s, ci_d, ci_t in blocks:
            q = row[ci] if ci < len(row) else None
            sold = row[ci_s] if ci_s is not None and ci_s < len(row) else None
            frd = row[ci_d] if ci_d is not None and ci_d < len(row) else None
            itq = row[ci_t] if ci_t is not None and ci_t < len(row) else None
            if ok(q) or ok(sold) or ok(frd) or ok(itq):
                recs.append((opt, code, store_name, country, q, sold, frd, itq)
                            + attrs)
                kept = True
        if not kept:
            recs.append((opt, "", "", "", None, None, None, None) + attrs)
    return pd.DataFrame(recs, columns=["Option", "Store code", "Location",
                                       "Country", "SOH", "NetSalesQty",
                                       "FirstReceived", "SOHInTransit"]
                                      + list(attr_cols))


def upload_fingerprint(uploads):
    """
    Short cache key built from Streamlit's own per-upload file_id (falling back
    to name+size). Used INSTEAD of hashing the file bytes: st.cache_data hashes
    every argument it can see, and hashing ~140 MB of workbooks on each rerun
    both costs seconds and keeps a second copy of the bytes alive.
    """
    h = hashlib.md5()
    for f in uploads:
        fid = getattr(f, "file_id", None) or f"{f.name}:{getattr(f, 'size', 0)}"
        h.update(str(fid).encode())
    return h.hexdigest()[:16]


@st.cache_data(show_spinner=False, max_entries=1)
def load_sources(_uploads, cache_key, spec_version):
    """
    _uploads: Streamlit UploadedFile objects. The leading underscore tells
    st.cache_data NOT to hash this argument - caching is keyed on cache_key
    (the upload fingerprint) and spec_version instead. Each file's bytes are
    materialised one at a time and released immediately, so peak memory is
    the largest single file rather than the sum of all five.
    Returns (frames dict, per-file read seconds, warnings).
    """
    frames, timings, warnings = {}, {}, []
    for f in _uploads:
        name = f.name
        # Stream the upload to a temp file and parse from disk. Streamlit
        # already holds the upload in memory; calling getvalue() would hold a
        # SECOND full copy, and on a 1 GB container five large extracts is
        # what tips the process over. openpyxl and pandas both read lazily
        # from a path, so peak memory becomes the parse itself, not the bytes.
        try:
            f.seek(0)
        except Exception:
            pass
        suffix = os.path.splitext(name)[1] or ".xlsx"
        tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
        try:
            shutil.copyfileobj(f, tmp, length=1024 * 1024)
        except TypeError:                     # object without a file interface
            tmp.write(f.getvalue())
        tmp.close()
        path = tmp.name
        try:
            kind = identify_file(path, name)
            if kind is None:
                warnings.append(
                    f"'{name}' was not recognised as DEPTH, RMS, SALE, SOH or WMS.")
                continue
            t0 = time.time()
            try:
                if _is_csvlike(name):
                    df = read_soh_pivot_csv(path) if kind == "SOH" else read_flat_csv(path, kind)
                else:
                    df = read_soh_pivot(path) if kind == "SOH" else read_flat(path, kind)
            except Exception as e:
                warnings.append(
                    f"'{name}' ({kind}) could not be read: {type(e).__name__}: {e}")
                continue
            frames[kind] = (pd.concat([frames[kind], df], ignore_index=True)
                            if kind in frames else df)
            timings[kind] = timings.get(kind, 0) + (time.time() - t0)
            # The Width module's Option Plan normally lives on its own sheet of
            # the DEPTH workbook ("Option Plan Target"). Read it when present;
            # a DEPTH workbook without it simply has none.
            if kind == "DEPTH" and not _is_csvlike(name):
                try:
                    op = read_flat(path, "OPLAN")
                    frames["OPLAN"] = (pd.concat([frames["OPLAN"], op], ignore_index=True)
                                       if "OPLAN" in frames else op)
                except ValueError:
                    pass                    # no Option Plan sheet in this workbook
                except Exception as e:
                    warnings.append(
                        f"'{name}': the Option Plan sheet could not be read "
                        f"({type(e).__name__}: {e}).")
        finally:
            # Always remove the temp file, including on an unrecognised or
            # unreadable upload - otherwise a failed run leaves 100+ MB behind.
            try:
                os.unlink(path)
            except OSError:
                pass
            gc.collect()

    return frames, timings, warnings


# ---------------------------------------------------------------------------
# ENGINE
# ---------------------------------------------------------------------------
def _canonical_options(*series):
    """
    Map each option code, upper-cased, to the spelling the stock systems use.

    DEPTH (and SALE) files are often maintained by hand, so the same option can
    arrive as "...-2Navy Blue" in one file and "...-2NAVY BLUE" in the SOH. An
    exact match treats those as different options and silently drops the DEPTH
    target onto the default grid. Matching is therefore case-insensitive - but
    the result keeps the SYSTEM's spelling, because some genuine codes are mixed
    case (e.g. "...-4Mid Blue") and the Oracle plan must carry the real code.
    The first source given wins: SOH, then WMS, then RMS.
    """
    canon = {}
    for ser in series:
        if ser is None:
            continue
        for o in pd.unique(_S(ser.astype(str))):
            # Blank cells stay blank even after conversion to text (pandas 3
            # keeps them as missing values, not the word "nan"), so anything
            # that is not a real piece of text is skipped. A blank code can't
            # be matched to anything, so skipping it changes no result.
            if not isinstance(o, str) or not o or o.lower() in ("nan", "none"):
                continue
            canon.setdefault(o.upper(), o)
    return canon


def _to_canonical(ser, canon):
    """Re-spell option codes in the system's form; unknown codes are kept as written."""
    s = _S(ser.astype(str))
    return s.str.upper().map(canon).fillna(s)


def prepare(frames, active_wh, reserve_map=None, wh_names=None,
            allowed=None, sale_days=None):
    """Normalise the five extracts into the tables the allocator consumes."""
    missing = [k for k in ("DEPTH", "SOH", "WMS") if k not in frames]
    if missing:
        raise ValueError(
            "Missing required file(s): " + ", ".join(missing)
            + ". Upload the DEPTH, SOH and WMS extracts. RMS is optional but "
              "strongly recommended - without it, in-transit stock is unknown "
              "and the engine will over-order. SALE is optional: when supplied "
              "it decides which lines are in scope, otherwise the SOH lifetime "
              "sales are used."
        )

    depth = frames["DEPTH"]
    sale = frames.get("SALE")          # optional
    soh, wms = frames["SOH"], frames["WMS"]
    # Attribute-only rows (an option no store holds) exist for Basics grouping;
    # they carry no stock, sales or store, so every other calculation skips them.
    soh = soh[_S(soh["Store code"]) != ""]
    rms = frames.get("RMS")
    warnings = []

    canon = _canonical_options(soh["Option"], wms["Option"],
                               rms["Option"] if rms is not None else None)
    _dep_raw = _S(depth["OPTION"].astype(str))
    _dep_opt = _to_canonical(depth["OPTION"], canon)
    _n_case = int((_dep_raw != _dep_opt).sum())
    if _n_case:
        warnings.append(
            f"{_n_case:,} DEPTH row(s) spell an option with different capitals from "
            f"the stock systems (e.g. 'Navy Blue' vs 'NAVY BLUE'). They were matched "
            f"anyway, using the system spelling.")

    _has_rank = "Allocation Rank" in depth.columns
    depth = depth.assign(
        Option=_dep_opt, Store=_S(depth["Store code"]),
        Target=pd.to_numeric(depth["New Depth"], errors="coerce").fillna(0),
        **({"Alloc Rank": pd.to_numeric(depth["Allocation Rank"], errors="coerce")}
           if _has_rank else {}))
    _agg = {"Target": ("Target", "max")}
    if _has_rank:
        _agg["Alloc Rank"] = ("Alloc Rank", "min")   # best (lowest) rank wins
    depth = depth.groupby(["Option", "Store"], as_index=False).agg(**_agg)

    # Reporting exports often carry a grand-total row above the data. It has
    # no style code or location but a very large quantity, so it must be
    # dropped before anything is aggregated or it doubles reported sales.
    if sale is not None:
      _key_blank = (sale["Item Style Code"].isna() | sale["Location Code"].isna()
                  | _S(sale["Item Style Code"]).str.lower().isin(["", "nan", "none", "total"])
                  | _S(sale["Location Code"]).str.lower().isin(["", "nan", "none", "total"]))
      if _key_blank.any():
        _dropped_qty = pd.to_numeric(
            sale.loc[_key_blank, "Net Sales Qty"], errors="coerce").fillna(0).sum()
        warnings.append(
            f"{int(_key_blank.sum())} SALE row(s) had no style code or location "
            f"(typically a grand-total row) and were excluded, removing "
            f"{_dropped_qty:,.0f} units of phantom demand.")
        sale = sale[~_key_blank]
      sale = sale.assign(
        Option=_to_canonical(_S(sale["Item Style Code"]) + _S(sale["Item Color"]), canon),
        Store=_S(sale["Location Code"]),
        Qty=pd.to_numeric(sale["Net Sales Qty"], errors="coerce").fillna(0),
      )
    # Master control: a store that is disabled or inactive is removed here, at
    # the single point every downstream calculation reads from, so no module
    # can accidentally keep serving it.
    if allowed is not None:
        _keep = _S(soh["Store code"]).isin(allowed)
        n_drop_stores = int((~_keep).sum())
        if n_drop_stores:
            soh = soh[_keep]
            warnings.append(
                f"Master control: {n_drop_stores:,} SOH row(s) removed for stores "
                f"marked disabled or inactive. Those stores take no part in this run.")
        if sale is not None:
            sale = sale[sale["Store"].isin(allowed)]
        depth = depth[depth["Store"].isin(allowed)]

    _soh_keyed = soh.assign(Store=_S(soh["Store code"]))
    country_map = pd.concat(
        ([sale[["Store", "Country"]]] if sale is not None else [])
        + [_soh_keyed[["Store", "Country"]]]
    ).dropna().drop_duplicates("Store")

    # Store code -> store name. SALE and SOH both carry it; SALE wins on
    # conflict because it is the transactional source.
    store_names = pd.concat(
        ([sale[["Store", "Location"]].rename(columns={"Location": "Store Name"})]
         if sale is not None else [])
        + [_soh_keyed[["Store", "Location"]].rename(columns={"Location": "Store Name"})]
    ).dropna().drop_duplicates("Store")

    # Option -> budget category, from the WMS extract. An Option can appear on
    # many warehouse rows, so take the first non-blank value per Option.
    if "Uda Product Type" in wms.columns:
        bc = wms.assign(Option=_S(wms["Option"]),
                        **{"Budget Category": _S(wms["Uda Product Type"])})
        bc = bc[bc["Budget Category"].notna() & (bc["Budget Category"] != "")
                & (bc["Budget Category"].str.lower() != "none")]
        budget_cat = bc.drop_duplicates("Option")[["Option", "Budget Category"]]
    else:
        warnings.append("WMS file has no 'Uda Product Type' column - Budget Category "
                        "will be blank.")
        budget_cat = pd.DataFrame(columns=["Option", "Budget Category"])

    # Option -> real pack size, from the WMS Pack Ratio on pack rows. Verified
    # consistent within an option in the source data.
    pr = wms.assign(Option=_S(wms["Option"]),
                    R=pd.to_numeric(wms.get("Pack Ratio"), errors="coerce"))
    pr = pr[(_S(pr["Pack Indicator"]).str.upper() == "Y") & pr["R"].notna() & (pr["R"] > 0)]
    pack_size_map = (pr.groupby("Option")["R"].max().astype(int).to_dict()
                     if len(pr) else {})

    # SCOPE. With a SALE file, a line is in scope only if it sold in that
    # (recent) window. Without one, the SOH lifetime sales stand in - which is
    # far more permissive, because "has ever sold" is not "is selling now".
    # min_ros is the guard that replaces the recency SALE used to provide.
    if sale is not None:
        sales = sale.groupby(["Option", "Store"], as_index=False)["Qty"].sum()
        sales = sales[sales["Qty"] > 0]
        scope_basis = "SALE file (recent period)"
    elif "NetSalesQty" in _soh_keyed.columns:
        sales = _soh_keyed.assign(
            Option=_S(_soh_keyed["Option"]),
            Qty=pd.to_numeric(_soh_keyed["NetSalesQty"], errors="coerce").fillna(0),
        ).groupby(["Option", "Store"], as_index=False)["Qty"].sum()
        sales = sales[sales["Qty"] > 0]
        scope_basis = "SOH lifetime sales"
        warnings.append(
            "No SALE file uploaded - scope is taken from SOH lifetime sales. "
            "A line is included if it has EVER sold, not if it is selling now; "
            "use the minimum rate of sale setting to exclude dormant lines.")
    else:
        # Neither a SALE file nor sales figures in SOH. Nothing can be scoped
        # by demand, so every stocked line is put in scope on its DEPTH target
        # and the run is clearly flagged as such.
        sales = (_soh_keyed.assign(Option=_S(_soh_keyed["Option"]), Qty=1.0)
                 .groupby(["Option", "Store"], as_index=False)["Qty"].sum())
        scope_basis = "no sales data - DEPTH targets only"
        warnings.append(
            "No SALE file, and the SOH extract carries no 'Net Sales Qty' column, so "
            "there is no sales figure anywhere in this run. Every stocked line is "
            "being sized on its DEPTH target alone, with no rate of sale and no "
            "cover adjustment. Check the SOH export includes sales and "
            "'First recieved date store'.")

    soh_norm = soh.assign(
        Option=_S(soh["Option"]), Store=_S(soh["Store code"]),
        SOH=pd.to_numeric(soh["SOH"], errors="coerce").fillna(0),
    )
    soh_ag = soh_norm.groupby(["Option", "Store"], as_index=False)["SOH"].sum()

    # IN-TRANSIT comes from two independent systems that do not always agree:
    #   RMS "Open Order Qty"      - orders raised, covering in-transit and
    #                               yet-to-dispatch
    #   SOH "Pack InTransit Qty"  - what the stock system shows as in flight
    # The greater of the two is used per Option x Store, so a movement recorded
    # in only one system is never missed and the pipeline is never understated.
    if "SOHInTransit" in soh_norm.columns:
        soh_it = (soh_norm.assign(
                      **{"InTransit SOH": pd.to_numeric(soh_norm["SOHInTransit"],
                                                        errors="coerce").fillna(0)})
                  .groupby(["Option", "Store"], as_index=False)["InTransit SOH"].sum())
    else:
        soh_it = pd.DataFrame(columns=["Option", "Store", "InTransit SOH"])
        warnings.append(
            "SOH file has no 'Pack InTransit Qty' column - in-transit is taken "
            "from the RMS open orders alone.")

    # Rate of sale, if the SOH export carries lifetime sales and the first
    # received date. Older exports without those columns simply yield no ROS
    # and the engine falls back to the DEPTH target.
    if {"NetSalesQty", "FirstReceived"} <= set(soh_norm.columns):
        ros = soh_norm.copy()
        ros["Sold"] = pd.to_numeric(ros["NetSalesQty"], errors="coerce")
        ros["First"] = pd.to_datetime(ros["FirstReceived"], errors="coerce")
        ros = ros.dropna(subset=["First"])
        ros["Days"] = (pd.Timestamp.now().normalize() - ros["First"]).dt.days
        ros = ros[ros["Days"] > 0]
        ros["ROS"] = ros["Sold"].clip(lower=0) / ros["Days"]
        ros = (ros.groupby(["Option", "Store"], as_index=False)
                  .agg(**{"ROS": ("ROS", "max"), "Days On Sale": ("Days", "max"),
                          "Lifetime Sold": ("Sold", "max")}))
        ros["ROS Days"] = ros["Days On Sale"]
        ros["ROS Basis"] = "SOH lifetime sales"

        # ---- period rate of sale, when a SALE file was supplied -----------
        # The SALE extract covers a stated number of days. A store that only
        # received the option part way through that window has had less time
        # to sell it, so the rate is measured over whichever is SHORTER: the
        # period the user states, or the days the store has actually traded
        # the option. Dividing a few days of sales by a 30-day window would
        # understate a new line badly.
        if sale is not None and sale_days and sale_days > 0:
            per = (sale.groupby(["Option", "Store"], as_index=False)["Qty"].sum()
                      .rename(columns={"Qty": "Period Sold"}))
            ros = ros.merge(per, on=["Option", "Store"], how="outer")
            ros["Period Sold"] = ros["Period Sold"].fillna(0)
            ros["Days On Sale"] = pd.to_numeric(ros["Days On Sale"], errors="coerce")
            ros["ROS Days"] = np.minimum(
                float(sale_days), ros["Days On Sale"].fillna(float(sale_days)))
            ros["ROS Days"] = ros["ROS Days"].clip(lower=1)
            ros["ROS"] = ros["Period Sold"].clip(lower=0) / ros["ROS Days"]
            ros["ROS Basis"] = f"SALE file over {sale_days:g} day(s), capped at days traded"
            warnings.append(
                f"Rate of sale is measured from the SALE file over {sale_days:g} day(s), "
                f"or the days the store has actually traded the option where that is "
                f"fewer. The SOH lifetime figure is not used for this run.")

    else:
        warnings.append(
            "SOH file has no 'Net Sales Qty' / 'First recieved date store' columns - "
            "rate-of-sale adjustment is inactive and DEPTH targets are used as-is.")
        ros = pd.DataFrame(columns=["Option", "Store", "ROS", "Days On Sale",
                                    "Lifetime Sold", "ROS Days", "ROS Basis"])

    if rms is not None and len(rms):
        rms = rms.assign(
            Option=_S(rms["Option"]), To=_S(rms["To Loc Key"]),
            Open=pd.to_numeric(rms["Open Order Qty"], errors="coerce").fillna(0),
        )
        in_transit = (rms[rms["To Loc Type"] == "S"]
                      .groupby(["Option", "To"], as_index=False)["Open"].sum()
                      .rename(columns={"To": "Store", "Open": "InTransit RMS"}))
        # Warehouse-bound movements, kept as their own bucket so the audit
        # trail can say whether a line was paid for by stock already sitting
        # in the warehouse or by stock still on its way in.
        wh_bound = rms[(rms["To Loc Type"] == "W") & (rms["To"].isin(active_wh))].copy()
        wh_bound["From"] = _S(wh_bound["From Loc Key"])
        wh_bound["Mode"] = np.where(
            _S(wh_bound.get("Pack Indicator", pd.Series("N", index=wh_bound.index))
               ).str.upper() == "Y", "P", "L")
        inbound = (wh_bound.groupby(["Option", "To", "Mode"], as_index=False)["Open"].sum()
                   .rename(columns={"To": "WH", "Open": "Inbound"}))
        inbound_src = (wh_bound.groupby(["Option", "To", "Mode"])["From"]
                       .agg(lambda x: ", ".join(sorted({(wh_names or GRID_WH).get(v, v)
                                                        for v in x})))
                       .reset_index().rename(columns={"To": "WH", "From": "Inbound From"}))
        inbound = inbound.merge(inbound_src, on=["Option", "WH", "Mode"], how="left")
        # (fromWH, toWH, option) -> total qty in transit on that lane, used by
        # the in-transit netting in Fashion and Basics. SUMMED across every RMS
        # line: a lane routinely carries several open orders for one option,
        # and building this as a plain dict kept only the last of them.
        _lanes = (wh_bound.groupby(["From", "To", "Option"], as_index=False)["Open"]
                  .sum())
        wh_transit_map = {(str(a).strip(), str(b).strip(), str(c).strip()): float(q)
                          for a, b, c, q in zip(
                              _lanes["From"], _lanes["To"],
                              _lanes["Option"], _lanes["Open"])}
    else:
        warnings.append(
            "No RMS file uploaded - in-transit and yet-to-dispatch stock is being "
            "treated as zero, which will overstate demand."
        )
        in_transit = pd.DataFrame(columns=["Option", "Store", "InTransit RMS"])
        wh_transit_map = {}
        inbound = pd.DataFrame(columns=["Option", "WH", "Mode", "Inbound", "Inbound From"])

    wms_ag = wms.assign(
        Option=_S(wms["Option"]), WH=_S(wms["Loc Key"]),
        Avail=pd.to_numeric(wms["Pack Available Qty"], errors="coerce").fillna(0),
        Ratio=pd.to_numeric(wms.get("Pack Ratio"), errors="coerce"),
    )
    wms_ag["Mode"] = np.where(
        _S(wms_ag["Pack Indicator"]).str.upper() == "Y", "P", "L")
    wms_ag = wms_ag[wms_ag["WH"].isin(active_wh)]

    # One barcode per Option x WH x mode. Pack rows carry exactly one Item Key;
    # loose rows carry one per size, so the barcode holding the most stock is
    # used as the representative and the full list is kept for the audit trail.
    keyed = wms_ag[wms_ag["Avail"] > 0].sort_values("Avail", ascending=False)
    item_keys = (keyed.groupby(["Option", "WH", "Mode"], as_index=False)
                 .agg(**{"Item Key": ("Item Key", "first"),
                         "Item Keys (all)": ("Item Key",
                                             lambda x: ", ".join(_S(pd.Series(x)).unique()[:8])),
                         "Pack Ratio": ("Ratio", "first")}))

    wms_ag = wms_ag.groupby(["Option", "WH", "Mode"], as_index=False)["Avail"].sum()
    wms_ag = wms_ag.merge(item_keys, on=["Option", "WH", "Mode"], how="left")

    if len(inbound):
        # A warehouse can have inbound stock for an Option it currently holds
        # none of, so this must be an outer join or that stock is invisible.
        wms_ag = wms_ag.merge(inbound, on=["Option", "WH", "Mode"], how="outer")
    else:
        wms_ag["Inbound"] = 0.0
        wms_ag["Inbound From"] = ""
    for c, fill in [("Avail", 0), ("Inbound", 0), ("Inbound From", ""),
                    ("Item Key", ""), ("Item Keys (all)", "")]:
        wms_ag[c] = wms_ag[c].fillna(fill)
    # Pack rows must have a ratio; fall back only if the extract omits it.
    wms_ag["Pack Ratio"] = np.where(
        wms_ag["Mode"] == "P",
        pd.to_numeric(wms_ag["Pack Ratio"], errors="coerce").fillna(FALLBACK_PACK_SIZE),
        1)
    wms_ag["Opening"] = wms_ag["Avail"] + wms_ag["Inbound"]

    # Reserve is per-warehouse: a warehouse absent from reserve_map keeps 0%,
    # so its entire available quantity is allocatable. It is applied at the
    # same rate to both buckets.
    rmap = reserve_map or {}
    wms_ag["Reserve %"] = wms_ag["WH"].map(rmap).fillna(0.0)
    keep = 1 - wms_ag["Reserve %"] / 100.0
    wms_ag["Pool Own"] = (wms_ag["Avail"] * keep).round().astype(np.int64)
    wms_ag["Pool Inbound"] = (wms_ag["Inbound"] * keep).round().astype(np.int64)
    wms_ag["Working Pool"] = wms_ag["Pool Own"] + wms_ag["Pool Inbound"]
    wms_ag["Reserve Held"] = wms_ag["Opening"] - wms_ag["Working Pool"]

    # Merge the two in-transit sources and keep the greater.
    it = in_transit.merge(soh_it, on=["Option", "Store"], how="outer")
    for c in ("InTransit RMS", "InTransit SOH"):
        if c not in it.columns:
            it[c] = 0.0
        it[c] = pd.to_numeric(it[c], errors="coerce").fillna(0)
    it["InTransit"] = it[["InTransit RMS", "InTransit SOH"]].max(axis=1)
    it["InTransit Source"] = np.select(
        [it["InTransit"] <= 0,
         it["InTransit RMS"] > it["InTransit SOH"],
         it["InTransit SOH"] > it["InTransit RMS"]],
        ["none", "RMS open order", "SOH in-transit"], default="both agree")
    in_transit = it

    # ---- do these files actually describe the same merchandise? ----------
    # Two extracts can each be perfectly valid and still have nothing in
    # common - a Women's sales file against a Kids stock file, or store codes
    # written as text in one export and as numbers in another. Either way the
    # run completes and produces almost nothing, which reads as a fault rather
    # than a data mismatch. These checks say so plainly.
    _soh_opts = set(soh_ag["Option"]) if len(soh_ag) else set()
    if _soh_opts:
        if sale is not None:
            _sale_opts = set(_S(sale["Option"]))
            if _sale_opts:
                _ov = len(_sale_opts & _soh_opts) / len(_sale_opts) * 100
                if _ov < 5:
                    warnings.append(
                        f"SALE and SOH share only {_ov:.1f}% of their options "
                        f"({len(_sale_opts & _soh_opts):,} of {len(_sale_opts):,}). "
                        f"These files may cover different divisions or seasons - a "
                        f"run on this pairing will produce little or nothing.")
        if len(depth):
            _d_pairs = set(zip(depth["Option"], depth["Store"]))
            _s_pairs = set(zip(soh_ag["Option"], soh_ag["Store"]))
            if _d_pairs:
                _dov = len(_d_pairs & _s_pairs) / len(_d_pairs) * 100
                if _dov < 5:
                    warnings.append(
                        f"DEPTH and SOH share only {_dov:.1f}% of their option x store "
                        f"combinations. Almost every line will fall back to the default "
                        f"target grid - check the two extracts cover the same "
                        f"merchandise and that store codes match.")
    _sale_stores = set(_S(sale["Store"])) if sale is not None else set()
    if _sale_stores:
        _ss = set(soh_ag["Store"]) if len(soh_ag) else set()
        _sov = len(_sale_stores & _ss) / len(_sale_stores) * 100
        if _sov < 50:
            warnings.append(
                f"SALE and SOH share only {_sov:.0f}% of their stores. Check the store "
                f"codes are written the same way in both extracts.")

    return (sales, depth, soh_ag, in_transit, wms_ag, country_map,
            store_names, budget_cat, pack_size_map, ros, scope_basis,
            wh_transit_map, warnings)


def build_universe(sales, depth, soh_ag, in_transit, country_map,
                   pack_thresholds, default_targets=None,
                   pack_size_map=None, mode=DEFAULT_MODE,
                   ros_adjust=ROS_ADJUST_ON, ros_tbl=None, min_ros=DEFAULT_MIN_ROS,
                   cover_bands=None, ros_min_days=DEFAULT_ROS_MIN_DAYS,
                   ros_max_days=DEFAULT_ROS_MAX_DAYS):
    """
    Scope = option x store with sales > 0. Target Stock comes from DEPTH where
    a row exists; otherwise the country's default Target Stock is applied, so
    a selling store is never skipped just because DEPTH has no row for it.
    """
    # Country must be attached BEFORE the target is resolved, because the
    # fallback target is country-specific.
    u = sales.merge(country_map, on="Store", how="left")
    u["Country"] = u["Country"].fillna("UNKNOWN")

    u = u.merge(depth, on=["Option", "Store"], how="left")

    dflt = default_targets or DEFAULT_TARGET_STOCK
    missing = u["Target"].isna()
    n_defaulted = int(missing.sum())
    u["Target Source"] = np.where(missing, "Default grid", "DEPTH file")
    u["Base Target"] = u["Target"]
    if missing.any():
        u.loc[missing, "Target"] = (
            u.loc[missing, "Country"].map(dflt).fillna(FALLBACK_TARGET_STOCK)
            .astype(float)
        )
    u["Base Target"] = u["Target"]

    u = (u.merge(soh_ag, on=["Option", "Store"], how="left")
           .merge(in_transit, on=["Option", "Store"], how="left"))
    if ros_tbl is not None and len(ros_tbl):
        u = u.merge(ros_tbl, on=["Option", "Store"], how="left")
    # Guarantee every rate-of-sale column exists even when the ROS table is
    # empty - an SOH export without sales or first-received columns produces
    # no rate of sale at all, and the cover logic below must still be able to
    # read these and find nothing rather than fail.
    for _c in ("ROS", "Days On Sale", "Lifetime Sold", "ROS Days",
               "Period Sold", "Option ROS Benchmark"):
        if _c not in u.columns:
            u[_c] = np.nan
    if "ROS Basis" not in u.columns:
        u["ROS Basis"] = "no rate of sale available"
    for c in ("SOH", "InTransit", "InTransit RMS", "InTransit SOH"):
        if c not in u.columns:
            u[c] = 0.0
        u[c] = pd.to_numeric(u[c], errors="coerce").fillna(0)
    if "InTransit Source" in u.columns:
        u["InTransit Source"] = u["InTransit Source"].fillna("none")

    # ---- rate of sale ----------------------------------------------------
    # Blend the store's own rate toward the option's benchmark, weighted by how
    # ---- minimum rate of sale ------------------------------------------
    # Tested on the store's OWN observed rate. Applied only where a rate
    # exists, so lines without one are never silently dropped by it.
    n_slow = 0
    if min_ros and min_ros > 0 and "ROS" in u.columns:
        too_slow = u["ROS"].notna() & (u["ROS"] < float(min_ros))
        n_slow = int(too_slow.sum())
        u = u[~too_slow].copy()

    # ---- banded target adjustment by rate of sale ------------------------
    # ROS is the store's OWN observed rate - lifetime sales over days on sale.
    # No blending: a store is judged on its own record, and simply left alone
    # when that record is too short or too old to be trusted.
    if "ROS" not in u.columns:
        u["ROS"] = np.nan
    u["Effective ROS"] = u["ROS"]

    lo = float(DEFAULT_ROS_MIN_DAYS if ros_min_days is None else ros_min_days)
    hi = float(DEFAULT_ROS_MAX_DAYS if ros_max_days is None else ros_max_days)
    bands = cover_bands or COVER_BANDS

    def _band(idx):
        """
        A blank threshold means the planner switched that action OFF - it is
        never silently replaced by a default. NaN comparisons evaluate False,
        so an absent threshold simply never triggers its band and the cover
        that would have fallen there is maintained instead.
        """
        return u["Country"].map(
            {c: v[idx] for c, v in bands.items()}).astype(float)

    u["Increase Up To (wks)"] = _band(0)
    u["Decrease From (wks)"]  = _band(1)
    u["Stop From (wks)"]      = _band(2)
    inc_pct = _band(3)
    dec_pct = _band(4)

    # Cover is measured on everything the store will have, not just what is on
    # the shelf today: SOH plus stock already on its way. A negative SOH counts
    # against the stock in transit when there is any, and is read as 0 when
    # there is none (soh_used).
    u["SOH Used"] = soh_used(u["SOH"], u["InTransit"])
    u["Cover Stock"] = (u["SOH Used"] + u["InTransit"].clip(lower=0)).clip(lower=0)
    with np.errstate(divide="ignore", invalid="ignore"):
        cover_d = np.where(u["ROS"] > 0,
                           u["Cover Stock"] / u["ROS"].replace(0, np.nan),
                           np.inf)
    u["Cover Days"] = np.where(u["ROS"].notna(), cover_d, np.nan)
    u["Cover Weeks"] = u["Cover Days"] / 7.0

    was_default = u["Target Source"].eq("Default grid").to_numpy()
    u["Target Stock Basis"] = np.where(was_default, TARGET_BASIS_DEFAULT,
                                       TARGET_BASIS_DEPTH)
    u["Cover Band"] = ""

    if ros_adjust:
        # Negative SOH lines are assessed like any other, on SOH Used. The flag
        # only records which rule applied, in the audit trail.
        bad_soh = u["SOH"] < 0
        # Too little history, or a lifetime average too old to describe today.
        in_window = u["Days On Sale"].notna() & (u["Days On Sale"] >= lo) \
                    & (u["Days On Sale"] <= hi)
        usable = u["ROS"].notna() & in_window

        # An action needs BOTH its threshold and (where it moves the target)
        # its percentage. Anything left blank is disabled, not defaulted.
        wk = u["Cover Weeks"]
        can_up   = u["Increase Up To (wks)"].notna() & inc_pct.notna()
        can_down = u["Decrease From (wks)"].notna() & dec_pct.notna()
        can_stop = u["Stop From (wks)"].notna()

        up   = usable & can_up & (wk <= u["Increase Up To (wks)"])
        stop = usable & can_stop & (wk >= u["Stop From (wks)"])
        down = usable & can_down & ~stop & (wk >= u["Decrease From (wks)"])
        keep = usable & ~up & ~down & ~stop

        u.loc[up,   "Target"] = (u.loc[up, "Base Target"]
                                 * (1 + inc_pct[up] / 100)).round()
        u.loc[down, "Target"] = (u.loc[down, "Base Target"]
                                 * (1 - dec_pct[down] / 100)).round()
        u.loc[stop, "Target"] = 0
        u["Target"] = u["Target"].clip(lower=0)

        u.loc[up,   "Cover Band"] = "Increase"
        u.loc[keep, "Cover Band"] = "Maintain"
        u.loc[down, "Cover Band"] = "Decrease"
        u.loc[stop, "Cover Band"] = "Do not replenish"

        for mask, tmpl, pct in ((up, TARGET_BASIS_UP, inc_pct),
                                (down, TARGET_BASIS_DOWN, dec_pct)):
            if mask.any():
                u.loc[mask, "Target Stock Basis"] = [
                    tmpl.format(pct=p, wks=w)
                    for p, w in zip(pct[mask], wk[mask].fillna(0))]
        if keep.any():
            u.loc[keep, "Target Stock Basis"] = [
                TARGET_BASIS_KEEP.format(wks=w) for w in wk[keep].fillna(0)]
        if stop.any():
            u.loc[stop, "Target Stock Basis"] = [
                TARGET_BASIS_STOP.format(wks=w) for w in wk[stop].fillna(0)]

        outside = u["ROS"].notna() & ~in_window
        u.loc[outside, "Target Stock Basis"] = TARGET_BASIS_WINDOW.format(lo=lo, hi=hi)
        # Record the data issue alongside the decision, rather than replacing it.
        neg = u["ROS"].notna() & bad_soh
        if neg.any():
            kept = neg & (u["InTransit"] > 0)
            u.loc[kept, "Target Stock Basis"] = (
                u.loc[kept, "Target Stock Basis"].astype(str)
                + "  [negative SOH kept - stock in transit covers it first]")
            zero = neg & ~(u["InTransit"] > 0)
            u.loc[zero, "Target Stock Basis"] = (
                u.loc[zero, "Target Stock Basis"].astype(str)
                + "  [negative SOH read as 0 - nothing in transit]")

    # Open Order Qty already covers in-transit AND yet-to-dispatch, so there is
    # no separate yet-to-dispatch term to add here.
    u["Total Pipeline"] = u["SOH Used"] + u["InTransit"]
    u["Base Need"] = np.where(u["Qty"] > 0, u["Target"], 0)
    u["Overstock Failsafe"] = u["Target"] - u["Total Pipeline"]
    u["Raw Need"] = np.minimum(u["Base Need"], u["Overstock Failsafe"])
    stockout = u["Total Pipeline"] <= 0
    u.loc[stockout, "Raw Need"] = u.loc[stockout, "Target"]

    thr = pack_thresholds or DEFAULT_PACK_THRESHOLD_PCT
    u["Pack Threshold %"] = u["Country"].map(thr).fillna(FALLBACK_THRESHOLD_PCT)

    # Demand is sized in the unit it will actually ship in:
    #   Pack  -> the option's own Pack Ratio from WMS (never a fixed 12)
    #   Loose -> eaches, so pack size 1 and no rounding applied
    if mode == MODE_PACK:
        u["Pack Size Used"] = (u["Option"].map(pack_size_map or {})
                               .fillna(1).astype(int))
    else:
        u["Pack Size Used"] = 1
    u["Rounded Need"] = round_to_pack_vec(u["Raw Need"], u["Pack Threshold %"],
                                          u["Pack Size Used"])
    return u, n_defaulted, n_slow


def allocate(u, wms_ag, mode=DEFAULT_MODE, country_priority=None, wh_names=None,
             wh_transit=None):
    """
    Rank every store by Total Sold Qty (highest first) within its Option, then
    walk that Option's country priority chain and take the full need from the
    first eligible warehouse that can cover it.

    A run is EITHER pack or loose, never both:
      Pack  - one barcode per option, ships only in whole packs of that
              option's own Pack Ratio. The need was already sized to that
              ratio in build_universe, so it is taken as-is.
      Loose - individual barcodes, ships in eaches, no pack rounding.

    A warehouse can only ship what is ON ITS SHELF. Stock already travelling
    between two warehouses is NOT treated as available there. Instead, before
    falling back to a backup warehouse, whatever that backup is already sending
    to the warehouse ahead of it in the chain is NETTED against the line - that
    quantity is already on its way to serve this market, so raising a second
    transfer for it would ship the same demand twice. This is the same rule
    the Basics module uses.
    """
    form_code = "P" if mode == MODE_PACK else "L"
    form_name = "Pack" if mode == MODE_PACK else "Loose"
    cprio = country_priority or COUNTRY_PRIORITY
    names = wh_names or GRID_WH

    keys = list(zip(wms_ag["Option"].to_numpy(), wms_ag["WH"].to_numpy(),
                    wms_ag["Mode"].to_numpy()))
    pool_own = dict(zip(keys, wms_ag["Pool Own"].to_numpy().astype(int)))
    inb_from = dict(zip(keys, wms_ag["Inbound From"].to_numpy()))
    # (fromWH, toWH, option) -> units already moving, consumed as it is netted
    netting = {}
    for (a, b, o), q in dict(wh_transit or {}).items():
        k = (str(a).strip().upper(), str(b).strip().upper(), str(o).strip().upper())
        netting[k] = netting.get(k, 0.0) + float(q)
    item_key = dict(zip(keys, wms_ag["Item Key"].to_numpy()))
    ratios = dict(zip(keys, wms_ag["Pack Ratio"].to_numpy().astype(int)))

    u = u.sort_values(["Option", "Qty"], ascending=[True, False], kind="mergesort")
    u["Sales Rank"] = u.groupby("Option").cumcount() + 1

    options = u["Option"].to_numpy()
    countries = u["Country"].to_numpy()
    needs = u["Rounded Need"].to_numpy()

    n = len(u)
    alloc = np.zeros(n, dtype=np.int64)
    from_own = np.zeros(n, dtype=np.int64)
    netted = np.zeros(n, dtype=np.int64)
    npacks = np.zeros(n, dtype=np.int64)
    pratio = np.zeros(n, dtype=np.int64)
    source = np.empty(n, dtype=object)
    status = np.empty(n, dtype=object)
    remark = np.empty(n, dtype=object)
    bkey = np.empty(n, dtype=object)
    leg_store = [[] for _ in range(n)]
    src_names = np.empty(n, dtype=object); src_names[:] = ""

    for i in range(n):
        need = needs[i]
        if need <= 0:
            source[i] = ""; status[i] = "No demand"; remark[i] = ""; bkey[i] = ""
            continue
        chain = cprio.get(countries[i])
        if not chain:
            source[i] = ""; status[i] = "No eligible warehouse"; remark[i] = ""
            bkey[i] = ""
            continue

        # PARTIAL FILLS. Each warehouse in the chain gives what it can - in
        # whole packs on a pack run - and any shortfall moves on to the next.
        # A store that cannot be fully supplied still gets everything the
        # network holds for it, in sales-rank order, rather than being skipped
        # for a lower-ranked store with a smaller need. Same policy as Basics.
        orig = int(need)
        net_here = 0
        legs_i, seen = [], []
        for rank, wh in enumerate(chain, start=1):
            if need <= 0:
                break
            # Before a backup warehouse is used, count what it is already
            # sending to the warehouse ahead of it in the chain.
            if rank > 1:
                nk = (str(wh).upper(), str(chain[rank - 2]).upper(),
                      str(options[i]).upper())
                avail = netting.get(nk, 0.0)
                take = int(min(need, avail))
                if take > 0:
                    netting[nk] = avail - take
                    need -= take
                    net_here += take
                if need <= 0:
                    break

            key = (options[i], wh, form_code)
            own = int(pool_own.get(key, 0))
            ratio = (max(1, int(ratios.get(key, FALLBACK_PACK_SIZE)))
                     if form_code == "P" else 1)
            seen.append((names.get(wh, wh), own))
            take = (min(need, own) // ratio) * ratio
            if take <= 0:
                continue
            pool_own[key] = own - take
            need -= take
            legs_i.append((wh, int(take), int(take // ratio) if form_code == "P" else 0,
                           item_key.get(key, ""), rank, ratio))

        got = sum(l[1] for l in legs_i)
        alloc[i] = got
        from_own[i] = got
        netted[i] = net_here
        leg_store[i] = [(l[0], l[1], l[2], l[3]) for l in legs_i]
        npacks[i] = sum(l[2] for l in legs_i)
        chain_names = " > ".join(names.get(w, w) for w in chain)

        if not legs_i:
            source[i] = ""; bkey[i] = ""
            if need <= 0 and net_here:
                status[i] = "Covered by stock already in transit"
                remark[i] = (f"No transfer raised: {net_here} unit(s) are already "
                             f"travelling toward {names.get(chain[0], chain[0])} and "
                             f"cover this line.")
            else:
                held = ", ".join(f"{n} {q}" for n, q in seen) or "none"
                status[i] = "Unfilled - no eligible warehouse had stock"
                remark[i] = (f"Nothing to send. {form_name} stock left for this option "
                             f"once higher-ranked stores were served: {held} "
                             f"(checked {chain_names})"
                             + (f"; {net_here} unit(s) netted off as already in "
                                f"transit" if net_here else "") + ".")
            continue

        first = legs_i[0]
        source[i] = first[0]
        src_names[i] = " + ".join(names.get(l[0], l[0]) for l in legs_i)
        bkey[i] = first[3]
        pratio[i] = first[5] if form_code == "P" else 0
        used = " + ".join(f"{names.get(l[0], l[0])} {l[1]}" for l in legs_i)
        qdesc = (f"{npacks[i]} pack(s) ({got} units)" if form_code == "P"
                 else f"{got} loose units")
        netnote = (f", after {net_here} unit(s) already in transit were netted off"
                   if net_here else "")
        top_rank = max(l[4] for l in legs_i)
        if need <= 0:
            if top_rank == 1 and len(legs_i) == 1:
                status[i] = f"Filled P1 - {form_name.lower()}"
                remark[i] = f"P1: {qdesc} fulfilled from {used}{netnote}."
            else:
                status[i] = (f"Filled P{top_rank} - {form_name.lower()} fallback "
                             f"from {names.get(legs_i[-1][0], legs_i[-1][0])}")
                remark[i] = (f"{qdesc} fulfilled across the chain: {used}"
                             f"{netnote}.")
        else:
            status[i] = f"Part filled - {got} of {orig}"
            remark[i] = (f"Partly supplied: {qdesc} of the {orig} required, from "
                         f"{used}{netnote}. Short {int(need)} - every eligible "
                         f"warehouse ({chain_names}) was used up.")

    u["Allocated Qty"] = alloc
    u["Qty from Own Stock"] = from_own
    u["Qty Netted (in transit)"] = netted
    u["Refill Form"] = np.where(alloc > 0, form_name, "")
    u["Item Key"] = bkey
    u["Pack Ratio Used"] = pratio
    u["Packs Shipped"] = npacks
    u["Source WH Code"] = source
    u["Source WH"] = src_names
    u["Fulfilment Status"] = status
    u["Source Remark"] = remark
    # One entry per warehouse a line drew from - a partly supplied store may be
    # served by two. The plan is built from these; the column is then dropped.
    u["Source Legs"] = leg_store
    return u, pool_own, netting


# ---------------------------------------------------------------------------
# WIDTH REPLENISHMENT (Option Plan / assortment build)
#
# Runs AFTER a full Fashion depth refill, on the warehouse stock that refill
# left behind. Fashion asks "does this store hold enough of option X?"; Width
# asks "does this store carry enough DIFFERENT options in this category?".
#
#   1. Gap. For every Store x Budget Category in the Option Plan, count the
#      category's options that are HEALTHY at the store: stock after today's
#      Fashion refill + in-transit (the larger of RMS and SOH) reaches
#          raw DEPTH target - (1 - country pack threshold) x pack size
#      (the full target where the option has no pack size). The target is the
#      RAW DEPTH figure, not the cover-band-adjusted one; with no DEPTH row the
#      country default applies, and a DEPTH target of 0 means the option is
#      never counted. Gap = Option Plan - healthy options.
#   2. Candidates. Per category, every option with whole-pack stock left in
#      ANY warehouse, ranked by that total, largest first - fixed once.
#   3. Push. Walking the candidates in that order, each store still short in
#      the category that has NEVER carried the candidate (no stock, nothing in
#      transit, no sales ever) receives it in whole packs, up to its target for
#      that option - never rounded up. The first pack (or in-transit stock
#      netted for it) closes one slot of the store's gap. Stores are served by
#      their best Store Rank on that category's DEPTH rows, then by category
#      sales. Round robin gives one pack per store per pass; Upfront fills each
#      store in turn. Warehouse routing and netting of warehouse-to-warehouse
#      transit work exactly as in Fashion.
# ---------------------------------------------------------------------------
def width_option_categories(soh_raw, budget_cat):
    """Option -> Budget Category. Taken from the SOH (the Option Plan uses the
    SOH's categories), falling back to the WMS category for options the SOH
    gives none. Keys of the returned dict are upper-cased categories."""
    cat = {}
    if soh_raw is not None and "Budget Category" in soh_raw.columns:
        s = pd.DataFrame({"Option": _S(soh_raw["Option"].astype(str)),
                          "Cat": _S(soh_raw["Budget Category"].astype(str))})
        s = s[s["Option"].notna() & (s["Option"] != "") & s["Cat"].notna()
              & ~s["Cat"].str.lower().isin(["", "nan", "none"])]
        cat = dict(zip(*[s.drop_duplicates("Option")[c] for c in ("Option", "Cat")]))
    if budget_cat is not None and len(budget_cat):
        for o, c in zip(budget_cat["Option"], budget_cat["Budget Category"]):
            if o not in cat and isinstance(c, str) and c.strip():
                cat[o] = c.strip()
    return cat


def allocate_width(oplan, opt_cat, depth, soh_ag, in_transit, sold_pairs, shipped,
                   cmap, store_names, cat_sales, default_targets, pack_thresholds,
                   pack_size_map, pool_own, netting, item_key, method=DEFAULT_CONN_METHOD,
                   country_priority=None, wh_names=None, allowed=None):
    """
    Returns (audit rows as a DataFrame, Store x Category summary, warnings).
    pool_own and netting are the dicts the Fashion allocator returned, and are
    drawn down further here.
    """
    cprio = country_priority or COUNTRY_PRIORITY
    names = wh_names or GRID_WH
    dflt = default_targets or DEFAULT_TARGET_STOCK
    thr = pack_thresholds or DEFAULT_PACK_THRESHOLD_PCT
    psize = pack_size_map or {}
    warns = []

    # ---- the Option Plan ------------------------------------------------
    plan = pd.DataFrame({
        "Store": _S(oplan["Store code"].astype(str)),
        "Category": _S(oplan["Budget Category"].astype(str)),
        "Option Plan": pd.to_numeric(oplan["Option Plan"], errors="coerce")})
    plan = plan[plan["Store"].notna() & (plan["Store"] != "")
                & plan["Category"].notna()
                & ~plan["Category"].str.lower().isin(["", "nan", "none"])
                & plan["Option Plan"].notna()]
    plan["CatU"] = plan["Category"].str.upper()
    # A repeated Store x Category keeps its last value, as the macro does.
    plan = plan.drop_duplicates(["Store", "CatU"], keep="last").reset_index(drop=True)

    country = dict(zip(cmap["Store"], cmap["Country"]))
    sname = dict(zip(store_names["Store"], store_names["Store Name"])) if len(store_names) else {}
    plan["Country"] = plan["Store"].map(country)
    plan["Store Name"] = plan["Store"].map(sname).fillna("")

    cat_opts = {}
    cat_display = {}
    for o, c in opt_cat.items():
        cu = c.upper()
        cat_opts.setdefault(cu, []).append(o)
        cat_display.setdefault(cu, c)
    for cu in cat_opts:
        cat_opts[cu] = sorted(set(cat_opts[cu]))

    note = pd.Series("", index=plan.index, dtype=object)
    if allowed is not None:
        note[~plan["Store"].isin(allowed) & (note == "")] = "Store disabled or inactive (master control)"
    note[plan["Country"].isna() & (note == "")] = "Store not found in the SOH extract"
    note[(note == "") & ~plan["Country"].map(lambda c: bool(cprio.get(c))).astype(bool)] = \
        "Country has no warehouse route"
    note[(note == "") & ~plan["CatU"].isin(cat_opts)] = "Category not found in the SOH extract"
    plan["Note"] = note
    live = plan[plan["Note"].isin(["", "Country has no warehouse route"])].copy()

    # ---- store position, after today's Fashion refill ---------------------
    pos = soh_ag[["Option", "Store", "SOH"]].copy()
    pos["SOH"] = pd.to_numeric(pos["SOH"], errors="coerce").fillna(0)
    if len(in_transit):
        it = in_transit[["Option", "Store", "InTransit"]].copy()
        it["InTransit"] = pd.to_numeric(it["InTransit"], errors="coerce").fillna(0).clip(lower=0)
        pos = pos.merge(it, on=["Option", "Store"], how="outer")
    else:
        pos["InTransit"] = 0.0
    if len(shipped):
        pos = pos.merge(shipped, on=["Option", "Store"], how="outer")
    else:
        pos["Shipped"] = 0.0
    for c in ("SOH", "InTransit", "Shipped"):
        pos[c] = pd.to_numeric(pos[c], errors="coerce").fillna(0)
    # Negative SOH counts against stock in transit, else reads as 0 (soh_used).
    pos["Position"] = soh_used(pos["SOH"], pos["InTransit"]) + pos["Shipped"] + pos["InTransit"]

    plan_stores = set(live["Store"])
    pos = pos[pos["Store"].isin(plan_stores)]
    # "Carried" = any stock, anything in transit or shipped today - judged on
    # each figure, so a negative SOH cannot make a carried option look new.
    held = {(o, s) for o, s, a, b, c in zip(pos["Option"], pos["Store"], pos["SOH"],
                                            pos["InTransit"], pos["Shipped"])
            if a > 0 or b > 0 or c > 0}
    carried = held | {(o, s) for o, s in sold_pairs if s in plan_stores}
    position = {(o, s): p for o, s, p in zip(pos["Option"], pos["Store"], pos["Position"])}

    has_depth = {(o, s): t for o, s, t in zip(depth["Option"], depth["Store"], depth["Target"])
                 if s in plan_stores}

    def target_for(o, s, ctry):
        """Raw DEPTH target, else the country default - never cover-adjusted."""
        if (o, s) in has_depth:
            return float(has_depth[(o, s)]), "DEPTH file"
        return float(dflt.get(ctry, FALLBACK_TARGET_STOCK)), "Default grid"

    # ---- step 1: healthy options and the gap -----------------------------
    healthy, n_nocap = [], 0
    for s, cu, ctry in zip(live["Store"], live["CatU"], live["Country"]):
        t_pct = float(thr.get(ctry, FALLBACK_THRESHOLD_PCT)) / 100.0
        h = 0
        for o in cat_opts.get(cu, []):
            cap, _src = target_for(o, s, ctry)
            if cap <= 0:
                n_nocap += 1
                continue
            p = int(psize.get(o, 0) or 0)
            cutoff = max(0.0, cap - (1 - t_pct) * p) if p > 0 else cap
            if position.get((o, s), 0.0) >= cutoff:
                h += 1
        healthy.append(h)
    live["Healthy Options"] = healthy
    live["Gap"] = (live["Option Plan"] - live["Healthy Options"]).clip(lower=0)
    if n_nocap:
        warns.append(
            f"Width: {n_nocap:,} option x store check(s) were left out of the healthy "
            f"count because the DEPTH target is 0 - such an option can never count as "
            f"healthy.")

    # ---- step 2: candidate options, by leftover pack stock ---------------
    left = {}
    for (o, wh, m), q in pool_own.items():
        if m == "P" and q > 0:
            left[o] = left.get(o, 0) + int(q)

    # Store priority per category: best Store Rank on that category's DEPTH
    # rows, then the store's sales in the category, then store code.
    rank_map = {}
    if "Alloc Rank" in depth.columns:
        d = depth[depth["Store"].isin(plan_stores) & depth["Alloc Rank"].notna()]
        for o, s, r in zip(d["Option"], d["Store"], d["Alloc Rank"]):
            c = opt_cat.get(o)
            if c is None:
                continue
            k = (c.upper(), s)
            if k not in rank_map or r < rank_map[k]:
                rank_map[k] = float(r)

    # ---- step 3: the push ------------------------------------------------
    def ship_pack(cand, chain, pack):
        """Up to one whole pack of cand through the chain: netting before each
        backup warehouse, then shelf stock. Returns ([(wh, qty)], netted)."""
        need, legs, net = pack, [], 0
        for rank, wh in enumerate(chain, start=1):
            if need <= 0:
                break
            if rank > 1:
                nk = (str(wh).upper(), str(chain[rank - 2]).upper(), str(cand).upper())
                avail = netting.get(nk, 0.0)
                take = int(min(need, avail) // pack) * pack
                if take > 0:
                    netting[nk] = avail - take
                    need -= take
                    net += take
                if need <= 0:
                    break
            key = (cand, wh, "P")
            own = int(pool_own.get(key, 0))
            take = (min(need, own) // pack) * pack
            if take > 0:
                pool_own[key] = own - take
                need -= take
                legs.append((wh, int(take)))
        return legs, net

    round_robin = method == CONN_ROUND_ROBIN
    rows = []
    added = {i: 0 for i in live.index}
    units = {i: 0 for i in live.index}
    gap = {i: int(np.ceil(g)) for i, g in zip(live.index, live["Gap"])}

    by_cat = {}
    for i, cu in zip(live.index, live["CatU"]):
        by_cat.setdefault(cu, []).append(i)

    for cu, idxs in by_cat.items():
        if not any(gap[i] > 0 for i in idxs):
            continue
        cands = [o for o in cat_opts.get(cu, []) if left.get(o, 0) > 0
                 and int(psize.get(o, 0) or 0) > 0]
        cands.sort(key=lambda o: (-left[o], o))
        order = sorted(idxs, key=lambda i: (
            rank_map.get((cu, live.at[i, "Store"]), float("inf")),
            -float(cat_sales.get((cu, live.at[i, "Store"]), 0.0)),
            live.at[i, "Store"]))

        for c_rank, cand in enumerate(cands, start=1):
            if not any(gap[i] > 0 for i in idxs):
                break
            pack = int(psize[cand])
            elig = []
            for i in order:
                if gap[i] <= 0:
                    continue
                s, ctry = live.at[i, "Store"], live.at[i, "Country"]
                chain = cprio.get(ctry)
                if not chain or (cand, s) in carried:
                    continue
                cap, src = target_for(cand, s, ctry)
                if cap <= 0:
                    continue
                elig.append({"i": i, "store": s, "country": ctry, "chain": chain,
                             "cap": cap, "src": src, "rem": cap, "legs": {},
                             "net": 0, "first": False})
            if not elig:
                continue

            def give(e):
                if e["rem"] < pack:               # never rounded up past the target
                    return False
                legs, net = ship_pack(cand, e["chain"], pack)
                got = sum(q for _, q in legs) + net
                if got <= 0:
                    return False
                for wh, q in legs:
                    e["legs"][wh] = e["legs"].get(wh, 0) + q
                e["net"] += net
                e["rem"] -= got
                if not e["first"]:
                    e["first"] = True
                    gap[e["i"]] -= 1              # one new option = one slot filled
                return True

            if round_robin:
                while True:
                    moved = False
                    for e in elig:
                        moved = give(e) or moved
                    if not moved:
                        break
            else:
                for e in elig:
                    while give(e):
                        pass

            for e in elig:
                own = sum(e["legs"].values())
                if own + e["net"] <= 0:
                    continue
                i = e["i"]
                added[i] += 1
                units[i] += own
                need = int(e["cap"] // pack) * pack
                legs = [(wh, q, q // pack, item_key.get((cand, wh, "P"), ""))
                        for wh, q in e["legs"].items()]
                used = " + ".join(f"{names.get(w, w)} {q}" for w, q, _, _ in legs)
                if own == 0:
                    status = "Width - covered by stock already in transit"
                elif own + e["net"] >= need:
                    status = "Width - new option filled"
                else:
                    status = f"Width - part filled - {own + e['net']} of {need}"
                rows.append({
                    "Refill Type": REFILL_WIDTH,
                    "Store": e["store"], "Option": cand, "Country": e["country"],
                    "Budget Category": cat_display.get(cu, cu),
                    "Store Name": live.at[i, "Store Name"],
                    "Target": e["cap"], "Target Source": e["src"],
                    "Rounded Need": need,
                    "Allocated Qty": int(own),
                    "Qty from Own Stock": int(own),
                    "Qty Netted (in transit)": int(e["net"]),
                    "Packs Shipped": int(own // pack),
                    "Pack Ratio Used": pack,
                    "Refill Form": "Pack" if own else "",
                    "Item Key": legs[0][3] if legs else "",
                    "Source WH Code": legs[0][0] if legs else "",
                    "Source WH": " + ".join(names.get(w, w) for w, *_ in legs),
                    "Fulfilment Status": status,
                    "Source Remark": (
                        f"New option for the store's {cat_display.get(cu, cu)} range "
                        f"(candidate #{c_rank} of {len(cands)} by leftover pack stock): "
                        f"{own // pack} pack(s) ({own} units)"
                        + (f" from {used}" if used else "")
                        + (f", {e['net']} unit(s) netted from warehouse-to-warehouse "
                           f"transit" if e["net"] else "")
                        + f". Option Plan {live.at[i, 'Option Plan']:g}, "
                          f"{live.at[i, 'Healthy Options']} healthy before width."),
                    "Option Plan": live.at[i, "Option Plan"],
                    "Healthy Options (before width)": live.at[i, "Healthy Options"],
                    "Width Candidate Rank": c_rank,
                    "Store Rank": rank_map.get((cu, e["store"]), np.nan),
                    "Source Legs": legs,
                })

    # ---- Store x Category summary ----------------------------------------
    summ = plan[["Country", "Store", "Store Name", "Category", "Option Plan", "Note"]].copy()
    summ["Healthy Options"] = live["Healthy Options"].reindex(summ.index)
    summ["Gap"] = live["Gap"].reindex(summ.index)
    summ["New Options Added"] = pd.Series(added).reindex(summ.index).fillna(0).astype(int)
    summ["Units Sent"] = pd.Series(units).reindex(summ.index).fillna(0).astype(int)
    summ["Gap Remaining"] = pd.Series(gap).reindex(summ.index)
    still = summ["Gap Remaining"].fillna(0) > 0
    summ.loc[still & (summ["Note"] == ""), "Note"] = (
        "Short - no further option with pack stock that the store has never carried")
    summ.loc[(summ["Gap"].fillna(0) <= 0) & (summ["Note"] == ""), "Note"] = (
        "Already at or above plan")
    summ.loc[(summ["Gap"].fillna(0) > 0) & ~still & (summ["Note"] == ""), "Note"] = (
        "Gap closed by width")
    summ = summ[["Country", "Store", "Store Name", "Category", "Option Plan",
                 "Healthy Options", "Gap", "New Options Added", "Units Sent",
                 "Gap Remaining", "Note"]].rename(columns={"Category": "Budget Category"})

    n_short = int(((summ["Gap"].fillna(0)) > 0).sum())
    n_closed = int(((summ["Gap"].fillna(0) > 0) & (summ["Gap Remaining"].fillna(0) <= 0)).sum())
    warns.append(
        f"Width: {len(plan):,} store x category row(s) in the Option Plan; {n_short:,} "
        f"were below plan after the Fashion refill. {len(rows):,} new option "
        f"placement(s), {sum(units.values()):,} units; {n_closed:,} gap(s) fully closed, "
        f"{n_short - n_closed:,} still short.")
    n_skip = int((plan["Note"].isin(["Store disabled or inactive (master control)",
                                     "Store not found in the SOH extract",
                                     "Category not found in the SOH extract"])).sum())
    if n_skip:
        warns.append(
            f"Width: {n_skip:,} Option Plan row(s) could not be used (store disabled, "
            f"store or category not in the SOH) - see the Note column of the width summary.")
    return pd.DataFrame(rows), summ, warns



# ---------------------------------------------------------------------------
# BASICS REPEAT REPLENISHMENT
#
# Fashion Replenishment asks "does this store need more of option X?".
# Basics Repeat asks "does this store hold enough BLACK T-SHIRTS, counting
# every size and every season together?".
#
# A group is Store x Budget Category x Item Colour. The whole group is
# refilled as one unit against a Max Cap, and only afterwards is it decided
# which option (size/season) the units come from - oldest season first, so
# older stock clears before newer.
#
# Differences from Fashion Replenishment, all deliberate:
#   - demand is the GROUP, not the option
#   - target is the Max Cap from the DEPTH file, not a cover-band adjustment
#   - rate of sale and weeks of cover play no part
#   - partial fulfilment is allowed (Fashion is all-or-nothing per line)
#   - in-transit already moving between two warehouses in a chain is consumed
#     before fresh stock is committed ("netting")
#   - loose stock is spread across sizes one unit at a time
# ---------------------------------------------------------------------------
SEASON_RANK = {"SP": 1, "SU": 2, "AU": 3, "FW": 4, "WI": 4}


def season_sort_key(seas_desc):
    """SP26 -> 261, AU26 -> 263 ... so older seasons sort first."""
    s = str(seas_desc or "").strip().upper()
    if len(s) < 3:
        return 999999                      # unknown -> treat as newest, ship last
    rank = SEASON_RANK.get(s[:2], 9)
    try:
        yr = int(s[2:])
    except ValueError:
        yr = 99999
    return yr * 10 + rank


def build_basics_groups(soh, depth, country_map, default_targets, allowed=None):
    """
    Collapse the SOH into Store x Budget Category x Item Colour groups.

    A group is in scope only if the COMBINED sales of its members is above
    zero - one size selling keeps the whole colour alive.
    """
    # The SOH readers already skip rows with no option code. This guard keeps
    # Basics safe if a blank code ever reaches it another way - applied first,
    # so every table built from the SOH below stays the same length.
    _opt = _S(soh["Option"].astype(str))
    soh = soh[_opt.notna() & (_opt != "")]

    d = soh.assign(
        Option=_S(soh["Option"]), Store=_S(soh["Store code"]),
        # Kept signed here: whether a negative counts depends on the option's
        # in-transit, which basics_need applies (soh_used).
        SOH=pd.to_numeric(soh["SOH"], errors="coerce").fillna(0),
        Sold=pd.to_numeric(soh.get("NetSalesQty"), errors="coerce").fillna(0).clip(lower=0),
        RowNo=np.arange(len(soh)),
    )
    # Category, colour and season belong to the OPTION, not to the row. Read
    # per row, one colour splits into several the moment an option appears
    # twice with different spelling. They are resolved once per option, from
    # its FIRST appearance in the file.
    _attrs = pd.DataFrame({
        "Option": d["Option"].to_numpy(),
        "RowNo": d["RowNo"].to_numpy(),
        "Cat": _S(soh.get("Budget Category", pd.Series("", index=soh.index))).to_numpy(),
        "Col": _S(soh.get("Item Colour", pd.Series("", index=soh.index))).to_numpy(),
        "Seas": _S(soh.get("Seas Desc", pd.Series("", index=soh.index))).to_numpy(),
    }).sort_values("RowNo", kind="mergesort").drop_duplicates("Option", keep="first")
    d = d.merge(_attrs.drop(columns=["RowNo"]), on="Option", how="left")
    for _c in ("Cat", "Col", "Seas"):
        d[_c] = d[_c].fillna("")

    # Attribute-only rows (options no store has held) have served their purpose:
    # they are in _attrs above. They hold no stock and belong to no store.
    d = d[d["Store"] != ""]
    if allowed is not None:
        d = d[d["Store"].isin(allowed)]

    unresolved = int((d["Cat"] == "").sum())
    d = d[d["Cat"] != ""].copy()
    d["Group"] = d["Cat"].str.upper() + "||" + d["Col"].str.upper()
    d["SeasonKey"] = d["Seas"].map(season_sort_key)

    # One row per option x store, so a repeated option does not double-count.
    # Group on the CASE-NORMALISED key only. Carrying the raw Cat/Col text in
    # the grouping would split "SS Polo" from "Ss Polo" into two colours and
    # understate the group's stock.
    d = (d.groupby(["Store", "Group", "Option"], as_index=False)
           .agg(**{"SOH": ("SOH", "sum"), "Sold": ("Sold", "sum"),
                   "SeasonKey": ("SeasonKey", "min"), "Seas": ("Seas", "first"),
                   "Cat": ("Cat", "first"), "Col": ("Col", "first"),
                   "RowNo": ("RowNo", "min")}))

    # EVERY option of a colour is a member of that colour's group at every
    # store where the group is present - at zero stock and zero sales if the
    # store has never held it. Basics refills the colour, not the option: a
    # store selling BLACK must be able to receive this season's BLACK even if
    # it never stocked that exact option. It also lets that option's Max Cap
    # count, and any stock already on its way to the store be netted.
    _att = _attrs[_attrs["Cat"] != ""].copy()
    _att["Group"] = _att["Cat"].str.upper() + "||" + _att["Col"].str.upper()
    _att["SeasonKey"] = _att["Seas"].map(season_sort_key)
    _full = (d[["Store", "Group"]].drop_duplicates()
             .merge(_att[["Group", "Option", "Cat", "Col", "Seas", "SeasonKey", "RowNo"]],
                    on="Group", how="inner"))
    _full = _full.merge(d[["Store", "Option"]].assign(_have=1),
                        on=["Store", "Option"], how="left")
    _add = _full[_full["_have"].isna()].drop(columns="_have").assign(SOH=0.0, Sold=0.0)
    if len(_add):
        d = pd.concat([d, _add[d.columns]], ignore_index=True)

    d = d.merge(country_map, on="Store", how="left")
    d["Country"] = d["Country"].fillna("UNKNOWN")
    # The attribute table covers EVERY option in the file, including those a
    # store currently holds none of. Max Caps are resolved against it, because
    # a zero-stock size still defines the group's cap.
    _attrs = _attrs.copy()
    _attrs["Group"] = (_attrs["Cat"].str.upper() + "||" + _attrs["Col"].str.upper())
    _attrs["SeasonKey"] = _attrs["Seas"].map(season_sort_key)
    _attrs = _attrs[_attrs["Cat"] != ""]
    return d, unresolved, _attrs


def basics_need(members, depth, in_transit, default_targets, pack_size_map,
                pack_thresholds, mode=DEFAULT_MODE, attrs=None):
    """
    Group demand: Max Cap minus everything the group already has.

    Max Cap comes from the DEPTH file for an Option + Store in the group -
    the NEWEST member that carries one wins, matching the macro's reverse
    scan - otherwise the country default applies.
    """
    # Option codes are matched CASE-INSENSITIVELY - the same option appears as
    # "326-1-KB003-4Mid Blue" in one extract and upper case in another.
    members = members.copy()
    members["_ok"] = members["Option"].str.upper()
    _dep = depth.rename(columns={"Target": "Cap"}).copy()
    _dep["_ok"] = _S(_dep["Option"]).str.upper()
    _dep["Store"] = _S(_dep["Store"])
    _dep = _dep.dropna(subset=["Cap"]).drop_duplicates(["_ok", "Store"], keep="last")
    m = members.merge(_dep[["_ok", "Store", "Cap"]], on=["_ok", "Store"], how="left")
    _it = in_transit[["Option", "Store", "InTransit"]].copy()
    _it["_ok"] = _S(_it["Option"]).str.upper()
    m = m.merge(_it[["_ok", "Store", "InTransit"]], on=["_ok", "Store"], how="left")
    m["InTransit"] = pd.to_numeric(m["InTransit"], errors="coerce").fillna(0).clip(lower=0)
    # Per option: a negative SOH counts against that option's stock in
    # transit, and reads as 0 when nothing is in transit.
    m["SOH"] = soh_used(m["SOH"], m["InTransit"])

    # Oldest season first; ties keep the order the source file lists them in.
    # That order decides the Max Cap tie-break below, so it must not be
    # alphabetical.
    m = m.sort_values(["Store", "Group", "SeasonKey", "RowNo"], kind="mergesort")
    grp = m.groupby(["Store", "Group"], as_index=False)

    g = grp.agg(**{"SOH": ("SOH", "sum"), "Sold": ("Sold", "sum"),
                   "InTransit": ("InTransit", "sum"),
                   "Members": ("Option", list), "Seasons": ("Seas", list),
                   "Cat": ("Cat", "first"), "Col": ("Col", "first"),
                   "Country": ("Country", "first")})
    # Cap: among the options this store actually carries, the newest season
    # holding a cap wins - the macro scans its members in reverse and stops at
    # the first hit.
    caps = (m.dropna(subset=["Cap"])
              .groupby(["Store", "Group"], as_index=False)["Cap"].last())
    g = g.merge(caps, on=["Store", "Group"], how="left", suffixes=("", "_y"))
    if "Cap_y" in g.columns:
        g["Cap"] = g["Cap_y"]
        g = g.drop(columns=["Cap_y"])
    g["Cap Source"] = np.where(g["Cap"].notna(), "Store grid", "Default grid")
    dflt = default_targets or DEFAULT_TARGET_STOCK
    g["Cap"] = g["Cap"].fillna(
        g["Country"].map(dflt)).fillna(FALLBACK_TARGET_STOCK)

    g = g[g["Sold"] > 0].copy()                      # scope gate
    g["Need"] = (g["Cap"] - g["SOH"] - g["InTransit"]).clip(lower=0)

    # Pack mode rounds the group need to whole packs of the group's own pack
    # size, using that country's threshold.
    if mode == MODE_PACK:
        psz = []
        for mem in g["Members"]:
            sz = 0
            for o in reversed(mem):
                if o in (pack_size_map or {}):
                    sz = int(pack_size_map[o])
                    break
            psz.append(sz)
        g["Pack Size"] = psz
        thr = pack_thresholds or DEFAULT_PACK_THRESHOLD_PCT
        t = g["Country"].map(thr).fillna(FALLBACK_THRESHOLD_PCT) / 100.0
        need = g["Need"].to_numpy(float)
        size = np.maximum(g["Pack Size"].to_numpy(float), 0)
        with np.errstate(divide="ignore", invalid="ignore"):
            full = np.where(size > 0, np.floor(need / np.where(size > 0, size, 1)), 0)
            rem = need - full * size
            bump = np.where((size > 0) & (rem / np.where(size > 0, size, 1) >= t), 1, 0)
        g["Need"] = np.where(size > 0, (full + bump) * size, need)
        g = g[g["Pack Size"] > 0]
    else:
        g["Pack Size"] = 1

    return g[g["Need"] > 0].copy()


def allocate_basics(groups, wms_ag, wh_transit, mode=DEFAULT_MODE,
                    country_priority=None, wh_names=None,
                    pack_thresholds=None, pack_size_map=None):
    """
    Fill each group from its country's warehouse chain.

    Groups competing for the same category+colour are served in order of
    their own sales, biggest first. Within a group, members are tried oldest
    season first.

    Before drawing fresh stock from the second or later warehouse in a chain,
    any stock ALREADY IN TRANSIT to it from the previous warehouse is used
    up - stock already moving is committed before stock that is not.
    """
    cprio = country_priority or COUNTRY_PRIORITY
    names = wh_names or GRID_WH
    form = "P" if mode == MODE_PACK else "L"

    keys = list(zip(wms_ag["Option"].to_numpy(), wms_ag["WH"].to_numpy(),
                    wms_ag["Mode"].to_numpy()))
    # The pool is the warehouse's OWN stock only. Stock already travelling
    # between warehouses is handled separately by netting below; counting it
    # in the pool as well would let the same units be both shipped and netted.
    pool = dict(zip(keys, wms_ag["Pool Own"].to_numpy().astype(float)))
    item_key = dict(zip(keys, wms_ag["Item Key"].to_numpy()))
    # Each option's own pack ratio at each warehouse, so a leg can report the
    # packs behind its units rather than assuming one size fits all.
    ratios = dict(zip(keys, wms_ag["Pack Ratio"].to_numpy().astype(int)))
    # (fromWH, toWH, option) -> qty, matched case-insensitively and consumed
    # as it is used.
    netting = {}
    for (a, b, o), q in dict(wh_transit).items():
        k = (str(a).strip().upper(), str(b).strip().upper(), str(o).strip().upper())
        netting[k] = netting.get(k, 0.0) + float(q)

    # itertuples renames any column whose name contains a space, so the pack
    # size must be reached by a valid identifier or it silently reads as 1 -
    # which would ship unit by unit instead of in whole packs.
    g = groups.rename(columns={"Pack Size": "PackSize"}).sort_values(
        ["Group", "Sold", "Store"], ascending=[True, False, True],
        kind="mergesort")
    legs, audit = [], []

    for row in g.itertuples(index=False):
        chain = cprio.get(row.Country) or []
        need = float(row.Need)
        rank = 0
        if not chain:
            audit.append({**_basics_audit(row), "Qty": 0, "WH": "", "WH Code": "",
                          "Option Used": "", "Remaining": need,
                          "Status": "No eligible warehouse"})
            continue

        members = list(row.Members)                  # already oldest season first
        psize = float(getattr(row, "PackSize", 1) or 1)

        if form == "L":
            # Loose: one unit at a time across sizes, so the store gets a
            # spread rather than one size fully stocked and the rest empty.
            active = list(members)
            taken = {}
            while need > 0 and active:
                moved = False
                for opt in list(active):
                    if need <= 0:
                        break
                    got = False
                    for wh in chain:
                        k = (opt, wh, "L")
                        if pool.get(k, 0) >= 1:
                            pool[k] -= 1
                            taken[(opt, wh)] = taken.get((opt, wh), 0) + 1
                            need -= 1
                            moved = got = True
                            break
                    if not got:
                        active.remove(opt)
                if not moved:
                    break
            for (opt, wh), q in taken.items():
                legs.append(_basics_leg(row, opt, wh, q, "Loose",
                                        item_key.get((opt, wh, "L"), ""), names))
                audit.append({**_basics_audit(row), "Qty": q, "WH": names.get(wh, wh),
                              "WH Code": wh, "Option Used": opt, "Remaining": need,
                              "Status": "Fulfilled" if need <= 0 else "Partial"})
        else:
            # Pack: strict waterfall - the oldest member is exhausted across
            # the whole chain before the next is touched.
            for opt in members:
                if need <= 0:
                    break
                for ci, wh in enumerate(chain):
                    if need <= 0:
                        break
                    # in-transit netting from the previous warehouse
                    # Before drawing fresh stock from a backup warehouse, use
                    # what that backup is ALREADY SENDING to the warehouse
                    # before it in the chain. The key is (this WH -> previous
                    # WH): e.g. for Qatar [QAT, JAFZA], stock moving
                    # JAFZA -> QAT. That stock is already on its way to serve
                    # this market, so it is counted against the need rather
                    # than committing more.
                    if ci > 0:
                        nk = (str(wh).upper(), str(chain[ci - 1]).upper(),
                              str(opt).upper())
                        avail = netting.get(nk, 0.0)
                        take = min(need, avail)
                        if take > 0:
                            netting[nk] = avail - take
                            need -= take
                            audit.append({**_basics_audit(row), "Qty": take,
                                          "WH": f"{names.get(wh, wh)}"
                                                f" -> {names.get(chain[ci-1], chain[ci-1])}"
                                                f" (in-transit, netted)",
                                          "WH Code": "", "Option Used": opt,
                                          "Remaining": need, "Status": "Netted"})
                    if need <= 0:
                        break
                    k = (opt, wh, "P")
                    avail = pool.get(k, 0.0)
                    if psize > 0:
                        ship = min(math.floor(need / psize) * psize,
                                   math.floor(avail / psize) * psize)
                    else:
                        ship = min(need, avail)
                    if ship > 0:
                        pool[k] = avail - ship
                        need -= ship
                        legs.append(_basics_leg(
                            row, opt, wh, ship, "Pack", item_key.get(k, ""), names,
                            ratio=psize or ratios.get(k)))
                        audit.append({**_basics_audit(row), "Qty": ship,
                                      "WH": names.get(wh, wh), "WH Code": wh,
                                      "Option Used": opt, "Remaining": need,
                                      "Status": "Fulfilled" if need <= 0 else "Partial"})
                    # A remainder above the threshold pulls one more whole pack.
                    if psize > 0 and 0 < need < psize:
                        thr = (pack_thresholds or DEFAULT_PACK_THRESHOLD_PCT)
                        t = thr.get(row.Country, FALLBACK_THRESHOLD_PCT) / 100.0
                        if need / psize >= t and pool.get(k, 0.0) >= psize:
                            pool[k] -= psize
                            legs.append(_basics_leg(
                                row, opt, wh, psize, "Pack (rounded up)",
                                item_key.get(k, ""), names,
                                ratio=psize or ratios.get(k)))
                            audit.append({**_basics_audit(row), "Qty": psize,
                                          "WH": names.get(wh, wh), "WH Code": wh,
                                          "Option Used": opt, "Remaining": 0,
                                          "Status": "Fulfilled"})
                            need = 0

        if need > 0:
            audit.append({**_basics_audit(row), "Qty": 0, "WH": "", "WH Code": "",
                          "Option Used": members[0] if members else "",
                          "Remaining": need, "Status": "Unfulfilled"})

    return legs, audit


def _basics_leg(row, opt, wh, qty, kind, item_key, names, ratio=0):
    """
    One shipment leg. `ratio` is the pack size actually used at that warehouse,
    so the plan can report packs as well as units. A loose leg ships eaches and
    has no pack, so its ratio is 0 and its pack count is 0.
    """
    r = int(ratio or 0)
    return {"Budget Category": row.Cat, "Item Colour": row.Col, "Option": opt,
            "Item Key": item_key, "From Code": wh, "From Name": names.get(wh, wh),
            "Store": row.Store, "Country": row.Country,
            "Qty": float(qty), "Refill Type": kind,
            "Pack Ratio Used": r,
            "Packs": int(qty // r) if r > 0 else 0}


def _basics_audit(row):
    d = row._asdict()
    # A namedtuple renames fields containing spaces, so "Cap Source" arrives
    # under a positional name. Fall back to a scan rather than guess the index.
    src = d.get("Cap Source") or next(
        (v for k, v in d.items() if isinstance(v, str)
         and v in ("Store grid", "Default grid")), "")
    return {"Budget Category": row.Cat, "Item Colour": row.Col, "Store": row.Store,
            "Country": row.Country, "Cap": row.Cap, "Cap Source": src,
            "Sold Qty": row.Sold, "Current Stock": row.SOH, "In-Transit": row.InTransit,
            "Refill Required": row.Need, "Members": " | ".join(row.Members),
            "Seasons": " | ".join(str(s) for s in row.Seasons)}


def _basics_standard_columns(detail):
    """
    Give the Basics audit the standard column names every results table
    reads - Option, Rounded Need, Allocated Qty, Fulfilment Status, Target
    Source, SOH - alongside its own. Without these, each summary table has to
    know about Basics separately, and every one that does not breaks.

    Basics writes one row per shipment LEG and repeats the group's need on
    each. Rounded Need therefore carries the need on the first leg of each
    group only, so any table that sums it counts the demand once.
    """
    if detail is None or not len(detail):
        cols = ["Option", "Rounded Need", "Allocated Qty", "Fulfilment Status",
                "Target Source", "SOH", "Country", "Store"]
        return pd.DataFrame(columns=cols)
    d = detail.copy()
    d["Option"] = d.get("Option Used", "")
    d["Allocated Qty"] = pd.to_numeric(d.get("Qty", 0), errors="coerce").fillna(0)
    d["Fulfilment Status"] = d.get("Status", "")
    d["Target Source"] = d.get("Cap Source", "")
    d["SOH"] = pd.to_numeric(d.get("Current Stock", 0), errors="coerce").fillna(0)
    need = pd.to_numeric(d.get("Refill Required", 0), errors="coerce").fillna(0)
    first_leg = ~d.duplicated(["Store", "Budget Category", "Item Colour"], keep="first")
    d["Rounded Need"] = need.where(first_leg, 0)
    return d


def _basics_plan(legs, country_map, store_names, wh_names, mode):
    """Oracle-ready plan for a Basics run, one row per From/To/option."""
    cols = ["FROM LOCATION", "TO LOCATION", "ITEM", "QUANTITY", "PACKS",
            "BUDGET CATEGORY", "STORE NAME", "ITEM KEY"]
    if not legs:
        return pd.DataFrame(columns=cols)
    df = pd.DataFrame(legs)
    df = (df.groupby(["From Code", "Store", "Option", "Item Key",
                      "Budget Category", "Country", "Refill Type"],
                     as_index=False)
            .agg(**{"Qty": ("Qty", "sum"), "Packs": ("Packs", "sum")}))
    out = pd.DataFrame({
        "FROM LOCATION": df["From Code"].to_numpy(),
        "TO LOCATION": df["Store"].to_numpy(),
        "ITEM": df["Option"].to_numpy(),
        "QUANTITY": df["Qty"].to_numpy().astype(int),
        "PACKS": df["Packs"].to_numpy().astype(int),
        "BUDGET CATEGORY": df["Budget Category"].to_numpy(),
        "STORE NAME": df["Store"].map(
            store_names.set_index("Store")["Store Name"]).fillna("").to_numpy(),
        "ITEM KEY": df["Item Key"].to_numpy(),
    })
    out["_ctry"] = df["Country"].to_numpy()
    out, _ = consolidate_regional(out.drop(columns=["_ctry"]),
                                  df["Country"].to_numpy(), wh_names)
    return out[cols]


def _basics_wh_summary(final, wms_ag, wh_names):
    shipped = (final.groupby("FROM LOCATION")["QUANTITY"].sum()
               if len(final) else pd.Series(dtype=float))
    w = wms_ag.groupby("WH", as_index=False).agg(
        Opening=("Opening", "sum"), **{"Working Pool": ("Working Pool", "sum")})
    w["WH Name"] = w["WH"].map(wh_names or GRID_WH)
    w["Shipped"] = w["WH"].map(shipped).fillna(0).astype(int)
    w["Unused Pool"] = w["Working Pool"] - w["Shipped"]
    w["Pool Utilisation %"] = (w["Shipped"] /
                               w["Working Pool"].replace(0, np.nan) * 100).round(1)
    return w[["WH", "WH Name", "Opening", "Working Pool", "Shipped",
              "Unused Pool", "Pool Utilisation %"]]


def build_connection_universe(depth, soh_ag, in_transit, sales, country_map,
                              pack_thresholds, pack_size_map=None,
                              mode=DEFAULT_MODE):
    """
    A CONNECTION is a first placement: the DEPTH file says this store should
    carry the option, but the store has no stock, nothing on its way, and has
    never sold it. Everything else is a replenishment and is excluded here.

    Demand is the DEPTH target itself - there is no rate of sale to adjust by,
    because the store has never traded the option.
    """
    # `depth` arrives from prepare() already normalised to Option / Store /
    # Target, so it is used as-is rather than re-read from the raw columns.
    u = depth.dropna(subset=["Target"]).copy()
    u = u[u["Target"] > 0]

    u = u.merge(country_map, on="Store", how="left")
    u["Country"] = u["Country"].fillna("UNKNOWN")

    u = (u.merge(soh_ag, on=["Option", "Store"], how="left")
           .merge(in_transit, on=["Option", "Store"], how="left")
           .merge(sales.rename(columns={"Qty": "Sold Qty"}),
                  on=["Option", "Store"], how="left"))
    for c in ("SOH", "InTransit", "Sold Qty", "InTransit RMS", "InTransit SOH"):
        if c not in u.columns:
            u[c] = 0.0
        u[c] = pd.to_numeric(u[c], errors="coerce").fillna(0)

    # The trigger: no stock, nothing inbound, nothing ever sold. Each tested
    # separately rather than as a sum, so a negative stock record cannot
    # cancel out real sales and make a trading line look like a connection.
    n_candidates = len(u)
    u = u[(u["SOH"] <= 0) & (u["InTransit"] <= 0) & (u["Sold Qty"] <= 0)].copy()

    # NO pack rounding. The DEPTH target is used exactly as written - it is
    # already set in multiples of the pack. Pack size comes only from the WMS
    # Pack Ratio for that option, and is used to size each round robin issue.
    u["Pack Threshold %"] = np.nan
    u["Pack Size Used"] = (u["Option"].map(pack_size_map or {}).fillna(1).astype(int)
                           if mode == MODE_PACK else 1)
    u["Base Target"] = u["Target"]
    u["Target Source"] = "DEPTH file"
    u["Target Stock Basis"] = CONN_BASIS
    u["Rounded Need"] = u["Target"].round().astype(np.int64)
    u["Total Pipeline"] = 0
    if "Alloc Rank" not in u.columns:
        u["Alloc Rank"] = np.nan
    return u, n_candidates


def allocate_connection(u, wms_ag, method=DEFAULT_CONN_METHOD, mode=DEFAULT_MODE,
                        country_priority=None, wh_names=None):
    """
    Share the available stock across the stores waiting for a first placement.

    Store order comes from the Allocation Rank column in the DEPTH file, lowest
    number served first. Where that column is absent, or a row has no rank, the
    store's own overall trading volume is used instead so the run is still
    deterministic.

    ROUND ROBIN issues ONE PACK per store per pass - the pack being the option's
    Pack Ratio from the WMS extract - and repeats against whatever is left in
    the pool until every target is met or the stock is gone. UPFRONT allocates
    each store's whole DEPTH target in turn.
    """
    form_code = "P" if mode == MODE_PACK else "L"
    form_name = "Pack" if mode == MODE_PACK else "Loose"
    cprio = country_priority or COUNTRY_PRIORITY
    names = wh_names or GRID_WH

    keys = list(zip(wms_ag["Option"].to_numpy(), wms_ag["WH"].to_numpy(),
                    wms_ag["Mode"].to_numpy()))
    pool_own = dict(zip(keys, wms_ag["Pool Own"].to_numpy().astype(int)))
    # A first placement may draw on stock already inbound to the warehouse:
    # the store holds none of the option, so there is nothing to net against.
    pool_inb = dict(zip(keys, wms_ag["Pool Inbound"].to_numpy().astype(int)))
    inb_from = dict(zip(keys, wms_ag["Inbound From"].to_numpy()))
    item_key = dict(zip(keys, wms_ag["Item Key"].to_numpy()))
    ratios = dict(zip(keys, wms_ag["Pack Ratio"].to_numpy().astype(int)))

    # Lowest Allocation Rank first. Unranked rows sort after every ranked one,
    # ordered by trading volume, so a partially ranked file still behaves.
    if "Alloc Rank" not in u.columns:
        u["Alloc Rank"] = np.nan
    u["_rank"] = pd.to_numeric(u["Alloc Rank"], errors="coerce")
    u["_unranked"] = u["_rank"].isna().astype(int)
    u["_rank"] = u["_rank"].fillna(np.inf)
    u["_vol"] = -pd.to_numeric(u.get("Store Volume", 0), errors="coerce").fillna(0)
    u = u.sort_values(["Option", "_unranked", "_rank", "_vol", "Store"],
                      kind="mergesort").copy()
    u["Store Rank"] = u.groupby("Option").cumcount() + 1
    rank_src = np.where(u["_unranked"].to_numpy() == 1,
                        "store volume (no rank in DEPTH)", "DEPTH Allocation Rank")
    u = u.drop(columns=["_rank", "_unranked", "_vol"])

    options = u["Option"].to_numpy()
    countries = u["Country"].to_numpy()
    needs = u["Rounded Need"].to_numpy().astype(np.int64)
    n = len(u)

    # Issue size per line: one pack at a time for round robin, the whole
    # requirement for upfront. A loose run has no pack, so the issue size is
    # the full need either way.
    packsz = np.ones(n, dtype=np.int64)
    if form_code == "P":
        for i in range(n):
            for wh in (cprio.get(countries[i]) or []):
                rr = ratios.get((options[i], wh, "P"))
                if rr:
                    packsz[i] = max(1, int(rr))
                    break
    # A pack run can only ship whole packs. DEPTH targets are set in multiples
    # of the pack, but where one is not (0.5% of rows in the current file, all
    # pack-ratio-10 items), the target is taken DOWN to the nearest whole pack
    # rather than issuing a quantity the warehouse cannot pick.
    n_part = 0
    if form_code == "P":
        whole = (needs // packsz) * packsz
        n_part = int((whole != needs).sum())
        needs = whole
    unit = packsz.copy() if method == CONN_ROUND_ROBIN else needs.copy()
    unit = np.maximum(unit, 1)

    alloc = np.zeros(n, dtype=np.int64)
    from_own = np.zeros(n, dtype=np.int64)
    from_inb = np.zeros(n, dtype=np.int64)
    npacks = np.zeros(n, dtype=np.int64)
    pratio = np.zeros(n, dtype=np.int64)
    rounds = np.zeros(n, dtype=np.int64)
    source = np.empty(n, dtype=object); source[:] = ""
    bkey = np.empty(n, dtype=object); bkey[:] = ""
    status = np.empty(n, dtype=object); status[:] = ""
    remark = np.empty(n, dtype=object); remark[:] = ""
    src_rank = np.zeros(n, dtype=np.int64)

    def draw(i, qty):
        """Take qty for row i from the first warehouse in its chain that can
        cover it. Returns the warehouse code, or None."""
        chain = cprio.get(countries[i])
        if not chain or qty <= 0:
            return None
        for rank, wh in enumerate(chain, start=1):
            key = (options[i], wh, form_code)
            own = pool_own.get(key, 0)
            inb = pool_inb.get(key, 0)
            if own + inb < qty:
                continue
            take_own = min(own, qty)
            take_inb = qty - take_own
            if take_own:
                pool_own[key] = own - take_own
            if take_inb:
                pool_inb[key] = inb - take_inb
            alloc[i] += qty
            from_own[i] += take_own
            from_inb[i] += take_inb
            if not source[i]:
                source[i] = wh
                bkey[i] = item_key.get(key, "")
                src_rank[i] = rank
                if form_code == "P":
                    pratio[i] = max(1, int(ratios.get(key, FALLBACK_PACK_SIZE)))
            return wh
        return None

    order = np.arange(n)
    if method == CONN_ROUND_ROBIN:
        # Pass after pass, one issue per line, until nothing more can be placed.
        max_rounds = int(np.ceil(needs.max() / unit.min())) + 1 if n else 0
        for rnd in range(1, max_rounds + 1):
            moved = False
            for i in order:
                short = needs[i] - alloc[i]
                # Whole packs only - stop rather than overshoot the DEPTH target.
                if short < unit[i]:
                    continue
                take = int(unit[i])
                if draw(i, take) is not None:
                    rounds[i] = rnd
                    moved = True
            if not moved:
                break
    else:
        for i in order:
            if draw(i, int(needs[i])) is not None:
                rounds[i] = 1

    for i in range(n):
        chain = cprio.get(countries[i])
        if not chain:
            status[i] = "No eligible warehouse"; continue
        if alloc[i] <= 0:
            status[i] = "Unfilled - no eligible warehouse had stock"
            remark[i] = (f"Connection not made. No {form_name.lower()} stock at any "
                         f"eligible warehouse: "
                         + " > ".join(names.get(w, w) for w in chain))
            continue
        ratio = pratio[i] if pratio[i] else 1
        npacks[i] = alloc[i] // ratio if form_code == "P" else 0
        whn = names.get(source[i], source[i])
        tag = f"P{src_rank[i]}"
        qdesc = (f"{npacks[i]} pack(s) of {ratio} ({alloc[i]} units)"
                 if form_code == "P" else f"{alloc[i]} loose units")
        if alloc[i] >= needs[i]:
            status[i] = f"Connected {tag} - {form_name.lower()}"
            fill = "full DEPTH target"
        else:
            status[i] = f"Part connected {tag} - {form_name.lower()}"
            fill = f"{alloc[i]} of {needs[i]} units - stock ran out"
        how = (f"round robin, {rounds[i]} pass(es)" if method == CONN_ROUND_ROBIN
               else "upfront allocation")
        remark[i] = (f"{tag}: first placement into {whn}-served store, {qdesc} "
                     f"({fill}) via {how}. Priority {u['Store Rank'].to_numpy()[i]} "
                     f"for this option, from {rank_src[i]}.")

    u["Allocated Qty"] = alloc
    u["Qty from Own Stock"] = from_own
    u["Qty from In-Transit"] = from_inb
    u["Refill Form"] = np.where(alloc > 0, form_name, "")
    u["Item Key"] = bkey
    u["Pack Ratio Used"] = pratio
    u["Packs Shipped"] = npacks
    u["Connection Rounds"] = rounds
    u["Priority Source"] = rank_src
    u.attrs["n_part_pack"] = n_part
    u["Source WH Code"] = source
    u["Source WH"] = pd.Series(source, index=u.index).map(names).fillna("")
    u["Fulfilment Status"] = status
    u["Source Remark"] = remark
    return u, pool_own, pool_inb


def consolidate_regional(final, countries, wh_names=None):
    """
    Roll Saudi and Qatar store lines sourced from JAFZA or DIP into one bulk
    line per option, addressed to that market's own warehouse.

    Quantities are only re-addressed, never changed: the total shipped from
    each source warehouse is identical before and after, so warehouse pools and
    every summary figure stay correct.
    """
    names = wh_names or GRID_WH
    f = final.copy()
    f["_ctry"] = countries

    roll = (f["_ctry"].isin(CONSOLIDATE_TO)
            & f["FROM LOCATION"].isin(CONSOLIDATE_FROM))
    # A warehouse can never ship to itself.
    roll &= f["FROM LOCATION"] != f["_ctry"].map(CONSOLIDATE_TO)
    if not roll.any():
        return final, 0

    direct = f[~roll].drop(columns=["_ctry"])
    grp = f[roll].copy()
    grp["TO LOCATION"] = grp["_ctry"].map(CONSOLIDATE_TO)
    agg = {"QUANTITY": ("QUANTITY", "sum"),
           "BUDGET CATEGORY": ("BUDGET CATEGORY", "first"),
           "ITEM KEY": ("ITEM KEY", "first")}
    if "PACKS" in grp.columns:
        agg["PACKS"] = ("PACKS", "sum")
    bulk = (grp.groupby(["FROM LOCATION", "TO LOCATION", "ITEM"], as_index=False)
               .agg(**agg))
    bulk["STORE NAME"] = (bulk["TO LOCATION"].map(names).fillna("")
                          + " (regional consolidation)")
    bulk = bulk[list(final.columns)]

    out = (pd.concat([direct, bulk], ignore_index=True)
             .sort_values(["ITEM", "TO LOCATION"]).reset_index(drop=True))
    return out, int(roll.sum())


def run_engine(frames, active_wh, pack_thresholds=None, default_targets=None,
               reserve_map=None, mode=DEFAULT_MODE, country_priority=None,
               wh_names=None, user_email=None, ros_adjust=ROS_ADJUST_ON,
               min_ros=DEFAULT_MIN_ROS, cover_bands=None,
               ros_min_days=DEFAULT_ROS_MIN_DAYS, ros_max_days=DEFAULT_ROS_MAX_DAYS,
               run_type=DEFAULT_RUN_TYPE, conn_method=DEFAULT_CONN_METHOD,
               allowed=None, consolidate=CONSOLIDATE_ON, sale_days=None,
               progress_cb=None, width_method=DEFAULT_CONN_METHOD):
    """Returns (plan, audit detail, warehouse summary, warnings, n_defaulted,
    seconds, width summary). The width summary is None except on a Width run."""
    def report(f, label):
        if progress_cb:
            progress_cb(f, label)

    if run_type == RUN_WIDTH and "OPLAN" not in frames:
        raise ValueError(
            "Width Replenishment needs the Option Plan: a sheet in the DEPTH workbook "
            "(usually 'Option Plan Target') with the columns Budget Category, Store "
            "Code and Option Plan. It was not found in the uploaded files.")

    t0 = time.time()
    width_summary = None
    report(0.10, "Normalising extracts and mapping stores to countries")
    (sales, depth, soh_ag, in_transit, wms_ag, cmap, store_names, budget_cat,
     pack_size_map, ros_tbl, scope_basis, wh_transit_map, warns) = prepare(
         frames, active_wh, reserve_map, wh_names, allowed, sale_days)

    # Fashion and Basics ship only what is on the shelf; stock in transit
    # between warehouses is netted, never shipped. The reported pool must say
    # the same, or utilisation is measured against stock that cannot move.
    if run_type in (RUN_REPLENISHMENT, RUN_BASICS, RUN_WIDTH):
        wms_ag["Working Pool"] = wms_ag["Pool Own"]

    if run_type == RUN_BASICS:
        report(0.35, "Grouping stock by category and colour")
        # Not pre-filtered by store: build_basics_groups applies master store
        # control itself, AFTER reading every option's attributes. Filtering
        # here would drop the rows for options no store has held yet.
        soh_raw = frames["SOH"]
        members, n_unres, opt_attrs = build_basics_groups(
            soh_raw, depth, cmap, default_targets, allowed)
        if n_unres:
            warns.append(
                f"{n_unres:,} SOH row(s) have no Budget Category and cannot be grouped "
                f"into a colour. They take no part in a Basics run.")
        report(0.55, "Sizing each colour group against its Max Cap")
        g = basics_need(members, depth, in_transit, default_targets,
                        pack_size_map, pack_thresholds, mode, opt_attrs)
        warns.append(
            f"Basics Repeat: {len(g):,} store x category x colour group(s) need stock. "
            f"Demand is the group's Max Cap less everything it already holds; rate of "
            f"sale and cover bands do not apply.")
        report(0.70, "Filling groups, oldest season first")
        legs, basics_audit = allocate_basics(
            g, wms_ag, wh_transit_map, mode, country_priority, wh_names,
            pack_thresholds, pack_size_map)
        detail = pd.DataFrame(basics_audit)

        # ---- options moving in RMS that the SOH has no row for ------------
        # Listed for visibility, exactly as the Excel macro does. They have no
        # Budget Category or colour, so they cannot join a colour group, have
        # no Max Cap and are never allocated - the listing changes nothing
        # about what ships. In-transit uses the platform's rule, the larger of
        # RMS Open Order Qty and SOH Pack InTransit Qty; with no SOH row the
        # SOH figure is zero, so the RMS total is what shows.
        rms_raw = frames.get("RMS")
        if rms_raw is not None and len(rms_raw):
            _in_soh = set(_S(frames["SOH"]["Option"]).str.upper())
            _r = rms_raw.assign(
                _o=_S(rms_raw["Option"]),
                _t=_S(rms_raw["To Loc Key"]),
                _ty=_S(rms_raw["To Loc Type"]).str.upper(),
                _q=pd.to_numeric(rms_raw["Open Order Qty"], errors="coerce").fillna(0))
            _r = _r[~_r["_o"].str.upper().isin(_in_soh) & (_r["_q"] > 0)]
            if len(_r):
                _m = (_r.groupby("_o")
                        .agg(q=("_q", "sum"), n_store=("_t", lambda x: x[_r.loc[x.index, "_ty"] == "S"].nunique()),
                             n_wh=("_t", lambda x: x[_r.loc[x.index, "_ty"] == "W"].nunique()))
                        .reset_index())
                _rows = []
                for o, q, ns, nw in zip(_m["_o"], _m["q"], _m["n_store"], _m["n_wh"]):
                    where = " + ".join(x for x in (
                        f"{ns} store(s)" if ns else "", f"{nw} warehouse(s)" if nw else "") if x)
                    _rows.append({
                        "Budget Category": "", "Item Colour": "",
                        "Store": f"RMS transit to {where}", "Country": "Not in SOH",
                        "Cap": 0, "Cap Source": "", "Sold Qty": 0, "Current Stock": 0,
                        "In-Transit": float(q), "Refill Required": 0,
                        "Members": o, "Seasons": "", "Qty": 0, "WH": "", "WH Code": "",
                        "Option Used": o, "Remaining": 0,
                        "Status": "Missing from SOH - In RMS transit only"})
                detail = pd.concat([detail, pd.DataFrame(_rows)], ignore_index=True)
                warns.append(
                    f"{len(_rows):,} option(s) have open orders in RMS "
                    f"({int(_m['q'].sum()):,} units) but no row in the SOH extract. They are "
                    f"listed in the audit trail as 'Missing from SOH - In RMS transit only' "
                    f"and are not replenished. Usually these are options outside the range "
                    f"the SOH was run for.")

        detail = _basics_standard_columns(detail)
        final = _basics_plan(legs, cmap, store_names, wh_names, mode)
        n_defaulted = int((g["Cap Source"] == "Default grid").sum())
        wh_summary = _basics_wh_summary(final, wms_ag, wh_names)
        detail.insert(0, "Run At", time.strftime("%Y-%m-%d %H:%M:%S"))
        detail.insert(0, "User", user_email or "unknown")
        report(1.0, "Complete")
        return final, detail, wh_summary, warns, n_defaulted, time.time() - t0, None

    if run_type == RUN_CONNECTION:
        report(0.35, "Finding stores that have never traded their DEPTH options")
        u, n_cand = build_connection_universe(
            depth, soh_ag, in_transit, sales, cmap, pack_thresholds,
            pack_size_map, mode)
        # Store size decides who is served first when stock is short. Total
        # lifetime volume across every option is the only ranking available -
        # none of these stores has sold the option in question.
        vol = (sales.groupby("Store", as_index=False)["Qty"].sum()
               .rename(columns={"Qty": "Store Volume"}))
        u = u.merge(vol, on="Store", how="left")
        u["Store Volume"] = u["Store Volume"].fillna(0)
        n_defaulted = n_slow = 0
        warns.append(
            f"Connection run: {len(u):,} of {n_cand:,} option x store combinations in "
            f"the DEPTH file have no stock, nothing inbound and no sales history, so "
            f"they qualify as a first placement.")
        report(0.60, f"Connecting {u['Option'].nunique():,} options - "
                     f"{conn_method.split(' -')[0].lower()}")
        detail, pool_own, pool_inb = allocate_connection(
            u, wms_ag, conn_method, mode, country_priority, wh_names)
        n_part = int(detail.attrs.get("n_part_pack", 0))
        if n_part:
            warns.append(
                f"{n_part:,} connection line(s) had a DEPTH target that is not a whole "
                f"multiple of the option's pack ratio. These were taken down to the "
                f"nearest whole pack, since a part pack cannot be picked.")
        n_out = n_stop = n_neg = 0
    else:
        report(0.35, "Calculating pipeline, failsafes and pack rounding")
        u, n_defaulted, n_slow = build_universe(sales, depth, soh_ag, in_transit,
                                            cmap, pack_thresholds, default_targets,
                                            pack_size_map, mode, ros_adjust,
                                            ros_tbl, min_ros, cover_bands,
                                            ros_min_days, ros_max_days)
        n_out = int(u["Target Stock Basis"].str.startswith("Not adjusted - outside").sum()) \
            if "Target Stock Basis" in u.columns else 0
        if n_out:
            warns.append(
                f"{n_out:,} option x store line(s) fall outside the {ros_min_days:g}-"
                f"{ros_max_days:g} day rate-of-sale window and kept their target "
                f"unadjusted - too new to judge, or too old for a lifetime average.")
        n_stop = int(u["Cover Band"].eq("Do not replenish").sum()) \
            if "Cover Band" in u.columns else 0
        if n_stop:
            warns.append(
                f"{n_stop:,} option x store line(s) were held back entirely - their cover "
                f"is at or above the country's stop threshold.")

        n_neg = int((u["SOH"] < 0).sum()) if "SOH" in u.columns else 0
        if n_neg:
            n_neg_it = int(((u["SOH"] < 0) & (u["InTransit"] > 0)).sum())
            warns.append(
                f"{n_neg:,} option x store line(s) show NEGATIVE stock on hand. "
                f"{n_neg_it:,} have stock in transit, so the negative was kept and the "
                f"incoming units cover it first; the other {n_neg - n_neg_it:,} have "
                f"nothing in transit and were read as 0. Worth raising the records "
                f"with whoever owns inventory accuracy.")
        if n_slow:
            warns.append(
                f"{n_slow:,} option x store line(s) were excluded for selling below the "
                f"minimum rate of sale ({min_ros:g}/day).")

        report(0.60, f"Allocating across warehouses - {u['Option'].nunique():,} options")
        detail, pool_own, pool_inb = allocate(u, wms_ag, mode, country_priority,
                                              wh_names, wh_transit_map)

    # Descriptive lookups for the output and audit trail
    detail = (detail.merge(store_names, on="Store", how="left")
                    .merge(budget_cat, on="Option", how="left"))
    detail["Store Name"] = detail["Store Name"].fillna("")
    detail["Budget Category"] = detail["Budget Category"].fillna("")

    # ---- Width: new options on the stock the depth refill left behind ------
    if run_type == RUN_WIDTH:
        detail.insert(0, "Refill Type", REFILL_DEPTH)
        if mode != MODE_PACK:
            warns.append(
                "Width replenishment ships whole packs only, so it was skipped on this "
                "Loose run - only the Fashion depth refill was planned. Switch the "
                "refill form to Pack to add new options.")
        else:
            report(0.75, "Width: counting healthy options against the Option Plan")
            soh_raw = frames["SOH"]
            opt_cat = width_option_categories(soh_raw, budget_cat)
            shipped = (detail.groupby(["Option", "Store"], as_index=False)["Allocated Qty"]
                       .sum().rename(columns={"Allocated Qty": "Shipped"}))
            # "Ever sold" = any sales in the SALE file or the SOH lifetime figure.
            sold = {(o, s) for o, s, q in zip(sales["Option"], sales["Store"], sales["Qty"])
                    if q > 0}
            if "NetSalesQty" in soh_raw.columns:
                _sr = soh_raw[_S(soh_raw["Store code"]) != ""]
                _q = pd.to_numeric(_sr["NetSalesQty"], errors="coerce").fillna(0)
                _sr = _sr[_q > 0]
                sold |= set(zip(_S(_sr["Option"].astype(str)), _S(_sr["Store code"])))
            cat_sales = {}
            for o, s, q in zip(sales["Option"], sales["Store"], sales["Qty"]):
                c = opt_cat.get(o)
                if c is not None and q > 0:
                    k = (c.upper(), s)
                    cat_sales[k] = cat_sales.get(k, 0.0) + float(q)
            item_keys = dict(zip(zip(wms_ag["Option"], wms_ag["WH"], wms_ag["Mode"]),
                                 wms_ag["Item Key"]))
            report(0.82, "Width: pushing new options into stores below plan")
            wrows, width_summary, wwarns = allocate_width(
                frames["OPLAN"], opt_cat, depth, soh_ag, in_transit, sold, shipped,
                cmap, store_names, cat_sales, default_targets, pack_thresholds,
                pack_size_map, pool_own, pool_inb, item_keys, width_method,
                country_priority, wh_names, allowed)
            warns.extend(wwarns)
            if len(wrows):
                detail = pd.concat([detail, wrows], ignore_index=True)
                for c in ("Allocated Qty", "Qty from Own Stock", "Qty Netted (in transit)",
                          "Packs Shipped", "Pack Ratio Used"):
                    if c in detail.columns:
                        detail[c] = pd.to_numeric(detail[c], errors="coerce").fillna(0).astype(np.int64)
                detail["Store Name"] = detail["Store Name"].fillna("")
                detail["Budget Category"] = detail["Budget Category"].fillna("")

    # These columns repeat a handful of values across 100k+ rows, so category
    # dtype cuts the audit trail's memory by roughly half.
    for c in ("Country", "Source WH", "Source WH Code", "Fulfilment Status",
              "Refill Form", "Target Source", "Budget Category"):
        if c in detail.columns:
            detail[c] = detail[c].astype("category")

    # Stamp who ran it - first column of the audit trail, so any line can be
    # traced back to the planner who generated it.
    # Surface the target and the rule that produced it near the front of the
    # audit trail - it is the first thing a planner checks on a surprising line.
    for col, pos in (("Target Stock Basis", 0), ("Target Stock", 0)):
        if col == "Target Stock" and "Target" in detail.columns:
            detail.insert(pos, "Target Stock", detail["Target"])
        elif col in detail.columns:
            detail.insert(pos, col, detail.pop(col))

    detail.insert(0, "User", user_email or "unknown")
    detail.insert(1, "Run At", time.strftime("%Y-%m-%d %H:%M:%S"))

    report(0.90, "Building Oracle transfer plan")
    hit = detail[detail["Allocated Qty"] > 0]
    if "Source Legs" in detail.columns:
        # Fashion: a partly supplied store can be served by two warehouses, so
        # each warehouse it drew from becomes its own plan line.
        # Columns are read by name, never by itertuples attribute: several
        # contain spaces, which itertuples silently renames to positions.
        recs, ctry = [], []
        for legs, store, opt, cat, sname, c in zip(
                hit["Source Legs"], hit["Store"], hit["Option"],
                hit["Budget Category"], hit["Store Name"], hit["Country"]):
            for wh, q, pk, ik in (legs or []):
                recs.append({"FROM LOCATION": wh, "TO LOCATION": store,
                             "ITEM": opt, "QUANTITY": int(q), "PACKS": int(pk),
                             "BUDGET CATEGORY": cat, "STORE NAME": sname,
                             "ITEM KEY": ik})
                ctry.append(c)
        final = pd.DataFrame(recs, columns=[
            "FROM LOCATION", "TO LOCATION", "ITEM", "QUANTITY", "PACKS",
            "BUDGET CATEGORY", "STORE NAME", "ITEM KEY"])
        plan_countries = np.array(ctry, dtype=object)
        detail = detail.drop(columns=["Source Legs"])
    else:
        final = pd.DataFrame({
            "FROM LOCATION": hit["Source WH Code"].to_numpy(),
            "TO LOCATION": hit["Store"].to_numpy(),
            "ITEM": hit["Option"].to_numpy(),
            "QUANTITY": hit["Allocated Qty"].to_numpy().astype(int),
            # Whole packs behind the quantity. Zero on a loose run, where
            # stock ships as individual units and there is no pack to count.
            "PACKS": hit["Packs Shipped"].to_numpy().astype(int),
            "BUDGET CATEGORY": hit["Budget Category"].to_numpy(),
            "STORE NAME": hit["Store Name"].to_numpy(),
            "ITEM KEY": hit["Item Key"].to_numpy(),
        })
        plan_countries = hit["Country"].to_numpy()

    n_rolled = 0
    if consolidate and len(final):
        final, n_rolled = consolidate_regional(final, plan_countries, wh_names)
        if n_rolled:
            warns.append(
                f"{n_rolled:,} store line(s) for Saudi Arabia and Qatar sourced from "
                f"JAFZA or DIP were rolled up to their regional warehouse in the "
                f"transfer plan. The audit trail still shows each store separately.")

    shipped = (final.groupby("FROM LOCATION")["QUANTITY"].sum()
               if len(final) else pd.Series(dtype=float))
    wh_summary = wms_ag.groupby("WH", as_index=False).agg(
        Opening=("Opening", "sum"),
        **{"Own Stock": ("Avail", "sum"),
           "Inbound In-Transit": ("Inbound", "sum"),
           "Working Pool": ("Working Pool", "sum"),
           "Reserve Held": ("Reserve Held", "sum"),
           "Reserve %": ("Reserve %", "first")})
    wh_summary["WH Name"] = wh_summary["WH"].map(wh_names or GRID_WH)
    wh_summary["Shipped"] = wh_summary["WH"].map(shipped).fillna(0).astype(int)
    wh_summary["Unused Pool"] = wh_summary["Working Pool"] - wh_summary["Shipped"]
    wh_summary["Pool Utilisation %"] = (
        wh_summary["Shipped"] / wh_summary["Working Pool"].replace(0, np.nan) * 100
    ).round(1)
    # From the plan, not the audit: a partly supplied line can draw from two
    # warehouses, and the audit's Source WH names only the first.
    shipped_own = shipped
    _net_col = ("Qty Netted (in transit)" if "Qty Netted (in transit)" in detail.columns
                else "Qty from In-Transit")
    shipped_inb = (detail.groupby("Source WH Code")[_net_col].sum()
                   if len(detail) and _net_col in detail.columns
                   else pd.Series(dtype=float))
    wh_summary["Shipped from Own"] = wh_summary["WH"].map(shipped_own).fillna(0).astype(int)
    wh_summary["Netted from In-Transit"] = wh_summary["WH"].map(shipped_inb).fillna(0).astype(int)
    wh_summary = wh_summary[["WH", "WH Name", "Own Stock", "Inbound In-Transit", "Opening",
                             "Reserve %", "Reserve Held", "Working Pool", "Shipped",
                             "Shipped from Own", "Netted from In-Transit",
                             "Unused Pool", "Pool Utilisation %"]]

    # Release the big intermediates before returning. On a 1 GB container the
    # peak, not the average, is what kills a run.
    del u, sales, soh_ag, in_transit, pool_own, pool_inb
    gc.collect()

    report(1.0, "Complete")
    return final, detail, wh_summary, warns, n_defaulted, time.time() - t0, width_summary


# ---------------------------------------------------------------------------
# EXPORT
# ---------------------------------------------------------------------------
# Audit trail files are written to the server's temp folder with this prefix so
# the clean-up below only ever touches the app's own files.
AUDIT_PREFIX = "gcc_audit_"
AUDIT_MAX_AGE_HOURS = 24


def sweep_old_audit_files(max_age_hours=AUDIT_MAX_AGE_HOURS):
    """
    Delete audit trail files last written more than max_age_hours ago. Catches
    files left behind by planners who ran once and closed the browser, so the
    temp folder does not grow until the next restart.
    """
    tmp = tempfile.gettempdir()
    cutoff = time.time() - max_age_hours * 3600
    try:
        names = os.listdir(tmp)
    except OSError:
        return
    for name in names:
        if name.startswith(AUDIT_PREFIX) and name.endswith(".csv"):
            path = os.path.join(tmp, name)
            try:
                if os.path.getmtime(path) < cutoff:
                    os.remove(path)
            except OSError:
                pass  # already gone, or in use - leave it


def write_csv_stream(df, chunk=100_000):
    """
    Write a DataFrame to a temp CSV in chunks and return the path. Peak memory
    stays at one chunk rather than the whole encoded file.
    """
    fh = tempfile.NamedTemporaryFile(delete=False, prefix=AUDIT_PREFIX, suffix=".csv",
                                     mode="w", encoding="utf-8-sig", newline="")
    path = fh.name
    try:
        for i in range(0, len(df), chunk):
            df.iloc[i:i + chunk].to_csv(fh, index=False, header=(i == 0))
    finally:
        fh.close()
    gc.collect()
    return path


def to_excel(sheets, sheet_name="Sheet1"):
    """sheets: a DataFrame, or a dict of {sheet_name: DataFrame} for a
    multi-sheet workbook (used to split Pack and Loose)."""
    if isinstance(sheets, pd.DataFrame):
        sheets = {sheet_name: sheets}
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, index=False, sheet_name=name[:31])
            ws = writer.sheets[name[:31]]
            for cell in ws[1]:
                cell.font = Font(bold=True)
            n = min(len(df), 200)
            sample = df.head(n)
            for i, col in enumerate(df.columns, start=1):
                letter = ws.cell(row=1, column=i).column_letter
                mx = sample[col].astype(str).map(len).max() if n else 0
                ws.column_dimensions[letter].width = min(
                    max(len(str(col)), int(mx) if pd.notna(mx) else 8) + 4, 40)
        # File > Info in Excel; nothing in the cells changes, so the Oracle
        # load reads the workbook exactly as before.
        props = writer.book.properties
        props.creator = CREDIT_AUTHORS
        props.lastModifiedBy = CREDIT_AUTHORS
        props.description = CREDIT_LINE
    return out.getvalue()


def _pick(df, *names, default=0):
    """First column present, else a constant series - lets one summary serve
    every module without each needing identical column names."""
    for n in names:
        if n in df.columns:
            return df[n]
    return pd.Series(default, index=df.index)


def summarise(final, detail, wh_summary, n_defaulted):
    # Fashion and Connections write one audit row per store-item; Basics writes
    # one per shipment leg and repeats the group's need on each, so the need is
    # counted once per group rather than once per leg.
    grp_keys = ["Store", "Budget Category", "Item Colour"]
    need_src = (detail.drop_duplicates(grp_keys)
                if "Refill Required" in detail.columns
                and all(k in detail.columns for k in grp_keys) else detail)

    need = int(pd.to_numeric(
        _pick(need_src, "Rounded Need", "Refill Required"), errors="coerce").fillna(0).sum())
    qty = pd.to_numeric(
        _pick(detail, "Allocated Qty", "Qty"), errors="coerce").fillna(0)
    got = int(qty.sum())
    status = _pick(detail, "Fulfilment Status", "Status", default="").astype(str)
    source = _pick(detail, "Target Source", "Cap Source", default="").astype(str)
    soh = pd.to_numeric(
        _pick(detail, "SOH", "Current Stock", default=0), errors="coerce").fillna(0)
    unfilled = status.str.startswith(("Unfilled", "Unfulfilled"))

    need_unfilled = pd.to_numeric(
        _pick(need_src, "Rounded Need", "Refill Required"), errors="coerce").fillna(0)
    unf_mask = _pick(need_src, "Fulfilment Status", "Status",
                     default="").astype(str).str.startswith(("Unfilled", "Unfulfilled"))

    return {
        "units": int(final["QUANTITY"].sum()) if len(final) else 0,
        "lines": len(final),
        "items": final["ITEM"].nunique() if len(final) else 0,
        "stores": final["TO LOCATION"].nunique() if len(final) else 0,
        "need": need, "got": got,
        "fill": (got / need * 100) if need else 0.0,
        "reserve": int(wh_summary["Reserve Held"].sum())
                   if "Reserve Held" in wh_summary.columns else 0,
        "fallback": int(status.str.contains("fallback", na=False).sum()),
        "unfilled": int(unfilled.sum()),
        "unmet_units": int(need_unfilled[unf_mask].sum()),
        "defaulted": n_defaulted,
        "defaulted_units": int(qty[source == "Default grid"].sum()),
        "wh_used": final["FROM LOCATION"].nunique() if len(final) else 0,
        "neg_soh": int((soh < 0).sum()),
        "neg_soh_stores": int(detail.loc[soh < 0, "Store"].nunique())
                          if "Store" in detail.columns else 0,
    }


# ---------------------------------------------------------------------------
# AUTHENTICATION
#
# Passwords are NEVER stored in readable form. Each one is salted and put
# through PBKDF2-HMAC-SHA256 (260,000 rounds); only the salt and the resulting
# hash are written to disk, and sign-in re-derives the hash to compare. A
# leaked credentials file therefore does not reveal anybody's password.
#
# STORAGE - PLEASE READ:
# The credentials file lives on the container's local disk. Streamlit
# Community Cloud gives an app NO persistent disk: the file survives normal
# use, but is wiped whenever the app reboots, sleeps and wakes, or you push a
# new commit. After that everyone is treated as a first-time user and sets a
# password again. To make credentials durable, either point AUTH_FILE at real
# persistent storage, or pre-seed users through Streamlit secrets (below),
# which survives restarts because it is held by the platform, not the disk.
# ---------------------------------------------------------------------------
AUTH_FILE = os.environ.get("GCC_AUTH_FILE", ".auth/users.json")
PBKDF2_ROUNDS = 260_000
MIN_PASSWORD_LEN = 8


def _auth_path():
    p = os.path.abspath(AUTH_FILE)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    return p


def _secret_block(name, default=None):
    """Read st.secrets[...] without exploding when no secrets file exists."""
    try:
        return st.secrets[name]
    except Exception:
        return default


def load_users():
    """
    Credential registry: {email: {salt, hash, rounds, created, last_login}}.
    Seeded from st.secrets["auth"]["users"] when present, so pre-provisioned
    accounts survive a container restart that wipes the local file.
    """
    users = {}
    seed = (_secret_block("auth", {}) or {})
    try:
        seeded = dict(seed.get("users", {}) or {})
    except Exception:
        seeded = {}
    for email, rec in seeded.items():
        if isinstance(rec, dict) and rec.get("hash") and rec.get("salt"):
            users[email.strip().lower()] = dict(rec)

    try:
        with open(_auth_path(), "r", encoding="utf-8") as fh:
            disk = json.load(fh)
        if isinstance(disk, dict):
            users.update({k.strip().lower(): v for k, v in disk.items()})
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        pass
    return users


def save_users(users):
    try:
        with open(_auth_path(), "w", encoding="utf-8") as fh:
            json.dump(users, fh, indent=1)
        return True
    except OSError:
        return False


def hash_password(password, salt=None):
    salt = salt or _pysecrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac(
        "sha256", password.encode("utf-8"), salt.encode("utf-8"), PBKDF2_ROUNDS)
    return salt, digest.hex()


def verify_password(password, rec):
    if not rec or not rec.get("salt") or not rec.get("hash"):
        return False
    rounds = int(rec.get("rounds", PBKDF2_ROUNDS))
    digest = hashlib.pbkdf2_hmac(
        "sha256", password.encode("utf-8"), rec["salt"].encode("utf-8"), rounds)
    return hmac.compare_digest(digest.hex(), rec["hash"])


EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[A-Za-z]{2,}$")


def email_allowed(email):
    """
    Registration allowlist. Without one, anyone who reaches the app could
    self-register, which is a door rather than a lock - so when neither an
    email nor a domain list is configured the app says so in the UI.
    Configure in .streamlit/secrets.toml:
        [auth]
        allowed_emails = ["planner@yourco.com"]
        allowed_domains = ["yourco.com"]
    """
    auth = _secret_block("auth", {}) or {}
    try:
        emails = {str(e).strip().lower() for e in (auth.get("allowed_emails") or [])}
        domains = {str(d).strip().lower().lstrip("@")
                   for d in (auth.get("allowed_domains") or [])}
    except Exception:
        emails, domains = set(), set()
    if not emails and not domains:
        return True, "open"
    email = email.strip().lower()
    if email in emails:
        return True, "listed"
    if email.rsplit("@", 1)[-1] in domains:
        return True, "domain"
    return False, "blocked"


def password_problem(pw, confirm):
    if len(pw) < MIN_PASSWORD_LEN:
        return f"Password must be at least {MIN_PASSWORD_LEN} characters."
    if pw != confirm:
        return "The two passwords do not match."
    if pw.strip() == "":
        return "Password cannot be blank."
    return None


def render_credit(footer=False):
    """The product credit. On the sign-in page it sits under the card; once
    signed in it is a slim footer fixed to the bottom of every page, with the
    release date so a reported problem can be matched to a version."""
    text = CREDIT_LINE.replace("&", "&amp;")
    if footer:
        st.html(f'<div class="credit-bar">{text} &middot; Release {APP_RELEASE}</div>')
    else:
        st.html(f'<div class="credit-line">{text}</div>')


def _login_shell(step_no, step_label, body_fn):
    """Renders the login card. body_fn draws the step-specific widgets."""
    st.html(f"""
    <div class="auth-wrap">
      <div class="auth-card">
        <div class="auth-brand">
          <span class="auth-dot"></span>
          <span class="auth-name">GCC REPLENISHMENT ENGINE</span>
        </div>
        <div class="auth-steps">
          <span class="as {'on' if step_no >= 1 else ''}">1 &middot; Identify</span>
          <span class="as-rail"></span>
          <span class="as {'on' if step_no >= 2 else ''}">2 &middot; {step_label}</span>
        </div>
      </div>
    </div>
    """)
    body_fn()


def render_login():
    """Two-step sign-in. Returns only when the visitor is authenticated."""
    st.session_state.setdefault("auth_stage", "email")
    st.session_state.setdefault("auth_email", "")

    users = load_users()
    stage = st.session_state.auth_stage
    email = st.session_state.auth_email

    left, mid, right = st.columns([1, 2, 1])
    with mid:
        # ---------- step 1: email ----------
        if stage == "email":
            _login_shell(1, "Password", lambda: None)
            st.markdown('<p class="auth-lead">Enter your work email to continue.</p>',
                        unsafe_allow_html=True)
            entered = st.text_input("Email address", key="auth_email_input",
                                    placeholder="you@company.com")
            if st.button("Continue", type="primary", use_container_width=True):
                e = (entered or "").strip().lower()
                if not EMAIL_RE.match(e):
                    st.error("That does not look like a valid email address.")
                else:
                    ok, reason = email_allowed(e)
                    if not ok:
                        st.error("This email is not authorised to use the platform. "
                                 "Ask your administrator to add it.")
                    else:
                        st.session_state.auth_email = e
                        st.session_state.auth_stage = (
                            "password" if e in users else "create")
                        st.rerun()
            ok, reason = email_allowed("probe@example.com")
            if reason == "open":
                st.warning(
                    "No allowlist is configured, so any email address can register. "
                    "Set allowed_emails or allowed_domains under [auth] in "
                    "Streamlit secrets before going live.")

        # ---------- step 2a: returning user ----------
        elif stage == "password":
            _login_shell(2, "Password", lambda: None)
            st.markdown(f'<p class="auth-lead">Welcome back, <b>{email}</b></p>',
                        unsafe_allow_html=True)
            pw = st.text_input("Password", type="password", key="auth_pw_input")
            c1, c2 = st.columns([3, 1])
            with c1:
                if st.button("Sign in", type="primary", use_container_width=True):
                    if verify_password(pw or "", users.get(email)):
                        rec = users[email]
                        rec["last_login"] = time.strftime("%Y-%m-%d %H:%M:%S")
                        users[email] = rec
                        save_users(users)
                        st.session_state.auth_user = email
                        st.session_state.auth_stage = "done"
                        st.rerun()
                    else:
                        st.error("Incorrect password. Please try again.")
            with c2:
                if st.button("Back", use_container_width=True):
                    st.session_state.auth_stage = "email"
                    st.rerun()

        # ---------- step 2b: first-time user ----------
        elif stage == "create":
            _login_shell(2, "Create password", lambda: None)
            st.markdown(
                f'<p class="auth-lead">First sign-in for <b>{email}</b>. '
                f'Choose a password.</p>', unsafe_allow_html=True)
            pw1 = st.text_input("New password", type="password", key="auth_new1")
            pw2 = st.text_input("Confirm new password", type="password", key="auth_new2")
            st.caption(f"At least {MIN_PASSWORD_LEN} characters. Stored only as a "
                       f"salted PBKDF2 hash - never in readable form.")
            c1, c2 = st.columns([3, 1])
            with c1:
                if st.button("Create password and sign in", type="primary",
                             use_container_width=True):
                    problem = password_problem(pw1 or "", pw2 or "")
                    if problem:
                        st.error(problem)
                    else:
                        salt, digest = hash_password(pw1)
                        users[email] = {"salt": salt, "hash": digest,
                                        "rounds": PBKDF2_ROUNDS,
                                        "created": time.strftime("%Y-%m-%d %H:%M:%S"),
                                        "last_login": time.strftime("%Y-%m-%d %H:%M:%S")}
                        if not save_users(users):
                            st.warning("Password set for this session, but the "
                                       "credentials file could not be written - it "
                                       "will not persist.")
                        st.session_state.auth_user = email
                        st.session_state.auth_stage = "done"
                        st.rerun()
            with c2:
                if st.button("Back", use_container_width=True):
                    st.session_state.auth_stage = "email"
                    st.rerun()

        render_credit()

    st.stop()


# ---------------------------------------------------------------------------
# STORE REGISTRY  (master control)
#
# Two independent switches per store, both of which remove it from every
# calculation:
#   ENABLED / DISABLED  structural - the store is not part of replenishment at
#                       all (franchise, outlet, permanently closed)
#   ACTIVE / INACTIVE   temporary  - the store is paused (refit, stock take,
#                       seasonal closure) and will come back
# A store must be BOTH enabled and active to be replenished. Keeping them
# separate means a store can be paused and resumed without disturbing its
# structural status, and the audit shows WHY it was excluded.
#
# A store seen for the first time is created ENABLED and ACTIVE, flagged as
# "new since last review" so a master can check it rather than have it
# silently dropped.
#
# STORAGE: same model as the credentials file. Point GCC_STORES_FILE at
# persistent storage or the registry is lost on every restart.
# ---------------------------------------------------------------------------
STORES_FILE = os.environ.get("GCC_STORES_FILE", ".master/stores.json")


def _stores_path():
    p = os.path.abspath(STORES_FILE)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    return p


def load_stores():
    try:
        with open(_stores_path(), "r", encoding="utf-8") as fh:
            data = json.load(fh)
        return data if isinstance(data, dict) else {}
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return {}


def save_stores(reg):
    try:
        with open(_stores_path(), "w", encoding="utf-8") as fh:
            json.dump(reg, fh, indent=1)
        return True
    except OSError:
        return False


def sync_stores(reg, soh, user="system"):
    """
    Fold every store found in an uploaded SOH extract into the registry.
    Existing entries keep their switches untouched; only the name and country
    are refreshed. New stores arrive enabled, active and flagged for review.
    Returns (registry, number of new stores).
    """
    if soh is None or not len(soh):
        return reg, 0
    df = soh.assign(Store=_S(soh["Store code"]),
                    Name=_S(soh["Location"]),
                    Ctry=_S(soh["Country"]))
    df = df[df["Store"] != ""].drop_duplicates("Store")
    now = time.strftime("%Y-%m-%d %H:%M:%S")
    new = 0
    for r in df.itertuples(index=False):
        code = r.Store
        if code in reg:
            reg[code]["name"] = r.Name or reg[code].get("name", "")
            reg[code]["country"] = r.Ctry or reg[code].get("country", "")
        else:
            reg[code] = {"name": r.Name, "country": r.Ctry,
                         "enabled": True, "active": True, "new": True,
                         "first_seen": now, "changed_by": user,
                         "changed_at": now}
            new += 1
    return reg, new


def allowed_stores(reg):
    """Codes eligible for replenishment: enabled AND active."""
    if not reg:
        return None          # no registry yet - do not filter anything
    return {c for c, v in reg.items()
            if v.get("enabled", True) and v.get("active", True)}


def excluded_summary(reg):
    if not reg:
        return 0, 0
    dis = sum(1 for v in reg.values() if not v.get("enabled", True))
    ina = sum(1 for v in reg.values()
              if v.get("enabled", True) and not v.get("active", True))
    return dis, ina


def is_master(email):
    """
    Master users are listed in Streamlit secrets:

        [auth]
        masters = ["you@company.com"]

    With no list configured every signed-in user can reach the page, and a
    warning says so - the same approach as the sign-in allowlist, so the
    platform is usable before it is configured but never quietly open.
    """
    auth = _secret_block("auth", {}) or {}
    try:
        masters = {str(m).strip().lower() for m in (auth.get("masters") or [])}
    except Exception:
        masters = set()
    if not masters:
        return True, "open"
    return (str(email).strip().lower() in masters), "listed"




def render_run_activity():
    """Master view of who ran what, and what it produced."""
    st.markdown('<p class="sec-title">Run activity</p>', unsafe_allow_html=True)
    st.markdown('<p class="sec-sub">Every replenishment run by every planner - '
                'successful and failed - with what each one produced.</p>',
                unsafe_allow_html=True)

    runs = load_runs()
    if not len(runs):
        st.info("No runs recorded yet. Activity appears here from the first run "
                "after this feature was switched on.")
        return

    today = pd.Timestamp.now().normalize().date()
    p1, p2, _ = st.columns([1.3, 1.3, 3])
    with p1:
        period = st.selectbox("Period", ["Today", "Yesterday", "Last 7 days",
                                         "Last 30 days", "Choose a date"],
                              key="act_period")
    if period == "Today":
        lo = hi = today
    elif period == "Yesterday":
        lo = hi = today - pd.Timedelta(days=1)
    elif period == "Last 7 days":
        lo, hi = today - pd.Timedelta(days=6), today
    elif period == "Last 30 days":
        lo, hi = today - pd.Timedelta(days=29), today
    else:
        with p2:
            pick = st.date_input("Date", value=today, key="act_date")
        lo = hi = pick
    lo = pd.Timestamp(lo).date(); hi = pd.Timestamp(hi).date()

    sel = runs[(runs["date"] >= lo) & (runs["date"] <= hi)]
    ok = sel[sel["status"] == "success"]
    bad = sel[sel["status"] != "success"]
    span = lo.strftime("%d %b %Y") if lo == hi else \
        f"{lo.strftime('%d %b')} - {hi.strftime('%d %b %Y')}"

    if not len(sel):
        st.info(f"No runs recorded for {span}.")
        return

    # ---- headline -------------------------------------------------------
    c = st.columns(6)
    kpi(c[0], "RUNS", f"{len(ok):,}", "successful", tone="teal", delay="d1")
    kpi(c[1], "PLANNERS", f"{ok['user'].nunique():,}", "ran at least once", delay="d1")
    kpi(c[2], "UNITS", f"{int(ok['units'].sum()):,}", "generated", tone="teal",
        delay="d2")
    kpi(c[3], "LINES", f"{int(ok['lines'].sum()):,}", "transfer lines", delay="d2")
    kpi(c[4], "PACKS", f"{int(ok['packs'].sum()):,}", "whole packs", delay="d3")
    kpi(c[5], "FAILED", f"{len(bad):,}", "runs with an error",
        tone="rose" if len(bad) else "", delay="d3")
    st.caption(f"Showing {span}.")

    # ---- by planner -----------------------------------------------------
    st.html('<div class="grp">By planner</div>')
    if len(ok):
        by_u = (ok.groupby("user")
                  .agg(Runs=("user", "size"), Units=("units", "sum"),
                       Lines=("lines", "sum"), Packs=("packs", "sum"),
                       Modules=("module", lambda x: ", ".join(sorted(set(x)))),
                       First=("ts", "min"), Last=("ts", "max"))
                  .reset_index().rename(columns={"user": "Planner"})
                  .sort_values("Units", ascending=False))
        fails = bad.groupby("user").size()
        by_u["Failed"] = by_u["Planner"].map(fails).fillna(0).astype(int)
        fmt = "%H:%M" if lo == hi else "%d %b %H:%M"
        by_u["First"] = by_u["First"].dt.strftime(fmt)
        by_u["Last"] = by_u["Last"].dt.strftime(fmt)
        st.dataframe(by_u, use_container_width=True, hide_index=True)

    # ---- by module and by market ----------------------------------------
    m_col, k_col = st.columns(2)
    with m_col:
        st.html('<div class="grp">By module</div>')
        if len(ok):
            by_m = (ok.groupby("module")
                      .agg(Runs=("module", "size"), Planners=("user", "nunique"),
                           Units=("units", "sum"), Lines=("lines", "sum"))
                      .reset_index().rename(columns={"module": "Module"})
                      .sort_values("Units", ascending=False))
            st.dataframe(by_m, use_container_width=True, hide_index=True)
    with k_col:
        st.html('<div class="grp">By market</div>')
        rows = []
        for d in ok.get("by_country", pd.Series(dtype=object)).dropna():
            if isinstance(d, dict):
                rows.extend(d.items())
        if rows:
            by_k = (pd.DataFrame(rows, columns=["Market", "Units"])
                      .groupby("Market", as_index=False)["Units"].sum()
                      .sort_values("Units", ascending=False))
            st.dataframe(by_k, use_container_width=True, hide_index=True)
        else:
            st.caption("No market split recorded for this period.")

    # ---- daily trend (multi-day periods) --------------------------------
    if lo != hi:
        st.html('<div class="grp">Day by day</div>')
        daily = (sel.assign(ok=sel["status"] == "success")
                   .groupby("date")
                   .agg(Runs=("ok", "sum"), Failed=("ok", lambda x: int((~x).sum())),
                        Planners=("user", "nunique"),
                        Units=("units", "sum"), Lines=("lines", "sum"))
                   .reset_index().rename(columns={"date": "Date"})
                   .sort_values("Date", ascending=False))
        daily["Runs"] = daily["Runs"].astype(int)
        st.dataframe(daily, use_container_width=True, hide_index=True)

    # ---- every run ------------------------------------------------------
    st.html('<div class="grp">Every run</div>')
    log = sel.copy()
    log["Time"] = log["ts"].dt.strftime("%d %b %H:%M")
    log["Status"] = np.where(log["status"] == "success", "Success", "Failed")
    view = log.rename(columns={
        "user": "Planner", "module": "Module", "refill": "Form", "units": "Units",
        "lines": "Lines", "packs": "Packs", "stores": "Stores", "options": "Options",
        "fill": "Fill %", "secs": "Seconds", "error": "Error"})
    cols = ["Time", "Planner", "Module", "Form", "Status", "Units", "Lines", "Packs",
            "Stores", "Options", "Fill %", "Seconds", "Error"]
    view = view[[c for c in cols if c in view.columns]]
    st.dataframe(view, use_container_width=True, hide_index=True)
    st.download_button(
        "Download this period (CSV)",
        data=view.to_csv(index=False).encode("utf-8-sig"),
        file_name=f"run_activity_{lo}_{hi}.csv", mime="text/csv")


def render_master_page(user):
    """Store-level master control. Only reachable by a master user."""
    ok, why = is_master(user)
    render_hero()
    top, back = st.columns([5, 1])
    with top:
        st.html(f'<div class="who"><span class="who-dot"></span>'
                f'Master control &mdash; signed in as <b>{user}</b></div>')
    with back:
        if st.button("Back to platform", use_container_width=True):
            st.session_state.page = "run"
            st.rerun()

    if not ok:
        st.error("This page is restricted to master users.")
        st.stop()
    if why == "open":
        st.warning("No master list is configured, so every signed-in user can reach "
                   "this page. Set masters under [auth] in Streamlit secrets before "
                   "going live.")

    view = st.radio("View", ["Run activity", "Store control"], horizontal=True,
                    key="master_view", label_visibility="collapsed")
    if view == "Run activity":
        render_run_activity()
        st.stop()

    st.markdown('<p class="sec-title">Store control</p>', unsafe_allow_html=True)
    st.markdown('<p class="sec-sub">Settings here apply to every user, on every run. '
                'A store must be both enabled and active to be replenished.</p>',
                unsafe_allow_html=True)

    reg = st.session_state.get("stores") or load_stores()

    # ---- capture the store list from an SOH extract -----------------------
    with st.expander("Refresh the store list from an SOH file", expanded=not reg):
        up = st.file_uploader("SOH extract", type=["xlsx", "xls", "csv"],
                              key="master_soh", label_visibility="collapsed")
        if up is not None and st.button("Read stores from this file"):
            try:
                frames, _, _ = load_sources([up], upload_fingerprint([up]),
                                            SPEC_VERSION)
                if "SOH" not in frames:
                    st.error("That file was not recognised as an SOH extract.")
                else:
                    reg, n_new = sync_stores(reg, frames["SOH"], user)
                    st.session_state.stores = reg
                    if save_stores(reg):
                        st.success(f"{len(reg):,} stores on file. {n_new:,} new.")
                    else:
                        st.warning(f"{len(reg):,} stores read, but the registry could "
                                   f"not be saved - check GCC_STORES_FILE.")
                    st.rerun()
            except Exception as exc:
                st.error(f"Could not read that file: {type(exc).__name__}: {exc}")

    if not reg:
        st.info("No stores captured yet. Upload an SOH extract above to build the list.")
        st.stop()

    # ---- summary ----------------------------------------------------------
    dis, ina = excluded_summary(reg)
    live = len(reg) - dis - ina
    n_new = sum(1 for v in reg.values() if v.get("new"))
    cards = [("ON FILE", f"{len(reg):,}", "stores captured", "", ""),
             ("REPLENISHING", f"{live:,}", "enabled and active", "teal", "d1"),
             ("DISABLED", f"{dis:,}", "structurally excluded", "rose", "d2"),
             ("INACTIVE", f"{ina:,}", "temporarily paused", "amber", "d3"),
             ("NEW", f"{n_new:,}", "since last review", "", "d4")]
    cols = st.columns(len(cards))
    for c, (eb, val, lab, tone, dly) in zip(cols, cards):
        kpi(c, eb, val, lab, tone=tone, delay=dly or "d1")

    # ---- editable grid ----------------------------------------------------
    rows = [{"Store Code": c, "Store Name": v.get("name", ""),
             "Country": v.get("country", ""),
             "Enabled": bool(v.get("enabled", True)),
             "Active": bool(v.get("active", True)),
             "New": bool(v.get("new", False)),
             "Last changed": v.get("changed_at", ""),
             "Changed by": v.get("changed_by", "")}
            for c, v in sorted(reg.items(),
                               key=lambda kv: (kv[1].get("country", ""),
                                               kv[1].get("name", "")))]
    df = pd.DataFrame(rows)

    f1, f2, f3 = st.columns([2, 2, 1])
    with f1:
        ctry = st.multiselect("Country", sorted(df["Country"].unique()),
                              default=[], placeholder="All countries")
    with f2:
        show = st.selectbox("Show", ["All stores", "Replenishing only",
                                     "Excluded only", "New since review"])
    with f3:
        st.write("")

    view = df.copy()
    if ctry:
        view = view[view["Country"].isin(ctry)]
    if show == "Replenishing only":
        view = view[view["Enabled"] & view["Active"]]
    elif show == "Excluded only":
        view = view[~(view["Enabled"] & view["Active"])]
    elif show == "New since review":
        view = view[view["New"]]

    st.caption(f"{len(view):,} of {len(df):,} stores shown. Tick or untick to change; "
               f"nothing is saved until you press Save.")
    edited = st.data_editor(
        view, key="store_editor", hide_index=True, use_container_width=True,
        column_config={
            "Store Code": st.column_config.TextColumn("Store Code", disabled=True),
            "Store Name": st.column_config.TextColumn("Store Name", disabled=True),
            "Country": st.column_config.TextColumn("Country", disabled=True),
            "Enabled": st.column_config.CheckboxColumn(
                "Enabled", help="Structural. Unticked means the store is not part of "
                                "replenishment at all."),
            "Active": st.column_config.CheckboxColumn(
                "Active", help="Temporary. Unticked means the store is paused and "
                               "will return."),
            "New": st.column_config.CheckboxColumn("New", disabled=True),
            "Last changed": st.column_config.TextColumn("Last changed", disabled=True),
            "Changed by": st.column_config.TextColumn("Changed by", disabled=True),
        })

    b1, b2, b3, _ = st.columns([1.4, 1.4, 1.6, 4])
    with b1:
        if st.button("Save changes", type="primary", use_container_width=True):
            now = time.strftime("%Y-%m-%d %H:%M:%S")
            changed = 0
            for _, r in edited.iterrows():
                code = str(r["Store Code"])
                cur = reg.get(code)
                if cur is None:
                    continue
                en, ac = bool(r["Enabled"]), bool(r["Active"])
                if cur.get("enabled", True) != en or cur.get("active", True) != ac:
                    cur["enabled"], cur["active"] = en, ac
                    cur["changed_by"], cur["changed_at"] = user, now
                    changed += 1
            st.session_state.stores = reg
            if save_stores(reg):
                st.success(f"Saved. {changed:,} store(s) changed.")
            else:
                st.error("Could not write the registry file - check GCC_STORES_FILE "
                         "points at writable, persistent storage.")
            st.rerun()
    with b2:
        if st.button("Mark all reviewed", use_container_width=True):
            for v in reg.values():
                v["new"] = False
            st.session_state.stores = reg
            save_stores(reg)
            st.rerun()
    with b3:
        st.download_button("Download store list",
                           data=df.to_csv(index=False).encode("utf-8-sig"),
                           file_name="store_master_list.csv", mime="text/csv",
                           use_container_width=True)

    st.html('<div class="vault-note">A store must be <b>enabled</b> and <b>active</b> '
            'to be replenished. Disabled is structural &mdash; the store is not part of '
            'replenishment at all. Inactive is temporary &mdash; the store is paused and '
            'will return. Either one removes it from every calculation, for every '
            'user.</div>')
    st.stop()



# ---------------------------------------------------------------------------
# CONTROL PANEL MEMORY
#
# Every setting a planner changes is saved against their sign-in and restored
# the next time they log in, so nobody re-types the same overrides every run.
# Stored per user, never shared: one planner's overrides cannot silently
# change another's run.
#
# STORAGE: same model as the credentials and store registry. Point
# GCC_PREFS_FILE at persistent storage or the memory is lost on restart.
# ---------------------------------------------------------------------------
PREFS_FILE = os.environ.get("GCC_PREFS_FILE", ".prefs/panel.json")


def _prefs_path():
    q = os.path.abspath(PREFS_FILE)
    os.makedirs(os.path.dirname(q), exist_ok=True)
    return q


def load_all_prefs():
    try:
        with open(_prefs_path(), "r", encoding="utf-8") as fh:
            data = json.load(fh)
        return data if isinstance(data, dict) else {}
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return {}


def load_panel(email):
    rec = load_all_prefs().get(str(email).strip().lower()) or {}
    return rec.get("settings") or {}, rec.get("saved_at", "")


def save_panel(email, settings):
    try:
        allp = load_all_prefs()
        allp[str(email).strip().lower()] = {
            "saved_at": time.strftime("%Y-%m-%d %H:%M"), "settings": settings}
        with open(_prefs_path(), "w", encoding="utf-8") as fh:
            json.dump(allp, fh, indent=1)
        return True
    except OSError:
        return False


def clear_panel(email):
    try:
        allp = load_all_prefs()
        allp.pop(str(email).strip().lower(), None)
        with open(_prefs_path(), "w", encoding="utf-8") as fh:
            json.dump(allp, fh, indent=1)
        return True
    except OSError:
        return False


def P(name, default):
    """A remembered setting, or the platform default if there is none."""
    saved = st.session_state.get("panel_prefs") or {}
    if name not in saved:
        return default
    v = saved[name]
    try:                                    # keep the default's type
        if isinstance(default, bool):
            return bool(v)
        if isinstance(default, int) and not isinstance(default, bool):
            return int(v)
        if isinstance(default, float):
            return float(v)
    except (TypeError, ValueError):
        return default
    return v


def P_choice(name, default, options):
    """A remembered choice, ignored if it is no longer a valid option."""
    v = P(name, default)
    return v if v in options else default


def P_rows(name, default_df):
    """A remembered table, ignored unless its columns still match."""
    rows = (st.session_state.get("panel_prefs") or {}).get(name)
    if not isinstance(rows, list) or not rows:
        return default_df
    try:
        df = pd.DataFrame(rows)
    except Exception:
        return default_df
    if set(df.columns) != set(default_df.columns) or len(df) != len(default_df):
        return default_df
    return df[list(default_df.columns)].reset_index(drop=True)



# ---------------------------------------------------------------------------
# RUN ACTIVITY LOG
#
# One line per run - who ran it, when, which module, what it produced - so a
# master user can see the day's activity across every planner.
#
# STORAGE: kept beside the control panel settings file by default, so it needs
# no extra configuration: wherever GCC_PREFS_FILE lives, persistent storage is
# already in place. GCC_RUNLOG_FILE overrides the location if ever needed.
# Written as JSON Lines - one small append per run, so concurrent runs by
# different planners cannot overwrite each other's records.
# ---------------------------------------------------------------------------
RUNLOG_FILE = os.environ.get(
    "GCC_RUNLOG_FILE",
    os.path.join(os.path.dirname(os.path.abspath(PREFS_FILE)), "runs.jsonl"))


def _runlog_path():
    q = os.path.abspath(RUNLOG_FILE)
    os.makedirs(os.path.dirname(q), exist_ok=True)
    return q


def log_run(record):
    """Append one run. Never raises - a logging fault must not break a run."""
    try:
        with open(_runlog_path(), "a", encoding="utf-8") as fh:
            fh.write(json.dumps(record, default=str) + "\n")
        return True
    except Exception:
        return False


def load_runs():
    """Every logged run, newest first. Unreadable lines are skipped, not fatal."""
    rows = []
    try:
        with open(_runlog_path(), "r", encoding="utf-8") as fh:
            for line in fh:
                line = line.strip()
                if not line:
                    continue
                try:
                    rows.append(json.loads(line))
                except ValueError:
                    continue
    except (FileNotFoundError, OSError):
        pass
    df = pd.DataFrame(rows)
    if not len(df):
        return df
    for c in ("units", "lines", "packs", "stores", "options", "need"):
        df[c] = pd.to_numeric(df.get(c, 0), errors="coerce").fillna(0).astype(int)
    for c in ("fill", "secs"):
        df[c] = pd.to_numeric(df.get(c, 0), errors="coerce").fillna(0.0)
    df["ts"] = pd.to_datetime(df["ts"], errors="coerce")
    df["date"] = df["ts"].dt.date
    return df.sort_values("ts", ascending=False).reset_index(drop=True)


def run_record(user, status, module, refill, final=None, detail=None, summary=None,
               secs=0.0, read_secs=0.0, error=""):
    """Build a compact log record for one run."""
    rec = {"ts": time.strftime("%Y-%m-%dT%H:%M:%S"), "user": str(user).lower(),
           "status": status, "module": module, "refill": refill,
           "secs": round(float(secs or 0) + float(read_secs or 0), 1), "error": error}
    if summary:
        rec.update({"units": summary.get("units", 0), "lines": summary.get("lines", 0),
                    "stores": summary.get("stores", 0), "options": summary.get("items", 0),
                    "need": summary.get("need", 0),
                    "fill": round(float(summary.get("fill", 0) or 0), 2)})
    if final is not None and len(final):
        rec["packs"] = int(pd.to_numeric(final.get("PACKS", 0), errors="coerce")
                           .fillna(0).sum())
        # Units by market. A line rolled up to a regional DC is credited to that
        # DC's market; every other line to its store's market.
        try:
            smap = (detail[["Store", "Country"]].drop_duplicates("Store")
                    .assign(Store=lambda x: x["Store"].astype(str))
                    .set_index("Store")["Country"].to_dict()) if detail is not None else {}
            inv = {v: k for k, v in CONSOLIDATE_TO.items()}
            ctry = final["TO LOCATION"].astype(str).map(
                lambda t: smap.get(t) or inv.get(t) or "Other")
            rec["by_country"] = {k: int(v) for k, v in
                                 final.groupby(ctry)["QUANTITY"].sum().items()}
        except Exception:
            rec["by_country"] = {}
    return rec


def require_login():
    if not st.session_state.get("auth_user"):
        render_login()
    return st.session_state.auth_user


# ---------------------------------------------------------------------------
# THEME
# ---------------------------------------------------------------------------
def inject_theme():
    st.html("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@500;600;700&family=Inter:wght@400;500;600&family=JetBrains+Mono:wght@400;500;700&display=swap');
    :root{ --ink:#0C1222; --ink-2:#141C33; --muted:#7A88A6; --line:#E4E8F0;
           --accent:#2F6FED; --teal:#0EA5A0; --amber:#E0A008; --rose:#E05252; --surface:#fff; }
    html, body, [class*="css"]{ font-family:'Inter',sans-serif; }
    .main .block-container{ padding-top:1.2rem; padding-bottom:4rem; max-width:1240px; }
    h1,h2,h3,h4{ font-family:'Space Grotesk',sans-serif !important; color:var(--ink); }
    footer{ visibility:hidden; }

    @keyframes riseIn{ from{opacity:0; transform:translateY(18px) scale(.985);} to{opacity:1; transform:none;} }
    @keyframes fadeIn{ from{opacity:0} to{opacity:1} }
    @keyframes laneFlow{ 0%{background-position:0% 50%} 100%{background-position:200% 50%} }
    @keyframes barGrow{ from{width:0%} }
    @keyframes pulseDot{ 0%,100%{opacity:.35;transform:scale(.85)} 50%{opacity:1;transform:scale(1.15)} }
    .rise{ animation:riseIn .55s cubic-bezier(.22,.68,.35,1) both; }
    .d1{animation-delay:.05s}.d2{animation-delay:.13s}.d3{animation-delay:.21s}
    .d4{animation-delay:.29s}.d5{animation-delay:.37s}.d6{animation-delay:.45s}
    @media (prefers-reduced-motion: reduce){ .rise,.hero,.kpi,.lane-track,.lane-dot{animation:none !important} }

    .hero{ position:relative; overflow:hidden;
      background: radial-gradient(1200px 300px at 12% -40%, rgba(47,111,237,.45), transparent 60%),
                  linear-gradient(118deg,#0C1222 0%,#1B2547 58%,#243163 100%);
      border-radius:18px; padding:30px 34px 26px; margin-bottom:26px;
      box-shadow:0 18px 44px rgba(12,18,34,.28); animation:fadeIn .6s ease both; }
    .hero-eyebrow{ font-family:'JetBrains Mono',monospace; font-size:.7rem; letter-spacing:.16em;
      text-transform:uppercase; color:#8DA2E0; }
    .hero-title{ font-family:'Space Grotesk',sans-serif; font-size:2.1rem; font-weight:700;
      color:#fff; margin:8px 0 4px; letter-spacing:-.02em; }
    .hero-sub{ font-size:.94rem; color:#B9C6EA; margin:0; }
    .lane{ display:flex; align-items:center; gap:12px; margin-top:20px; flex-wrap:wrap; }
    .lane-node{ font-family:'JetBrains Mono',monospace; font-size:.72rem; color:#E9EEFC;
      background:rgba(255,255,255,.10); border:1px solid rgba(255,255,255,.22);
      padding:6px 13px; border-radius:999px; white-space:nowrap; }
    .lane-track{ flex:1; min-width:60px; height:3px; border-radius:3px;
      background:linear-gradient(90deg,rgba(255,255,255,.12) 0%,var(--accent) 25%,var(--teal) 50%,rgba(255,255,255,.12) 75%);
      background-size:200% 100%; animation:laneFlow 3.4s linear infinite; }
    .lane-dot{ width:7px;height:7px;border-radius:50%;background:var(--teal);
      animation:pulseDot 1.8s ease-in-out infinite; }

    .step{ font-family:'JetBrains Mono',monospace; font-size:.7rem; letter-spacing:.12em;
      text-transform:uppercase; color:var(--accent); font-weight:600; margin:2px 0 4px; }
    .sec-title{ font-family:'Space Grotesk',sans-serif; font-weight:600; font-size:1.14rem;
      color:var(--ink); margin:0; }
    .sec-sub{ font-size:.84rem; color:var(--muted); margin-top:3px; }

    .kpi{ position:relative; background:var(--surface); border:1px solid var(--line);
      border-radius:14px; padding:18px 20px 16px; height:100%;
      box-shadow:0 1px 2px rgba(12,18,34,.05), 0 12px 26px rgba(12,18,34,.07);
      transition:transform .22s ease, box-shadow .22s ease; overflow:hidden; }
    .kpi:hover{ transform:translateY(-3px); box-shadow:0 18px 38px rgba(12,18,34,.13); }
    .kpi::before{ content:''; position:absolute; left:0; top:0; bottom:0; width:4px; background:var(--accent); }
    .kpi.teal::before{background:var(--teal)} .kpi.amber::before{background:var(--amber)}
    .kpi.rose::before{background:var(--rose)}
    .kpi-eyebrow{ font-family:'JetBrains Mono',monospace; font-size:.65rem; letter-spacing:.12em;
      text-transform:uppercase; color:var(--muted); }
    .kpi-value{ font-family:'Space Grotesk',sans-serif; font-size:2rem; font-weight:700;
      color:var(--ink); line-height:1.08; margin:7px 0 3px; font-variant-numeric:tabular-nums; }
    .kpi-label{ font-size:.85rem; color:var(--ink-2); }
    .kpi-cap{ font-size:.74rem; color:var(--muted); margin-top:5px; }
    .meter{ height:5px; border-radius:4px; background:#EDF1F7; margin-top:11px; overflow:hidden; }
    .meter > span{ display:block; height:100%; border-radius:4px;
      background:linear-gradient(90deg,var(--teal),var(--accent));
      animation:barGrow 1.1s cubic-bezier(.22,.68,.35,1) both; }
    .alert{ background:#FDF6E7; border:1px solid #F0DCA4; border-radius:11px;
      padding:12px 17px; font-size:.87rem; color:#7A5B05; margin:14px 0 4px; }
    .alert b{ color:#5B4200; }
    .alert.warn{ background:#FBECEC; border-color:#EFC2C2; color:#8A3A3A; }
    .alert.warn b{ color:#6E2626; }
    .stDataFrame{ border-radius:11px; overflow:hidden; }

    /* ============ Step 1 control deck ============ */
    .grp{ font-family:'JetBrains Mono',monospace; font-size:.62rem; letter-spacing:.18em;
      text-transform:uppercase; color:var(--muted); font-weight:600;
      margin:18px 0 8px; padding-bottom:5px; border-bottom:1px solid var(--line); }

    .ribbon{ display:flex; flex-wrap:wrap; gap:7px; margin:2px 0 4px; }
    .ribbon .rb{ font-family:'JetBrains Mono',monospace; font-size:.68rem; color:var(--muted);
      background:#F4F7FC; border:1px solid var(--line); border-radius:999px; padding:4px 11px;
      white-space:nowrap; }
    .ribbon .rb b{ color:var(--ink); font-weight:700; }

    /* warehouse node cards */
    .node{ border:1px solid var(--line); border-radius:12px; padding:11px 13px 10px;
      background:var(--surface); position:relative; overflow:hidden; margin-top:-6px;
      transition:opacity .2s ease, border-color .2s ease, transform .2s ease; }
    .node::before{ content:''; position:absolute; left:0; top:0; bottom:0; width:3px;
      background:var(--nc); }
    .node:hover{ transform:translateY(-2px); border-color:var(--nc); }
    .node.off{ opacity:.34; filter:grayscale(1); }
    .node-code{ font-family:'JetBrains Mono',monospace; font-size:.74rem; color:var(--ink);
      font-weight:700; letter-spacing:.04em; }
    .node-serves{ font-family:'JetBrains Mono',monospace; font-size:.62rem; color:var(--nc);
      letter-spacing:.09em; margin-top:4px; font-weight:600; }
    .node-meta{ font-size:.66rem; color:var(--muted); margin-top:3px; }

    /* routing lanes */
    .lanes{ display:flex; flex-direction:column; gap:5px; }
    .lane-row{ display:flex; align-items:center; gap:8px; padding:6px 10px;
      border:1px solid var(--line); border-radius:10px; background:var(--surface);
      transition:border-color .2s ease, background .2s ease; }
    .lane-row:hover{ border-color:#CBD6E8; background:#FBFCFE; }
    .lane-row.broken{ background:#FDF3F3; border-color:#F2C9C9; }
    .ctry{ font-family:'JetBrains Mono',monospace; font-size:.7rem; font-weight:700;
      color:var(--ink); width:38px; flex:none; }
    .ctry-full{ font-size:.75rem; color:var(--muted); width:132px; flex:none;
      overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
    .rail{ flex:1; height:1px; background:repeating-linear-gradient(90deg,
      var(--line) 0 5px, transparent 5px 10px); min-width:14px; }
    .hop{ font-family:'JetBrains Mono',monospace; font-size:.65rem; font-weight:600;
      color:var(--nc); border:1px solid var(--nc); background:color-mix(in srgb, var(--nc) 8%, white);
      border-radius:999px; padding:3px 10px; white-space:nowrap; }
    .hop.bk{ border-style:dashed; opacity:.8; }
    .hop.dead{ color:#B6BFCE; border-color:#DFE4EC; background:#F6F8FB;
      text-decoration:line-through; }
    .arw{ color:#C3CCDC; font-size:.85rem; }
    .warn{ font-family:'JetBrains Mono',monospace; font-size:.6rem; color:var(--rose);
      background:#FBE7E7; border-radius:999px; padding:3px 9px; letter-spacing:.06em; }

    /* rule strips (pack rounding + default target) */
    .rules{ display:flex; flex-direction:column; gap:9px; margin-top:4px; }
    .rule{ border:1px solid var(--line); border-radius:11px; padding:10px 13px;
      background:var(--surface); }
    .rule-head{ display:flex; align-items:baseline; gap:9px; margin-bottom:8px; }
    .rule-pct{ font-family:'Space Grotesk',sans-serif; font-size:1.15rem; font-weight:700;
      color:var(--ink); font-variant-numeric:tabular-nums; }
    .rule-cs{ font-family:'JetBrains Mono',monospace; font-size:.63rem; color:var(--muted);
      letter-spacing:.1em; }
    .strip{ display:flex; align-items:center; gap:4px; flex-wrap:wrap; }
    .strip-cap{ font-family:'JetBrains Mono',monospace; font-size:.61rem; color:var(--muted);
      margin-left:7px; }

    /* proportional threshold bar - one pack, drawn without implying a size */
    .tbar{ display:flex; height:12px; border-radius:6px; overflow:hidden;
      background:#EDF1F7; border:1px solid #E2E8F2; }
    .tb-dn{ background:repeating-linear-gradient(45deg,#DCE3EE 0 4px,#E9EEF6 4px 8px);
      transition:width .28s cubic-bezier(.22,.68,.35,1); }
    .tb-up{ background:linear-gradient(90deg,var(--teal),var(--accent));
      transition:width .28s cubic-bezier(.22,.68,.35,1); }
    .tb-legend{ display:flex; gap:14px; flex-wrap:wrap; margin-top:7px;
      font-family:'JetBrains Mono',monospace; font-size:.6rem; color:var(--muted); }
    .tb-legend .sw{ display:inline-block; width:8px; height:8px; border-radius:2px;
      margin-right:5px; vertical-align:-1px; }
    .tb-legend .sw.dn{ background:#DCE3EE; }
    .tb-legend .sw.up{ background:linear-gradient(90deg,var(--teal),var(--accent)); }
    .tb-ex{ font-family:'JetBrains Mono',monospace; font-size:.58rem; color:var(--muted);
      margin-top:5px; letter-spacing:.02em; }

    /* reserve vault */
    .vault{ border:1px solid var(--line); border-radius:12px; padding:12px 14px 11px;
      background:var(--surface); position:relative; overflow:hidden; }
    .vault::before{ content:''; position:absolute; left:0; top:0; bottom:0; width:3px;
      background:#8B5CF6; }
    .vault.off{ opacity:.45; filter:grayscale(1); }
    .vault-head{ display:flex; align-items:center; justify-content:space-between;
      margin-bottom:10px; }
    .vault-name{ font-family:'JetBrains Mono',monospace; font-size:.72rem; font-weight:700;
      color:var(--ink); letter-spacing:.04em; }
    .vault-tag{ font-family:'JetBrains Mono',monospace; font-size:.6rem; letter-spacing:.08em;
      text-transform:uppercase; padding:3px 9px; border-radius:999px;
      background:#F1F4F9; color:var(--muted); }
    .vault-tag.on{ background:#EFE9FE; color:#6D3FE0; }
    .vault-tag.off-tag{ background:#E6F6F4; color:#0B7C77; }
    .split{ display:flex; height:14px; border-radius:7px; overflow:hidden;
      background:#EDF1F7; }
    .sp-work{ background:linear-gradient(90deg,var(--teal),var(--accent));
      transition:width .3s cubic-bezier(.22,.68,.35,1); }
    .sp-res{ background:repeating-linear-gradient(45deg,#8B5CF6 0 5px,#A78BFA 5px 10px);
      transition:width .3s cubic-bezier(.22,.68,.35,1); }
    .split-legend{ display:flex; gap:16px; flex-wrap:wrap; margin-top:8px;
      font-family:'JetBrains Mono',monospace; font-size:.62rem; color:var(--muted); }
    .split-legend .sw{ display:inline-block; width:9px; height:9px; border-radius:3px;
      margin-right:6px; vertical-align:-1px; }
    .sw.work{ background:linear-gradient(90deg,var(--teal),var(--accent)); }
    .sw.res{ background:#8B5CF6; }
    .vault-note{ font-size:.7rem; color:var(--muted); margin-top:8px; line-height:1.45; }

    /* asymmetric adjustment + cover-day bars */
    .skew{ display:flex; flex-direction:column; gap:6px; margin:10px 0 4px; }
    .skew-row{ display:flex; align-items:center; gap:8px; }
    .skew-lab{ font-family:'JetBrains Mono',monospace; font-size:.6rem; color:var(--muted);
      width:88px; flex:none; text-align:right; }
    .skew-bar{ flex:1; height:10px; border-radius:5px; background:#EDF1F7;
      display:flex; overflow:hidden; }
    .sk-dn{ background:linear-gradient(90deg,#F0A5A5,var(--rose));
      transition:width .28s cubic-bezier(.22,.68,.35,1); }
    .sk-up{ background:linear-gradient(90deg,var(--teal),var(--accent));
      transition:width .28s cubic-bezier(.22,.68,.35,1); }
    .skew-val{ font-family:'JetBrains Mono',monospace; font-size:.66rem; font-weight:700;
      color:var(--ink); width:44px; flex:none; }
    .mirror{ margin:12px 0 4px; }
    .mir-track{ position:relative; height:14px; border-radius:7px; background:#EDF1F7;
      overflow:hidden; }
    .mir-dn{ position:absolute; top:0; bottom:0;
      background:linear-gradient(90deg,var(--rose),#F0A5A5);
      transition:width .28s cubic-bezier(.22,.68,.35,1), left .28s cubic-bezier(.22,.68,.35,1); }
    .mir-up{ position:absolute; top:0; bottom:0;
      background:linear-gradient(90deg,var(--teal),var(--accent));
      transition:width .28s cubic-bezier(.22,.68,.35,1); }
    .mir-axis{ position:absolute; left:50%; top:-2px; bottom:-2px; width:2px;
      background:var(--ink); border-radius:2px; }
    .mir-labs{ display:flex; justify-content:space-between; margin-top:7px;
      font-family:'JetBrains Mono',monospace; font-size:.62rem; }
    .mir-labs i{ font-style:normal; color:var(--muted); font-size:.56rem; }
    .mir-l{ color:var(--rose); font-weight:700; text-align:left; }
    .mir-c{ color:var(--ink); font-weight:700; text-align:center; }
    .mir-r{ color:var(--accent); font-weight:700; text-align:right; }

    .cw{ margin:10px 0 2px; }
    .cw-head, .cw-foot{ font-family:'JetBrains Mono',monospace; font-size:.56rem;
      color:var(--muted); line-height:1.4; }
    .cw-head{ margin-bottom:6px; }
    .cw-foot{ margin-top:6px; font-style:italic; }
    .cw-row{ display:flex; align-items:center; gap:7px; margin-bottom:3px; }
    .cw-d{ font-family:'JetBrains Mono',monospace; font-size:.58rem; color:var(--ink);
      width:30px; flex:none; text-align:right; }
    .cw-bar{ flex:1; height:8px; border-radius:4px; background:#EDF1F7; overflow:hidden; }
    .cw-own{ display:block; height:100%; border-radius:4px;
      background:linear-gradient(90deg,var(--teal),var(--accent));
      transition:width .28s cubic-bezier(.22,.68,.35,1); }
    .cw-p{ font-family:'JetBrains Mono',monospace; font-size:.58rem; color:var(--muted);
      width:34px; flex:none; }

    .lg{ margin:10px 0 4px; }
    .lg-track{ position:relative; height:12px; border-radius:6px; background:#EDF1F7;
      overflow:hidden; }
    .lg-grace{ position:absolute; left:0; top:0; bottom:0;
      background:repeating-linear-gradient(45deg,#E0A008 0 5px,#F0C65C 5px 10px);
      transition:width .28s cubic-bezier(.22,.68,.35,1); }
    .lg-labs{ display:flex; justify-content:space-between; margin-top:7px;
      font-family:'JetBrains Mono',monospace; font-size:.6rem; color:var(--muted); }
    .lg-labs i{ font-style:normal; font-size:.55rem; }
    .lg-mid{ color:#8A6608; font-weight:700; }

    .bandbar{ margin:12px 0 4px; }
    .bd-track{ display:flex; height:22px; border-radius:6px; overflow:hidden;
      border:1px solid var(--line); }
    .bd{ display:flex; align-items:center; justify-content:center;
      font-family:'JetBrains Mono',monospace; font-size:.56rem; font-weight:700;
      color:#fff; white-space:nowrap; overflow:hidden;
      transition:width .28s cubic-bezier(.22,.68,.35,1); }
    .bd-inc{ background:linear-gradient(90deg,var(--teal),var(--accent)); }
    .bd-keep{ background:#C7D3E6; color:var(--ink); }
    .bd-dec{ background:linear-gradient(90deg,#F0A5A5,var(--rose)); }
    .bd-stop{ background:#7A2E2E; }
    .bd-labs{ display:flex; justify-content:space-between; margin-top:5px;
      font-family:'JetBrains Mono',monospace; font-size:.58rem; color:var(--muted); }
    .bd-note{ font-family:'JetBrains Mono',monospace; font-size:.55rem;
      color:var(--muted); margin-top:3px; letter-spacing:.06em; }

    .covs{ display:flex; flex-direction:column; gap:4px; margin-top:12px; }
    .cov-row{ display:flex; align-items:center; gap:8px; }
    .cov-c{ font-family:'JetBrains Mono',monospace; font-size:.6rem; font-weight:700;
      color:var(--ink); width:34px; flex:none; }
    .cov-bar{ flex:1; height:7px; border-radius:4px; background:#EDF1F7; overflow:hidden; }
    .cov-bar > span{ display:block; height:100%; border-radius:4px;
      background:linear-gradient(90deg,var(--teal),var(--accent)); }
    .cov-v{ font-family:'JetBrains Mono',monospace; font-size:.6rem; color:var(--muted);
      width:34px; flex:none; }

    /* ---------- sign-in ---------- */
    .auth-wrap{ display:flex; justify-content:center; margin:6vh 0 0; }
    .auth-card{ width:100%; border:1px solid var(--line); border-radius:16px;
      background:var(--surface); padding:22px 24px 18px;
      box-shadow:0 1px 2px rgba(12,18,34,.05), 0 18px 40px rgba(12,18,34,.10); }
    .auth-brand{ display:flex; align-items:center; gap:9px; margin-bottom:16px; }
    .auth-dot{ width:9px; height:9px; border-radius:50%;
      background:linear-gradient(180deg,var(--teal),var(--accent)); }
    .auth-name{ font-family:'JetBrains Mono',monospace; font-size:.68rem;
      letter-spacing:.16em; color:var(--muted); font-weight:600; }
    .auth-steps{ display:flex; align-items:center; gap:10px; }
    .as{ font-family:'JetBrains Mono',monospace; font-size:.62rem; letter-spacing:.1em;
      text-transform:uppercase; color:#B6BFCE; background:#F4F7FC;
      border:1px solid var(--line); border-radius:999px; padding:4px 11px; }
    .as.on{ color:var(--accent); border-color:var(--accent); background:#F2F6FF; }
    .as-rail{ flex:1; height:1px; background:repeating-linear-gradient(90deg,
      var(--line) 0 5px, transparent 5px 10px); }
    .auth-lead{ font-size:.9rem; color:var(--ink-2); margin:16px 0 2px; }

    /* product credit */
    .credit-line{ text-align:center; font-size:.74rem; color:var(--muted);
      margin:26px 0 0; letter-spacing:.01em; }
    .credit-bar{ position:fixed; left:0; right:0; bottom:0; z-index:999;
      text-align:center; font-size:.7rem; color:var(--muted);
      background:rgba(255,255,255,.92); border-top:1px solid var(--line);
      padding:5px 12px; letter-spacing:.01em; }

    /* signed-in strip */
    .who{ font-family:'JetBrains Mono',monospace; font-size:.66rem; color:var(--muted);
      display:flex; align-items:center; gap:8px; margin:-14px 0 14px; }
    .who b{ color:var(--ink); }
    .who-dot{ width:7px; height:7px; border-radius:50%; background:var(--teal); }

    /* refill form cards */
    .forms{ display:flex; gap:10px; }
    .form-card{ flex:1; border:1px solid var(--line); border-radius:12px;
      padding:11px 13px 10px; background:var(--surface);
      transition:opacity .2s ease, border-color .2s ease, transform .2s ease; }
    .form-card.on{ border-color:var(--accent); box-shadow:0 6px 18px rgba(47,111,237,.12); }
    .form-card.off{ opacity:.32; filter:grayscale(1); }
    .form-top{ display:flex; align-items:center; justify-content:space-between; }
    .form-name{ font-family:'JetBrains Mono',monospace; font-size:.72rem; font-weight:700;
      color:var(--ink); letter-spacing:.04em; }
    .ord{ font-family:'JetBrains Mono',monospace; font-size:.58rem; font-weight:700;
      color:#fff; background:var(--accent); border-radius:999px; padding:2px 7px; }
    .run-gl{ font-size:1.1rem; color:var(--accent); font-weight:700; }
    .conn{ margin:10px 0 4px; }
    .conn-row{ display:flex; align-items:center; gap:5px; margin-bottom:5px; }
    .conn-lab{ font-family:'JetBrains Mono',monospace; font-size:.6rem; color:var(--muted);
      width:52px; flex:none; }
    .cp{ width:22px; height:12px; border-radius:3px; flex:none; }
    .cp.on{ background:linear-gradient(180deg,var(--teal),var(--accent)); }
    .cp.dim{ background:#EDF1F7; border:1px solid #DCE3EE; }
    .conn-note{ font-family:'JetBrains Mono',monospace; font-size:.58rem;
      color:var(--muted); margin-top:6px; }
    .glyphs{ display:flex; align-items:center; gap:4px; margin:9px 0 7px; min-height:13px; }
    .gl-dot{ width:9px; height:9px; border-radius:50%;
      background:linear-gradient(180deg,var(--teal),var(--accent)); }
    .gl-box{ width:20px; height:13px; border-radius:3px;
      background:linear-gradient(180deg,var(--teal),var(--accent));
      box-shadow:inset 0 0 0 1px rgba(255,255,255,.45); }
    .form-sub{ font-size:.66rem; color:var(--muted); line-height:1.35; }

    /* Streamlit puts a class named st-key-PLUS-THE-WIDGET-KEY on each widget
       tab buttons can be styled without touching every other button. */
    .st-key-pick_Pack, .st-key-pick_Loose,
    .st-key-run_fashion, .st-key-run_conn, .st-key-run_basics, .st-key-run_width{ margin-top:-30px !important; }
    .st-key-pick_Pack button, .st-key-pick_Loose button,
    .st-key-run_fashion button, .st-key-run_conn button,
    .st-key-run_basics button, .st-key-run_width button{
      border-top-left-radius:0 !important; border-top-right-radius:0 !important;
      border-top:0 !important; min-height:34px; font-size:.78rem;
      font-family:'JetBrains Mono',monospace; letter-spacing:.06em; }
    .st-key-pick_Pack button:disabled, .st-key-pick_Loose button:disabled,
    .st-key-run_fashion button:disabled, .st-key-run_conn button:disabled,
    .st-key-run_basics button:disabled, .st-key-run_width button:disabled{
      color:var(--accent) !important; background:#F2F6FF !important;
      border:1px solid var(--accent) !important; border-top:0 !important;
      opacity:1 !important; }

    /* card acts as a tab: flat bottom so it joins its click target */
    /* The click target is pulled up 30px to sit flush against the card, so the
       card must reserve that much padding underneath or it covers the sub-text. */
    .form-card.tabbed{ border-bottom-left-radius:0; border-bottom-right-radius:0;
      border-bottom:none; padding:11px 13px 38px; margin-bottom:0; cursor:default;
      min-height:120px; }
    .form-card.tabbed.on{ border-color:var(--accent); border-bottom:none;
      box-shadow:0 -4px 16px rgba(47,111,237,.10); }
    .form-card.tabbed.off{ opacity:.42; }
    .form-card.tabbed.off:hover{ opacity:.72; border-color:#C7D3E6; }

    /* Pull the tab's click target flush against its card. Streamlit adds a
       st-key-PLUS-THE-WIDGET-KEY class to keyed widgets, so this is scoped
       refill tabs only and leaves every other button alone. If that class is
       ever absent the rule simply does not apply and the layout still works. */
    div[class*="st-key-pick_"]{ margin-top:-1.05rem !important; }
    div[class*="st-key-pick_"] button{
      border-top-left-radius:0 !important; border-top-right-radius:0 !important;
      border-top:none !important; margin-top:0 !important;
      min-height:34px !important; font-size:.78rem !important; }
    </style>
    """)


def render_hero():
    st.html("""
    <div class="hero">
      <div class="hero-eyebrow">Multi-Node &middot; Allocation &middot; Oracle Export</div>
      <div class="hero-title">GCC Replenishment Engine</div>
      <p class="hero-sub">Sales-ranked allocation across the source warehouse network, and an optional reserve held back at JAFZA.</p>
      <div class="lane">
        <span class="lane-node">DIP</span><span class="lane-node">KSA</span>
        <span class="lane-node">QAT</span><span class="lane-node">JAFZA</span>
        <span class="lane-dot"></span><span class="lane-track"></span><span class="lane-dot"></span>
        <span class="lane-node">6 GCC MARKETS</span>
      </div>
    </div>
    """)


def kpi(col, eyebrow, value, label, caption="", tone="", delay="d1", meter=None):
    m = f'<div class="meter"><span style="width:{max(0,min(100,meter)):.1f}%"></span></div>' if meter is not None else ""
    c = f'<div class="kpi-cap">{caption}</div>' if caption else ""
    with col:
        st.html(f"""<div class="kpi {tone} rise {delay}">
          <div class="kpi-eyebrow">{eyebrow}</div><div class="kpi-value">{value}</div>
          <div class="kpi-label">{label}</div>{c}{m}</div>""")


def render_kpis(s, runtime):
    r1 = st.columns(4)
    kpi(r1[0], "Transfer Volume", f"{s['units']:,}", "Units to ship", delay="d1")
    kpi(r1[1], "Order Lines", f"{s['lines']:,}", "Store x item lines", tone="teal", delay="d2")
    kpi(r1[2], "Coverage", f"{s['items']:,}", "Items covered",
        caption=f"across {s['stores']:,} stores", tone="amber", delay="d3")
    kpi(r1[3], "Demand Fill Rate", f"{s['fill']:.1f}%", "Of total rounded need",
        caption=f"{s['got']:,} of {s['need']:,} units", tone="teal", delay="d4", meter=s["fill"])
    r2 = st.columns(4)
    kpi(r2[0], "Reserve Carried Forward", f"{s['reserve']:,}", "Units held at JAFZA",
        caption="secured for the next run", tone="amber", delay="d4")
    kpi(r2[1], "Fallback Sourced", f"{s['fallback']:,}", "Lines from a backup WH",
        caption="priority-1 warehouse could not cover", tone="rose", delay="d5")
    kpi(r2[2], "Unmet Demand", f"{s['unmet_units']:,}", "Units with no stock",
        caption=f"{s['unfilled']:,} store-item lines", tone="rose", delay="d6")
    kpi(r2[3], "Run Time", f"{runtime:.1f}s", "Engine execution",
        caption="excludes file reading", tone="teal", delay="d6")

    if s["defaulted"]:
        st.html(f"""<div class="alert rise d6">
          <b>{s['defaulted']:,} option x store combinations sold but have no row in the DEPTH
          file</b>, so the default target stock grid was applied to size them. They contributed
          <b>{s['defaulted_units']:,} units</b> to this plan. Check the Target Source column in
          the audit trail to see which lines these are.</div>""")

    if s.get("neg_soh"):
        st.html(f"""<div class="alert warn rise d6">
          <b>Data quality &mdash; {s['neg_soh']:,} lines across {s['neg_soh_stores']} stores
          report NEGATIVE stock on hand.</b> Where stock is in transit to the store, the
          negative was kept, so the incoming units cover it first; where nothing is in
          transit it was read as 0. The SOH Used column in the audit trail shows the figure
          each line was planned on. Raise the underlying records with whoever owns
          inventory accuracy.</div>""")


# ---------------------------------------------------------------------------
# APP
# ---------------------------------------------------------------------------
st.set_page_config(page_title="GCC Replenishment Engine", page_icon="\U0001F4E6", layout="wide")
inject_theme()

# Nothing below renders until the visitor is authenticated.
CURRENT_USER = require_login()
render_credit(footer=True)

render_hero()

# Restore this planner's own control panel from their last run.
if "panel_prefs" not in st.session_state:
    _saved, _saved_at = load_panel(CURRENT_USER)
    st.session_state.panel_prefs = _saved
    st.session_state.panel_saved_at = _saved_at

st.session_state.setdefault("page", "run")
STORE_REG = st.session_state.get("stores")
if STORE_REG is None:
    STORE_REG = load_stores()
    st.session_state.stores = STORE_REG
IS_MASTER, _MASTER_WHY = is_master(CURRENT_USER)

if st.session_state.page == "master":
    render_master_page(CURRENT_USER)      # ends the script

_ident, _mc, _out = st.columns([4, 1, 1])
with _ident:
    st.html(f'<div class="who"><span class="who-dot"></span>'
            f'Signed in as <b>{CURRENT_USER}</b></div>')
with _mc:
    if IS_MASTER and st.button("Master control", use_container_width=True):
        st.session_state.page = "master"
        st.rerun()
with _out:
    if st.button("Sign out", use_container_width=True):
        for _k in ("auth_user", "auth_stage", "auth_email", "page"):
            st.session_state.pop(_k, None)
        st.rerun()

ALLOWED_STORES = allowed_stores(STORE_REG)
if STORE_REG:
    _dis, _ina = excluded_summary(STORE_REG)
    if _dis or _ina:
        st.html(f'<div class="alert rise d1">'
                f'<b>Master settings are active.</b> {_dis:,} store(s) disabled and '
                f'{_ina:,} inactive are excluded from every run.</div>')

for k in ("final", "detail", "wh_summary", "summary", "plan_bytes",
          "detail_path", "runtime", "read_time", "width_summary"):
    st.session_state.setdefault(k, None)

# --- Step 1: rules --------------------------------------------------------
WH_ACCENT = {"44324": "#2F6FED", "22748": "#0EA5A0", "170001": "#E0A008", "242211": "#8B5CF6"}
COUNTRY_SHORT = {"Kuwait": "KUW", "Qatar": "QAT", "Bahrain": "BAH",
                 "Oman": "OMN", "Saudi Arabia": "KSA", "United Arab Emirates": "UAE"}


# Illustrative pack sizes only - the real size always comes from each
# option's WMS Pack Ratio. These are shown purely so a planner can see that
# the same threshold means a different unit cut-off per item.
EXAMPLE_PACK_SIZES = (9, 10, 12)


def threshold_bar(threshold_pct):
    """
    One pack drawn as a proportional bar, independent of pack size: the left
    portion is the remainder that rounds DOWN, the right portion rounds UP.
    A worked cut-off is shown for a few example pack sizes so it is obvious
    the figure moves with the item's own Pack Ratio.
    """
    down = max(0.0, min(100.0, float(threshold_pct)))
    up = 100.0 - down
    ex = " &middot; ".join(
        f"{n}&rarr;{n * down / 100:.1f}+" for n in EXAMPLE_PACK_SIZES)
    return (f'<div class="tbar">'
            f'<span class="tb-dn" style="width:{down}%"></span>'
            f'<span class="tb-up" style="width:{up}%"></span></div>'
            f'<div class="tb-legend">'
            f'<span><i class="sw dn"></i>below {down:.0f}% of a pack &rarr; rounds down</span>'
            f'<span><i class="sw up"></i>at or above &rarr; rounds up</span></div>'
            f'<div class="tb-ex">cut-off by pack size &nbsp;{ex}</div>')


with st.container(border=True):
    st.html('<div class="step">Step 1 &mdash; Allocation rules</div>')
    st.markdown('<p class="sec-title">Control deck</p>', unsafe_allow_html=True)
    st.markdown('<p class="sec-sub">Everything below has a working default. Touch it only '
                'to override this run.</p>', unsafe_allow_html=True)

    # ---- control panel memory ----------------------------------------------
    if st.session_state.get("panel_prefs"):
        _pm_l, _pm_r = st.columns([5, 1])
        with _pm_l:
            st.html(
                f'<div class="who"><span class="who-dot"></span>'
                f'Your settings from <b>'
                f'{st.session_state.get("panel_saved_at") or "your last run"}</b> '
                f'have been restored. Change anything below and the next run '
                f'saves it again.</div>')
        with _pm_r:
            if st.button("Reset to defaults", use_container_width=True,
                         help="Forget the saved settings and start from the "
                              "platform defaults."):
                clear_panel(CURRENT_USER)
                for _k in ("panel_prefs", "panel_saved_at", "refill_mode",
                           "run_type", "routing_df", "wh_registry",
                           "band_editor", "thr_editor", "tgt_editor"):
                    st.session_state.pop(_k, None)
                for _k in [k for k in list(st.session_state) if k.startswith("wh_")]:
                    st.session_state.pop(_k, None)
                st.rerun()

    ribbon = st.empty()

    # ---- run type (replenishment / connection) -----------------------------
    st.html('<div class="grp">Run type</div>')
    st.session_state.setdefault(
        "run_type", P_choice("run_type", DEFAULT_RUN_TYPE, list(RUN_KEYS)))

    RUN_TABS = [
        (RUN_REPLENISHMENT, "Fashion Replenishment",
         "top up stores already trading the option",
         "&#8635;"),
        (RUN_CONNECTION, "Connections",
         "place an option into a store for the first time",
         "&#43;"),
        (RUN_BASICS, "Basics Replenishment",
         "refill a whole colour to its max cap, oldest season first",
         "&#9635;"),
        (RUN_WIDTH, "Width Replenishment",
         "fashion refill, then new options up to each store's option plan",
         "&#8596;"),
    ]
    rt_cols = st.columns(len(RUN_TABS))
    for col, (m, label, sub, glyph) in zip(rt_cols, RUN_TABS):
        with col:
            live = st.session_state.run_type == m
            st.html(
                f'<div class="form-card tabbed {"on" if live else "off"}">'
                f'<div class="form-top"><span class="form-name">{label}</span>'
                f'{"<span class=ord>active</span>" if live else ""}</div>'
                f'<div class="glyphs run-gl">{glyph}</div>'
                f'<div class="form-sub">{sub}</div></div>')
            if st.button("Selected" if live else f"Use {label}",
                         key=f"run_{RUN_KEYS[m]}", use_container_width=True,
                         type="primary" if live else "secondary", disabled=live):
                st.session_state.run_type = m
                st.rerun()
    run_type = st.session_state.run_type

    if run_type == RUN_CONNECTION:
        _cm_opts = [CONN_ROUND_ROBIN, CONN_UPFRONT]
        conn_method = st.radio(
            "How to share the stock", _cm_opts,
            index=_cm_opts.index(P_choice("conn_method", CONN_ROUND_ROBIN, _cm_opts)),
            horizontal=False,
            help="Round robin spreads one pack at a time so as many stores as "
                 "possible get the option. Upfront fills each store's whole target "
                 "in turn, so fewer stores get full depth.")
        rr = conn_method == CONN_ROUND_ROBIN
        st.html(
            '<div class="conn">'
            + ('<div class="conn-row"><span class="conn-lab">pass 1</span>'
               '<span class="cp on"></span><span class="cp on"></span>'
               '<span class="cp on"></span><span class="cp on"></span>'
               '<span class="cp on"></span></div>'
               '<div class="conn-row"><span class="conn-lab">pass 2</span>'
               '<span class="cp on"></span><span class="cp on"></span>'
               '<span class="cp dim"></span><span class="cp dim"></span>'
               '<span class="cp dim"></span></div>'
               '<div class="conn-note">every store gets one pack, then the '
               'balance goes to those still short</div>'
               if rr else
               '<div class="conn-row"><span class="conn-lab">store 1</span>'
               '<span class="cp on"></span><span class="cp on"></span>'
               '<span class="cp on"></span></div>'
               '<div class="conn-row"><span class="conn-lab">store 2</span>'
               '<span class="cp on"></span><span class="cp on"></span>'
               '<span class="cp on"></span></div>'
               '<div class="conn-row"><span class="conn-lab">store 3</span>'
               '<span class="cp dim"></span><span class="cp dim"></span>'
               '<span class="cp dim"></span></div>'
               '<div class="conn-note">each store is filled to its full target '
               'before the next one starts &mdash; the last stores may get nothing'
               '</div>')
            + '</div>')
        st.html('<div class="vault-note">A connection is triggered where the DEPTH file '
                'sets a target but the store has <b>no stock, nothing inbound and no '
                'sales history</b>. Cover bands and rate of sale do not apply &mdash; '
                'there is nothing yet to measure. Busier stores are served first when '
                'stock is short.</div>')
    else:
        conn_method = DEFAULT_CONN_METHOD

    if run_type == RUN_WIDTH:
        _wm_opts = [CONN_ROUND_ROBIN, CONN_UPFRONT]
        width_method = st.radio(
            "How to share new options", _wm_opts,
            index=_wm_opts.index(P_choice("width_method", CONN_ROUND_ROBIN, _wm_opts)),
            horizontal=False,
            help="Round robin gives every store short in a category one pack of the "
                 "new option, then repeats up to each store's target. Upfront fills "
                 "each store to its target in turn, in Store Rank order.")
        st.html('<div class="vault-note">A Width run is a full <b>Fashion '
                'Replenishment</b> first, at the cover-band-adjusted targets. Then, for '
                'every store and Budget Category in the DEPTH file\'s <b>Option Plan '
                'Target</b> sheet, options are counted as <b>healthy</b> when stock after '
                'that refill plus in-transit reaches the <b>raw DEPTH target</b> less '
                '(1 &minus; pack threshold) &times; pack size. Where a store carries fewer '
                'healthy options than its plan, options it has <b>never carried</b> are '
                'sent from the stock left over &mdash; the options with the most pack '
                'stock across all warehouses first, in whole packs up to the target, '
                'stores in <b>Store Rank</b> order. Pack runs only.</div>')
    else:
        width_method = DEFAULT_CONN_METHOD

    # Panel flags that only some run types put on screen. Defined up front so
    # the settings can always be saved, whichever module is running.
    customise = tgt_customise = False

    # ---- refill form (pack / loose) ----------------------------------------
    # The two cards ARE the selector - each is a clickable tab. No radio.
    st.html('<div class="grp">Refill form</div>')

    if "refill_mode" not in st.session_state:
        st.session_state.refill_mode = P_choice(
            "refill_mode", DEFAULT_MODE, [MODE_PACK, MODE_LOOSE])

    FORM_TABS = [
        (MODE_PACK, "Pack", "whole packs &middot; size from Pack Ratio",
         '<span class="gl-box"></span>' * 3),
        (MODE_LOOSE, "Loose", "eaches &middot; barcode per size",
         '<span class="gl-dot"></span>' * 5),
    ]

    tab_cols = st.columns(len(FORM_TABS))
    for col, (m, label, sub, glyph) in zip(tab_cols, FORM_TABS):
        with col:
            live = st.session_state.refill_mode == m
            st.html(
                f'<div class="form-card tabbed {"on" if live else "off"}">'
                f'<div class="form-top"><span class="form-name">{label}</span>'
                f'{"<span class=ord>active</span>" if live else ""}</div>'
                f'<div class="glyphs">{glyph}</div>'
                f'<div class="form-sub">{sub}</div></div>')
            if st.button("Selected" if live else f"Use {label}",
                         key=f"pick_{m}", use_container_width=True,
                         type="primary" if live else "secondary",
                         disabled=live,
                         help=f"Replenish in {label.lower()}"):
                st.session_state.refill_mode = m
                st.rerun()

    refill_mode = st.session_state.refill_mode
    st.html('<div class="vault-note">' + (
        "Pack size is taken per option from the WMS <b>Pack Ratio</b> column "
        "&mdash; there is no assumed pack of 12. Demand is rounded to that "
        "option's own pack size using the country thresholds below."
        if refill_mode == MODE_PACK else
        "Loose ships in eaches, so no pack rounding is applied &mdash; the "
        "country thresholds below do not affect a loose run.") + '</div>')


    # Weeks of cover, rate of sale and the target bands measure trading
    # history. A connection has none, so the whole section is hidden and the
    # engine is given inert values.
    if run_type in FASHION_RUNS:
        # ---- dynamic target stock by rate of sale --------------------------------
        st.html('<div class="grp">Target stock &mdash; weeks of cover</div>')

        ros_on = st.toggle(
            "Adjust target stock by weeks of cover", value=P("ros_on", ROS_ADJUST_ON),
            help="Cover Weeks = (SOH + in-transit) / ROS / 7, where ROS is the store's own "
                 "rate. Cover is read against the country band below: too little "
                 "raises the target, too much cuts it, far too much stops the line.")

        band_l, band_r = st.columns([1.55, 1])

        with band_l:
            band_df = pd.DataFrame([
                {"Country": c,
                 "Increase Up To (wks)": v[0], "Decrease From (wks)": v[1],
                 "Stop From (wks)": v[2], "Increase %": v[3], "Decrease %": v[4]}
                for c, v in COVER_BANDS.items()]).sort_values("Country").reset_index(drop=True)
            band_df = P_rows("cover_bands", band_df)
            if ros_on:
                band_edit = st.data_editor(
                    band_df, key="band_editor", hide_index=True, use_container_width=True,
                    column_config={
                        "Country": st.column_config.TextColumn("Country", disabled=True),
                        "Increase Up To (wks)": st.column_config.NumberColumn(
                            "Increase \u2264", min_value=0, max_value=104, step=1,
                            help="At or below this many weeks of cover, raise the target."),
                        "Decrease From (wks)": st.column_config.NumberColumn(
                            "Decrease \u2265", min_value=0, max_value=104, step=1,
                            help="At or above this many weeks, cut the target."),
                        "Stop From (wks)": st.column_config.NumberColumn(
                            "Stop \u2265", min_value=0, max_value=999, step=1,
                            help="At or above this many weeks, do not replenish at all."),
                        "Increase %": st.column_config.NumberColumn(
                            "Inc %", min_value=0, max_value=200, step=5),
                        "Decrease %": st.column_config.NumberColumn(
                            "Dec %", min_value=0, max_value=100, step=5),
                    })
                if st.button("Reset cover bands", use_container_width=True):
                    st.session_state.pop("band_editor", None)
                    st.rerun()
            else:
                st.dataframe(band_df, use_container_width=True, hide_index=True)
                band_edit = band_df

            cover_bands, band_warn, band_off = {}, [], []
            for _, rr in band_edit.iterrows():
                def _n(col):
                    # A cleared cell stays blank. It switches that action off; it is
                    # never quietly replaced by a default.
                    x = pd.to_numeric(rr[col], errors="coerce")
                    return np.nan if pd.isna(x) else float(x)
                inc_to, dec_fr, stop_fr = (_n("Increase Up To (wks)"),
                                           _n("Decrease From (wks)"),
                                           _n("Stop From (wks)"))
                # Only the thresholds actually supplied are checked against each
                # other - a blank is a deliberate choice, not an error.
                pairs = [(inc_to, dec_fr, "<"), (inc_to, stop_fr, "<"),
                         (dec_fr, stop_fr, "<=")]
                bad = any(pd.notna(a) and pd.notna(b)
                          and not (a < b if op == "<" else a <= b)
                          for a, b, op in pairs)
                if bad:
                    band_warn.append(str(rr["Country"]))
                    inc_to, dec_fr, stop_fr = COVER_BANDS.get(
                        rr["Country"], (6, 16, 25, 30, 30))[:3]
                off = [lab for lab, v in (("increase", inc_to), ("decrease", dec_fr),
                                          ("stop", stop_fr)) if pd.isna(v)]
                if off:
                    band_off.append(f"{COUNTRY_SHORT.get(rr['Country'], rr['Country'])}"
                                    f" ({', '.join(off)})")
                cover_bands[rr["Country"]] = (inc_to, dec_fr, stop_fr,
                                              _n("Increase %"), _n("Decrease %"))
            if band_warn:
                st.warning("Where two thresholds are both set they must rise left to "
                           "right (increase < decrease <= stop). Reverted to defaults "
                           "for: " + ", ".join(band_warn))
            if band_off:
                st.info("Blank cells switch that action off - cover that would have "
                        "fallen there is maintained instead. Off: " + " · ".join(band_off))

        with band_r:
            if ros_on:
                ros_min_days = st.number_input(
                    "Rate trustable from (trading days)", 0, 365,
                    int(P("ros_min_days", DEFAULT_ROS_MIN_DAYS)), 1,
                    help="Below this a store has too little history for its rate to mean "
                         "anything. The target is used exactly as supplied.")
                ros_max_days = st.number_input(
                    "Rate trustable up to (trading days)", 1, 3650,
                    int(P("ros_max_days", DEFAULT_ROS_MAX_DAYS)), 5,
                    help="Above this a lifetime average no longer describes how the option "
                         "is selling now, so the target is left alone.")
                min_ros = st.number_input(
                    "Minimum rate of sale (units/day) to replenish at all",
                    min_value=0.0, max_value=5.0,
                    value=float(P("min_ros", DEFAULT_MIN_ROS)),
                    step=0.01, format="%.2f",
                    help="Lines selling slower than this are excluded entirely. "
                         "0 disables it.")
            else:
                ros_min_days, ros_max_days, min_ros = 0, 99999, 0.0

            # band ladder for the country with the widest span, as an illustration
            # Ladder for the country with the widest span, as an illustration. Any
            # threshold left blank simply has no segment - the neighbouring
            # "maintain" band absorbs it.
            def _span(kv):
                vals = [v for v in kv[1][:3] if pd.notna(v)]
                return max(vals) if vals else 0
            ref = max(cover_bands.items(), key=_span) if cover_bands \
                else ("", (6, 16, 25, 30, 30))
            i0, d0, s0, ip, dp = ref[1]
            edges = [v for v in (i0, d0, s0) if pd.notna(v)]
            span = max((max(edges) * 1.4) if edges else 1, 1)

            seg, cursor = [], 0.0
            if pd.notna(i0) and pd.notna(ip):
                seg.append(("inc", cursor, i0, f"+{ip:.0f}%")); cursor = i0
            stop_at = s0 if pd.notna(s0) else None
            dec_at = d0 if (pd.notna(d0) and pd.notna(dp)) else None
            hold_to = dec_at if dec_at is not None else (stop_at if stop_at is not None else span)
            if hold_to > cursor:
                seg.append(("keep", cursor, hold_to, "hold")); cursor = hold_to
            if dec_at is not None:
                end = stop_at if stop_at is not None else span
                if end > cursor:
                    seg.append(("dec", cursor, end, f"&minus;{dp:.0f}%")); cursor = end
            if stop_at is not None and span > cursor:
                seg.append(("stop", cursor, span, "stop"))

            bars = "".join(
                f'<span class="bd bd-{k}" style="width:{(hi-loi)/span*100:.1f}%">{lab}</span>'
                for k, loi, hi, lab in seg)
            marks = "".join(f"<span>{v:.0f}</span>" for v in edges)
            st.html(
                f'<div class="bandbar"><div class="bd-track">{bars}</div>'
                f'<div class="bd-labs"><span>0</span>{marks}<span>wks</span></div>'
                f'<div class="bd-note">weeks of cover &rarr; action</div></div>')

            st.html('<div class="vault-note">' + (
                f"A store is judged on its own rate of sale only. Outside the "
                f"{ros_min_days:g}&ndash;{ros_max_days:g} day window the target is used "
                f"exactly as supplied. A negative stock on hand counts against stock in "
                f"transit, or as 0 when nothing is in transit. Every line records which "
                f"band it landed in."
                if ros_on else
                "Cover-band adjustment is off &mdash; targets are used exactly as supplied.")
                + '</div>')


    else:
        ros_on = False
        min_ros = 0.0
        cover_bands = dict(COVER_BANDS)
        ros_min_days, ros_max_days = DEFAULT_ROS_MIN_DAYS, DEFAULT_ROS_MAX_DAYS

    # ---- warehouse network (editable) --------------------------------------
    if "wh_registry" not in st.session_state:
        _saved_reg = (st.session_state.get("panel_prefs") or {}).get("wh_registry")
        st.session_state.wh_registry = (dict(_saved_reg)
                                        if isinstance(_saved_reg, dict) and _saved_reg
                                        else dict(GRID_WH))
    if "routing_df" not in st.session_state:
        _default_routing = pd.DataFrame(
            routing_rows_from(COUNTRY_PRIORITY, sorted(COUNTRY_PRIORITY)))
        st.session_state.routing_df = P_rows("routing", _default_routing)

    reg = st.session_state.wh_registry
    accent = {c: WH_PALETTE[i % len(WH_PALETTE)] for i, c in enumerate(reg)}

    st.html('<div class="grp">Source warehouses</div>')
    wh_cols = st.columns(max(1, len(reg)))
    active_wh = []
    rdf = st.session_state.routing_df
    for i, (code, name) in enumerate(reg.items()):
        col = wh_cols[i % len(wh_cols)]
        serves, primary = [], []
        if code in rdf.columns:
            for _, r in rdf.iterrows():
                v = pd.to_numeric(r.get(code), errors="coerce")
                if pd.notna(v) and v > 0:
                    serves.append(COUNTRY_SHORT.get(r["Country"], str(r["Country"])[:3].upper()))
                    if v == 1:
                        primary.append(r["Country"])
        with col:
            on = st.checkbox(name, value=P(f"wh_{code}", True), key=f"wh_{code}")
            st.html(f"""
            <div class="node {'' if on else 'off'}" style="--nc:{accent[code]}">
              <div class="node-code">{code}</div>
              <div class="node-serves">{' '.join(serves) if serves else '&mdash;'}</div>
              <div class="node-meta">{len(primary)} primary &middot; {len(serves)-len(primary)} backup</div>
            </div>""")
        if on:
            active_wh.append(code)

    # ---- routing (editable matrix + live lanes) ----------------------------
    st.html('<div class="grp">Routing</div>')
    st.markdown('<p class="sec-sub">Set a priority number per country: '
                '<b>1</b> is tried first, <b>2</b> next, and a blank cell means that '
                'warehouse cannot serve that market.</p>', unsafe_allow_html=True)

    edit_net = st.toggle("Edit the network", value=False,
                         help="Change priorities, or add and remove warehouses.")

    wh_codes = list(reg.keys())
    for c in wh_codes:
        if c not in st.session_state.routing_df.columns:
            st.session_state.routing_df[c] = None
    keep_cols = ["Country"] + wh_codes
    st.session_state.routing_df = st.session_state.routing_df[
        [c for c in keep_cols if c in st.session_state.routing_df.columns]]

    if edit_net:
        edited = st.data_editor(
            st.session_state.routing_df, hide_index=True, use_container_width=True,
            column_config={
                **{"Country": st.column_config.TextColumn("Country", disabled=True)},
                **{c: st.column_config.NumberColumn(
                    f"{reg[c]}", min_value=1, max_value=9, step=1,
                    help=f"Priority for {reg[c]} ({c}) - blank = not eligible")
                   for c in wh_codes},
            })
        st.session_state.routing_df = edited

        a, b = st.columns(2)
        with a:
            st.markdown("**Add a warehouse**")
            nc = st.text_input("Code", key="new_wh_code", placeholder="e.g. 27405")
            nn = st.text_input("Name", key="new_wh_name", placeholder="e.g. KUWAIT 3PL")
            if st.button("Add warehouse", use_container_width=True):
                nc2, nn2 = str(nc).strip(), str(nn).strip()
                if not nc2 or not nn2:
                    st.warning("Both a code and a name are required.")
                elif nc2 in reg:
                    st.warning(f"{nc2} is already in the network.")
                else:
                    st.session_state.wh_registry[nc2] = nn2
                    st.session_state.routing_df[nc2] = None
                    st.rerun()
        with b:
            st.markdown("**Remove a warehouse**")
            victim = st.selectbox("Warehouse", options=wh_codes,
                                  format_func=lambda c: f"{reg[c]} ({c})",
                                  key="rm_wh")
            st.caption("Any country routed only through it will have no source.")
            if st.button("Remove warehouse", use_container_width=True,
                         disabled=len(reg) <= 1):
                st.session_state.wh_registry.pop(victim, None)
                st.session_state.routing_df = st.session_state.routing_df.drop(
                    columns=[victim], errors="ignore")
                st.session_state.pop(f"wh_{victim}", None)
                st.rerun()

        if st.button("Reset network to default", use_container_width=True):
            st.session_state.wh_registry = dict(GRID_WH)
            st.session_state.routing_df = pd.DataFrame(
                routing_rows_from(COUNTRY_PRIORITY, sorted(COUNTRY_PRIORITY)))
            st.rerun()
    else:
        st.dataframe(st.session_state.routing_df.rename(columns=reg),
                     use_container_width=True, hide_index=True)

    country_priority = priority_from_matrix(st.session_state.routing_df, wh_codes)

    lane_html = ['<div class="lanes">']
    for country in st.session_state.routing_df["Country"]:
        chain = country_priority.get(country, [])
        usable = [w for w in chain if w in active_wh]
        hops = []
        for rank, w in enumerate(chain, start=1):
            live = w in active_wh
            cls = "hop" + ("" if live else " dead") + (" bk" if rank > 1 else "")
            hops.append(f'<span class="{cls}" style="--nc:{accent.get(w,"#7A88A6")}">'
                        f'{reg.get(w, w)}</span>')
            if rank < len(chain):
                hops.append('<span class="arw">&rsaquo;</span>')
        if not chain:
            hops.append('<span class="warn">not routed</span>')
        lane_html.append(
            f'<div class="lane-row{" broken" if not usable else ""}">'
            f'<span class="ctry">{COUNTRY_SHORT.get(country, str(country)[:3].upper())}</span>'
            f'<span class="ctry-full">{country}</span>'
            f'<span class="rail"></span>{"".join(hops)}'
            f'{"<span class=warn>no source</span>" if chain and not usable else ""}</div>')
    lane_html.append('</div>')
    st.html("".join(lane_html))


    # The reserve protects future top-ups. A connection is a one-off first
    # placement, so nothing is held back.
    if run_type in FASHION_RUNS:
        # ---- inventory reserve (JAFZA only) ------------------------------------
        st.html('<div class="grp">Inventory reserve</div>')
        rv_ctl, rv_vis = st.columns([1, 1.35])

        with rv_ctl:
            reserve_choice = st.radio(
                f"Reserve inventory from {reg.get(RESERVE_WH_CODE, RESERVE_WH_CODE)}?",
                options=["Yes", "No"],
                index=0 if P("reserve_on", DEFAULT_RESERVE_ON) else 1,
                horizontal=True,
                help="Held back from the working pool and never released during a run. "
                     "It stays in the warehouse and returns in tomorrow's WMS snapshot.",
            )
            reserve_on = reserve_choice == "Yes"
            if reserve_on:
                reserve_pct = st.slider("Reserve %", min_value=0, max_value=50,
                                        value=int(P("reserve_pct", DEFAULT_RESERVE_PCT)),
                                        step=1,
                                        format="%d%%", label_visibility="collapsed")
            else:
                reserve_pct = 0

        reserve_map = {RESERVE_WH_CODE: float(reserve_pct)} if reserve_on else {}
        jafza_live = RESERVE_WH_CODE in active_wh and RESERVE_WH_CODE in reg

        with rv_vis:
            work = 100 - reserve_pct
            if not jafza_live:
                vis = ('<div class="vault off"><div class="vault-head">'
                       f'<span class="vault-name">{reg.get(RESERVE_WH_CODE, RESERVE_WH_CODE)}</span>'
                       '<span class="vault-tag">warehouse switched off</span></div>'
                       '<div class="split"><span class="sp-work" style="width:100%"></span></div>'
                       '<div class="split-legend"><span>no stock drawn from this node</span></div>'
                       '</div>')
            elif reserve_on:
                vis = (f'<div class="vault"><div class="vault-head">'
                       f'<span class="vault-name">{reg.get(RESERVE_WH_CODE, RESERVE_WH_CODE)}</span>'
                       f'<span class="vault-tag on">holding {reserve_pct}%</span></div>'
                       f'<div class="split"><span class="sp-work" style="width:{work}%"></span>'
                       f'<span class="sp-res" style="width:{reserve_pct}%"></span></div>'
                       f'<div class="split-legend">'
                       f'<span><i class="sw work"></i>{work}% allocatable now</span>'
                       f'<span><i class="sw res"></i>{reserve_pct}% carried to next run</span>'
                       f'</div></div>')
            else:
                vis = ('<div class="vault"><div class="vault-head">'
                       f'<span class="vault-name">{reg.get(RESERVE_WH_CODE, RESERVE_WH_CODE)}</span>'
                       '<span class="vault-tag off-tag">no reserve</span></div>'
                       '<div class="split"><span class="sp-work" style="width:100%"></span></div>'
                       '<div class="split-legend">'
                       '<span><i class="sw work"></i>100% allocatable now</span></div></div>')
            others = ", ".join(n for c, n in reg.items() if c != RESERVE_WH_CODE) or "No other warehouse"
            st.html(vis + f'<div class="vault-note">{others} allocate their full '
                          f'available quantity &mdash; no reserve applied.</div>')


    else:
        reserve_on = False
        reserve_pct = 0
        reserve_map = {}

    # Pack rounding and the default target grid are used by Fashion and by
    # Basics (where the grid is the Default Max Cap). A connection ships only
    # what the DEPTH file asks for, in whole packs, so neither applies there.
    if run_type in (RUN_REPLENISHMENT, RUN_BASICS, RUN_WIDTH):
        # ---- rounding + targets ------------------------------------------------
        c_left, c_right = st.columns([1, 1])

        with c_left:
            st.html('<div class="grp">Pack rounding</div>')
            customise = st.toggle("Override thresholds",
                                  value=P("thresholds_on", False),
                                  help="A remainder at or above the cut rounds up to a full pack.")
            grid_df = pd.DataFrame([{"Country": c, "Threshold %": p}
                                    for c, p in DEFAULT_PACK_THRESHOLD_PCT.items()]
                                   ).sort_values("Country").reset_index(drop=True)
            grid_df = P_rows("thresholds", grid_df)
            if customise:
                edited = st.data_editor(
                    grid_df, key="thr_editor", hide_index=True, use_container_width=True,
                    column_config={
                        "Country": st.column_config.TextColumn("Country", disabled=True),
                        "Threshold %": st.column_config.NumberColumn(
                            "Threshold %", min_value=0, max_value=100, step=5, format="%d%%"),
                    })
                if st.button("Reset thresholds", use_container_width=True):
                    st.session_state.pop("thr_editor", None)
                    st.rerun()
            else:
                edited = grid_df

            pack_thresholds = {}
            for _, r in edited.iterrows():
                v = pd.to_numeric(r["Threshold %"], errors="coerce")
                v = FALLBACK_THRESHOLD_PCT if pd.isna(v) else min(100, max(0, float(v)))
                pack_thresholds[r["Country"]] = v

            groups = {}
            for c, p in sorted(pack_thresholds.items()):
                groups.setdefault(p, []).append(COUNTRY_SHORT.get(c, c))
            blocks = []
            for p, cs in sorted(groups.items()):
                blocks.append(f'<div class="rule"><div class="rule-head">'
                              f'<span class="rule-pct">{p:.0f}%</span>'
                              f'<span class="rule-cs">{" ".join(cs)}</span></div>'
                              f'{threshold_bar(p)}</div>')
            st.html(f'<div class="rules">{"".join(blocks)}</div>')

        with c_right:
            st.html('<div class="grp">Default target stock</div>')
            tgt_customise = st.toggle("Override targets",
                                      value=P("targets_on", False),
                                      help="Used when an Option + Store has no row in DEPTH.")
            tgt_df = pd.DataFrame([{"Country": c, "Default Target Stock": v}
                                   for c, v in DEFAULT_TARGET_STOCK.items()]
                                  ).sort_values("Country").reset_index(drop=True)
            tgt_df = P_rows("targets", tgt_df)
            if tgt_customise:
                tgt_edited = st.data_editor(
                    tgt_df, key="tgt_editor", hide_index=True, use_container_width=True,
                    column_config={
                        "Country": st.column_config.TextColumn("Country", disabled=True),
                        "Default Target Stock": st.column_config.NumberColumn(
                            "Default Target Stock", min_value=0, max_value=999, step=12),
                    })
                if st.button("Reset targets", use_container_width=True):
                    st.session_state.pop("tgt_editor", None)
                    st.rerun()
            else:
                tgt_edited = tgt_df

            default_targets = {}
            for _, r in tgt_edited.iterrows():
                v = pd.to_numeric(r["Default Target Stock"], errors="coerce")
                v = FALLBACK_TARGET_STOCK if pd.isna(v) else max(0, float(v))
                default_targets[r["Country"]] = v

            tgroups = {}
            for c, v in sorted(default_targets.items()):
                tgroups.setdefault(v, []).append(COUNTRY_SHORT.get(c, c))
            tblocks = []
            vmax = max(tgroups) if tgroups else 1
            for v, cs in sorted(tgroups.items()):
                width = 100.0 * v / vmax if vmax else 0
                tblocks.append(
                    f'<div class="rule"><div class="rule-head">'
                    f'<span class="rule-pct">{v:.0f}</span>'
                    f'<span class="rule-cs">{" ".join(cs)}</span></div>'
                    f'<div class="tbar"><span class="tb-up" style="width:{width:.0f}%"></span></div>'
                    f'<div class="tb-ex">{v:.0f} units &middot; rounded to each option\'s own '
                    f'pack size at run time</div></div>')
            st.html(f'<div class="rules">{"".join(tblocks)}</div>')


    else:
        pack_thresholds = dict(DEFAULT_PACK_THRESHOLD_PCT)
        default_targets = dict(DEFAULT_TARGET_STOCK)
        groups = {FALLBACK_THRESHOLD_PCT: []}
        tgroups = {FALLBACK_TARGET_STOCK: []}
        st.html('<div class="grp">Not used on a connection run</div>')
        st.html(
            '<div class="vault-note">Default target stock, pack rounding, the '
            'inventory reserve, weeks of cover and rate of sale are all '
            'replenishment controls. A connection places exactly what the DEPTH '
            'file specifies, in whole packs, into stores that have never traded '
            'the option &mdash; combinations absent from DEPTH are never '
            'connected on a default target.</div>')

    # ---- live config ribbon -------------------------------------------------
    thr_txt = " / ".join(f"{p:.0f}%" for p in sorted(groups))
    tgt_txt = " / ".join(f"{v:.0f}" for v in sorted(tgroups))
    reachable = sum(1 for ch in country_priority.values() if any(w in active_wh for w in ch))
    ribbon.html(f"""
    <div class="ribbon">
      <span class="rb"><b>{len(active_wh)}</b>/{len(reg)} warehouses</span>
      <span class="rb"><b>{reachable}</b>/{len(st.session_state.routing_df)} markets reachable</span>
      <span class="rb">run <b>{run_type}</b></span>
      <span class="rb">refill <b>{refill_mode}</b></span>
      {'' if run_type == RUN_CONNECTION else
       f'<span class="rb">thresholds <b>{thr_txt}</b></span>'
       f'<span class="rb">default target <b>{tgt_txt}</b></span>'
       f'<span class="rb">JAFZA reserve <b>{f"{reserve_pct}%" if reserve_on else "off"}</b></span>'}
      <span class="rb">build <b>{SPEC_VERSION}</b></span>
    </div>""")
# --- Step 2: files --------------------------------------------------------
with st.container(border=True):
    st.html('<div class="step">Step 2 &mdash; Source data</div>')
    st.markdown('<p class="sec-title">Upload the five extracts</p>', unsafe_allow_html=True)
    st.markdown('<p class="sec-sub">DEPTH, SOH and WMS are required. RMS is strongly '
                'recommended (it supplies in-transit stock). SALE is optional &mdash; '
                'supply it to scope the run on a recent period, or omit it and the SOH '
                'lifetime sales are used instead. Files are identified automatically '
                'from their columns, so upload order does not matter.</p>',
                unsafe_allow_html=True)

    uploads = st.file_uploader(
        "Source files (.xlsx or .csv)", type=["xlsx", "xls", "csv", "tsv", "txt"],
        accept_multiple_files=True, label_visibility="collapsed")

    if uploads:
        cache_key = upload_fingerprint(uploads)
        t_read = time.time()
        with st.spinner("Reading and identifying files..."):
            frames, timings, read_warnings = load_sources(uploads, cache_key, SPEC_VERSION)
        read_secs = time.time() - t_read
        st.session_state.read_time = read_secs

        for w in read_warnings:
            st.warning(w)

        _kinds = ["DEPTH", "RMS", "SALE", "SOH", "WMS"]
        if run_type == RUN_WIDTH or "OPLAN" in frames:
            _kinds.append("OPLAN")
        cols = st.columns(len(_kinds))
        for i, kind in enumerate(_kinds):
            label = "OPTION PLAN" if kind == "OPLAN" else kind
            with cols[i]:
                if kind in frames:
                    st.metric(label, f"{len(frames[kind]):,}",
                              help=(f"rows parsed in {timings.get(kind,0):.1f}s"
                                    if kind != "OPLAN" else
                                    "Store x Budget Category rows read from the "
                                    "DEPTH workbook's Option Plan sheet"))
                else:
                    st.metric(label, "—")
        if run_type == RUN_WIDTH and "DEPTH" in frames and "OPLAN" not in frames:
            st.warning("Width Replenishment needs the Option Plan: add an 'Option Plan "
                       "Target' sheet (Budget Category, Store Code, Option Plan) to the "
                       "DEPTH workbook and upload it again.")
        # ---- period of the SALE file -------------------------------------
        # Only asked for when a SALE file is present. Without one the rate of
        # sale comes from the SOH lifetime figure and this does not apply.
        sale_days = None
        if "SALE" in frames:
            st.html('<div class="grp">Sales period</div>')
            sd_l, sd_r = st.columns([1, 1.6])
            with sd_l:
                sale_days = st.number_input(
                    "How many days of sales does this SALE file cover?",
                    min_value=1, max_value=730,
                    value=int(P("sale_days", DEFAULT_SALE_DAYS)), step=1,
                    help="The rate of sale is this file's quantity divided by the "
                         "number of days it covers - or by the days the store has "
                         "actually traded the option, whichever is fewer.")
            with sd_r:
                st.html(
                    f'<div class="vault-note">Rate of sale = SALE quantity &divide; '
                    f'<b>{sale_days:g} days</b>, capped at the days each store has '
                    f'actually held the option. A store that received a line 5 days '
                    f'ago is measured over 5 days, not {sale_days:g} &mdash; otherwise '
                    f'a new line looks far slower than it is. The SOH lifetime figure '
                    f'is not used while a SALE file is attached.</div>')

        cap, btn = st.columns([3, 1])
        with cap:
            st.caption(f"Parsed in {read_secs:.1f}s. Files are cached, so re-running does "
                       f"not re-read them. Build {SPEC_VERSION}.")
        with btn:
            if st.button("Re-read files", use_container_width=True,
                         help="Clears the cached parse and reads the uploads again. Use "
                              "this if a column looks missing after an app update."):
                load_sources.clear()
                st.rerun()

        if st.button("Run Replenishment", type="primary", disabled=not frames):
            sweep_old_audit_files()
            bar, txt = st.empty(), st.empty()

            def progress_cb(frac, label):
                bar.progress(min(1.0, max(0.0, frac)))
                txt.markdown(
                    f"<span style='font-family:JetBrains Mono,monospace;font-size:.8rem;"
                    f"color:#2F6FED;'>{int(frac*100):3d}%</span> "
                    f"<span style='font-size:.86rem;color:#7A88A6;'>{label}</span>",
                    unsafe_allow_html=True)

            try:
                (final, detail, wh_summary, warns, n_defaulted, secs,
                 width_summary) = run_engine(
                    frames, set(active_wh), pack_thresholds, default_targets,
                    reserve_map, refill_mode, country_priority,
                    st.session_state.wh_registry, CURRENT_USER,
                    ros_on, min_ros, cover_bands, ros_min_days, ros_max_days,
                    run_type, conn_method, ALLOWED_STORES, CONSOLIDATE_ON,
                    sale_days, progress_cb, width_method)

                # Remember this panel for the next time this planner signs in.
                _panel = {
                    "run_type": run_type,
                    "refill_mode": refill_mode,
                    "conn_method": conn_method,
                    "width_method": width_method,
                    "ros_on": bool(ros_on),
                    "min_ros": float(min_ros),
                    "ros_min_days": int(ros_min_days),
                    "ros_max_days": int(ros_max_days),
                    "reserve_on": bool(reserve_on),
                    "reserve_pct": int(reserve_pct),
                    "thresholds_on": bool(customise),
                    "targets_on": bool(tgt_customise),
                    "thresholds": [{"Country": c, "Threshold %": v}
                                   for c, v in pack_thresholds.items()],
                    "targets": [{"Country": c, "Default Target Stock": v}
                                for c, v in default_targets.items()],
                    "cover_bands": [
                        {"Country": c, "Increase Up To (wks)": v[0],
                         "Decrease From (wks)": v[1], "Stop From (wks)": v[2],
                         "Increase %": v[3], "Decrease %": v[4]}
                        for c, v in (cover_bands or COVER_BANDS).items()],
                    "routing": st.session_state.routing_df.to_dict("records"),
                    "wh_registry": dict(st.session_state.wh_registry),
                    "sale_days": int(sale_days) if sale_days else None,
                }
                _panel.update({f"wh_{c}": (c in set(active_wh))
                               for c in st.session_state.wh_registry})
                st.session_state.panel_prefs = _panel
                if save_panel(CURRENT_USER, _panel):
                    st.session_state.panel_saved_at = time.strftime("%Y-%m-%d %H:%M")

                st.session_state.final = final
                st.session_state.detail = detail
                st.session_state.wh_summary = wh_summary
                st.session_state.width_summary = width_summary
                st.session_state.summary = summarise(final, detail, wh_summary, n_defaulted)
                st.session_state.runtime = secs
                st.session_state.plan_bytes = to_excel(final, refill_mode)
                # The audit trail can run to a million rows. Holding its CSV in
                # memory needs hundreds of megabytes and is what exhausts a
                # small container, so it is written to disk in chunks and
                # streamed to the browser instead.
                # Replace this user's previous audit file rather than leaving
                # it on disk: only the latest run can be downloaded anyway.
                _old_path = st.session_state.detail_path
                st.session_state.detail_path = write_csv_stream(detail)
                if _old_path and _old_path != st.session_state.detail_path:
                    try:
                        os.remove(_old_path)
                    except OSError:
                        pass

                log_run(run_record(CURRENT_USER, "success", run_type, refill_mode,
                                   final, detail, st.session_state.summary,
                                   secs, read_secs))

                bar.empty(); txt.empty()
                for w in warns:
                    st.warning(w)
                st.success(f"Replenishment complete - {len(final):,} transfer lines in {secs:.1f}s "
                           f"(files parsed in {read_secs:.1f}s).")
            except ValueError as e:
                for k in ("final", "detail", "wh_summary", "summary", "width_summary"):
                    st.session_state[k] = None
                log_run(run_record(CURRENT_USER, "failed", run_type, refill_mode,
                                   error=f"ValueError: {e}"[:300]))
                bar.empty(); txt.empty(); st.error(str(e))
            except Exception as e:
                for k in ("final", "detail", "wh_summary", "summary", "width_summary"):
                    st.session_state[k] = None
                log_run(run_record(CURRENT_USER, "failed", run_type, refill_mode,
                                   error=f"{type(e).__name__}: {e}"[:300]))
                bar.empty(); txt.empty()
                st.error(f"Something went wrong ({type(e).__name__}: {e}).")
                with st.expander("Technical details"):
                    st.code(traceback.format_exc())

# --- Step 3 / 4 -----------------------------------------------------------
if st.session_state.final is not None:
    final = st.session_state.final
    detail = st.session_state.detail
    s = st.session_state.summary

    st.html('<div class="step" style="margin-top:16px;">Step 3 &mdash; Run summary</div>')
    render_kpis(s, st.session_state.runtime)

    with st.container(border=True):
        st.markdown('<p class="sec-title">Warehouse network</p>', unsafe_allow_html=True)
        st.markdown('<p class="sec-sub">What each node shipped, and what it is holding back.</p>',
                    unsafe_allow_html=True)
        st.dataframe(st.session_state.wh_summary, use_container_width=True, hide_index=True)

    with st.container(border=True):
        st.markdown('<p class="sec-title">By country</p>', unsafe_allow_html=True)
        by_c = detail.groupby("Country", as_index=False).agg(
            Lines=("Option", "size"), Need=("Rounded Need", "sum"),
            Allocated=("Allocated Qty", "sum"))
        by_c["Fill %"] = (by_c["Allocated"] / by_c["Need"].replace(0, np.nan) * 100).round(1)
        st.dataframe(by_c, use_container_width=True, hide_index=True)

    ws_ = st.session_state.get("width_summary")
    if ws_ is not None:
        with st.container(border=True):
            st.markdown('<p class="sec-title">Width &mdash; option plan by store and '
                        'category</p>', unsafe_allow_html=True)
            st.markdown('<p class="sec-sub">Healthy options after the Fashion refill, the '
                        'gap to plan, and the new options sent to close it.</p>',
                        unsafe_allow_html=True)
            _rt = detail["Refill Type"].astype(str) if "Refill Type" in detail.columns \
                else pd.Series("", index=detail.index)
            _q = pd.to_numeric(detail["Allocated Qty"], errors="coerce").fillna(0)
            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Depth refill units", f"{int(_q[_rt == REFILL_DEPTH].sum()):,}")
            k2.metric("Width units", f"{int(_q[_rt == REFILL_WIDTH].sum()):,}")
            k3.metric("New option placements",
                      f"{int(ws_['New Options Added'].sum()):,}")
            _short = int((ws_["Gap"].fillna(0) > 0).sum())
            _closed = int(((ws_["Gap"].fillna(0) > 0)
                           & (ws_["Gap Remaining"].fillna(0) <= 0)).sum())
            k4.metric("Gaps closed", f"{_closed:,} of {_short:,}")
            st.dataframe(ws_, use_container_width=True, hide_index=True)
            st.download_button(
                "Download width summary (CSV)",
                data=ws_.to_csv(index=False).encode("utf-8-sig"),
                file_name="gcc_width_summary.csv", mime="text/csv")

    st.html('<div class="step" style="margin-top:24px;">Step 4 &mdash; Export</div>')
    with st.container(border=True):
        head, dl = st.columns([3, 1])
        with head:
            st.markdown('<p class="sec-title">Oracle transfer plan</p>', unsafe_allow_html=True)
            st.markdown('<p class="sec-sub">FROM LOCATION and TO LOCATION are location codes '
                        '(Loc Key), ready to import.</p>', unsafe_allow_html=True)
        with dl:
            st.download_button("Download Transfer Plan", data=st.session_state.plan_bytes,
                               file_name="gcc_replenishment_transfer_plan.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               type="primary", use_container_width=True)
        st.dataframe(final.head(5000), use_container_width=True, hide_index=True)
        if len(final) > 5000:
            st.caption(f"Showing the first 5,000 of {len(final):,} lines. The download has all.")

    with st.expander("Calculation detail - audit trail", expanded=False):
        st.markdown('<p class="sec-sub">Every intermediate column behind the allocation: '
                    'country, sales rank, pipeline, failsafes, pack threshold, source '
                    'warehouse and why.</p>', unsafe_allow_html=True)
        _ap = st.session_state.detail_path
        if _ap and os.path.exists(_ap):
            st.download_button("Download Audit Trail (CSV)",
                               data=open(_ap, "rb"),
                               file_name="gcc_replenishment_audit_trail.csv",
                               mime="text/csv",
                               help="CSV rather than Excel - the audit trail runs to six "
                                    "figures of rows, beyond what a worksheet can hold, and "
                                    "building it as .xlsx would exhaust the app's memory. "
                                    "Opens directly in Excel.")
        else:
            st.warning("Audit trail expired - please run again. Audit files are kept "
                       f"on the server for {AUDIT_MAX_AGE_HOURS} hours after a run.")
        st.dataframe(detail.head(20000), use_container_width=True, hide_index=True)
        if len(detail) > 20000:
            st.caption(f"Showing the first 20,000 of {len(detail):,} rows for page performance.")
