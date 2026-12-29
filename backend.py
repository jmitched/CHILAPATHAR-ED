"""Tabbed ESD dashboard (Daily / Revenue / Billing / Outstanding).

A separate version of seeth_dashboard. Reads the user-supplied public Google
Drive folders and Google Sheet, caches source files, and serves a
self-contained tabbed dashboard.

Run:  python server.py    (or double-click run_dashboard.bat)
"""

from __future__ import annotations
import base64

import csv
import email.utils
import gzip
import hashlib
import io
import json
import os
import pickle
import re
import shutil
import sys
import tempfile
import threading
import time
import urllib.parse
import urllib.request
import warnings
import zipfile
import xml.etree.ElementTree as ET
import webbrowser
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta, timezone

try:
    from flask import Flask, Response, jsonify, request, send_from_directory
except Exception:
    Flask = Response = jsonify = request = send_from_directory = None

warnings.filterwarnings("ignore", message="Workbook contains no default style")

BASE = os.path.dirname(os.path.abspath(__file__))
CACHE = os.path.join(BASE, "cache")
FILES_DIR = os.path.join(CACHE, "files")
PARSED_DIR = os.path.join(CACHE, "parsed")
PARSER_VERSION = "5"
os.makedirs(FILES_DIR, exist_ok=True)
os.makedirs(PARSED_DIR, exist_ok=True)
META_PATH = os.path.join(CACHE, "meta.json")
DATA_PATH = os.path.join(CACHE, "dashboard_data.json")

# ---- Sources supplied by the user -----------------------------------------
# New root folder (remapped): https://drive.google.com/drive/folders/1NfeoCPedcGheKYiqmUJwjFHuD28QN4jM
F_ROOT = "1NfeoCPedcGheKYiqmUJwjFHuD28QN4jM"
F_PERF = "1I0_CO2PkoJEDu752O88IC7T4334N0Ye0"            # APDCL PERFORMANCE REPORT
F_BILL_ROOT = "1UetTtVlXowV2pBBgWFMkthI29EtTQBds"       # BILLING REPORT (ESD sub-folders)
F_OUTSTANDING = "1idS1fCbKUdd8AmimYT8F87y11ZoIHuQN"     # billingPaymentStatus
F_DAILY = "1SBYvqRJT6lbQKA_c1pDmEk1jWYtiwpS0"           # DAILY DATA (year/month/day CSVs)
F_PENDING = "1k-Yz4H9wCTYrfv9aEu1epnn9G6cyDHIg"         # Pending service connection (status-wise CSV/XLS)
F_ANTITHEFT = "1hX_hBzwQC_FQ73gEgO9nKC19qYpM7xyS"  # Antitheft & Arrear Drives monthly sheets folder
# Revenue sheet: prefer the xlsx in the new root folder; fall back to the
# published Google Sheet if the file is unavailable.
SHEET_FILE_ID = "1F8wPtoMcc_G3LahfKkPqmbtv47Gq3VVD"      # NLEC REV DATA.xlsx
F_REV_BILLING = "119-FpuR9YdR_m2fUP0aeb_DKIfmMOtQ0"       # Billing efficiency CSVs (consumers, billing %)
F_REV_COLLECTION = "1sn93Mz5EuPKuOI1OVSb8IbsrBoiWf8ki"    # Collection efficiency CSVs (demand, collection, CE)
F_SMART = "1XW8tUc76UDKh7xcNbHUh6RkrerWZsM_U"             # Smart meter negative balance consumer lists
F_JJM = "1bIQJxLwGQEPJq_30Z3vy0vXKmmhCBLAI"                # JJM consumer lists (CHESD / JESD)
F_PREPAID = "1u668H7QZqlyNmyx_3vEKG-VTU0PlLsTj"            # Prepaid consumer lists (CHESD / JESD)
ERP_PR_SHEET = "16zGe17KJJVJEsJa9W-rcEBDtxHvxIouP"       # ERP ALL PR public sheet
ERP_PR_GID = "2084248634"
ERP_PO_SHEET = "1PkZktO4svi_VVKQLT69Nz1HUOByEF9td"       # ERP ALL PO public sheet
ERP_PO_GID = "192853680"
F_STORE = "1f7Ao071Hd2t79bg16eesoX7i5yoywoDw"            # ERP store stock files
F_ESUVIDHA = "1jAUcSUQcXulosOhnBX5AOU0UNnwj2lPN"        # E-SUVIDHA PERFORMANCE app / saved records folder
ESUVIDHA_LOCAL_DIR = r"F:\OfflineCoding\E SUVIDHA PERFORMANCE"
ESUVIDHA_WORK_NAME = "esuvidha_work.json"
ESUVIDHA_WORK_FALLBACK_ID = "1btbAqiax8XKticm58-hzCbraBNh1cEfm"
ESUVIDHA_REPORT_EXTS = (".xlsx", ".xlsm", ".xls", ".csv")
ERP_LOC_MAP = {"CPED": "CHILAPATHAR ED", "CLSD": "CHILAPATHAR ESD", "JNSD": "JONAI ESD"}
ERP_ACCT_MAP = {"A": "ASSET", "K": "COST CENTER", "D": "SERVICE"}
ERP_PR_COLS = ["PURCHASE REQUISITION NUMBER", "Deletion Indicator", "Item Category",
               "Acct Assignment Cat.", "MATERIAL NO", "DESCRIPTION",
               "Quantity requested", "Storage Location"]
ERP_PO_COLS = ["PO NUMBER", "SUPPLIER", "MATERIAL CODE", "DESCRIPTION",
               "Deletion Indicator", "Item Category", "Acct Assignment Cat.",
               "Storage Location", "Order Quantity", "Order Unit",
               "Still to be invoiced (qty)", "Still to be invoiced (val.)"]
SMART_CAT_SHEET = "1z6xOs18ocpN_jdWw7ToZ43dqc4Jqdrdz"     # APDCL consumer categories and codes
SMART_CAT_GID = "1094177101"
SMART_CAT_PATH = os.path.join(CACHE, "smart_categories.json")
SHEET_ID = "1uYz9cpL0FH53cf13259DsRxfMMtrEZQY"          # legacy NLEC REV DATA sheet fallback
SHEET_TABS = [
    ("BE", "be", "be"),
    ("CE", "ce", "ce"),
    ("AT&C Loss", "atn", "atn"),
]
SHEET_GID = "1244298181"  # AT&C Loss tab in the user's link

ESDS = ("CHILAPATHAR", "JONAI")
ESD_SHEET_NAMES = {"CHILAPATHAR": "Chilapathar ESD", "JONAI": "Jonai ESD"}
AUTO_REFRESH_SECONDS = 15 * 60
UA = {"User-Agent": "Mozilla/5.0 (compatible; ESD-Tabbed-Dashboard/1.0)"}

MONTHS = {
    "january": 1, "jan": 1, "february": 2, "febuary": 2, "feb": 2,
    "march": 3, "mar": 3, "april": 4, "apr": 4, "may": 5,
    "june": 6, "jun": 6, "july": 7, "jul": 7, "august": 8, "aug": 8,
    "september": 9, "sept": 9, "sep": 9, "october": 10, "oct": 10,
    "november": 11, "nov": 11, "december": 12, "dec": 12,
}
MONTH_NAMES = {
    1: "January", 2: "February", 3: "March", 4: "April", 5: "May", 6: "June",
    7: "July", 8: "August", 9: "September", 10: "October", 11: "November", 12: "December",
}

build_lock = threading.Lock()
TOKEN_CACHE = {}
STATE = {"data": None, "built_at": None, "building": False, "last_error": None}
try:
    with open(DATA_PATH, encoding="utf-8") as _f:
        STATE["data"] = json.load(_f)
        STATE["built_at"] = STATE["data"].get("generated_at")
except (OSError, ValueError):
    pass


# ---- Generic helpers ------------------------------------------------------
def urlopen(url, headers=None, method="GET", timeout=90):
    """Open a URL, retrying transient DNS/network failures."""
    req = urllib.request.Request(url, headers=headers or UA, method=method)
    last_error = None
    for attempt in range(5):
        try:
            return urllib.request.urlopen(req, timeout=timeout)
        except Exception as exc:
            last_error = exc
            time.sleep(0.6 * (attempt + 1))
    raise last_error


def num(value):
    if value is None:
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip().replace(",", "").replace("\u00a0", " ").strip()
    if not s or s in ("-", "N/A", "NA"):
        return 0.0
    m = re.search(r"-?\d+(?:\.\d+)?", s.replace("%", ""))
    return float(m.group()) if m else 0.0


def optional_num(value):
    """Like num(), but blanks / #ERROR! remain None instead of 0."""
    s = clean(value)
    if not s or "#error" in s.lower() or s in ("-", "N/A", "NA"):
        return None
    m = re.search(r"-?\d+(?:\.\d+)?", s.replace(",", ""))
    return float(m.group()) if m else None


def clean(value):
    if value is None:
        return ""
    return str(value).replace("\r", " ").replace("\n", " ").strip()


def month_year(text):
    m = re.search(r"([A-Za-z]+)[_\s-]+(\d{4})", clean(text))
    if not m:
        return None
    month = MONTHS.get(m.group(1).lower())
    return (int(m.group(2)), month) if month else None


def key_of(year, month):
    return f"{year:04d}-{month:02d}"


def parse_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    s = clean(value)[:10]
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def months_elapsed(d, today):
    if not d:
        return None
    n = (today.year - d.year) * 12 + (today.month - d.month)
    if today.day < d.day:
        n -= 1
    return max(n, 0)


def load_meta():
    try:
        with open(META_PATH, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_meta(meta):
    with open(META_PATH, "w", encoding="utf-8") as f:
        json.dump(meta, f)


# ---- Drive discovery / cache ----------------------------------------------
def list_folder(folder_id):
    html = urlopen(
        f"https://drive.google.com/embeddedfolderview?id={folder_id}", timeout=40
    ).read().decode("utf-8", "replace")
    entries = []
    for m in re.finditer(
        r'id="entry-([A-Za-z0-9_-]+)"[\s\S]{0,2000}?flip-entry-title">([^<]+)</div>', html
    ):
        entries.append({"id": m.group(1), "name": clean(m.group(2))})
    return entries


ROOT_RESOLVED = False


def resolve_root_sources(force=False):
    """Resolve source folder/file IDs from the remapped root Drive folder."""
    global F_PERF, F_BILL_ROOT, F_OUTSTANDING, F_DAILY, SHEET_FILE_ID, ROOT_RESOLVED
    if ROOT_RESOLVED and not force:
        return
    try:
        entries = list_folder(F_ROOT)
    except Exception:
        return
    if not entries:
        return
    targets = {
        "apdcl performance report": "F_PERF",
        "billing report": "F_BILL_ROOT",
        "billingpaymentstatus": "F_OUTSTANDING",
        "daily data": "F_DAILY",
    }
    for entry in entries:
        name = clean(entry["name"]).lower()
        key = targets.get(name)
        if key:
            globals()[key] = entry["id"]
        elif "nlec rev data" in name and name.endswith((".xlsx", ".xls", ".csv")):
            SHEET_FILE_ID = entry["id"]
    ROOT_RESOLVED = True


def walk_files(folder_id, extensions, name_contains=None, max_depth=5):
    """Recursively collect files from a Drive folder tree, keeping folder paths.

    The tree is discovered at runtime, so adding a folder such as ``2027`` or a
    new month level does not require a code change.
    """
    exts = tuple(x.lower() for x in extensions)
    found, seen_folders, seen_files = [], {folder_id}, set()
    level = [(folder_id, 0, ())]
    while level:
        with ThreadPoolExecutor(max_workers=min(8, len(level))) as pool:
            listings = list(pool.map(lambda item: list_folder(item[0]), level))
        next_level = []
        for (fid, depth, path), entries in zip(level, listings):
            for e in entries:
                name = e["name"]
                lower = name.lower()
                if lower.endswith(exts) and (not name_contains or name_contains in lower):
                    if e["id"] not in seen_files:
                        seen_files.add(e["id"])
                        found.append({**e, "path": list(path)})
                elif depth < max_depth and not re.search(r"\.[A-Za-z0-9]{2,5}$", name):
                    if e["id"] not in seen_folders:
                        seen_folders.add(e["id"])
                        next_level.append((e["id"], depth + 1, path + (name,)))
        level = next_level
    found.sort(key=lambda x: (x["name"].lower(), x["id"]))
    return found


# Drive file/folder name aliases for ESD recognition (option).
ESD_ALIASES = {
    "CHILAPATHAR": ["chilapathar esd", "chilapathar", "chesd"],
    "JONAI": ["jonai esd", "jonai", "jesd"],
}

def esd_from_text(text):
    lower = clean(text).lower()
    for esd, aliases in ESD_ALIASES.items():
        if any(a in lower for a in aliases):
            return esd
    return None


def esd_from_path(name, path=None):
    for text in [name] + list(reversed(path or [])):
        esd = esd_from_text(text)
        if esd:
            return esd
    return None


def discover():
    """Return {perf, billing, outstanding} lists of (id, name, esd)."""
    resolve_root_sources()
    found = {"perf": [], "billing": [], "outstanding": []}

    # Files may be nested under year/month folders; never hard-code years.
    for e in walk_files(F_PERF, (".csv",), "performance_report"):
        found["perf"].append((e["id"], e["name"], None))

    for e in walk_files(F_BILL_ROOT, (".xls", ".xlsx")):
        esd = esd_from_path(e["name"], e.get("path"))
        if esd:
            found["billing"].append((e["id"], e["name"], esd))

    for e in walk_files(F_OUTSTANDING, (".csv", ".xls", ".xlsx")):
        esd = esd_from_path(e["name"], e.get("path"))
        if esd:
            found["outstanding"].append((e["id"], e["name"], esd))

    found["pending"] = []
    for e in walk_files(F_PENDING, (".csv", ".xls", ".xlsx")):
        esd = esd_from_path(e["name"], e.get("path"))
        if not esd:
            nm = (e.get("name") or "").upper()
            if "CHILA" in nm or "CHESD" in nm: esd = "CHILAPATHAR"
            elif "JONAI" in nm or "JESD" in nm: esd = "JONAI"
        if esd:
            found["pending"].append((e["id"], e["name"], esd))
    return found


# ---- Daily sub-division report (new source) --------------------------------
def norm_name(value):
    """Normalise a sub-division / column name for fuzzy header matching."""
    return re.sub(r"[^a-z0-9]+", "", clean(value).lower())


DAILY_ESD_KEYS = {
    "chilapathar": "Chilapathar ESD",
    "chesd": "Chilapathar ESD",
    "jonai": "Jonai ESD",
    "jesd": "Jonai ESD",
    "nlakhimpur": "North Lakhimpur ESD",
    "bihpuria": "Bihpuria ESD",
    "nowboicha": "Nowboibha ESD",
    "nowboibha": "Nowboibha ESD",
    "dhemaji": "Dhemaji ESD",
    "dhakuakhana": "Dhakhuakhana ESD",
    "ghilamara": "Ghilamara ESD",
}
DAILY_NLEC_ORDER = [
    "North Lakhimpur ESD", "Bihpuria ESD", "Nowboibha ESD", "Dhemaji ESD",
    "Ghilamara ESD", "Dhakhuakhana ESD", "Chilapathar ESD", "Jonai ESD",
]


def rev_metric_sources():
    """Monthly billing / collection efficiency CSVs used by the Revenue tab."""
    out = []
    for folder, kind in ((F_REV_BILLING, "rev-billing"), (F_REV_COLLECTION, "rev-collection")):
        try:
            for entry in list_folder(folder):
                if entry["name"].lower().endswith(".csv"):
                    out.append((entry["id"], entry["name"], kind))
        except Exception as exc:
            print(f"[{datetime.now():%H:%M:%S}] revenue source folder unavailable {folder}: {exc}",
                  file=sys.stderr)
    return out


def parse_rev_metric(local, name, kind):
    """Return [(esd, YYYY-MM, record)] for one billing / collection CSV."""
    my = month_year(name)
    if not my:
        return []
    key = key_of(*my)
    with open(local, "rb") as f:
        rows = list(csv.reader(io.StringIO(f.read().decode("utf-8-sig", "replace"))))
    if not rows:
        return []
    col = {clean(h).lower(): i for i, h in enumerate(rows[0])}

    def get(row, field):
        i = col.get(field.lower())
        return row[i] if i is not None and i < len(row) else ""

    out = []
    for row in rows[1:]:
        esd = esd_from_text(get(row, "Sub Division") or get(row, "Sub Division Name"))
        if not esd:
            continue
        if kind == "rev-billing":
            rec = {
                "total_consumers": num(get(row, "Total Consumers")),
                "billable_consumers": num(get(row, "Billable Consumer")),
                "consumer_billed": num(get(row, "Billed Consumer")),
                "billing_pct": num(get(row, "Billing %")),
            }
        else:
            rec = {
                "current_demand": num(get(row, "Current Demand")),
                "total_collection": num(get(row, "Total Collection")),
                "ce": optional_num(get(row, "Efficiency %")),
            }
        out.append((esd, key, rec))
    return out


def smart_category_map():
    """Category code -> display name from the APDCL category sheet.

    Falls back to the last saved copy when the sheet is unreachable."""
    url = (f"https://docs.google.com/spreadsheets/d/{SMART_CAT_SHEET}/gviz/tq"
           f"?tqx=out:csv&gid={SMART_CAT_GID}")
    mapping = {}
    try:
        text = urlopen(url, timeout=60).read().decode("utf-8-sig", "replace")
        for row in csv.reader(io.StringIO(text)):
            if len(row) >= 4 and row[1].strip() and row[3].strip():
                mapping[row[1].strip()] = clean(row[3])
        if mapping:
            with open(SMART_CAT_PATH, "w", encoding="utf-8") as f:
                json.dump(mapping, f)
    except Exception as exc:
        print(f"[{datetime.now():%H:%M:%S}] category sheet unavailable: {exc}", file=sys.stderr)
    if not mapping:
        try:
            with open(SMART_CAT_PATH, encoding="utf-8") as f:
                mapping = json.load(f)
        except (OSError, ValueError):
            mapping = {}
    return mapping


def discover_smart():
    """Consumer-list CSVs in the smart meter negative balance folder."""
    out = []
    try:
        for entry in list_folder(F_SMART):
            if entry["name"].lower().endswith(".csv"):
                out.append((entry["id"], entry["name"]))
    except Exception as exc:
        print(f"[{datetime.now():%H:%M:%S}] smart meter folder unavailable: {exc}", file=sys.stderr)
    return out


def parse_smart_file(local, name):
    """Return [esd, consumer, name, category code, department, balance, last recharge]."""
    with open(local, "rb") as f:
        rows = list(csv.reader(io.StringIO(f.read().decode("utf-8-sig", "replace"))))
    if not rows:
        return []
    col = {clean(h).lower(): i for i, h in enumerate(rows[0])}

    def get(row, field):
        i = col.get(field.lower())
        return row[i] if i is not None and i < len(row) else ""

    esd = esd_from_text(name) or ""
    out = []
    for row in rows[1:]:
        consumer = clean(get(row, "Consumer No"))
        if not consumer:
            continue
        raw_date = clean(get(row, "Last Recharge Date"))
        try:
            last = datetime.strptime(raw_date[:10], "%d/%m/%Y").date().isoformat()
        except ValueError:
            last = ""
        out.append([esd, consumer, clean(get(row, "Consumer Name")),
                    clean(get(row, "Category Code")), clean(get(row, "Department Name")),
                    num(get(row, "Current Balance")), last])
    return out


def discover_jjm():
    """JJM consumer list workbooks (CHESD / JESD)."""
    out = []
    try:
        for entry in list_folder(F_JJM):
            if entry["name"].lower().endswith((".xlsx", ".xls", ".csv")):
                out.append((entry["id"], entry["name"]))
    except Exception as exc:
        print(f"[{datetime.now():%H:%M:%S}] JJM folder unavailable: {exc}", file=sys.stderr)
    return out


def discover_prepaid():
    """Prepaid consumer list workbooks (CHESD / JESD)."""
    out = []
    try:
        for entry in list_folder(F_PREPAID):
            if entry["name"].lower().endswith((".xlsx", ".xls", ".csv")):
                out.append((entry["id"], entry["name"]))
    except Exception as exc:
        print(f"[{datetime.now():%H:%M:%S}] Prepaid folder unavailable: {exc}", file=sys.stderr)
    return out


def parse_consumer_list(local, name, esd_override=None):
    """Consumer rows from a JJM / prepaid list: [(digits, record), ...]."""
    rows = workbook_rows(local, 40)
    if not rows:
        return []
    headers = [clean(h) for h in rows[0]]
    col = {h.lower(): i for i, h in enumerate(headers) if h}
    idx = col.get("consumer no")
    if idx is None:
        return []
    esd = esd_override or esd_from_text(name) or ""
    out = []
    for row in rows[1:]:
        value = clean(row[idx]) if idx < len(row) else ""
        digits = re.sub(r"\D", "", value)
        if not digits:
            continue
        rec = {"ESD": esd, "Source File": name}
        for h, i in col.items():
            if i < len(row):
                rec[headers[i]] = clean(row[i])
        out.append((digits, rec))
    return out


def parse_jjm_file(local, name):
    """Backward-compatible wrapper for JJM consumer lists."""
    return [rec for _digits, rec in parse_consumer_list(local, name)]


def parse_outstanding_rows(local, name, esd):
    """Full consumer rows from billingPaymentStatus, keyed by digits-only ID."""
    rows = workbook_rows(local, 39)
    if not rows:
        return {}
    headers = [clean(h) for h in rows[0]]
    col = {h.lower(): i for i, h in enumerate(headers) if h}
    idx = col.get("consumer no")
    if idx is None:
        return {}
    out = {}
    for row in rows[1:]:
        digits = re.sub(r"\D", "", clean(row[idx]) if idx < len(row) else "")
        if not digits:
            continue
        rec = {"ESD": esd, "Source File": name}
        for h, i in col.items():
            if i < len(row):
                rec[headers[i]] = clean(row[i])
        out[digits] = rec
    return out


def parse_erp_pr(local):
    """Parse the ERP ALL PR sheet into item rows with forward-filled PR numbers."""
    with open(local, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))
    if not rows:
        return {"cols": ERP_PR_COLS, "rows": [], "summary": {"locations": [], "total_materials": 0, "total_items": 0}}
    hdr = [clean(h) for h in rows[0]]
    idx = {h: i for i, h in enumerate(hdr) if h}

    def get(r, col):
        i = idx.get(col)
        return clean(r[i]) if i is not None and i < len(r) else ""

    out = []
    current_pr = ""
    for r in rows[1:]:
        first = get(r, "Item of requisition")
        m = re.search(r"Purchase Requisition\s+(\d+)", first, re.I)
        if m:
            current_pr = m.group(1)
            continue
        if not any(clean(c) for c in r):
            continue
        if not (get(r, "Processing status") or get(r, "Item Category") or
                get(r, "Material") or get(r, "Short Text")):
            continue
        acct = get(r, "Acct Assignment Cat.")
        loc = get(r, "Storage Location")
        out.append({
            "PURCHASE REQUISITION NUMBER": current_pr,
            "Deletion Indicator": get(r, "Deletion Indicator"),
            "Item Category": get(r, "Item Category"),
            "Acct Assignment Cat.": ERP_ACCT_MAP.get(acct.upper(), acct),
            "MATERIAL NO": get(r, "Material"),
            "DESCRIPTION": get(r, "Short Text"),
            "Quantity requested": get(r, "Quantity requested"),
            "Storage Location": ERP_LOC_MAP.get(loc.upper(), loc),
        })
    locs = []
    for code, label in ERP_LOC_MAP.items():
        items = [r for r in out if r["Storage Location"] == label]
        locs.append({"code": code, "location": label,
                     "materials": sum(1 for r in items if r["MATERIAL NO"]),
                     "items": len(items)})
    unassigned = [r for r in out if r["Storage Location"] not in ERP_LOC_MAP.values()]
    if unassigned:
        locs.append({"code": "", "location": "OTHER / UNASSIGNED",
                     "materials": sum(1 for r in unassigned if r["MATERIAL NO"]),
                     "items": len(unassigned)})
    summary = {"locations": locs,
               "total_materials": sum(1 for r in out if r["MATERIAL NO"]),
               "total_items": len(out)}
    return {"cols": ERP_PR_COLS, "rows": out, "summary": summary}


def erp_iso_date(value):
    """Normalise SAP/Sheet date strings (M/D/YYYY, D/M/YYYY, ISO) to YYYY-MM-DD."""
    s = clean(value)
    if not s:
        return ""
    for fmt in ("%m/%d/%Y", "%d/%m/%Y", "%Y-%m-%d", "%d.%m.%Y", "%d-%b-%Y"):
        try:
            return datetime.strptime(s[:10], fmt).date().isoformat()
        except ValueError:
            continue
    m = re.search(r"(\d{4})-(\d{2})-(\d{2})", s)
    return m.group(0) if m else ""


def parse_erp_po(local):
    """Parse the ERP ALL PO sheet into item rows with mapped codes."""
    with open(local, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))
    if not rows:
        return {"cols": ERP_PO_COLS, "rows": []}
    hdr = [clean(h) for h in rows[0]]
    idx = {h: i for i, h in enumerate(hdr) if h}

    def get(r, col):
        i = idx.get(col)
        return clean(r[i]) if i is not None and i < len(r) else ""

    out = []
    for r in rows[1:]:
        item = get(r, "Item")
        if not re.fullmatch(r"\d+", item):
            continue
        acct = get(r, "Acct Assignment Cat.")
        loc = get(r, "Storage Location")
        out.append({
            "PO NUMBER": get(r, "Purchasing Document"),
            "SUPPLIER": get(r, "Supplier/Supplying Plant"),
            "MATERIAL CODE": get(r, "Material"),
            "DESCRIPTION": get(r, "Short Text"),
            "Deletion Indicator": get(r, "Deletion Indicator"),
            "Item Category": get(r, "Item Category"),
            "Acct Assignment Cat.": ERP_ACCT_MAP.get(acct.upper(), acct),
            "Storage Location": ERP_LOC_MAP.get(loc.upper(), loc),
            "Order Quantity": get(r, "Order Quantity"),
            "Order Unit": get(r, "Order Unit"),
            "Still to be invoiced (qty)": get(r, "Still to be invoiced (qty)"),
            "Still to be invoiced (val.)": get(r, "Still to be invoiced (val.)"),
            "_doc_date": erp_iso_date(get(r, "Document Date")),
        })
    return {"cols": ERP_PO_COLS, "rows": out}


def parse_store_file(local, name):
    """Material-wise store stock with mapped storage location names."""
    rows = workbook_rows(local, 60)
    if not rows:
        return {"cols": [], "rows": []}
    raw_headers = [clean(h) for h in rows[0]]
    while raw_headers and not raw_headers[-1]:
        raw_headers.pop()
    seen, cols = set(), []
    for i, h in enumerate(raw_headers):
        label = h or f"Column {i + 1}"
        unique = label
        n = 2
        while unique in seen:
            unique = f"{label} ({n})"
            n += 1
        seen.add(unique)
        cols.append((i, unique))
    out = []
    for r in rows[1:]:
        rec = {}
        for i, label in cols:
            v = clean(r[i]) if i < len(r) else ""
            if label == "Storage Location":
                v = ERP_LOC_MAP.get(v.upper(), v)
            rec[label] = v
        if any(rec.values()):
            out.append(rec)
    return {"cols": [label for _, label in cols], "rows": out}


def build_erp(meta, force, sources):
    """Fetch and parse ALL PR, ALL PO and the three store stock workbooks."""
    pr_url = f"https://docs.google.com/spreadsheets/d/{ERP_PR_SHEET}/export?format=csv&gid={ERP_PR_GID}"
    po_url = f"https://docs.google.com/spreadsheets/d/{ERP_PO_SHEET}/export?format=csv&gid={ERP_PO_GID}"
    pr_local = acquire_public_csv("erp-pr", pr_url, "ERP ALL PR", meta, force)
    po_local = acquire_public_csv("erp-po", po_url, "ERP ALL PO", meta, force)
    pr = parsed_result("erp-pr", meta, "erp-pr", pr_url, lambda: parse_erp_pr(pr_local))
    po = parsed_result("erp-po", meta, "erp-po", po_url, lambda: parse_erp_po(po_local))
    sources.append({"kind": "ERP ALL PR", "name": "Purchase Requisition", "id": ERP_PR_SHEET})
    sources.append({"kind": "ERP ALL PO", "name": "Purchase Order", "id": ERP_PO_SHEET})
    stores = {}
    store_tokens = {}
    try:
        entries = list_folder(F_STORE)
    except Exception as exc:
        print(f"[{datetime.now():%H:%M:%S}] ERP store folder unavailable: {exc}", file=sys.stderr)
        entries = []
    for entry in entries:
        name = clean(entry["name"])
        if not name.lower().endswith((".xlsx", ".xls", ".csv")):
            continue
        label = re.sub(r"\.(xlsx|xls|csv)$", "", name, flags=re.I).strip()
        try:
            local = acquire(entry["id"], name, "erp-store", meta, force)
            stores[label] = parsed_result(entry["id"], meta, "erp-store", name,
                                          lambda p=local, n=name: parse_store_file(p, n))
            store_tokens[label] = {"id": entry["id"], "name": name,
                                   "token": meta.get(entry["id"], {}).get("token")}
            sources.append({"kind": f"ERP Store · {label}", "name": name, "id": entry["id"]})
        except Exception as exc:
            print(f"[{datetime.now():%H:%M:%S}] ERP store {name} unavailable: {exc}", file=sys.stderr)
    return {"pr": pr, "po": po, "stores": stores,
            "loc_map": ERP_LOC_MAP, "acct_map": ERP_ACCT_MAP,
            "tokens": {"pr": meta.get("erp-pr", {}).get("token"),
                       "po": meta.get("erp-po", {}).get("token"),
                       "stores": store_tokens}}


def daily_sources():
    """Discover dated CSVs in the year / month / day folder tree.

    A date can have more than one CSV (sub-division details and a separate
    UNITS BILLED file), so files are grouped by date.
    """
    resolve_root_sources()
    grouped = {}
    for year_entry in list_folder(F_DAILY):
        if re.search(r"\.[A-Za-z0-9]{2,5}$", year_entry["name"]):
            continue
        ym = re.search(r"(20\d{2})", year_entry["name"])
        fallback_year = int(ym.group(1)) if ym else None
        for month_entry in list_folder(year_entry["id"]):
            if re.search(r"\.[A-Za-z0-9]{2,5}$", month_entry["name"]):
                continue
            month = next((MONTHS[w] for w in clean(month_entry["name"]).lower().split()
                          if w in MONTHS), None)
            ym = re.search(r"(20\d{2})", month_entry["name"])
            year = int(ym.group(1)) if ym else fallback_year
            if not month or not year:
                continue
            for entry in list_folder(month_entry["id"]):
                m = re.match(r"^(\d{1,2})\.csv$", entry["name"], re.I)
                if not m:
                    continue
                day = int(m.group(1))
                key = f"{year:04d}-{month:02d}-{day:02d}"
                rec = grouped.setdefault(key, {"date": key, "year": year,
                                               "month": month, "day": day, "files": []})
                rec["files"].append({"id": entry["id"], "name": entry["name"]})
    return [grouped[k] for k in sorted(grouped)]


def parse_daily(local, source):
    """Parse one daily CSV into the requested ESD-level metrics."""
    with open(local, "rb") as f:
        rows = list(csv.reader(io.StringIO(f.read().decode("utf-8-sig", "replace"))))
    if not rows:
        return None
    col = {norm_name(h): i for i, h in enumerate(rows[0])}
    recs = {}

    def g(row, field):
        i = col.get(norm_name(field))
        return row[i] if i is not None and i < len(row) else ""

    for row in rows[1:]:
        name = clean(g(row, "Sub Division Name"))
        esd = DAILY_ESD_KEYS.get(norm_name(name))
        if not esd:
            continue
        billed = num(g(row, "Total Billed"))
        paid = num(g(row, "Paid Consumer Count (Consolidated)"))
        recs[esd] = {
            "esd": esd,
            "name": name,
            "total_consumer": num(g(row, "Total Consumer")),
            "billable_consumer": num(g(row, "Total Billable Consumer")),
            "total_billed": billed,
            "units_billed_mu": optional_num(g(row, "UNITS BILLED (MU)")),
            "billing_pct": num(g(row, "Billing %")),
            "arrear_demand": num(g(row, "Arread Demand")),
            "current_demand": num(g(row, "Currend Demand")),
            "arrear_collection": num(g(row, "Arrear Collection (Consolidated)")),
            "total_collection": num(g(row, "Total Collection")),
            "paid_count": paid,
            "paid_pct": round(paid / billed * 100, 2) if billed else None,
            "collection_pct": num(g(row, "Collection %")),
        }
    if not recs:
        return None
    return {
        "date": source["date"],
        "label": f"{source['day']} {MONTH_NAMES[source['month']]} {source['year']}",
        "file": source.get("name", ""),
        "ed": {esd: recs[esd] for esd in ("Chilapathar ESD", "Jonai ESD") if esd in recs},
        "nlec": [recs[esd] for esd in DAILY_NLEC_ORDER if esd in recs],
    }


def parse_daily_units(local):
    """Parse a separate UNITS BILLED CSV into {ESD: value}."""
    with open(local, "rb") as f:
        rows = list(csv.reader(io.StringIO(f.read().decode("utf-8-sig", "replace"))))
    if not rows:
        return {}
    col = {norm_name(h): i for i, h in enumerate(rows[0])}
    unit_col = next((i for h, i in col.items() if "unitsbilled" in h), None)
    if unit_col is None:
        return {}
    out = {}
    for row in rows[1:]:
        for h, i in col.items():
            esd = DAILY_ESD_KEYS.get(h)
            if not esd or i == unit_col or i >= len(row):
                continue
            value = optional_num(row[i])
            if value is not None:
                out[esd] = value
    return out


def build_daily_entry(entry, meta, force, sources):
    """Load every CSV for one date and return the merged daily snapshot."""
    detail = None
    units = {}
    for f in entry["files"]:
        local = acquire(f["id"], f["name"], "daily", meta, force)
        candidate = parse_daily(local, entry)
        if candidate and not detail:
            detail = candidate
            sources.append({"kind": f"Daily sub-division report · {candidate['label']}",
                            "name": f["name"], "id": f["id"]})
        units.update(parse_daily_units(local))
    if not detail:
        # A details CSV may be replaced by a UNITS BILLED CSV in Drive; keep
        # using the previously cached details snapshot for the same day.
        for file_id, info in meta.items():
            if info.get("kind") not in ("daily", "daily-detail"):
                continue
            m = re.match(r"^(\d{1,2})\.csv$", info.get("name", ""), re.I)
            if not m or int(m.group(1)) != entry["day"]:
                continue
            local = os.path.join(FILES_DIR, f"{file_id}.bin")
            if not os.path.exists(local):
                continue
            candidate = parse_daily(local, entry)
            if candidate:
                detail = candidate
                sources.append({"kind": f"Daily sub-division report · {candidate['label']} (cached)",
                                "name": info["name"], "id": file_id})
                break
    if detail and units:
        for rec in list(detail["ed"].values()) + detail["nlec"]:
            if rec["esd"] in units:
                rec["units_billed_mu"] = units[rec["esd"]]
        sources.append({"kind": f"Daily units billed · {detail['label']}",
                        "name": "UNITS BILLED", "id": "daily-units"})
    return detail


TAB_SOURCE_KINDS = {
    "daily": ("daily",),
    "revenue": ("perf", "sheet-file", "sheet", "rev-billing", "rev-collection"),
    "billing": ("billing",),
    "outstanding": ("outstanding",),
    "smart": ("smart",),
    "data": ("pending", "jjm", "prepaid", "smart", "erp-pr", "erp-po", "erp-store", "esuvidha"),
}


def token_modified(token):
    """Drive Last-Modified (ISO) from a saved "size|Last-Modified" token."""
    part = str(token or "").split("|", 1)[-1].strip()
    try:
        return email.utils.parsedate_to_datetime(part).astimezone(timezone.utc).isoformat()
    except (TypeError, ValueError):
        return None


def head_token(file_id, url=None):
    url = url or f"https://drive.usercontent.google.com/download?id={file_id}&export=download&confirm=t"
    try:
        h = urlopen(url, method="HEAD", timeout=40)
        token = f"{h.headers.get('Content-Length')}|{h.headers.get('Last-Modified') or h.headers.get('ETag')}"
        h.close()
        return token
    except Exception:
        return None


def prefetch_tokens(entries, meta, force=False):
    TOKEN_CACHE.clear()
    ids = {item[0] for item in entries}

    def check(fid):
        TOKEN_CACHE[fid] = None if force else head_token(fid)

    with ThreadPoolExecutor(max_workers=12) as pool:
        list(pool.map(check, ids))


def acquire_all(items, meta, force=False):
    """Download or confirm every source file in parallel before parsing."""
    def run(item):
        file_id, name, kind = item
        acquire(file_id, name, kind, meta, force)

    with ThreadPoolExecutor(max_workers=8) as pool:
        list(pool.map(run, items))


def parsed_result(file_id, meta, kind, extra, parse):
    """Return the parsed result for a source file, reusing the saved copy
    while the Drive file (timestamp and size) and parser version are unchanged."""
    info = meta.get(file_id, {})
    sig = f"{PARSER_VERSION}|{info.get('fetched')}|{info.get('size')}|{extra}"
    path = os.path.join(PARSED_DIR, f"{file_id}.{kind}.pkl")
    try:
        with open(path, "rb") as f:
            cached = pickle.load(f)
        if cached.get("sig") == sig:
            return cached["result"]
    except Exception:
        pass
    result = parse()
    try:
        tmp = path + ".part"
        with open(tmp, "wb") as f:
            pickle.dump({"sig": sig, "result": result}, f)
        os.replace(tmp, path)
    except Exception:
        pass
    return result


def acquire(file_id, name, kind, meta, force=False):
    local = os.path.join(FILES_DIR, f"{file_id}.bin")
    url = f"https://drive.usercontent.google.com/download?id={file_id}&export=download&confirm=t"
    token = TOKEN_CACHE.get(file_id, "__unknown__")
    cached = meta.get(file_id, {})
    if not force and token not in (None, "__unknown__") and token == cached.get("token") and os.path.exists(local):
        return local
    last_error = None
    for attempt in range(3):
        try:
            with urlopen(url, timeout=180) as r:
                data = r.read()
                token = f"{r.headers.get('Content-Length')}|{r.headers.get('Last-Modified')}"
            if len(data) < 10 or b"<title>Google Drive" in data[:4000]:
                raise RuntimeError("unexpected Drive response")
            tmp = local + ".part"
            with open(tmp, "wb") as f:
                f.write(data)
            os.replace(tmp, local)
            meta[file_id] = {
                "token": token, "name": name, "kind": kind,
                "size": len(data), "fetched": datetime.now(timezone.utc).isoformat(),
            }
            return local
        except Exception as exc:
            last_error = exc
            time.sleep(1 + attempt)
    raise RuntimeError(f"download failed for {name}: {last_error}")


# ---- E-SUVIDHA PERFORMANCE (mapped to F_ESUVIDHA Drive folder) -------------
ESUVIDHA_DEFAULT_RULES = {
    "meter_keywords": ["edited-correct fetch", "edited correct fetch", "no change"],
    "response_keywords": ["no fetch", "defective", "inaccessible"],
}


def esuvidha_normalise_state(raw):
    """Normalise esuvidha_work.json to {records, rules, last_circle}."""
    raw = raw if isinstance(raw, dict) else {}
    rules = raw.get("rules") if isinstance(raw.get("rules"), dict) else {}
    records = []
    for rec in raw.get("records", []) or []:
        if not isinstance(rec, dict):
            continue
        item = {
            "id": str(rec.get("id") or ""),
            "circle": str(rec.get("circle") or ""),
            "month": str(rec.get("month") or ""),
            "year": str(rec.get("year") or ""),
            "bidder": str(rec.get("bidder") or "M/s Pragyaware Informatics Pvt. Ltd."),
            "y": int(num(rec.get("y"))),
            "a": int(num(rec.get("a"))),
            "b": int(num(rec.get("b"))),
            "x": int(num(rec.get("x"))),
            "e": int(num(rec.get("e"))),
            "f": int(num(rec.get("f"))),
            "signature": str(rec.get("signature") or ""),
            "date": str(rec.get("date") or ""),
            "seal_path": str(rec.get("seal_path") or ""),
            "notes": str(rec.get("notes") or ""),
            "source_file": str(rec.get("source_file") or ""),
            "sample_decisions": dict(rec.get("sample_decisions") or {}),
        }
        item["c"] = (item["b"] / item["a"]) * 100.0 if item["a"] > 0 else 0.0
        item["d"] = (item["f"] / item["e"]) * 100.0 if item["e"] > 0 else 0.0
        item["sla"] = (item["c"] + item["d"]) / 2.0
        records.append(item)
    return {
        "records": records,
        "rules": {
            "meter_keywords": list(rules.get("meter_keywords") or ESUVIDHA_DEFAULT_RULES["meter_keywords"]),
            "response_keywords": list(rules.get("response_keywords") or ESUVIDHA_DEFAULT_RULES["response_keywords"]),
        },
        "last_circle": str(raw.get("last_circle") or ""),
    }


def discover_esuvidha():
    """Find the esuvidha_work.json inside the mapped E-SUVIDHA Drive folder."""
    try:
        files = walk_files(F_ESUVIDHA, (".json",), max_depth=4)
    except Exception as exc:
        print(f"[{datetime.now():%H:%M:%S}] E-Suvidha folder listing failed: {exc}", file=sys.stderr)
        files = []
    work = next((f for f in files if clean(f["name"]).lower() == ESUVIDHA_WORK_NAME), None)
    reports = [f for f in files if clean(f["name"]).lower().endswith(ESUVIDHA_REPORT_EXTS)]
    return {
        "work": {"id": work["id"], "name": work["name"]} if work else
                {"id": ESUVIDHA_WORK_FALLBACK_ID, "name": ESUVIDHA_WORK_NAME},
        "reports": [{"id": f["id"], "name": f["name"]} for f in reports],
        "folder_id": F_ESUVIDHA,
    }


def load_esuvidha_state(meta, force=False):
    """Load saved E-Suvidha state from the mapped Drive folder, importing the
    local F:\\OfflineCoding\\E SUVIDHA PERFORMANCE work file when it is newer
    or contains records that Drive does not have yet."""
    info = discover_esuvidha()
    work = info["work"]
    state = {"records": [], "rules": dict(ESUVIDHA_DEFAULT_RULES), "last_circle": ""}
    remote_ok = False
    remote_modified = None
    try:
        local = acquire(work["id"], work["name"], "esuvidha", meta, force)
        with open(local, "r", encoding="utf-8") as f:
            state = esuvidha_normalise_state(json.load(f))
        remote_ok = True
        remote_modified = token_modified(meta.get(work["id"], {}).get("token"))
    except Exception as exc:
        print(f"[{datetime.now():%H:%M:%S}] E-Suvidha Drive state unavailable: {exc}", file=sys.stderr)

    local_dir = ESUVIDHA_LOCAL_DIR
    local_work = os.path.join(local_dir, "data", ESUVIDHA_WORK_NAME)
    local_reports = []
    if os.path.isdir(local_dir):
        for root, dirs, names in os.walk(local_dir):
            dirs[:] = [d for d in dirs if d.lower() not in ("__pycache__", ".git", "tests")]
            for name in names:
                if name.lower().endswith(ESUVIDHA_REPORT_EXTS):
                    full = os.path.join(root, name)
                    local_reports.append({"name": os.path.relpath(full, local_dir).replace("\\", "/"),
                                          "size": os.path.getsize(full),
                                          "modified": datetime.fromtimestamp(os.path.getmtime(full)).isoformat()})
    local_reports.sort(key=lambda x: x["name"].lower())
    local_imported = False
    if os.path.isfile(local_work):
        try:
            with open(local_work, "r", encoding="utf-8") as f:
                local_state = esuvidha_normalise_state(json.load(f))
            local_mtime = datetime.fromtimestamp(os.path.getmtime(local_work), timezone.utc).isoformat()
            if local_state["records"] and (not state["records"] or
                                           not remote_ok or
                                           (remote_modified and local_mtime > remote_modified)):
                state = local_state
                local_imported = True
                remote_modified = local_mtime
        except (OSError, ValueError):
            pass

    return {
        "folder_id": F_ESUVIDHA,
        "folder_url": f"https://drive.google.com/drive/folders/{F_ESUVIDHA}",
        "work_file_id": work["id"],
        "work_file_url": f"https://drive.google.com/file/d/{work['id']}/view",
        "work_file_name": work["name"],
        "drive_reports": info["reports"],
        "local_dir": local_dir if os.path.isdir(local_dir) else "",
        "local_reports": local_reports,
        "local_imported": local_imported,
        "updated_at": remote_modified,
        "records": state["records"],
        "rules": state["rules"],
        "last_circle": state["last_circle"],
        "final_sla": (sum(r["sla"] for r in state["records"]) / len(state["records"])) if state["records"] else 0.0,
    }


def sheet_url(tab):
    return (f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/gviz/tq"
            f"?tqx=out:csv&sheet={urllib.parse.quote(tab)}")


def sheet_rows_from_local(tab, meta, force=False):
    """Read a BE/CE/AT&C tab from the local NLEC xlsx in the root folder."""
    resolve_root_sources()
    if not SHEET_FILE_ID:
        return None
    try:
        local = acquire(SHEET_FILE_ID, "NLEC REV DATA.xlsx", "sheet-file", meta, force)
        from openpyxl import load_workbook

        tmp = os.path.join(tempfile.gettempdir(), f"tabs_{os.path.basename(local)}.xlsx")
        shutil.copyfile(local, tmp)
        wb = load_workbook(tmp, read_only=True, data_only=True)
        name_map = {clean(n).lower(): n for n in wb.sheetnames}
        sheet_name = name_map.get(clean(tab).lower())
        if not sheet_name:
            wb.close()
            return None
        sh = wb[sheet_name]
        rows = []
        for row in sh.iter_rows(min_row=1, max_row=300, max_col=30, values_only=True):
            vals = ["" if v is None else v for v in row]
            if len(vals) < 30:
                vals += [""] * (30 - len(vals))
            rows.append(vals)
        wb.close()
        try:
            os.remove(tmp)
        except OSError:
            pass
        return rows
    except Exception as exc:
        print(f"[{datetime.now():%H:%M:%S}] local sheet {tab} unavailable: {exc}", file=sys.stderr)
        return None


def acquire_sheet(tab, key, meta, force=False):
    """Cache each revenue sheet tab as CSV.

    Prefer the NLEC xlsx in the remapped root folder; fall back to the legacy
    published Google Sheet if that file cannot be read.
    """
    local = os.path.join(FILES_DIR, f"{key}.csv")

    rows = sheet_rows_from_local(tab, meta=meta, force=force)
    if rows is not None:
        source_token = meta.get(SHEET_FILE_ID, {}).get("token") if SHEET_FILE_ID else None
        token = f"local-xlsx|{SHEET_FILE_ID}|{source_token}|{len(rows)}"
        cached = meta.get(key, {})
        if not force and token == cached.get("token") and os.path.exists(local):
            return local
        tmp = local + ".part"
        with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
            csv.writer(f).writerows(rows)
        os.replace(tmp, local)
        meta[key] = {"token": token, "name": f"Sheet tab: {tab}", "kind": "sheet-file",
                     "size": sum(len(str(v)) for row in rows for v in row),
                     "fetched": datetime.now(timezone.utc).isoformat()}
        return local

    url = sheet_url(tab)
    token = None if force else head_token(None, url)
    cached = meta.get(key, {})
    if token and token == cached.get("token") and os.path.exists(local):
        return local
    with urlopen(url, timeout=90) as r:
        data = r.read()
    token = f"{len(data)}|{r.headers.get('ETag')}"
    tmp = local + ".part"
    with open(tmp, "wb") as f:
        f.write(data)
    os.replace(tmp, local)
    meta[key] = {"token": token, "name": f"Sheet tab: {tab}", "kind": "sheet",
                 "size": len(data), "fetched": datetime.now(timezone.utc).isoformat()}
    return local


def acquire_public_csv(key, url, name, meta, force=False):
    """Download a public Google Sheet as CSV, reusing it while unchanged."""
    local = os.path.join(FILES_DIR, f"{key}.csv")
    cached = meta.get(key, {})
    if not force:
        try:
            h = urlopen(url, method="HEAD", timeout=40)
            head = f"{h.headers.get('Content-Length')}|{h.headers.get('Last-Modified') or h.headers.get('ETag')}"
            h.close()
            if head not in ("|None", "None|None") and head == cached.get("token") and os.path.exists(local):
                return local
        except Exception:
            pass
    with urlopen(url, timeout=90) as r:
        data = r.read()
    token = f"{len(data)}|{r.headers.get('Last-Modified') or r.headers.get('ETag')}"
    tmp = local + ".part"
    with open(tmp, "wb") as f:
        f.write(data)
    os.replace(tmp, local)
    meta[key] = {"token": token, "name": name, "kind": key,
                 "size": len(data), "fetched": datetime.now(timezone.utc).isoformat()}
    return local


XLSX_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
XLSX_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
XLSX_EPOCH = datetime(1899, 12, 30)
XLSX_DATE_IDS = set(range(14, 23)) | set(range(27, 37)) | set(range(45, 48)) | set(range(50, 59))


def _xlsx_date_styles(z):
    """Style indexes whose number format shows a date, so serials become dates."""
    if "xl/styles.xml" not in z.namelist():
        return set()
    styles = ET.fromstring(z.read("xl/styles.xml"))
    custom = {int(nf.get("numFmtId")): nf.get("formatCode", "") for nf in styles.iter(XLSX_NS + "numFmt")}
    xfs = styles.find(XLSX_NS + "cellXfs")
    if xfs is None:
        return set()
    out = set()
    for i, xf in enumerate(xfs):
        fid = int(xf.get("numFmtId", 0) or 0)
        code = re.sub(r'"[^"]*"|\[[^\]]*\]', "", custom.get(fid, "")).lower()
        if fid in XLSX_DATE_IDS or (fid in custom and re.search(r"[dmy]", code)):
            out.add(i)
    return out


def _xlsx_col(ref):
    m = re.match(r"[A-Za-z]+", ref or "")
    if not m:
        return None
    n = 0
    for ch in m.group(0).upper():
        n = n * 26 + ord(ch) - 64
    return n - 1


def _xlsx_value(c, shared, date_styles):
    kind = c.get("t")
    if kind == "inlineStr":
        node = c.find(XLSX_NS + "is")
        return "".join(t.text or "" for t in node.iter(XLSX_NS + "t")) if node is not None else ""
    v = c.find(XLSX_NS + "v")
    if v is None or v.text is None:
        return ""
    text = v.text
    if kind == "s":
        idx = int(text)
        return shared[idx] if idx < len(shared) else ""
    if kind in ("str", "e", "inlineStr"):
        return text
    if kind == "b":
        return text == "1"
    try:
        number = float(text)
    except ValueError:
        return text
    if int(c.get("s", 0) or 0) in date_styles:
        return XLSX_EPOCH + timedelta(days=number)
    return int(number) if number.is_integer() else number


def xlsx_stream_rows(local, max_col, hard_limit=150000):
    """Stream the first sheet's XML instead of building openpyxl cell objects."""
    with zipfile.ZipFile(local) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            for _, el in ET.iterparse(z.open("xl/sharedStrings.xml")):
                if el.tag == XLSX_NS + "si":
                    shared.append("".join(t.text or "" for t in el.iter(XLSX_NS + "t")))
                    el.clear()
        sheet_ref = ET.fromstring(z.read("xl/workbook.xml")).find(XLSX_NS + "sheets")[0].get(XLSX_REL)
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        target = next(r.get("Target") for r in rels if r.get("Id") == sheet_ref).lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        date_styles = _xlsx_date_styles(z)

        def rows():
            expect = 1
            with z.open(target) as sheet:
                for _, el in ET.iterparse(sheet):
                    if el.tag != XLSX_NS + "row":
                        continue
                    r = int(el.get("r") or expect)
                    while expect < r and expect <= hard_limit:
                        yield [""] * max_col
                        expect += 1
                    if r > hard_limit:
                        break
                    vals = [""] * max_col
                    for c in el.iter(XLSX_NS + "c"):
                        col = _xlsx_col(c.get("r"))
                        if col is not None and col < max_col:
                            vals[col] = _xlsx_value(c, shared, date_styles)
                    el.clear()
                    expect = r + 1
                    yield vals

        out, blanks = [], 0
        for i, vals in enumerate(rows()):
            if i and not any(str(v).strip() for v in vals):
                blanks += 1
                if blanks >= 4:
                    break
            else:
                blanks = 0
            out.append(vals)
        return out


def workbook_rows(local, max_col, hard_limit=150000):
    """Read tabular source files used by billing/outstanding (xlsx/xls/csv)."""
    lower = str(local).lower()
    try:
        with open(local, "rb") as f:
            head = f.read(4)
    except OSError:
        head = b""

    if lower.endswith(".csv") or head.startswith(b"Date") or head.startswith(b"\xef\xbb\xbfDate"):
        import csv
        out, blanks = [], 0
        with open(local, "r", encoding="utf-8-sig", newline="") as f:
            for i, row in enumerate(csv.reader(f)):
                if i >= hard_limit:
                    break
                vals = ["" if v is None else v for v in row[:max_col]]
                if len(vals) < max_col:
                    vals += [""] * (max_col - len(vals))
                if i and not any(str(v).strip() for v in vals):
                    blanks += 1
                    if blanks >= 4:
                        break
                else:
                    blanks = 0
                out.append(vals)
        return out

    if lower.endswith(".xls") and not head.startswith(b"PK"):
        import xlrd
        wb = xlrd.open_workbook(local)
        sh = wb.sheet_by_index(0)
        out, blanks = [], 0
        for r in range(min(sh.nrows, hard_limit)):
            vals = []
            for c in range(min(max_col, sh.ncols)):
                v = sh.cell_value(r, c)
                vals.append("" if v is None else v)
            if len(vals) < max_col:
                vals += [""] * (max_col - len(vals))
            if r and not any(str(v).strip() for v in vals):
                blanks += 1
                if blanks >= 4:
                    break
            else:
                blanks = 0
            out.append(vals)
        return out

    try:
        return xlsx_stream_rows(local, max_col, hard_limit)
    except Exception as exc:
        print(f"[{datetime.now():%H:%M:%S}] fast xlsx reader failed, using openpyxl: {exc}", file=sys.stderr)

    from openpyxl import load_workbook

    tmp = os.path.join(tempfile.gettempdir(), f"tabs_{os.path.basename(local)}.xlsx")
    shutil.copyfile(local, tmp)
    wb = load_workbook(tmp, read_only=True, data_only=True)
    sh = wb[wb.sheetnames[0]]
    out, blanks = [], 0
    for i, row in enumerate(sh.iter_rows(min_row=1, max_row=hard_limit, max_col=max_col,
                                         values_only=True)):
        vals = ["" if v is None else v for v in row]
        if i and not any(str(v).strip() for v in vals):
            blanks += 1
            if blanks >= 4:
                break
        else:
            blanks = 0
        out.append(vals)
    wb.close()
    try:
        os.remove(tmp)
    except OSError:
        pass
    return out


# ---- Parsers --------------------------------------------------------------
def parse_perf(local, name):
    with open(local, "rb") as f:
        rows = list(csv.reader(io.StringIO(f.read().decode("utf-8-sig", "replace"))))
    if not rows:
        return {}
    col = {clean(h).lower(): i for i, h in enumerate(rows[0])}

    def get(row, field):
        i = col.get(field.lower())
        return row[i] if i is not None and i < len(row) else ""

    my = month_year(name)
    if not my:
        return {}
    year, month = my
    fields = {
        "total_consumers": "Total Consumers", "billable_consumers": "Billable Consumers",
        "consumer_billed": "Consumer Billed", "arrear_demand": "Arrear Demand",
        "arrear_collection": "Arrear Collection", "current_demand": "Current Demand",
        "total_collection": "Total Collection",
    }
    out = {}
    for r in rows[1:]:
        division = clean(get(r, "Division")).lower()
        sub = clean(get(r, "Sub Division")).lower()
        if division != "chilapathar" or sub not in ESDS_LOWER:
            continue
        rec = {k: num(get(r, v)) for k, v in fields.items()}
        rec["ce"] = optional_num(get(r, "Collection Efficiency"))
        rec["billing_pct"] = round(rec["consumer_billed"] / rec["billable_consumers"] * 100, 2) \
            if rec["billable_consumers"] else 0.0
        out[f"{sub.upper()}|{key_of(year, month)}"] = rec
    return out


ESDS_LOWER = tuple(e.lower() for e in ESDS)


def parse_sheet_tab(local, field):
    """Parse one BE / CE / AT&C sheet tab into {esd_name: {YYYY-MM: value}}."""
    with open(local, encoding="utf-8-sig") as f:
        rows = list(csv.reader(f))
    out = {}
    year = None
    in_section = False
    mcols = {1: 4, 2: 5, 3: 6, 4: 8, 5: 9, 6: 10,
             7: 12, 8: 13, 9: 14, 10: 16, 11: 17, 12: 18}
    for row in rows:
        joined = " ".join(row)
        header = re.search(r"(BE|CE|AT&C\s*Loss)\s*%?\s*for the year\s*(\d{4})", joined, re.I)
        if header:
            year = int(header.group(2))
            in_section = True
            continue
        if not in_section or len(row) < 4:
            continue
        if clean(row[3]).lower() == "name of esd" and not any(clean(v) for v in row[4:]):
            # The linked sheet has a second (current year) table with no year header.
            if year is not None:
                year += 1
            continue
        name = clean(row[3])
        if not name or "esd" not in name.lower():
            continue
        for month, idx in mcols.items():
            value = optional_num(row[idx]) if idx < len(row) else None
            if value is not None and year:
                out.setdefault(name, {})[key_of(year, month)] = round(value, 2)
    return out


def merge_sheet(tabs):
    """Combine BE / CE / AT&C values and verify AT&C against the formula."""
    merged = defaultdict(lambda: defaultdict(dict))
    for field, values in tabs.items():
        for esd, periods in values.items():
            for key, value in periods.items():
                merged[esd][key][field] = value
    for esd, periods in merged.items():
        for key, rec in periods.items():
            be, ce = rec.get("be"), rec.get("ce")
            if be is not None and ce is not None:
                rec["calculated_atn"] = round(100.0 - be * ce / 100.0, 2)
                source = rec.get("atn")
                if source is not None and abs(source - rec["calculated_atn"]) <= 2.0:
                    rec["atn"] = round(source, 2)
                    rec["basis"] = "Sheet"
                else:
                    rec["atn"] = rec["calculated_atn"]
                    rec["basis"] = "Calculated"
            else:
                rec["basis"] = "Sheet"
    return {esd: dict(periods) for esd, periods in merged.items()}


def parse_billing_report(local, name, esd):
    """Category-level billing quality counts + eSuvidha billing share."""
    rows = workbook_rows(local, 55)
    if not rows:
        return None
    col = {clean(h): i for i, h in enumerate(rows[0]) if clean(h)}
    my = month_year(name)
    key = key_of(*my) if my else re.sub(r"[^A-Za-z0-9]+", "_", name).strip("_")

    def g(row, field):
        i = col.get(field)
        return row[i] if i is not None and i < len(row) else ""

    cats = defaultdict(lambda: {
        "name": "", "total": 0, "zero_units": 0, "less_than_10": 0,
        "defective": 0, "estimated": 0, "defective_estimated": 0,
    })
    total = esuvidha = defective_zero = defective_lt10 = 0
    consumers = []
    high_units = []
    # Wider candidate set so Admin-editable high-units thresholds can add rows
    # below the statutory default (300 / 3000) without re-reading Drive.
    high_pool = []
    for row in rows[1:]:
        if not (clean(g(row, "Consumer No")) or clean(g(row, "Consumer Name"))):
            continue
        total += 1
        cat = clean(g(row, "Category Code Name")) or "UNKNOWN"
        rec = cats[cat]
        rec["name"] = cat
        rec["total"] += 1
        units = num(g(row, "UNIB"))
        if units == 0:
            rec["zero_units"] += 1
        if units < 10:
            rec["less_than_10"] += 1
        defective = "DEFECTIVE" in clean(g(row, "Metering Status")).upper()
        estimated = "ESTIMATED" in clean(g(row, "Billing Status")).upper()
        if defective:
            rec["defective"] += 1
        if estimated:
            rec["estimated"] += 1
        if defective and estimated:
            rec["defective_estimated"] += 1
        if defective and units == 0:
            defective_zero += 1
        if defective and units < 10:
            defective_lt10 += 1
        if "esuvidha" in clean(g(row, "Updated By")).lower():
            esuvidha += 1
        connected_load = optional_num(g(row, "Connected Load"))
        current_demand = optional_num(g(row, "Current Demand"))
        bill_type = clean(g(row, "Bill Type"))
        bill_days = optional_num(g(row, "No. LOf Days"))
        ratio = (units / connected_load) if connected_load and connected_load > 0 else None
        if (ratio is not None and current_demand is not None
                and bill_days is not None and bill_days <= 31
                and ratio >= 100 and current_demand >= 1000):
            high_pool.append({
                "esd": esd, "month": key,
                "consumer": clean(g(row, "Consumer No")),
                "category": cat,
                "connected_load": round(connected_load, 2),
                "units": units,
                "current_demand": round(current_demand, 2),
                "bill_type": bill_type,
                "days": bill_days,
                "ratio": round(ratio, 1),
            })
        if (ratio is not None
                and ratio >= 300
                and current_demand is not None and current_demand >= 3000
                and bill_type.upper() == "NOR"
                and bill_days is not None and bill_days <= 31):
            high_units.append({
                "esd": esd, "month": key,
                "consumer": clean(g(row, "Consumer No")),
                "category": cat,
                "connected_load": round(connected_load, 2),
                "units": units,
                "current_demand": round(current_demand, 2),
                "bill_type": bill_type,
                "days": bill_days,
                "ratio": round(units / connected_load, 1),
            })
        if units < 10:
            consumers.append({
                "esd": esd, "month": key,
                "consumer": clean(g(row, "Consumer No")),
                "name": clean(g(row, "Consumer Name")),
                "category": cat,
                "bill_date": clean(g(row, "Bill Date"))[:10],
                "status": clean(g(row, "Billing Status")),
                "meter": clean(g(row, "Metering Status")),
                "units": units,
                "defective": defective,
            })

    category_rows = sorted(cats.values(), key=lambda r: r["total"], reverse=True)
    totals = {field: sum(r[field] for r in category_rows) for field in
              ("total", "zero_units", "less_than_10", "defective", "estimated", "defective_estimated")}
    totals["defective_zero_units"] = defective_zero
    totals["defective_less_than_10"] = defective_lt10
    return {
        "esd": esd, "file": name, "key": key,
        "label": f"{MONTH_NAMES[my[1]]} {my[0]}" if my else name,
        "rows": total,
        "esuvidha_count": esuvidha,
        "esuvidha_pct": round(esuvidha / total * 100, 2) if total else 0.0,
        "categories": category_rows,
        "totals": totals,
        "consumers": consumers,
        "high_units": high_units,
        "high_pool": high_pool,
    }



def read_any_table(local, name=""):
    lower = str(local).lower()
    try:
        with open(local, "rb") as f:
            head = f.read(4)
    except OSError:
        head = b""
    if lower.endswith(".csv") or head.startswith(b"SL ") or head.startswith(b"\xef\xbb\xbfSL") or head.startswith(b"Date") or head.startswith(b"\xef\xbb\xbfDate"):
        import csv
        with open(local, "r", encoding="utf-8-sig", newline="") as f:
            return [list(r) for r in csv.reader(f)]
    rows = workbook_rows(local, 60, hard_limit=200000)
    return rows


def parse_pending_service(local, name, esd):
    """Parse a pending service connection CSV/XLS into status-wise rows."""
    rows = read_any_table(local, name)
    if not rows:
        return None
    headers = [clean(h) for h in rows[0]]
    while headers and not headers[-1]:
        headers.pop()
    col = {norm_name(h): i for i, h in enumerate(headers) if h}
    def g(row, *names):
        for nm in names:
            i = col.get(norm_name(nm))
            if i is not None and i < len(row):
                return row[i]
        return ""
    out_rows = []
    for row in rows[1:]:
        consumer = clean(g(row, "Consumer No", "ConsumerNo"))
        status = clean(g(row, "Status"))
        if not consumer and not status and not clean(g(row, "Name")):
            continue
        rec = {}
        for h in headers:
            if not h: continue
            i = col.get(norm_name(h))
            val = row[i] if i is not None and i < len(row) else ""
            if norm_name(h) in ("consumerno", "consumer"):
                rec[h] = consumer or clean(val)
            elif norm_name(h) in ("slno", "sl"):
                n = num(val)
                rec[h] = int(n) if n is not None and float(n).is_integer() else clean(val)
            elif norm_name(h) in ("category", "load"):
                n = num(val)
                rec[h] = (int(n) if n is not None and float(n).is_integer() else round(float(n), 3)) if n is not None else clean(val)
            else:
                rec[h] = clean(val)
        rec["ESD"] = esd
        out_rows.append(rec)
    if not out_rows:
        return None
    by_status = {}
    for r in out_rows:
        st = clean(r.get("Status")) or "UNKNOWN"
        by_status.setdefault(st, []).append(r)
    statuses = sorted(by_status.keys(), key=lambda s: (-len(by_status[s]), s.lower()))
    return {
        "esd": esd,
        "file": name,
        "rows": len(out_rows),
        "headers": [h for h in headers if h] + ["ESD"],
        "statuses": statuses,
        "status_counts": {s: len(by_status[s]) for s in statuses},
        "by_status": by_status,
    }



def _parse_month_from_name(name):
    txt = clean(name).replace("&#39;", "'").replace("&amp;", "&")
    m = re.search(r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\W*'?(\d{2,4})\b", txt, re.I)
    if m:
        mon = m.group(1)[:3].title()
        yr = int(m.group(2))
        if yr < 100: yr += 2000
        try:
            d = datetime.strptime(f"01 {mon} {yr}", "%d %b %Y")
            return d.strftime("%Y-%m"), d.strftime("%B %Y")
        except Exception:
            pass
    m = re.search(r"(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})", txt)
    if m:
        try:
            yr = int(m.group(3)); yr = yr+2000 if yr < 100 else yr
            d = datetime(yr, int(m.group(2)), int(m.group(1)))
            return d.strftime("%Y-%m"), d.strftime("%B %Y")
        except Exception:
            pass
    return "", clean(name)[:60]


def _xlsx_rows(file_id):
    """Download a public Google Sheet as xlsx and return rows as list of dicts by column number (1-based)."""
    url = f"https://docs.google.com/spreadsheets/d/{file_id}/export?format=xlsx"
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    data = urllib.request.urlopen(req, timeout=60).read()
    z = zipfile.ZipFile(io.BytesIO(data))
    ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    strings = []
    if 'xl/sharedStrings.xml' in z.namelist():
        sst = ET.fromstring(z.read('xl/sharedStrings.xml'))
        for si in sst.findall('.//m:si', ns):
            strings.append(''.join((x.text or '') for x in si.findall('.//m:t', ns)))
    sheet_name = 'xl/worksheets/sheet1.xml'
    if sheet_name not in z.namelist():
        sheets = [n for n in z.namelist() if n.startswith('xl/worksheets/sheet')]
        sheet_name = sheets[0] if sheets else None
    if not sheet_name:
        return []
    sheet = ET.fromstring(z.read(sheet_name))
    def cell_val(c):
        t = c.attrib.get('t')
        v = c.find('m:v', ns)
        if v is None:
            is_el = c.find('m:is', ns)
            if is_el is not None:
                return ''.join(x.text or '' for x in is_el.findall('.//m:t', ns))
            return ''
        val = v.text or ''
        if t == 's':
            idx = int(val)
            return strings[idx] if 0 <= idx < len(strings) else val
        return val
    def col_num(ref):
        m = re.match(r'([A-Z]+)', ref or '')
        if not m: return 0
        n = 0
        for ch in m.group(1): n = n * 26 + (ord(ch) - 64)
        return n
    out = []
    for row in sheet.findall('.//m:sheetData/m:row', ns):
        cells = {}
        for c in row.findall('m:c', ns):
            cn = col_num(c.attrib.get('r', ''))
            if cn:
                cells[cn] = cell_val(c)
        out.append(cells)
    return out


def parse_antitheft_arrear_sheet(file_id, name):
    """Parse one monthly antitheft/arrear Google Sheet for Chilapathar & Jonai."""
    rows = _xlsx_rows(file_id)
    if not rows:
        month_key, month_label = _parse_month_from_name(name)
        return {"month_key": month_key, "month_label": month_label, "as_of": "", "antitheft": [], "arrear": [], "source_id": file_id, "source_name": name}

    def gv(r, c):
        if r < 0 or r >= len(rows): return ''
        return clean(rows[r].get(c, ''))

    header_text = gv(0, 1)
    m = re.search(r"(\d{1,2}[./-]\d{1,2}[./-]\d{2,4})", header_text)
    as_of = ""
    if m:
        try:
            d = datetime.strptime(m.group(1).replace("/", ".").replace("-", "."), "%d.%m.%Y")
            as_of = d.strftime("%d.%m.%Y")
        except Exception:
            as_of = m.group(1)
    month_key, month_label = _parse_month_from_name(name)
    if not month_key and as_of:
        try:
            d = datetime.strptime(as_of, "%d.%m.%Y")
            month_key, month_label = d.strftime("%Y-%m"), d.strftime("%B %Y")
        except Exception:
            pass
    if not month_key:
        d = date.today()
        month_key, month_label = d.strftime("%Y-%m"), d.strftime("%B %Y")

    hdr_idx = 0
    for i in range(min(5, len(rows))):
        rowvals = [clean(v).lower() for v in rows[i].values()]
        if any('sub division' in v for v in rowvals):
            hdr_idx = i
            break
    hdr = rows[hdr_idx] if hdr_idx < len(rows) else {}
    col_to_hdr = {cn: clean(val) for cn, val in hdr.items() if clean(val)}
    sub_col = 2
    for cn, h in col_to_hdr.items():
        if 'sub division' in h.lower():
            sub_col = cn
            break

    antitheft = []
    arrear_start = None
    for i in range(hdr_idx + 1, len(rows)):
        row = rows[i]
        sub = clean(row.get(sub_col, ''))
        sub_u = sub.upper()
        joined = ' '.join(clean(v) for v in row.values()).upper()
        if 'ARREAR DRIVES' in joined:
            arrear_start = i
            break
        esd = esd_from_text(sub)
        if not esd:
            # fallback aliases
            if 'CHESD' in sub_u or 'CHILAPATHAR' in sub_u: esd = 'CHILAPATHAR'
            elif 'JESD' in sub_u or 'JONAI' in sub_u: esd = 'JONAI'
        if not esd:
            continue
        rec = {"ESD": ESD_SHEET_NAMES.get(esd, esd), "Month": month_label, "As On": as_of}
        for cn, h in col_to_hdr.items():
            key = 'SL No' if h.lower().startswith('sl') else ('Sub division' if 'sub division' in h.lower() else h)
            rec[key] = clean(row.get(cn, ''))
        rec['Sub division'] = ESD_SHEET_NAMES.get(esd, esd)
        for k, v in list(rec.items()):
            if isinstance(v, str) and re.fullmatch(r'\d+\.0+', v):
                rec[k] = v.split('.')[0]
        antitheft.append(rec)

    arrear = []
    if arrear_start is not None:
        arrear_hdr_idx = None
        for i in range(arrear_start, min(arrear_start + 5, len(rows))):
            vals = {cn: clean(v) for cn, v in rows[i].items()}
            has_chil = any('CHILAPATHAR' in v.upper() for v in vals.values())
            has_jon = any(v.upper() == 'JONAI' or 'JONAI' in v.upper() for v in vals.values())
            if has_chil and has_jon:
                arrear_hdr_idx = i
                break
        if arrear_hdr_idx is None:
            for i in range(arrear_start, min(arrear_start + 4, len(rows))):
                if clean(rows[i].get(2, '')).upper() == 'ARREAR DRIVES' and i + 1 < len(rows):
                    arrear_hdr_idx = i + 1
                    break
        esd_col = {}
        if arrear_hdr_idx is not None:
            for cn, val in rows[arrear_hdr_idx].items():
                hv = clean(val).upper().replace(' ESC', ' ESD')
                if 'CHILAPATHAR' in hv or 'CHESD' in hv:
                    esd_col['Chilapathar ESD'] = cn
                elif hv == 'JONAI' or hv.startswith('JONAI ') or 'JESD' in hv:
                    esd_col['Jonai ESD'] = cn
        data_start = (arrear_hdr_idx + 1) if arrear_hdr_idx is not None else (arrear_start + 2)
        for i in range(data_start, len(rows)):
            row = rows[i]
            metric = clean(row.get(2, ''))
            if not metric:
                continue
            mu = metric.upper()
            if mu in ('ARREAR DRIVES', 'ARREAR DRIVES (CUMMULATIVE)'):
                continue
            for esd_name, cn in [('Chilapathar ESD', esd_col.get('Chilapathar ESD')), ('Jonai ESD', esd_col.get('Jonai ESD'))]:
                val = clean(row.get(cn, '')) if cn else ''
                if re.fullmatch(r'\d+\.0+', val):
                    val = val.split('.')[0]
                arrear.append({"ESD": esd_name, "Month": month_label, "As On": as_of, "Metric": metric, "Value": val})

    return {
        "month_key": month_key,
        "month_label": month_label,
        "as_of": as_of,
        "antitheft": antitheft,
        "arrear": arrear,
        "source_id": file_id,
        "source_name": name,
    }


def parse_antitheft_arrear():
    """Read all monthly antitheft/arrear sheets from the Drive folder."""
    try:
        raw_entries = list_folder(F_ANTITHEFT)
    except Exception:
        raw_entries = []
    seen = set()
    files = []
    for e in raw_entries:
        fid = e.get("id")
        name = e.get("name", "")
        if not fid or fid in seen:
            continue
        seen.add(fid); files.append({"id": fid, "name": name, "path": name, "mimeType": e.get("mimeType", "")})
    months = []
    for f in files:
        try:
            m = parse_antitheft_arrear_sheet(f["id"], f.get("name", ""))
            if m:
                months.append(m)
        except Exception as e:
            months.append({"month_key":"", "month_label": clean(f.get("name","")), "as_of":"", "antitheft":[], "arrear":[], "source_id": f.get("id"), "source_name": f.get("name",""), "error": str(e)})
    months.sort(key=lambda x: x.get("month_key") or "", reverse=True)
    return {"source_folder_id": F_ANTITHEFT, "months": months, "pulled_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
def parse_outstanding(local, name, esd, today):
    rows = workbook_rows(local, 39)
    if not rows:
        return None
    col = {clean(h): i for i, h in enumerate(rows[0]) if clean(h)}
    my = month_year(name)

    def g(row, field):
        i = col.get(field)
        return row[i] if i is not None and i < len(row) else ""

    cat_amt, cat_cnt, feed_amt, feed_cnt = (defaultdict(float) for _ in range(4))
    cat_tdc, feed_tdc = defaultdict(float), defaultdict(float)
    cat_def, feed_idx, feed_buckets = defaultdict(int), defaultdict(lambda: [0, 0]), defaultdict(lambda: [0, 0, 0])
    buckets = {"m3": [0, 0.0], "m6": [0, 0.0], "m12": [0, 0.0]}
    payment_months = defaultdict(lambda: [0, 0.0])
    feeder_payment_months = defaultdict(lambda: defaultdict(lambda: [0, 0.0]))
    ageing_consumers = []
    total_rows = 0

    for row in rows[1:]:
        consumer = clean(g(row, "Consumer No"))
        if not consumer and not clean(g(row, "Consumer Name")):
            continue
        total_rows += 1
        cat = clean(g(row, "Category")) or "UNKNOWN"
        feed = clean(g(row, "Feeder Name")) or "UNKNOWN"
        amt = num(g(row, "Outstanding"))
        status = clean(g(row, "Connection Status")).upper()
        indexed = clean(g(row, "Indexed")).lower() in ("yes", "y", "true", "1")
        defective = "DEFECTIVE" in clean(g(row, "Meter Status")).upper()
        paid = parse_date(g(row, "Last Payment Date"))
        elapsed = months_elapsed(paid, today)

        if paid:
            pkey = key_of(paid.year, paid.month)
            payment_months[pkey][0] += 1
            payment_months[pkey][1] += amt
            fp = feeder_payment_months[feed][pkey]
            fp[0] += 1
            fp[1] += amt
            ageing_consumers.append({
                "esd": esd,
                "consumer": consumer,
                "name": clean(g(row, "Consumer Name")),
                "phone": clean(g(row, "Mobile No")),
                "category": cat,
                "feeder": feed,
                "outstanding": round(amt, 2),
                "status": status,
                "meter": clean(g(row, "Meter Status")),
                "indexed": indexed,
                "paid": paid.isoformat(),
            })

        cat_amt[cat] += amt
        cat_cnt[cat] += 1
        feed_amt[feed] += amt
        feed_cnt[feed] += 1
        if status == "TDC":
            cat_tdc[cat] += amt
            feed_tdc[feed] += amt
        if defective:
            cat_def[cat] += 1
        fi = feed_idx[feed]
        fi[0] += 1
        if indexed:
            fi[1] += 1
        if elapsed is not None:
            for bucket, threshold in (("m3", 3), ("m6", 6), ("m12", 12)):
                if elapsed >= threshold and (bucket != "m12" or elapsed > 12):
                    buckets[bucket][0] += 1
                    buckets[bucket][1] += amt
                    feed_buckets[feed][{"m3": 0, "m6": 1, "m12": 2}[bucket]] += 1

    def pairs(mapping, count_map=None):
        out = []
        for k, v in mapping.items():
            rec = {"name": k, "amount": round(v, 2)}
            if count_map is not None:
                rec["count"] = count_map.get(k, 0)
            out.append(rec)
        return sorted(out, key=lambda x: x["amount"], reverse=True)

    feed_index = [{
        "name": feed, "total": n, "indexed": idx, "not_indexed": n - idx,
        "indexed_pct": round(idx / n * 100, 2) if n else 0.0,
        "not_indexed_pct": round((n - idx) / n * 100, 2) if n else 0.0,
    } for feed, (n, idx) in feed_idx.items()]
    feed_index.sort(key=lambda x: x["indexed_pct"])

    return {
        "esd": esd, "file": name, "rows": total_rows,
        "as_on": today.isoformat(),
        "period": f"{MONTH_NAMES[my[1]]} {my[0]}" if my else name,
        "category_outstanding": pairs(cat_amt, cat_cnt),
        "feeder_outstanding": pairs(feed_amt, feed_cnt),
        "category_tdc_outstanding": pairs(cat_tdc),
        "feeder_tdc_outstanding": pairs(feed_tdc),
        "category_defective": sorted(({"name": k, "count": v} for k, v in cat_def.items()),
                                     key=lambda x: x["count"], reverse=True),
        "feeder_indexed": feed_index,
        "buckets": {k: {"count": v[0], "amount": round(v[1], 2)} for k, v in buckets.items()},
        "feeder_buckets": [{"name": f, "m3": v[0], "m6": v[1], "m12": v[2]}
                           for f, v in sorted(feed_buckets.items(), key=lambda kv: kv[1][0], reverse=True)],
        "payment_months": {k: {"count": v[0], "amount": round(v[1], 2)}
                           for k, v in sorted(payment_months.items())},
        "feeder_payment_months": {
            f: {k: {"count": v[0], "amount": round(v[1], 2)} for k, v in sorted(months.items())}
            for f, months in feeder_payment_months.items()
        },
        "ageing_consumers_cols": ["esd","consumer","name","phone","category","feeder","outstanding","status","meter","indexed","paid"],
        "ageing_consumers_rows": [[c.get("esd",""),c.get("consumer",""),c.get("name",""),c.get("phone",""),c.get("category",""),c.get("feeder",""),c.get("outstanding",0),c.get("status",""),c.get("meter",""),c.get("indexed",""),c.get("paid","")] for c in ageing_consumers],
    }


# ---- Build pipeline -------------------------------------------------------
def build_data(force=False):
    today = date.today()
    meta = load_meta()
    found = discover()
    daily_entries = daily_sources()
    rev_entries = rev_metric_sources()
    smart_entries = discover_smart()
    jjm_entries = discover_jjm()
    prepaid_entries = discover_prepaid()
    esuvidha_info = discover_esuvidha()
    all_entries = [x for group in found.values() for x in group] + \
        [(f["id"], f["name"], None) for d in daily_entries for f in d["files"]] + \
        [(fid, name, None) for fid, name, _ in rev_entries] + \
        [(fid, name, None) for fid, name in smart_entries] + \
        [(fid, name, None) for fid, name in jjm_entries] + \
        [(fid, name, None) for fid, name in prepaid_entries] + \
        [(esuvidha_info["work"]["id"], esuvidha_info["work"]["name"], None)]
    if SHEET_FILE_ID:
        all_entries.append((SHEET_FILE_ID, "NLEC REV DATA.xlsx", None))
    prefetch_tokens(all_entries, meta, force)
    fetch_list = [(fid, name, kind) for kind in ("perf", "billing", "outstanding", "pending")
                  for fid, name, _ in found.get(kind, [])]
    fetch_list += [(f["id"], f["name"], "daily") for d in daily_entries for f in d["files"]]
    fetch_list += rev_entries
    fetch_list += [(fid, name, "smart") for fid, name in smart_entries]
    fetch_list += [(fid, name, "jjm") for fid, name in jjm_entries]
    fetch_list += [(fid, name, "prepaid") for fid, name in prepaid_entries]
    fetch_list += [(esuvidha_info["work"]["id"], esuvidha_info["work"]["name"], "esuvidha")]
    acquire_all(fetch_list, meta, force)

    kind_by_id = {fid: kind for fid, _name, kind in fetch_list}
    if SHEET_FILE_ID:
        kind_by_id[SHEET_FILE_ID] = "sheet-file"
    last_updates = {}
    for tab, kinds in TAB_SOURCE_KINDS.items():
        stamps = [token_modified(meta.get(fid, {}).get("token"))
                  for fid, kind in kind_by_id.items() if kind in kinds]
        stamps = [s for s in stamps if s]
        last_updates[tab] = max(stamps) if stamps else None

    smart_rows = {e: [] for e in ESDS}
    for file_id, name in smart_entries:
        local = acquire(file_id, name, "smart", meta, force)
        for row in parsed_result(file_id, meta, "smart", name, lambda: parse_smart_file(local, name)):
            if row[0] in smart_rows:
                smart_rows[row[0]].append(row[1:])
    smart_categories = smart_category_map()

    # Only consumer numbers come from the JJM lists. Details are pulled from
    # billingPaymentStatus (POST PAID) or the prepaid consumer lists (PREPAID).
    jjm_records = {}
    for file_id, name in jjm_entries:
        local = acquire(file_id, name, "jjm", meta, force)
        for digits, rec in parsed_result(file_id, meta, "jjm", name + "|consumers",
                                         lambda p=local, n=name: parse_consumer_list(p, n)):
            if digits:
                jjm_records[digits] = {"Consumer No": rec.get("Consumer No", ""),
                                       "ESD": rec.get("ESD", "")}
    prepaid_by_consumer = {}
    for file_id, name in prepaid_entries:
        local = acquire(file_id, name, "prepaid", meta, force)
        for digits, rec in parsed_result(file_id, meta, "prepaid", name + "|rows",
                                         lambda p=local, n=name: parse_consumer_list(p, n)):
            if digits:
                prepaid_by_consumer[digits] = rec

    rev_metrics = {e: {} for e in ESDS}
    for file_id, name, kind in rev_entries:
        local = acquire(file_id, name, kind, meta, force)
        for esd, key, rec in parsed_result(file_id, meta, kind, name,
                                           lambda: parse_rev_metric(local, name, kind)):
            rev_metrics[esd].setdefault(key, {}).update(rec)

    perf = {e: {} for e in ESDS}
    billing = {e: {} for e in ESDS}
    outstanding = {}
    daily = None
    sources = []

    for file_id, name, _ in found["perf"]:
        p = acquire(file_id, name, "perf", meta, force)
        for compound, rec in parsed_result(file_id, meta, "perf", name,
                                           lambda: parse_perf(p, name)).items():
            esd, key = compound.split("|", 1)
            perf[esd][key] = rec
        sources.append({"kind": "Revenue / performance report", "name": name, "id": file_id})

    for file_id, name, esd in found["billing"]:
        p = acquire(file_id, name, "billing", meta, force)
        parsed = parsed_result(file_id, meta, "billing", esd + "|" + name,
                               lambda: parse_billing_report(p, name, esd))
        if parsed:
            existing = billing[esd].get(parsed["key"])
            if not existing or parsed["rows"] > existing["rows"]:
                billing[esd][parsed["key"]] = parsed
                sources.append({"kind": f"Billing report · {esd.title()}", "name": name, "id": file_id})

    post_by_consumer = {}
    for file_id, name, esd in found["outstanding"]:
        p = acquire(file_id, name, "outstanding", meta, force)
        parsed = parsed_result(file_id, meta, "outstanding", f"{esd}|{today.isoformat()}",
                               lambda fp=p, fn=name, fe=esd: parse_outstanding(fp, fn, fe, today))
        if parsed:
            outstanding[esd] = parsed
            sources.append({"kind": f"Outstanding · {esd.title()}", "name": name, "id": file_id})
        for digits, rec in parsed_result(file_id, meta, "outstanding-rows", name,
                                         lambda fp=p, fn=name, fe=esd: parse_outstanding_rows(fp, fn, fe)).items():
            post_by_consumer[digits] = rec
    for file_id, name in prepaid_entries:
        esd = esd_from_text(name) or ""
        sources.append({"kind": f"Prepaid consumer list · {esd.title()}" if esd else "Prepaid consumer list",
                        "name": name, "id": file_id})
    jjm_skip_cols = ("Consumer No", "ESD", "Source File", "Sl. No")
    postpaid = prepaid = not_found = 0
    for digits, rec in jjm_records.items():
        extra = post_by_consumer.get(digits)
        if extra:
            rec["Segment"] = "POST PAID"
            postpaid += 1
            for k, v in extra.items():
                if k not in jjm_skip_cols:
                    rec[k] = v
        elif digits in prepaid_by_consumer:
            rec["Segment"] = "PREPAID"
            prepaid += 1
            for k, v in prepaid_by_consumer[digits].items():
                if k not in jjm_skip_cols:
                    rec[k] = v
        else:
            rec["Segment"] = "NOT FOUND"
            not_found += 1
    esd_order = {e: i for i, e in enumerate(ESDS)}
    jjm_rows = sorted(jjm_records.values(),
                      key=lambda r: (esd_order.get(r.get("ESD", ""), 99), r.get("Consumer No", "")))
    jjm_hidden = ("ESD", "Consumer No", "Segment", "Source File", "Sl. No")
    jjm_cols = ["ESD", "Consumer No"]
    for rec in jjm_rows:
        for k in rec:
            if k not in jjm_hidden and k not in jjm_cols:
                jjm_cols.append(k)
    jjm_post_cols = list(dict.fromkeys(["ESD", "Consumer No"] +
        [k for rec in jjm_rows if rec.get("Segment") == "POST PAID" for k in rec
         if k not in jjm_hidden]))
    jjm_pre_cols = list(dict.fromkeys(["ESD", "Consumer No"] +
        [k for rec in jjm_rows if rec.get("Segment") == "PREPAID" for k in rec
         if k not in jjm_hidden]))

    pending_service = {}
    for file_id, name, esd in found.get("pending", []):
        p = acquire(file_id, name, "pending", meta, force)
        parsed = parsed_result(file_id, meta, "pending", esd + "|" + name,
                               lambda: parse_pending_service(p, name, esd))
        if parsed:
            pending_service[esd] = parsed
            sources.append({"kind": f"Pending service connection - {esd.title()}", "name": name, "id": file_id})

    daily_dates = {}
    if daily_entries:
        for entry in daily_entries:
            try:
                parsed = build_daily_entry(entry, meta, force, sources)
                if parsed:
                    parsed["available_dates"] = [d["date"] for d in daily_entries]
                    daily_dates[entry["date"]] = parsed
            except Exception as exc:
                print(f"[{datetime.now():%H:%M:%S}] daily report unavailable for {entry['date']}: {exc}", file=sys.stderr)
        if daily_dates:
            daily = daily_dates[max(daily_dates)]

    tabs = {}
    for tab, key, _field in SHEET_TABS:
        try:
            local = acquire_sheet(tab, f"rev_sheet_{key}", meta, force)
            tabs[key] = parse_sheet_tab(local, key)
            sources.append({"kind": "Revenue data sheet", "name": f"{tab} tab", "id": f"rev_sheet_{key}"})
        except Exception as exc:
            print(f"[{datetime.now():%H:%M:%S}] sheet tab {tab} unavailable: {exc}", file=sys.stderr)

    eff = merge_sheet(tabs)
    erp = build_erp(meta, force, sources)
    esuvidha = load_esuvidha_state(meta, force)
    if esuvidha["records"] or esuvidha["local_reports"]:
        sources.append({"kind": "E-SUVIDHA PERFORMANCE",
                        "name": esuvidha["work_file_name"], "id": esuvidha["work_file_id"]})
    file_groups = {
        "perf": [fid for fid, _name, _esd in found.get("perf", [])],
        "billing": [fid for fid, _name, _esd in found.get("billing", [])],
        "outstanding": [fid for fid, _name, _esd in found.get("outstanding", [])],
        "daily": [f["id"] for d in daily_entries for f in d["files"]],
        "revmetrics": [fid for fid, _name, _kind in rev_entries],
        "smart": [fid for fid, _name in smart_entries],
        "sheet": [SHEET_FILE_ID] if SHEET_FILE_ID else [],
        "erp_store": [entry["id"] for entry in (erp.get("tokens", {}).get("stores", {}).values())],
        "esuvidha": [esuvidha["work_file_id"]],
    }
    file_tokens = {}
    for ids in file_groups.values():
        for fid in ids:
            tok = meta.get(fid, {}).get("token")
            if tok:
                file_tokens[fid] = tok
    payload = {
        "file_groups": file_groups,
        "file_tokens": file_tokens,
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "as_on_date": today.isoformat(),
        "esds": list(ESDS),
        "esd_sheet_names": ESD_SHEET_NAMES,
        "sheet_name": "NLEC REV DATA",
        "months": sorted({k for e in ESDS for k in perf[e]}),
        "eff_months": sorted({k for recs in eff.values() for k in recs}),
        "billing": billing,
        "billing_months": sorted({k for e in ESDS for k in billing[e]}),
        "outstanding": outstanding,
        "daily": daily,
        "daily_dates": daily_dates,
        "perf": perf,
        "eff": eff,
        "sources": sources,
        "month_names": MONTH_NAMES,
        "pending_service": pending_service,
        "rev_metrics": rev_metrics,
        "last_updates": last_updates,
        "jjm": {"cols": jjm_cols, "post_cols": jjm_post_cols, "pre_cols": jjm_pre_cols,
                "rows": jjm_rows, "consumers": len(jjm_records),
                "postpaid": postpaid, "prepaid": prepaid, "not_found": not_found,
                "matched": postpaid + prepaid},
        "smart_meter": {
            "as_on": today.isoformat(),
            "cols": ["consumer", "name", "category_code", "department", "balance", "last_recharge"],
            "rows": smart_rows,
            "categories": smart_categories,
            "source_folder_id": F_SMART,
        },
        "erp": erp,
        "esuvidha": esuvidha,
        "antitheft_arrear": (parse_antitheft_arrear() if True else {"months":[]}),
    }
    with open(DATA_PATH, "w", encoding="utf-8") as f:
        json.dump(payload, f, separators=(",", ":"))
    save_meta(meta)
    return payload


def rebuild(force=False):
    with build_lock:
        STATE["building"] = True
        try:
            data = build_data(force=force)
            STATE["data"] = data
            STATE["built_at"] = data["generated_at"]
            STATE["last_error"] = None
            print(f"[{datetime.now():%H:%M:%S}] tabbed dashboard rebuilt — "
                  f"{len(data['months'])} revenue months, {len(data['sources'])} sources", flush=True)
            return data
        except Exception as exc:
            STATE["last_error"] = str(exc)
            print(f"[{datetime.now():%H:%M:%S}] rebuild failed: {exc}", file=sys.stderr, flush=True)
            if STATE["data"] is None:
                try:
                    with open(DATA_PATH, encoding="utf-8") as f:
                        STATE["data"] = json.load(f)
                except (OSError, ValueError):
                    pass
            return STATE["data"]
        finally:
            STATE["building"] = False


def auto_loop():
    while True:
        time.sleep(AUTO_REFRESH_SECONDS)
        if STATE["data"] is not None:
            rebuild()


if Flask is not None:
    app = Flask(__name__, static_folder=None)


    def dashboard_html():
        """Serve the shared UI with the fetch progress bar injected."""
        with open(os.path.join(BASE, "index.html"), "r", encoding="utf-8") as f:
            html = f.read()
        with open(os.path.join(BASE, "xlsx.full.min.js"), "rb") as f:
            xlsx_b64 = base64.b64encode(f.read()).decode("ascii")
        html = html.replace('<script src="xlsx.full.min.js"></script>',
                            '<script src="data:text/javascript;base64,' + xlsx_b64 + '"></script>', 1)
        with open(os.path.join(BASE, "progress_shim.js"), "r", encoding="utf-8") as f:
            progress = f.read()

        shim = """<script>
    (function () {
      var P = window.__EDProgress;
      if (P) P.show('Loading dashboard data…', 3000);
      var realFetch = window.fetch ? window.fetch.bind(window) : null;

      window.fetch = function (url, options) {
        var pending = realFetch
          ? realFetch(url, options)
          : Promise.reject(new Error('fetch unavailable'));
        var s = String(url || '');
        if (s.indexOf('/api/refresh') === 0) {
          if (P) {
            P.hold();
            P.show('Checking Google Drive…', 180000);
          }
          return pending.then(function (response) {
            if (P) P.set('Dashboard updated', 100);
            setTimeout(function () {
              if (P) {
                P.release();
                P.hide();
              }
            }, 500);
            return response;
          }, function (error) {
            if (P) {
              P.release();
              P.hide();
            }
            throw error;
          });
        }
        if (s.indexOf('/api/data') === 0) {
          return pending.then(function (response) {
            if (P) P.hide();
            return response;
          });
        }
        return pending;
      };
    })();
    </script>
    """
        return html.replace("</head>", "<script>\n" + progress + "\n</script>\n" + shim + "</head>", 1)


    @app.route("/")
    def index():
        response = Response(dashboard_html(), mimetype="text/html")
        response.headers["Cache-Control"] = "no-store, max-age=0"
        return response


    _DATA_BYTES = {"key": None, "raw": None, "gz": None}


    def payload_bytes(data):
        """Serialize once per data version and keep both raw and gzipped copies."""
        key = data.get("generated_at")
        if _DATA_BYTES["key"] != key or _DATA_BYTES["raw"] is None:
            raw = json.dumps(data, separators=(",", ":")).encode("utf-8")
            _DATA_BYTES.update(key=key, raw=raw,
                               gz=gzip.compress(raw, compresslevel=6, mtime=0))
        return _DATA_BYTES["raw"], _DATA_BYTES["gz"]


    @app.route("/api/data")
    def api_data():
        data = STATE["data"] or rebuild()
        if not data:
            return jsonify({"error": "no data available"}), 503
        raw, packed = payload_bytes(data)
        if "gzip" in request.headers.get("Accept-Encoding", "").lower():
            return Response(packed, mimetype="application/json",
                            headers={"Content-Encoding": "gzip", "Cache-Control": "no-store"})
        return Response(raw, mimetype="application/json", headers={"Cache-Control": "no-store"})


    @app.route("/api/refresh")
    def api_refresh():
        data = rebuild(force=request.args.get("full") == "1")
        return jsonify({"ok": bool(data), "generated_at": STATE["built_at"],
                        "error": STATE["last_error"], "building": STATE["building"]})


    @app.route("/api/health")
    def api_health():
        return jsonify({"ok": STATE["data"] is not None, "built_at": STATE["built_at"],
                        "building": STATE["building"], "error": STATE["last_error"],
                        "auto_refresh_seconds": AUTO_REFRESH_SECONDS})

    @app.route("/api/esuvidha/save", methods=["POST"])
    def api_esuvidha_save():
        """Persist E-Suvidha state locally and forward to the mapped Apps Script /exec URL."""
        body = request.get_json(silent=True) or {}
        state = esuvidha_normalise_state(body.get("state") or {})
        endpoint = str(body.get("endpoint") or "").strip()
        local_path = os.path.join(CACHE, ESUVIDHA_WORK_NAME)
        try:
            tmp = local_path + ".part"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(state, f, indent=2, ensure_ascii=False)
            os.replace(tmp, local_path)
        except OSError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 500
        remote = None
        if endpoint.startswith("https://script.google.com/"):
            try:
                payload = json.dumps({"action": "save", "folder_id": F_ESUVIDHA,
                                      "work_file_id": ESUVIDHA_WORK_FALLBACK_ID, "state": state})
                form = urllib.parse.urlencode({"payload": payload}).encode("utf-8")
                with urlopen(endpoint, data=form, headers={"Content-Type": "application/x-www-form-urlencoded"},
                             method="POST", timeout=60) as resp:
                    remote = resp.read().decode("utf-8", "replace")[:1000]
            except Exception as exc:
                return jsonify({"ok": True, "local": True, "remote": False, "error": str(exc)})
        if STATE["data"] is not None:
            try:
                STATE["data"].setdefault("esuvidha", {}).update(state)
            except Exception:
                pass
        return jsonify({"ok": True, "local": True, "remote": bool(remote), "response": remote})


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8766"))
    print(f"\n  CHILAPATHAR ED -> http://localhost:{port}\n", flush=True)
    threading.Thread(target=lambda: rebuild(), daemon=True).start()
    threading.Thread(target=auto_loop, daemon=True).start()
    if os.environ.get("NO_BROWSER") != "1":
        threading.Timer(1.5, lambda: webbrowser.open(f"http://localhost:{port}")).start()
    app.run(host="0.0.0.0", port=port, threaded=True, debug=False)
