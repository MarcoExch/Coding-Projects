"""
Notice PDF Renamer v3
=====================
Rename, log, file and track state tax notice PDFs against the State Notice Tracker
('PE & Infra' tab).  Every feature can be switched off in  Settings > Preferences.

Features
  * PDF preview + tracker matching + name builder (column W naming convention)
  * New Notice Intake  - reads the PDF, pre-fills tracker fields, sends the row to the
                         open tracker in Excel (formula columns are never touched)
  * Batch auto-rename  - renames every file with a strong, unique tracker match
  * Folder <-> Tracker - PDFs not in tracker / tracker rows with no PDF / duplicates
  * Auto-filing        - same folder, \\Renamed, or \\Jurisdiction\\Entity
  * Tracker Link (col X) filled automatically after a rename
  * Split / merge PDFs
  * Deadline extraction + folder deadline scan (flags anything due soon)
  * Outlook escalation drafts to PG (draft only - never sends)
  * Zip import + bulk file actions: import one or many .zip files (PDFs extracted, Zip File Date
    remembered per file), multi-select files to set Zip File Date (also written to the tracker),
    open, move, skip, merge or batch-rename them together
  * Multi-tab: reads every tracker tab (row 4 has 'Notice #' + 'File Name (auto)');
    intake routes new notices to the tab for the entity's asset class
  * 8-bit sound effects + streaks

Install once:   py -m pip install pymupdf pillow openpyxl pywin32
Build:          py -m PyInstaller --onefile --windowed --name "Notice PDF Renamer" --collect-all pymupdf
                    --hidden-import win32timezone "File renamer.py"

Shortcuts:  Ctrl+Enter Rename | Ctrl+Z Undo | Alt+Down/Up Next/Prev file | PgDn/PgUp page
            Ctrl+Wheel zoom | Ctrl+F search tracker | Ctrl+B batch rename | Ctrl+I intake tab
"""
import os
import re
import sys
import csv
import json
import math
import wave
import struct
import shutil
import difflib
import hashlib
import tempfile
import functools
import zipfile
import io
import datetime
import threading
import queue
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog, font as tkfont

try:
    import pymupdf as fitz
except ImportError:
    import fitz  # PyMuPDF
from PIL import Image, ImageTk
from openpyxl import load_workbook

try:
    import winsound
except ImportError:
    winsound = None
try:
    import win32com.client as win32
    import pythoncom
except ImportError:
    win32 = None
    pythoncom = None

# ============================================================== constants
APP_TITLE = "Notice PDF Renamer"
APP_VERSION = "7.1"
CONFIG_PATH = os.path.join(os.path.expanduser("~"), ".notice_renamer.json")
SHEET_NAME = "PE & Infra"          # default tab if an entity's asset class is unknown to the map
UNASSIGNED_TAB = "Unassigned"
# Control Sheet asset class -> tracker tab
ASSET_TABS = {"Private Equity": "PE & Infra", "Infrastructure": "PE & Infra", "Real Estate": "Real Estate",
              "Private Debt": "Private Debt", "RICs": "Other Assets", "Royalties": "Other Assets",
              "Multi": "Other Assets"}
HEADER_ROW = 4
FIRST_DATA_ROW = 5
COLS = {
    "Notice #": "notice", "Status": "status", "Zip File Date": "zipdate",
    "Client / Entity": "entity", "Jurisdiction": "juris", "CAP ID (auto)": "cap",
    "FEIN (auto)": "fein", "Tax Type": "taxtype", "Notice Date": "noticedate",
    "Tax Year / Period": "taxyear", "Notice Type": "type",
    "Letter ID / Notice Ref": "letter", "State Account Number": "acct",
    "Tax Due (Refund)": "tax", "Penalties": "penalty", "Interest": "interest",
    "Total Due (Refund)": "total", "Assigned To": "assigned",
    "Resolution / Notes": "notes", "File Name (auto)": "filename", "Link": "link",
    "Escalate to PG? (auto)": "escalate", "Escalation Reason (auto)": "esc_reason",
    "Notice Reason": "reason", "Date Resolved": "resolved", "Approved / Paid Date": "paid",
    "Flag": "flag", "Review Notes": "review", "Payments/Credits": "credits", "POA on File?": "poa",
    "Date PG Notified": "pgdate", "Notified By": "pgby", "Threshold Exception": "thresh",
    "Date Logged": "logged", "Logged By": "loggedby", "Response Due": "respond", "Asset Class (auto)": "assetclass",
}
# Edit Notice tab: field -> tracker header (formula columns are never written)
EDIT_TO_HEADER = {
    "notice": "Notice #", "status": "Status", "zipdate": "Zip File Date", "entity": "Client / Entity",
    "juris": "Jurisdiction", "taxtype": "Tax Type", "noticedate": "Notice Date", "taxyear": "Tax Year / Period",
    "type": "Notice Type", "letter": "Letter ID / Notice Ref", "acct": "State Account Number",
    "tax": "Tax Due (Refund)", "penalty": "Penalties", "interest": "Interest", "assigned": "Assigned To",
    "resolved": "Date Resolved", "paid": "Approved / Paid Date", "reason": "Notice Reason",
    "notes": "Resolution / Notes", "credits": "Payments/Credits", "poa": "POA on File?",
    "pgdate": "Date PG Notified", "pgby": "Notified By", "thresh": "Threshold Exception",
    "logged": "Date Logged", "respond": "Response Due",
}
INPUT_HEADERS = {"Status", "Assigned To", "Notice Type", "Tax Type", "Notice Reason", "POA on File?", "Flag",
                 "Response Due", "Date Resolved", "Zip File Date", "Resolution / Notes", "Review Notes", "Approved / Paid Date"}
EDIT_DATE_FIELDS = {"zipdate", "noticedate", "resolved", "paid", "pgdate", "logged", "respond"}
CONTROL_COLS = [("cap", "CAPs ID"), ("name", "Legal Entity"), ("asset", "Asset Class"), ("rtype", "Return Type"),
                ("fein", "FEIN"), ("signatory", "Authorized Signatory"), ("bank", "Bank Account"),
                ("routing", "Routing #"), ("account", "Account #"), ("notes", "Notes")]
ASSET_CLASSES = ["Private Equity", "Infrastructure", "Real Estate", "Private Debt", "RICs", "Royalties", "Multi"]
PAY_METHODS = ["Check", "ACH", "Online Portal", "Wire", "Credit Card", "Refund Offset", "Other"]
PAY_BY = ["Client", "KPMG", "PG", "Other"]
PAYMENTS_SHEET = "Payments"
# Tile-grid map: code -> (column, row). Extra tiles for Federal, NYC and International on the bottom row.
TILE_LAYOUT = {
    "AK": (0, 0), "ME": (11, 0),
    "WI": (6, 1), "VT": (10, 1), "NH": (11, 1),
    "WA": (1, 2), "ID": (2, 2), "MT": (3, 2), "ND": (4, 2), "MN": (5, 2), "IL": (6, 2), "MI": (7, 2), "NY": (9, 2), "MA": (10, 2),
    "OR": (1, 3), "NV": (2, 3), "WY": (3, 3), "SD": (4, 3), "IA": (5, 3), "IN": (6, 3), "OH": (7, 3), "PA": (8, 3), "NJ": (9, 3), "CT": (10, 3), "RI": (11, 3),
    "CA": (1, 4), "UT": (2, 4), "CO": (3, 4), "NE": (4, 4), "MO": (5, 4), "KY": (6, 4), "WV": (7, 4), "VA": (8, 4), "MD": (9, 4), "DE": (10, 4),
    "AZ": (2, 5), "NM": (3, 5), "KS": (4, 5), "AR": (5, 5), "TN": (6, 5), "NC": (7, 5), "SC": (8, 5), "DC": (9, 5),
    "OK": (4, 6), "LA": (5, 6), "MS": (6, 6), "AL": (7, 6), "GA": (8, 6),
    "HI": (0, 7), "TX": (4, 7), "FL": (9, 7),
    "FED": (0, 8.4), "NYC": (1, 8.4), "INTL": (2, 8.4),
}
STATE_CODES = {
    "Alabama": "AL", "Alaska": "AK", "Arizona": "AZ", "Arkansas": "AR", "California": "CA", "Colorado": "CO",
    "Connecticut": "CT", "Delaware": "DE", "District of Columbia": "DC", "Florida": "FL", "Georgia": "GA", "Hawaii": "HI",
    "Idaho": "ID", "Illinois": "IL", "Indiana": "IN", "Iowa": "IA", "Kansas": "KS", "Kentucky": "KY", "Louisiana": "LA",
    "Maine": "ME", "Maryland": "MD", "Massachusetts": "MA", "Michigan": "MI", "Minnesota": "MN", "Mississippi": "MS",
    "Missouri": "MO", "Montana": "MT", "Nebraska": "NE", "Nevada": "NV", "New Hampshire": "NH", "New Jersey": "NJ",
    "New Mexico": "NM", "New York": "NY", "North Carolina": "NC", "North Dakota": "ND", "Ohio": "OH", "Oklahoma": "OK",
    "Oregon": "OR", "Pennsylvania": "PA", "Rhode Island": "RI", "South Carolina": "SC", "South Dakota": "SD",
    "Tennessee": "TN", "Texas": "TX", "Utah": "UT", "Vermont": "VT", "Virginia": "VA", "Washington": "WA",
    "West Virginia": "WV", "Wisconsin": "WI", "Wyoming": "WY", "Federal": "FED", "New York City": "NYC",
}
TILE_NAMES = {v: k for k, v in STATE_CODES.items()}
TILE_NAMES["INTL"] = "International / Other"
MAP_SHADES = ["#F2F2F2", "#FFF2CC", "#FFD966", "#F4B183", "#E06666", "#990000"]


def juris_code(juris):
    j = str(juris or "").strip()
    if not j:
        return ""
    if j in STATE_CODES:
        return STATE_CODES[j]
    if j.upper() in TILE_LAYOUT:
        return j.upper()
    low = j.lower()
    if low in ("nyc", "new york city", "city of new york"):
        return "NYC"
    if low in ("irs", "federal", "us", "u.s."):
        return "FED"
    if "columbia" in low:
        return "DC"
    for name, code in STATE_CODES.items():
        if low == name.lower():
            return code
    return "INTL"


def rec_due(r):
    """Response Due date for a tracker record (Response Due column, else 'Respond by' in Notes)."""
    return parse_date(r.get("respond")) or respond_by_from_notes(r.get("notes"))


def respond_by_from_notes(notes):
    m = re.search(r"respond by\s+(\d{1,2}/\d{1,2}/\d{2,4})", str(notes or ""), re.I)
    return parse_date(m.group(1)) if m else None
QUICK_SUFFIXES = ["Response", "Payment", "2nd Notice", "POA", "Correspondence"]
SUFFIX_RX = re.compile(r"^(p\d+(-\d+)?|response.*|payment.*|\d(st|nd|rd|th) notice|poa|correspondence|merged|copy|final)$", re.I)
# intake field -> tracker header (input columns only; formula cells are skipped at write time)
INTAKE_TO_HEADER = {
    "notice": "Notice #", "status": "Status", "zipdate": "Zip File Date",
    "entity": "Client / Entity", "juris": "Jurisdiction", "taxtype": "Tax Type",
    "noticedate": "Notice Date", "taxyear": "Tax Year / Period", "type": "Notice Type",
    "letter": "Letter ID / Notice Ref", "acct": "State Account Number",
    "tax": "Tax Due (Refund)", "penalty": "Penalties", "interest": "Interest",
    "assigned": "Assigned To", "notes": "Resolution / Notes", "reason": "Notice Reason",
    "credits": "Payments/Credits", "poa": "POA on File?",
}
ENTITY_FIELDS = ("cap", "fein", "asset", "rtype")
DATE_FIELDS = {"zipdate", "noticedate"}
MONEY_FIELDS = {"tax", "penalty", "interest", "credits"}


def net_total(v):
    """Total Due = Tax + Penalties + Interest - Payments/Credits (same as the tracker formula)."""
    return sum(to_float(v.get(k, "")) for k in ("tax", "penalty", "interest")) - to_float(v.get("credits", ""))
STATUSES = ["Open", "Open - Client", "Open - State", "In Progress", "Response Sent", "Awaiting State", "Closed"]
NOTICE_TYPES = ["Balance Due", "Information Request", "Adjustment / Assessment", "Refund / Credit",
                "Non-Filer", "Penalty", "Audit / Examination", "Lien / Levy", "Other"]
TAX_TYPES = ["Income", "Franchise", "Composite", "Withholding", "PTET", "Sales & Use", "Other"]
STATES = ["Federal", "Alabama", "Alaska", "Arizona", "Arkansas", "California", "Colorado", "Connecticut",
          "Delaware", "District of Columbia", "Florida", "Georgia", "Hawaii", "Idaho", "Illinois", "Indiana",
          "Iowa", "Kansas", "Kentucky", "Louisiana", "Maine", "Maryland", "Massachusetts", "Michigan",
          "Minnesota", "Mississippi", "Missouri", "Montana", "Nebraska", "Nevada", "New Hampshire",
          "New Jersey", "New Mexico", "New York", "New York City", "North Carolina", "North Dakota", "Ohio",
          "Oklahoma", "Oregon", "Pennsylvania", "Rhode Island", "South Carolina", "South Dakota", "Tennessee",
          "Texas", "Utah", "Vermont", "Virginia", "Washington", "West Virginia", "Wisconsin", "Wyoming"]
ILLEGAL_CHARS = r'[<>:"/\\|?*]'
MAX_NAME_LEN = 150
LOG_NAME = "_rename_log.csv"
ZIP_DATES_NAME = "_zip_dates.json"   # per-folder: file name -> Zip File Date
STATUS_NAME = "_file_status.json"    # per-folder: Skipped / Renamed marks kept between sessions
ORIGINALS_DIR = "_originals"
ZIPS_DONE_DIR = "_zips_done"
SKIP_DIRS = (ORIGINALS_DIR, ZIPS_DONE_DIR)

DEFAULTS = {
    "sound": True, "streaks": True, "auto_suggest": True, "auto_advance": True, "hide_closed": True,
    "initials": "", "tutorial_done": False, "map": True, "map_metric": "count", "dashboard": True, "qu_with_rename": True, "auto_name": True, "show_timing": False, "batch_pages": 2, "batch_ocr": False, "package_root": "", "package_move": False, "autosave": "change", "autosave_delay": 5, "autosave_minutes": 5, "intake": True, "auto_number": True, "subfolders": True, "zip_layout": "dated", "zip_archive": False, "ocr": False, "deadlines": True, "deadline_days": 14, "last_assigned": "",
    "dest_mode": "same", "filing_root": "", "keep_originals": True,
    "fill_link": True, "link_style": "hyperlink",
    "outlook": True, "escalate_threshold": 10000, "pg_to": "", "pg_cc": "", "draft_mode": "display",
    "batch_min_score": 10, "batch_confirm": True,
    "zoom": 0, "folder": "", "tracker": "",
}

UI_FONT = "Aptos"   # falls back to Segoe UI / Arial if Aptos is not installed
GREEN = "#B5E6A2"
GREEN_LT = "#E2EFDA"
GREY = "#D9D9D9"
AMBER = "#FFF2CC"
RED = "#9C0006"
RED_LT = "#F8CBAD"
OK_GREEN = "#375623"


# ============================================================== helpers
def load_config():
    cfg = dict(DEFAULTS)
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            cfg.update(json.load(f))
    except Exception:
        pass
    return cfg


def save_config(cfg):
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, indent=2)
    except Exception:
        pass


@functools.lru_cache(maxsize=50000)
def _norm(s):
    return re.sub(r"[^A-Z0-9]", "", s.upper())


def norm(s):
    s = str(s or "")
    return _norm(s) if len(s) < 400 else _norm.__wrapped__(s)      # long letter texts are not cached


@functools.lru_cache(maxsize=50000)
def _entity_key(s):
    t = s.lower()
    t = re.sub(r"partn[a-z]*\s+group", "pg", t)
    t = re.sub(r"\bl\.?\s?p\.?(?=\W|$)", "lp", t)
    t = re.sub(r"\bl\.?l\.?c\.?", "llc", t)
    return re.sub(r"[^a-z0-9]", "", t)


def entity_key(s):
    """Loose key for entity names (memoized)."""
    s = str(s or "")
    return _entity_key(s) if len(s) < 400 else _entity_key.__wrapped__(s)


def _entity_key_unused(s):
    """Loose key for entity names: ignores case, punctuation, 'Partners Group' vs 'PG', L.P./LP, L.L.C./LLC."""
    t = str(s or "").lower()
    t = re.sub(r"partn[a-z]*\s+group", "pg", t)
    t = re.sub(r"\bl\.?\s?p\.?(?=\W|$)", "lp", t)
    t = re.sub(r"\bl\.?l\.?c\.?", "llc", t)
    return re.sub(r"[^a-z0-9]", "", t)


def canonical_entity(name, entities):
    """Return the Control Sheet legal name when the match is obvious (exact, or same loose key), else ''."""
    n = str(name or "").strip()
    if not n:
        return ""
    if n in entities:
        return n
    k = entity_key(n)
    hits = [e for e in entities if entity_key(e) == k]
    return hits[0] if len(hits) == 1 else ""


def set_combo_values(cb, values):
    """Set a combobox's list and remember the full list for autocomplete."""
    cb._full_values = list(values)
    cb.configure(values=list(values))


def combo_matches(full, text):
    """Items matching every typed word (any order), also ignoring punctuation and PG / Partners Group differences."""
    t = str(text or "").lower().strip()
    if not t:
        return list(full)
    words = [w for w in re.split(r"\s+", t) if w]
    out = []
    for v in full:
        lv, kv = str(v).lower(), entity_key(v)
        if all(w in lv or (entity_key(w) and entity_key(w) in kv) for w in words):
            out.append(v)
    out.sort(key=lambda v: (not str(v).lower().startswith(t), not any(str(v).lower().startswith(w) for w in words[:1]), len(str(v))))
    return out


def attach_autocomplete(cb):
    """Type-ahead for ttk.Combobox: a live suggestion list drops down under the box as you type (matches any part
    of the name, words in any order). Down/Up move through it, Enter / Tab / click take the highlighted item."""
    if getattr(cb, "_ac", False):
        return
    cb._ac = True
    cb._full_values = list(cb.cget("values") or [])
    st = {"pop": None, "lb": None, "items": []}

    def matches(text):
        return combo_matches(getattr(cb, "_full_values", []), text)

    def hide(*_):
        if st["pop"] is not None:
            try:
                st["pop"].destroy()
            except Exception:
                pass
        st["pop"], st["lb"], st["items"] = None, None, []

    def pick(value):
        cb.set(value)
        cb.icursor("end")
        cb.selection_clear()
        hide()
        cb.event_generate("<<ComboboxSelected>>")

    def show(items):
        if not items:
            hide()
            return
        if st["pop"] is None:
            pop = tk.Toplevel(cb)
            pop.overrideredirect(True)
            try:
                pop.attributes("-topmost", True)
            except Exception:
                pass
            lb = tk.Listbox(pop, height=8, activestyle="dotbox", exportselection=False, relief="solid", bd=1,
                            font=(UI_FONT, 10), selectbackground=GREEN, selectforeground="black")
            sb = ttk.Scrollbar(pop, orient="vertical", command=lb.yview)
            lb.configure(yscrollcommand=sb.set)
            sb.pack(side="right", fill="y")
            lb.pack(side="left", fill="both", expand=True)
            lb.configure(takefocus=0)
            lb.bind("<Button-1>", lambda e: st["items"] and pick(st["items"][max(0, min(len(st["items"]) - 1, lb.nearest(e.y)))]))
            st["pop"], st["lb"] = pop, lb
        lb = st["lb"]
        st["items"] = items[:200]
        lb.delete(0, "end")
        for v in st["items"]:
            lb.insert("end", v)
        lb.selection_clear(0, "end")
        lb.selection_set(0)
        lb.activate(0)
        lb.configure(height=min(8, len(st["items"])))
        cb.update_idletasks()
        x, y, w = cb.winfo_rootx(), cb.winfo_rooty() + cb.winfo_height(), max(cb.winfo_width(), 320)
        st["pop"].geometry(f"{w}x{min(8, len(st['items'])) * 20 + 6}+{x}+{y}")
        st["pop"].lift()

    def move(d):
        lb = st["lb"]
        if lb is None:
            return False
        cur = (lb.curselection() or (0,))[0]
        n = max(0, min(len(st["items"]) - 1, cur + d))
        lb.selection_clear(0, "end")
        lb.selection_set(n)
        lb.activate(n)
        lb.see(n)
        return True

    def on_key(e):
        if e.keysym in ("Up", "Down", "Left", "Right", "Return", "KP_Enter", "Tab", "ISO_Left_Tab", "Escape", "Shift_L",
                        "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R", "Home", "End"):
            return
        text = cb.get().strip()
        full = getattr(cb, "_full_values", [])
        if not text or text in full:
            hide()
            return
        show(matches(text))

    def on_down(e):
        if st["pop"] is not None:
            move(1)
            return "break"            # keep typing focus in the box
        return None                   # no list open -> normal drop-down

    def on_up(e):
        if st["pop"] is not None:
            move(-1)
            return "break"
        return None

    def accept():
        """Take the highlighted suggestion, or the best match for what was typed."""
        if st["pop"] is not None and st["items"]:
            sel = st["lb"].curselection()
            pick(st["items"][sel[0] if sel else 0])
            return
        text = cb.get().strip()
        full = getattr(cb, "_full_values", [])
        if not text or text in full or not full:
            hide()
            return
        hits = matches(text)
        if hits:
            pick(hits[0])

    def on_tab(e):
        accept()            # then let Tk move focus as normal

    def on_enter(e):
        accept()
        try:
            nxt = cb.tk_focusNext()
            if nxt is not None:
                nxt.focus_set()
        except Exception:
            pass
        return "break"

    def on_escape(e):
        if st["pop"] is not None:
            hide()
            return "break"

    def on_post():
        hide()
        cb.configure(values=getattr(cb, "_full_values", []))   # the arrow always shows the full list

    cb.bind("<KeyRelease>", on_key, add="+")
    cb.bind("<Down>", on_down, add="+")
    cb.bind("<Up>", on_up, add="+")
    cb.bind("<Tab>", on_tab, add="+")
    cb.bind("<Shift-Tab>", on_tab, add="+")
    cb.bind("<Return>", on_enter, add="+")
    cb.bind("<KP_Enter>", on_enter, add="+")
    cb.bind("<Escape>", on_escape, add="+")
    cb.bind("<FocusOut>", lambda e: cb.after(150, lambda: (cb.focus_get() is None or cb.focus_get() != cb) and hide()), add="+")
    cb.bind("<Destroy>", lambda e: hide(), add="+")
    cb.configure(postcommand=on_post)


def enter_moves_next(w):
    """Enter in a plain entry jumps to the next field (like Tab)."""
    def go(e):
        try:
            w.tk_focusNext().focus_set()
        except Exception:
            pass
        return "break"
    w.bind("<Return>", go, add="+")
    w.bind("<KP_Enter>", go, add="+")


def abbreviate_entity(name):
    s = str(name or "").replace("Partners Group", "PG")
    s = s.replace("/", "-").replace("\\", "-").replace(":", "")
    return s.strip()


def safe_folder_name(s):
    s = re.sub(ILLEGAL_CHARS, "-", str(s or "").strip()).rstrip(". ")
    return s or "Unknown"


def clean_cell(v):
    if v is None:
        return ""
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime("%m/%d/%Y")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def to_float(s):
    try:
        t = str(s).replace("$", "").replace(",", "").strip()
        if t.startswith("(") and t.endswith(")"):
            t = "-" + t[1:-1]
        return float(t) if t not in ("", "-") else 0.0
    except ValueError:
        return 0.0


def money(v):
    f = to_float(v)
    return f"(${abs(f):,.2f})" if f < 0 else f"${f:,.2f}"


def open_external(path):
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


def lp(path):
    """Windows long-path support: adds the long-path prefix to paths of 240+ characters so deep folders (e.g. DG downloads) still work."""
    if not sys.platform.startswith("win") or not path:
        return path
    p = os.path.abspath(path)
    if p.startswith("\\\\?\\") or len(p) < 240:
        return p
    if p.startswith("\\\\"):
        return "\\\\?\\UNC\\" + p[2:]
    return "\\\\?\\" + p


def unlp(path):
    if path.startswith("\\\\?\\UNC\\"):
        return "\\\\" + path[8:]
    if path.startswith("\\\\?\\"):
        return path[4:]
    return path


def file_md5(path):
    h = hashlib.md5()
    with open(lp(path), "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def list_pdfs_recursive(root, skip=SKIP_DIRS, ext=".pdf"):
    out = []
    for dp, dns, fns in os.walk(lp(root)):
        dns[:] = [d for d in dns if d not in skip]
        for fn in fns:
            if fn.lower().endswith(ext):
                out.append(unlp(os.path.join(dp, fn)))
    return out


def unique_path(path):
    if not os.path.exists(lp(path)):
        return path
    stem, ext = os.path.splitext(path)
    i = 2
    while os.path.exists(lp(f"{stem} ({i}){ext}")):
        i += 1
    return f"{stem} ({i}){ext}"


def tidy_name(name):
    """Clean a file name: collapse spaces, drop empty ' - ' parts and ' - 0 - ' CAP IDs, no space before .pdf."""
    n = str(name or "").strip()
    if not n:
        return n
    ext = ".pdf" if n.lower().endswith(".pdf") else ""
    stem = n[:-4] if ext else n
    stem = re.sub(r"\s+", " ", stem)
    parts = [p.strip() for p in stem.split(" - ")]
    parts = [p for p in parts if p and p not in ("0", "-", "??")] if len(parts) > 1 else parts
    stem = " - ".join(parts).strip(" -")
    return stem + ext


def validate_name(name, dest_dir, current_path):
    issues = []
    if not name.strip():
        return ["Name is blank"]
    stem = name[:-4] if name.lower().endswith(".pdf") else name
    if re.search(ILLEGAL_CHARS, stem):
        issues.append('Illegal character ( < > : " / \\ | ? * )')
    if len(name) > MAX_NAME_LEN:
        issues.append(f"Too long ({len(name)} > {MAX_NAME_LEN})")
    if stem != stem.strip() or "  " in stem:
        issues.append("Extra spaces")
    if "??" in stem:
        issues.append("Unknown state code (??)")
    if dest_dir:
        target = os.path.join(dest_dir, name)
        if os.path.exists(target) and os.path.normcase(target) != os.path.normcase(current_path or ""):
            issues.append("A file with this name already exists in the destination")
    return issues


# ============================================================== dates & text extraction
MONTHS = {m: i for i, m in enumerate(["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct",
                                       "nov", "dec"], 1)}
DATE_RX = re.compile(
    r"(?P<mdy>\b(0?[1-9]|1[0-2])[/\-.](0?[1-9]|[12]\d|3[01])[/\-.](\d{4}|\d{2})\b)"
    r"|(?P<iso>\b(\d{4})-(\d{2})-(\d{2})\b)"
    r"|(?P<long>\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\.?\s+(\d{1,2}),?\s+(\d{4})\b)"
    r"|(?P<dmy>\b(\d{1,2})\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\.?\s+(\d{4})\b)",
    re.I)


def _mk_date(y, m, d):
    try:
        y = int(y)
        if y < 100:
            y += 2000
        return datetime.date(y, int(m), int(d))
    except ValueError:
        return None


def parse_date_match(m):
    g = m.groups()
    if m.group("mdy"):
        return _mk_date(g[3], g[1], g[2])
    if m.group("iso"):
        return _mk_date(g[5], g[6], g[7])
    if m.group("long"):
        return _mk_date(g[11], MONTHS[g[9][:3].lower()], g[10])
    if m.group("dmy"):
        return _mk_date(g[15], MONTHS[g[14][:3].lower()], g[13])
    return None


def parse_date(s):
    if isinstance(s, datetime.datetime):
        return s.date()
    if isinstance(s, datetime.date):
        return s
    m = DATE_RX.search(str(s or ""))
    return parse_date_match(m) if m else None


def all_dates(text):
    out = []
    for m in DATE_RX.finditer(text):
        d = parse_date_match(m)
        if d and 2000 <= d.year <= 2100:
            out.append((m.start(), d))
    return out


def date_after_label(text, labels, window=60):
    rx = re.compile(r"(?:%s)" % "|".join(labels), re.I)
    for lm in rx.finditer(text):
        seg = text[lm.end(): lm.end() + window]
        m = DATE_RX.search(seg)
        if m:
            d = parse_date_match(m)
            if d:
                return d, text[lm.start(): lm.end() + m.end()].replace("\n", " ")
    return None, ""


ID_TOKEN = r"[:#\s.]*(?:is\s+)?([A-Z0-9][A-Z0-9\-]{4,})"


def token_after_label(text, labels):
    rx = re.compile(r"(?:%s)%s" % ("|".join(labels), ID_TOKEN), re.I)
    for m in rx.finditer(text):
        tok = m.group(1).strip("-")
        if any(c.isdigit() for c in tok) and not DATE_RX.fullmatch(tok):
            return tok, m.group(0).replace("\n", " ")
    return "", ""


AMOUNT = r"\(?-?\$?\s?\d{1,3}(?:,\d{3})*\.\d{2}\)?|\(?-?\$?\s?\d+\.\d{2}\)?"


def amount_after_label(text, labels):
    rx = re.compile(r"(?:%s)[^\n$\d(]{0,40}(%s)" % ("|".join(labels), AMOUNT), re.I)
    m = rx.search(text)
    if m:
        return to_float(m.group(1)), m.group(0).replace("\n", " ")
    return None, ""


FITZ_LOCK = threading.RLock()   # PyMuPDF isn't thread-safe: background readers and the screen take turns
FG_WANT = threading.Event()      # set while the screen thread needs the PDF engine - background work steps aside


class fg_lock:
    """Screen-thread access to PyMuPDF: jumps the queue ahead of background readers."""
    def __enter__(self):
        FG_WANT.set()
        FITZ_LOCK.acquire()
        return self

    def __exit__(self, *a):
        FITZ_LOCK.release()
        FG_WANT.clear()


class bg_lock:
    """Background access to PyMuPDF: waits while the screen needs it, holds it only briefly."""
    def __enter__(self):
        import time
        while True:
            while FG_WANT.is_set():
                time.sleep(0.004)
            FITZ_LOCK.acquire()
            if not FG_WANT.is_set():
                return self
            FITZ_LOCK.release()          # the screen asked in the meantime - let it go first

    def __exit__(self, *a):
        FITZ_LOCK.release()


def get_pdf_text(doc, pages=3, ocr=False):
    with FITZ_LOCK:
        return _get_pdf_text(doc, pages, ocr)


def _get_pdf_text(doc, pages=3, ocr=False):
    parts, ocr_note = [], ""
    for i in range(min(pages, doc.page_count)):
        page = doc[i]
        t = page.get_text()
        if not t.strip() and ocr and i == 0:          # OCR is slow (seconds per page) - page 1 only
            ocr_note = "OCR"
            try:
                tp = page.get_textpage_ocr(full=True)
                t = page.get_text(textpage=tp)
            except Exception:
                ocr_note = "OCR unavailable (install Tesseract-OCR)"
        parts.append(t)
    return "\n".join(parts), ocr_note


_EXTRACT_CACHE = {}


def extract_fields(text, entities=None, states=STATES):
    key = (hash(text), len(entities or ()))
    hit = _EXTRACT_CACHE.get(key)
    if hit is not None:
        return dict(hit[0]), dict(hit[1])
    res = _extract_fields(text, entities, states)
    if len(_EXTRACT_CACHE) > 300:
        _EXTRACT_CACHE.clear()
    _EXTRACT_CACHE[key] = res
    return dict(res[0]), dict(res[1])


def _extract_fields(text, entities=None, states=STATES):
    """Best-effort read of a state notice. Returns (fields, evidence)."""
    f, ev = {}, {}
    up = text.upper()

    # jurisdiction
    juris = ""
    if re.search(r"CITY OF NEW YORK|NYC DEPARTMENT OF FINANCE|NEW YORK CITY", up):
        juris = "New York City"
    elif re.search(r"INTERNAL REVENUE SERVICE|DEPARTMENT OF THE TREASURY", up):
        juris = "Federal"
    else:
        best, best_n = "", 0
        for s in states:
            if s in ("Federal", "New York City"):
                continue
            n = len(re.findall(r"\b%s\b" % re.escape(s.upper()), up))
            if n and re.search(r"%s\s+(DEPARTMENT|DEPT|STATE|FRANCHISE|COMPTROLLER|DIVISION|REVENUE|TAX)" % re.escape(s.upper()), up):
                n += 5
            if n > best_n or (n == best_n and n and len(s) > len(best)):
                best, best_n = s, n
        juris = best
    if juris:
        f["juris"], ev["juris"] = juris, "Agency / state name in letter"

    # entity (Control Sheet legal names)
    if entities:
        ntext = norm(text)
        hits = [e for e in entities if len(norm(e)) > 6 and norm(e) in ntext]
        if not hits:
            ktext = entity_key(text)
            hits = [e for e in entities if len(entity_key(e)) > 8 and entity_key(e) in ktext]
        if hits:
            f["entity"], ev["entity"] = max(hits, key=len), "Control Sheet name found in letter"
        else:
            lines = [ln.strip() for ln in text.splitlines()
                     if re.search(r"PARTNERS GROUP|\bPG\b|L\.?P\.?\b|LLC|S\.?C\.?A|LTD", ln, re.I)]
            best, score = "", 0.0
            ekeys = [(e, norm(e)) for e in entities]
            for ln in lines[:40]:
                nl = norm(ln)
                if len(nl) < 6:
                    continue
                for e, ne in ekeys:
                    if abs(len(ne) - len(nl)) > max(len(ne), len(nl)) * 0.35:
                        continue
                    sm = difflib.SequenceMatcher(None, nl, ne)
                    if sm.real_quick_ratio() < 0.82 or sm.quick_ratio() < 0.82:
                        continue
                    r = sm.ratio()
                    if r > score:
                        best, score = e, r
            if score >= 0.82:
                f["entity"], ev["entity"] = best, f"Close match ({int(score * 100)}%) - please confirm"

    # dates
    nd, s = date_after_label(text, [r"notice\s+date", r"date\s+of\s+notice", r"letter\s+date", r"date\s+issued",
                                    r"issue\s+date", r"mailing\s+date", r"date\s+mailed", r"notice\s+issued",
                                    r"\bdate\s*:"])
    if not nd:
        ds = all_dates(text[:1500])
        if ds:
            nd, s = ds[0][1], "First date on page 1"
    if nd:
        f["noticedate"], ev["noticedate"] = nd, s

    rb, s = date_after_label(text, [r"respond\s+by", r"reply\s+by", r"response\s+(?:is\s+)?due", r"pay(?:ment)?\s+by",
                                    r"payment\s+due(?:\s+date)?", r"due\s+date", r"must\s+be\s+received\s+by",
                                    r"on\s+or\s+before", r"no\s+later\s+than", r"amount\s+due\s+by"], window=50)
    if not rb and nd:
        m = re.search(r"within\s+(\d{1,3})\s+days", text, re.I)
        if m:
            rb = nd + datetime.timedelta(days=int(m.group(1)))
            s = m.group(0) + " of notice date"
    if rb and (not nd or rb >= nd):
        f["respond_by"], ev["respond_by"] = rb, s

    # IDs
    tok, s = token_after_label(text, [r"letter\s+id", r"letter\s+(?:number|no\.?|#)", r"notice\s+(?:number|no\.?|#|id)",
                                      r"notice\s+reference", r"reference\s+(?:number|no\.?|#)", r"ref(?:erence)?\.?\s*#",
                                      r"document\s+(?:locator|id|number)", r"correspondence\s+id",
                                      r"case\s+(?:number|no\.?|id)", r"assessment\s+(?:number|no\.?|id)",
                                      r"bill\s+(?:number|no\.?)", r"control\s+(?:number|no\.?)"])
    if tok:
        f["letter"], ev["letter"] = tok, s
    tok, s = token_after_label(text, [r"account\s+(?:number|no\.?|#|id)", r"taxpayer\s+(?:id|number|account)",
                                      r"customer\s+(?:id|number)", r"entity\s+id", r"tax\s+account\s*(?:number|no\.?)?",
                                      r"corporation\s+(?:number|no\.?)"])
    if tok:
        f["acct"], ev["acct"] = tok, s

    # FEIN (XX-XXXXXXX)
    m = re.search(r"\b(\d{2}-\d{7})\b", text)
    if m:
        f["fein"], ev["fein"] = m.group(1), m.group(0)

    # tax year / period
    m = re.search(r"(?:tax\s+(?:year|period)|period\s+end(?:ing|ed)?|year\s+end(?:ing|ed)?|taxable\s+year)[^\n\d]{0,25}"
                  r"((?:\d{1,2}[/\-]\d{1,2}[/\-])?(20\d{2}))", text, re.I)
    if m:
        f["taxyear"], ev["taxyear"] = m.group(2), m.group(0).replace("\n", " ")

    # amounts
    for key, labels in [
        ("tax", [r"tax\s+(?:due|amount|owed|assessed)", r"additional\s+tax", r"unpaid\s+tax", r"\btax\b(?!\s+year|\s+period|\s+type)"]),
        ("penalty", [r"penalt(?:y|ies)"]),
        ("interest", [r"interest"]),
        ("total", [r"total\s+(?:amount\s+)?(?:due|owed|balance)", r"balance\s+due", r"amount\s+(?:you\s+)?owe",
                   r"amount\s+due", r"total\s+due", r"overpayment(?:\s+of)?", r"refund\s+(?:amount|of)"]),
    ]:
        v, s = amount_after_label(text, labels)
        if v is not None:
            f[key], ev[key] = v, s
    if re.search(r"\b(REFUND|OVERPAYMENT|CREDIT\s+BALANCE|WE\s+OWE\s+YOU)\b", up):
        for k in ("tax", "total"):
            if k in f and f[k] > 0:
                f[k] = -f[k]
        ev["refund"] = "Refund / overpayment language (amounts shown negative)"
    if "total" in f and not any(k in f for k in ("tax", "penalty", "interest")):
        f["tax"], ev["tax"] = f["total"], "Only a total was found - placed in Tax Due"

    # notice type
    for name, rx in [
        ("Lien / Levy", r"\bLIEN\b|\bLEVY\b|WARRANT"),
        ("Audit / Examination", r"\bAUDIT\b(?!\s+CHANGE)|EXAMINATION"),
        ("Non-Filer", r"FAILURE\s+TO\s+FILE|NON-?FILER|NO\s+RECORD\s+OF\s+(?:YOUR\s+)?RETURN|RETURN\s+NOT\s+(?:FILED|RECEIVED)|HAVE\s+NOT\s+FILED"),
        ("Refund / Credit", r"\bREFUND\b|OVERPAYMENT|CREDIT\s+BALANCE"),
        ("Information Request", r"REQUEST\s+FOR\s+(?:ADDITIONAL\s+)?INFORMATION|INFORMATION\s+REQUEST|PLEASE\s+PROVIDE|PLEASE\s+SEND|WE\s+NEED\s+(?:MORE|ADDITIONAL)"),
        ("Adjustment / Assessment", r"ASSESSMENT|ADJUST(?:ED|MENT)|PROPOSED|DEFICIENCY|WE\s+CHANGED"),
        ("Penalty", r"PENALTY\s+NOTICE|NOTICE\s+OF\s+PENALTY|PENALTY\s+ASSESS"),
        ("Balance Due", r"BALANCE\s+DUE|AMOUNT\s+DUE|PAYMENT\s+DUE|AMOUNT\s+YOU\s+OWE|PLEASE\s+PAY"),
    ]:
        if re.search(rx, up):
            f["type"], ev["type"] = name, "Keyword match"
            break

    # tax type
    for name, rx in [("Withholding", r"WITHHOLDING"), ("Composite", r"COMPOSITE"),
                     ("PTET", r"PASS-?THROUGH\s+ENTITY\s+TAX|\bPTET\b|\bPTE\s+TAX"),
                     ("Franchise", r"FRANCHISE(?!\s+TAX\s+BOARD)"), ("Sales & Use", r"SALES\s+(?:AND|&)\s+USE|\bUSE\s+TAX")]:
        if re.search(rx, up):
            f["taxtype"], ev["taxtype"] = name, "Keyword match"
            break
    else:
        f["taxtype"], ev["taxtype"] = "Income", "Default"
    return f, ev


# ============================================================== tracker
def load_tracker(path):
    tmp = os.path.join(tempfile.gettempdir(), "_renamer_tracker_copy.xlsx")
    shutil.copy2(path, tmp)
    wb = load_workbook(tmp, data_only=True, read_only=True)
    recs, sheets, missing = [], [], []
    for sname in wb.sheetnames:
        ws = wb[sname]
        try:
            if ws.sheet_state != "visible":
                continue
        except Exception:
            pass
        rows = ws.iter_rows(min_row=HEADER_ROW, values_only=True)
        try:
            header = [clean_cell(h) for h in next(rows)]
        except StopIteration:
            continue
        idx = {COLS[h]: i for i, h in enumerate(header) if h in COLS}
        if "notice" not in idx or "filename" not in idx:
            continue
        sheets.append(sname)
        missing += [f"{h} ({sname})" for h, k in COLS.items() if k not in idx]
        for n, r in enumerate(rows, start=HEADER_ROW + 1):
            rec = {k: clean_cell(r[i]) if i < len(r) else "" for k, i in idx.items()}
            if not rec.get("notice"):
                continue
            rec["_row"] = n
            rec["_sheet"] = sname
            recs.append(rec)
    if not sheets:
        raise ValueError("No tracker tabs found (row 4 needs 'Notice #' and 'File Name (auto)').")

    ref = {"entities": {}, "state_codes": {}, "asset_short": {}, "reasons": [], "sheets": sheets}
    if "Control Sheet" in wb.sheetnames:
        for n, r in enumerate(wb["Control Sheet"].iter_rows(min_row=6, max_col=10, values_only=True), start=6):
            if len(r) > 2 and r[1]:
                info = {k: clean_cell(r[i]) if i < len(r) else "" for i, (k, _) in enumerate(CONTROL_COLS)}
                info["_row"] = n
                ref["entities"][str(r[1]).strip()] = info
    ref["payments"] = []
    if PAYMENTS_SHEET in wb.sheetnames:
        for n, r in enumerate(wb[PAYMENTS_SHEET].iter_rows(min_row=5, max_col=12, values_only=True), start=5):
            if r and r[0] not in (None, ""):
                keys = ["notice", "tab", "entity", "juris", "date", "amount", "method", "conf", "paidby", "notes", "logged", "loggedby"]
                d = {k: clean_cell(r[i]) if i < len(r) else "" for i, k in enumerate(keys)}
                d["_row"] = n
                ref["payments"].append(d)
    if "State Codes" in wb.sheetnames:
        for r in wb["State Codes"].iter_rows(min_row=5, max_row=60, values_only=True):
            if len(r) > 1 and r[0] and r[1]:
                ref["state_codes"][str(r[0]).strip()] = str(r[1]).strip()
    if "Lists" in wb.sheetnames:
        for r in wb["Lists"].iter_rows(min_row=5, max_row=80, values_only=True):
            if len(r) > 0 and r[0]:
                ref["reasons"].append(str(r[0]).strip())
            if len(r) > 4 and r[3] and r[4]:
                ref["asset_short"][str(r[3]).strip()] = str(r[4]).strip()
    wb.close()
    blank_names = sum(1 for r in recs if not r.get("filename"))
    return recs, ref, missing, blank_names


ASSET_SHORT_DEFAULT = {"Private Equity": "PE", "Infrastructure": "INFRA", "Real Estate": "RE", "Private Debt": "PD",
                       "RICs": "RIC", "Royalties": "ROY", "Multi": "MULTI"}
FOLLOWUP_RX = [("Payment Confirmation", r"PAYMENT (?:CONFIRMATION|RECEIVED|RECEIPT)|THANK YOU FOR YOUR PAYMENT|RECEIPT OF PAYMENT"),
               ("2nd Notice", r"SECOND NOTICE|2ND NOTICE|REMINDER NOTICE"),
               ("Final Notice", r"FINAL NOTICE|NOTICE OF INTENT TO LEVY|LAST NOTICE"),
               ("POA", r"POWER OF ATTORNEY|FORM 2848|AUTHORIZATION TO REPRESENT"),
               ("Response", r"\bRESPONSE TO\b|IN RESPONSE TO YOUR|WE RECEIVED YOUR (?:LETTER|RESPONSE|CORRESPONDENCE)"),
               ("Closure", r"NO FURTHER ACTION|CASE (?:IS )?CLOSED|ACCOUNT IS (?:NOW )?(?:PAID|SETTLED)|BALANCE (?:IS )?ZERO")]


ASSET_KEYWORDS = [("Real Estate", r"REAL ESTATE|\bREIT\b|PROPERTY|PROPERTIES|\bREALTY\b|\bRE\b"),
                  ("Infrastructure", r"INFRASTRUCTURE|\bINFRA\b|ENERGY|POWER|UTILIT|MIDSTREAM|RENEWABLE|DIRECT INFRA"),
                  ("Private Debt", r"\bDEBT\b|CREDIT|\bLOAN|LENDING|\bMEZZ|SENIOR SECURED|\bCLO\b"),
                  ("Royalties", r"ROYALT"),
                  ("RICs", r"\bRIC\b|REGULATED INVESTMENT"),
                  ("Private Equity", r"PRIVATE EQUITY|\bPE\b|SECONDAR|BUYOUT|\bACCESS\b|BLOCKER|DIRECT EQUITY|\bPF\b")]
TAB_ASSET = {"Real Estate": "Real Estate", "Private Debt": "Private Debt"}


def guess_asset(name, tab=""):
    """Best guess of asset class from an entity name (used only when the Control Sheet has none)."""
    up = str(name or "").upper()
    for asset, rx in ASSET_KEYWORDS:
        if re.search(rx, up):
            return asset
    return TAB_ASSET.get(tab, "")


_ENT_STOP = {"partners", "partner", "group", "pg", "lp", "llc", "l", "p", "the", "inc", "ltd", "co", "company", "fund",
             "holdings", "holding", "sca", "sarl", "of", "and", "usd", "a", "b"}
_FNAME_NOISE = re.compile(r"\b(notice|letter|cp\d+[a-z]?|ltr\d*|irs|tax|scan|scanned|copy|final|response|rev|v\d+|"
                          r"\d{1,2}[.\-_]\d{1,2}[.\-_]\d{2,4}|\d{8}|20\d{2}[.\-_]\d{2}[.\-_]\d{2}|page|pg\d+|p\d+)\b", re.I)


def _ent_tokens(s):
    t = re.sub(r"partn[a-z]*\s+group", " pg ", str(s or "").lower())
    t = re.sub(r"\bl\.?\s?p\.?(?=\W|$)", " lp ", t)
    t = re.sub(r"\bl\.?l\.?c\.?", " llc ", t)
    return [w for w in re.findall(r"[a-z0-9]+", t)]


@functools.lru_cache(maxsize=20000)
def _ent_core_c(s):
    return frozenset(w for w in _ent_tokens(s) if w not in _ENT_STOP)


def _ent_core(s):
    """Distinctive words of an entity name (drops Partners Group / LP / LLC etc.); numbers are kept."""
    return set(_ent_core_c(str(s or "")))


def clean_fname_entity(fname):
    """Turn a client file name into a likely entity name (strip extension, dates, notice codes, separators)."""
    stem = os.path.splitext(os.path.basename(str(fname or "")))[0]
    stem = re.sub(r"[_]+", " ", stem)
    stem = _FNAME_NOISE.sub(" ", stem)
    parts = [p.strip(" -–.,") for p in re.split(r"\s[-–]\s|\s{2,}", stem) if p.strip(" -–.,")]
    cand = max(parts, key=lambda p: len(_ent_core(p)), default="") if parts else ""
    cand = re.sub(r"^\d+\s+", "", cand).strip()
    return re.sub(r"\s{2,}", " ", cand)


def resolve_entity(text, fname, entities, records=None, extracted=""):
    """Best Control Sheet entity for a notice. Returns (entity, how, confidence 0-100, is_new).
    Order: FEIN in letter > exact name in file name > exact name in letter > account/Letter ID seen on an existing notice
    > best word-match on the file name > text extraction > new name guessed from the file name."""
    ents = entities or {}
    if not ents:
        guess = clean_fname_entity(fname)
        return (extracted or guess, "file name" if not extracted else "letter", 40, True)
    up = str(text or "")
    # 1) FEIN printed on the letter
    feins = set(re.findall(r"\b\d{2}-\d{7}\b", up))
    if feins:
        hits = [e for e, i in ents.items() if (i.get("fein") or "") in feins]
        if len(hits) == 1:
            return hits[0], "FEIN on letter", 100, False
    fkey = entity_key(os.path.splitext(os.path.basename(str(fname or "")))[0])
    # 2) full entity name inside the file name
    if fkey:
        hits = [e for e in ents if len(entity_key(e)) > 8 and entity_key(e) in fkey]
        if hits:
            return max(hits, key=lambda e: len(entity_key(e))), "file name", 97, False
    # 3) name found in the letter (exact / normalized) - from extraction
    if extracted and extracted in ents:
        return extracted, "letter", 95, False
    # 4) account # / Letter ID already used on another notice
    if records:
        ntext = norm(up)
        for r in records:
            for k in ("acct", "letter"):
                v = norm(r.get(k))
                if len(v) >= 6 and v in ntext and r.get("entity") in ents:
                    return r["entity"], f"same {'account #' if k == 'acct' else 'Letter ID'} as notice {r.get('notice')}", 90, False
    # 5) best word-match between the file name and each entity (numbers must agree)
    fcore = _ent_core(clean_fname_entity(fname)) or _ent_core(os.path.basename(str(fname or "")))
    best, bscore = "", 0.0
    if fcore:
        fnums = {w for w in fcore if w.isdigit()}
        for e in ents:
            ecore = _ent_core(e)
            if not ecore:
                continue
            enums = {w for w in ecore if w.isdigit()}
            if enums != fnums and (enums or fnums):
                continue                      # "Access 824" must not match "Access 82"
            inter = len(ecore & fcore)
            if not inter:
                continue
            sc = inter / len(ecore | fcore)
            if sc > bscore:
                best, bscore = e, sc
    if bscore >= 0.6:
        return best, f"best match on file name ({int(bscore * 100)}%)", int(60 + bscore * 35), False
    # 6) fuzzy / partial from the letter text
    if extracted:
        canon = canonical_entity(extracted, ents)
        if canon:
            return canon, "letter", 85, False
    # 7) new entity - name from the file name (or letter), still offer the closest existing one
    guess = clean_fname_entity(fname) if fcore else ""
    if sum(1 for w in _ent_core(guess) if w.isalpha() and len(w) > 2) < 2:
        guess = ""                                  # e.g. "scan0005" is not an entity name
    name = extracted or guess
    if best and bscore >= 0.4:
        return name or best, f"new? (closest: {best}, {int(bscore * 100)}%)", 45, True
    return name, "new - from " + ("letter" if extracted else "file name"), 40, True


def asset_short_for(asset, ref):
    return (ref.get("asset_short", {}) or {}).get(asset) or ASSET_SHORT_DEFAULT.get(asset, "")


def state_code_for(juris, ref):
    j = str(juris or "").strip()
    if not j:
        return ""
    if j == "Federal":
        return "FED"
    return (ref.get("state_codes", {}) or {}).get(j) or STATE_CODES.get(j) or (j.upper() if len(j) <= 4 else "??")


def detect_followup(text, fname=""):
    up = (str(fname) + " " + str(text or "")[:2500]).upper()
    for label, rx in FOLLOWUP_RX:
        if re.search(rx, up):
            return label
    return ""


def tracker_style_name(notice, juris, entity, ref, suffix=""):
    """Replicates the column W formula so a brand-new intake row can be named immediately."""
    if not (notice and juris and entity):
        return ""
    code = state_code_for(juris, ref) or "??"
    info = ref.get("entities", {}).get(entity.strip(), {})
    parts = [notice.strip(), code]
    if info.get("cap"):
        parts.append(info["cap"])
    parts.append(abbreviate_entity(entity))
    short = asset_short_for(info.get("asset", ""), ref)
    if short:
        parts.append(short)
    if suffix:
        parts.append(suffix)
    return " - ".join(parts) + ".pdf"


# ============================================================== Excel / Outlook bridge (pywin32)
class OfficeBridge:
    def __init__(self):
        self.available = win32 is not None

    def _need(self):
        if not self.available:
            raise RuntimeError("Excel/Outlook features need pywin32:\n\n    py -m pip install pywin32\n\nthen rebuild the app.")

    def workbook(self, path):
        self._need()
        wb = getattr(self, "_wb", None)
        if wb is not None and getattr(self, "_wb_path", None) == path:
            try:
                _ = wb.Name          # still open?
                return wb
            except Exception:
                self._wb = None
        wb = self._open_workbook(path)
        self._wb, self._wb_path = wb, path
        return wb

    def _open_workbook(self, path):
        try:
            xl = win32.GetActiveObject("Excel.Application")
        except Exception:
            xl = win32.Dispatch("Excel.Application")
        xl.Visible = True
        target = os.path.normcase(os.path.abspath(path))
        base = os.path.basename(path).lower()
        for wb in xl.Workbooks:
            try:
                if os.path.normcase(str(wb.FullName)) == target or str(wb.Name).lower() == base:
                    return wb
            except Exception:
                continue
        return xl.Workbooks.Open(path)

    def _headers(self, ws):
        # read live every time (one call) so columns you insert in Excel mid-session are always respected
        vals = ws.Range(ws.Cells(HEADER_ROW, 1), ws.Cells(HEADER_ROW, 60)).Value[0]
        return {str(v).strip(): i + 1 for i, v in enumerate(vals) if v}

    def _touch(self):
        self.dirty = True
        self.last_write = datetime.datetime.now().timestamp()

    def save(self, path):
        """Save the tracker workbook in Excel (same as Ctrl+S)."""
        wb = self.workbook(path)
        wb.Save()
        self.dirty = False
        return True

    def reset_cache(self):
        self._hdr_cache = {}

    def _fast(self, wb, on=True):
        """Pause screen redraw, events and recalculation while writing; restore afterwards."""
        app = wb.Application
        try:
            if on:
                self._prev_calc = app.Calculation
                app.ScreenUpdating = False
                app.EnableEvents = False
                app.Calculation = -4135          # manual
            else:
                app.Calculation = getattr(self, "_prev_calc", -4105)
                app.EnableEvents = True
                app.ScreenUpdating = True
        except Exception:
            try:
                app.ScreenUpdating = not on
            except Exception:
                pass

    @staticmethod
    def _serial(d):
        return (d - datetime.date(1899, 12, 30)).days

    def append_row(self, path, values, sheet=SHEET_NAME, fast=True):
        self._touch()
        """values: {header: value}. Writes to the first row with a blank Notice # on `sheet`. Never overwrites formulas."""
        wb = self.workbook(path)
        ws = wb.Worksheets(sheet)
        hdr = self._headers(ws)
        ncol = hdr["Notice #"]
        col_vals = ws.Range(ws.Cells(FIRST_DATA_ROW, ncol), ws.Cells(FIRST_DATA_ROW + 3000, ncol)).Value
        row = FIRST_DATA_ROW + next(i for i, v in enumerate(col_vals) if v[0] in (None, ""))
        last = max(hdr.values())
        rowf = ws.Range(ws.Cells(row, 1), ws.Cells(row, last)).Formula[0]          # one read for the whole row
        abovef = ws.Range(ws.Cells(row - 1, 1), ws.Cells(row - 1, last)).FormulaR1C1[0]
        is_f = lambda col: str(rowf[col - 1]).startswith("=")
        skipped = []
        if fast:
            self._fast(wb, True)
        try:
            for h, v in values.items():
                if h not in hdr or v in (None, ""):
                    continue
                c = ws.Cells(row, hdr[h])
                if is_f(hdr[h]):
                    skipped.append(h)
                    continue
                if isinstance(v, datetime.date):
                    c.Value = self._serial(v)
                    c.NumberFormat = "mm/dd/yyyy"
                elif h == "Notice #":
                    c.NumberFormat = "@"
                    c.Value = str(v)
                else:
                    c.Value = v
            for h, col in hdr.items():   # carry formulas down if past the pre-filled block
                if not is_f(col) and str(rowf[col - 1]) == "" and h not in values and str(abovef[col - 1]).startswith("="):
                    ws.Cells(row, col).FormulaR1C1 = abovef[col - 1]
        finally:
            if fast:
                self._fast(wb, False)
        try:
            fname = ws.Cells(row, hdr["File Name (auto)"]).Value
        except Exception:
            fname = ""
        return row, (fname or ""), skipped

    def append_rows(self, path, items):
        """items: [(values, sheet)]. Writes every row with recalculation paused once. Returns [row, ...]."""
        wb = self.workbook(path)
        rows = []
        self._fast(wb, True)
        try:
            for vals, sheet in items:
                row, _, _ = self.append_row(path, vals, sheet, fast=False)
                rows.append(row)
        finally:
            self._fast(wb, False)
        return rows

    def max_notice(self, path, sheets):
        """Highest numeric Notice # across the given tabs in the OPEN workbook (live, includes unsaved rows)."""
        wb = self.workbook(path)
        best = 0
        for sh in sheets:
            try:
                ws = wb.Worksheets(sh)
                ncol = self._headers(ws)["Notice #"]
                vals = ws.Range(ws.Cells(FIRST_DATA_ROW, ncol), ws.Cells(FIRST_DATA_ROW + 3000, ncol)).Value
            except Exception:
                continue
            for v in vals:
                t = clean_cell(v[0])
                if t.isdigit():
                    best = max(best, int(t))
        return best

    def set_values(self, path, updates):
        self._touch()
        """updates: [(sheet, row, header, value)]. Skips formula cells. Returns count written."""
        wb = self.workbook(path)
        n, hdrs = 0, {}
        self._fast(wb, True)
        try:
            n = self._set_values(wb, updates, hdrs)
        finally:
            self._fast(wb, False)
        return n

    def _set_values(self, wb, updates, hdrs):
        n = 0
        for sheet, row, header, value in updates:
            ws = wb.Worksheets(sheet)
            if sheet not in hdrs:
                hdrs[sheet] = self._headers(ws)
            col = hdrs[sheet].get(header)
            if not col or not row:
                continue
            c = ws.Cells(row, col)
            if header not in INPUT_HEADERS and c.HasFormula:
                continue
            if isinstance(value, datetime.date):
                c.Value = self._serial(value)
                c.NumberFormat = "mm/dd/yyyy"
            elif header == "Notice #":
                c.NumberFormat = "@"
                c.Value = str(value)
            else:
                c.Value = value
            n += 1
        return n

    def append_payment(self, path, pay):
        self._touch()
        """pay: dict with notice, tab, entity, juris, date, amount, method, conf, paidby, notes, logged, loggedby."""
        wb = self.workbook(path)
        ws = wb.Worksheets(PAYMENTS_SHEET)
        vals = ws.Range("A5:A5000").Value
        row = 5 + next(i for i, v in enumerate(vals) if v[0] in (None, ""))
        order = ["notice", "tab", "entity", "juris", "date", "amount", "method", "conf", "paidby", "notes", "logged", "loggedby"]
        for i, k in enumerate(order, start=1):
            v = pay.get(k, "")
            c = ws.Cells(row, i)
            if k == "notice":
                c.NumberFormat = "@"
                c.Value = str(v)
            elif isinstance(v, datetime.date):
                c.Value = self._serial(v)
                c.NumberFormat = "mm/dd/yyyy"
            elif v not in (None, ""):
                c.Value = v
        return row

    def save_entity(self, path, old_name, info):
        self._touch()
        """Add or update an entity on the Control Sheet (row 6+). Returns the row."""
        wb = self.workbook(path)
        ws = wb.Worksheets("Control Sheet")
        names = ws.Range("B6:B2000").Value
        key = (old_name or info.get("name", "")).strip()
        row = None
        for i, v in enumerate(names):
            if v[0] not in (None, "") and str(v[0]).strip() == key:
                row = 6 + i
                break
        if row is None:
            row = 6 + next(i for i, v in enumerate(names) if v[0] in (None, ""))
            if row > 6:
                ws.Rows(row - 1).Copy()
                ws.Rows(row).PasteSpecial(-4122)   # formats only
                ws.Application.CutCopyMode = False
        for col, (k, _) in enumerate(CONTROL_COLS, start=1):
            c = ws.Cells(row, col)
            if c.HasFormula:
                continue
            v = info.get(k, "")
            if k == "cap" and str(v).isdigit():
                c.Value = int(v)
            else:
                c.Value = v
        return row

    def rename_entity(self, path, sheets, old, new):
        self._touch()
        """Replace exact Client / Entity matches on every tracker tab. Returns count."""
        wb = self.workbook(path)
        n = 0
        for sh in sheets:
            ws = wb.Worksheets(sh)
            col = self._headers(ws).get("Client / Entity")
            if not col:
                continue
            vals = ws.Range(ws.Cells(FIRST_DATA_ROW, col), ws.Cells(FIRST_DATA_ROW + 3000, col)).Value
            for i, v in enumerate(vals):
                if v[0] not in (None, "") and str(v[0]).strip() == old:
                    ws.Cells(FIRST_DATA_ROW + i, col).Value = new
                    n += 1
        return n

    def move_row(self, path, src_sheet, row, dest_sheet):
        self._touch()
        """Move one notice's typed values (not formulas) to the first free row of another tracker tab."""
        wb = self.workbook(path)
        src, dst = wb.Worksheets(src_sheet), wb.Worksheets(dest_sheet)
        hs, hd = self._headers(src), self._headers(dst)
        ncol = hd["Notice #"]
        vals = dst.Range(dst.Cells(FIRST_DATA_ROW, ncol), dst.Cells(FIRST_DATA_ROW + 3000, ncol)).Value
        drow = FIRST_DATA_ROW + next(i for i, v in enumerate(vals) if v[0] in (None, ""))
        for h, sc in hs.items():
            c = src.Cells(row, sc)
            if c.HasFormula or h not in hd:
                continue
            d = dst.Cells(drow, hd[h])
            if d.HasFormula:
                continue
            link = None
            try:
                if c.Hyperlinks.Count:
                    link = c.Hyperlinks(1).Address
            except Exception:
                pass
            if h == "Notice #":
                d.NumberFormat = "@"
            if c.Value not in (None, ""):
                d.NumberFormat = c.NumberFormat
                d.Value = c.Value
            if link:
                dst.Hyperlinks.Add(Anchor=d, Address=link, TextToDisplay=str(c.Value or "Open PDF"))
            try:
                c.Hyperlinks.Delete()
            except Exception:
                pass
            c.ClearContents()
        return drow

    def read_values(self, path, sheet, row, headers):
        """Live values from the open workbook for one row (after Excel recalculates)."""
        wb = self.workbook(path)
        ws = wb.Worksheets(sheet)
        hdr = self._headers(ws)
        try:
            if wb.Application.Calculation != -4105:      # not automatic -> recalc this sheet
                ws.Calculate()
        except Exception:
            pass
        last = max(hdr.values())
        vals = ws.Range(ws.Cells(row, 1), ws.Cells(row, last)).Value[0]   # one read for the whole row
        out = {}
        for h in headers:
            if h in hdr:
                v = vals[hdr[h] - 1]
                if hasattr(v, "year") and hasattr(v, "month"):
                    v = datetime.date(v.year, v.month, v.day)
                out[h] = clean_cell(v)
        return out

    def set_links(self, path, pairs, style="hyperlink"):
        self._touch()
        """pairs: [(notice #, file path, sheet)]. Returns count written."""
        wb = self.workbook(path)
        by_sheet = {}
        for p in pairs:
            by_sheet.setdefault(p[2] if len(p) > 2 and p[2] else SHEET_NAME, []).append(p[:2])
        return sum(self._set_links_sheet(wb.Worksheets(sh), prs, style) for sh, prs in by_sheet.items())

    def _set_links_sheet(self, ws, pairs, style):
        hdr = self._headers(ws)
        if "Link" not in hdr:
            raise RuntimeError("No 'Link' column in the tracker header row.")
        ncol, lcol = hdr["Notice #"], hdr["Link"]
        vals = ws.Range(ws.Cells(FIRST_DATA_ROW, ncol), ws.Cells(FIRST_DATA_ROW + 3000, ncol)).Value
        lookup = {}
        for i, v in enumerate(vals):
            if v[0] not in (None, ""):
                lookup.setdefault(clean_cell(v[0]), FIRST_DATA_ROW + i)
        n = 0
        for notice, fpath in pairs:
            r = lookup.get(str(notice).strip())
            if not r:
                continue
            cell = ws.Cells(r, lcol)
            if cell.HasFormula:
                continue
            if style == "hyperlink":
                try:
                    cell.Hyperlinks.Delete()
                except Exception:
                    pass
                ws.Hyperlinks.Add(Anchor=cell, Address=fpath, TextToDisplay="Open PDF")
            else:
                cell.Value = fpath
            n += 1
        return n

    def outlook_draft(self, to, cc, subject, html, attachment=None, mode="display"):
        self._need()
        ol = win32.Dispatch("Outlook.Application")
        m = ol.CreateItem(0)
        m.To, m.CC, m.Subject = to, cc, subject
        if attachment and os.path.exists(attachment):
            m.Attachments.Add(os.path.abspath(attachment))
        if mode == "save":
            m.HTMLBody = html
            m.Save()
        else:
            m.Display(False)
            m.HTMLBody = html + (m.HTMLBody or "")   # keeps the user's default signature


# ============================================================== background Excel worker
class ExcelWorker:
    """Runs every Excel call on one background thread (with its own COM connection), in order.
    call() waits for the answer; submit() returns at once and runs a callback on the screen thread when done."""
    BUSY = (-2147418111, -2147417846)          # RPC_E_CALL_REJECTED / RPC_E_SERVERCALL_RETRYLATER

    def __init__(self):
        self.q = queue.Queue()
        self.results = queue.Queue()
        self.bridge = OfficeBridge()
        self.pending = 0
        threading.Thread(target=self._run, daemon=True).start()

    def _run(self):
        if pythoncom is not None:
            try:
                pythoncom.CoInitialize()
            except Exception:
                pass
        while True:
            name, args, kw, ev, box, cb = self.q.get()
            try:
                box["r"] = self._do(name, args, kw)
            except Exception as ex:
                box["e"] = ex
            self.pending = max(0, self.pending - 1)
            if ev is not None:
                ev.set()
            if cb is not None:
                self.results.put((cb, box.get("r"), box.get("e")))

    def _do(self, name, args, kw):
        import time
        fn = getattr(self.bridge, name)
        for attempt in range(30):
            try:
                return fn(*args, **kw)
            except Exception as ex:
                code = getattr(ex, "hresult", None) or (ex.args[0] if getattr(ex, "args", None) else None)
                if code in self.BUSY or "rejected" in str(ex).lower() or "busy" in str(ex).lower():
                    time.sleep(0.2)          # Excel is busy (e.g. user typing / saving) - try again shortly
                    continue
                raise
        return fn(*args, **kw)

    def call(self, name, *args, **kw):
        ev, box = threading.Event(), {}
        self.pending += 1
        self.q.put((name, args, kw, ev, box, None))
        ev.wait()
        if "e" in box:
            raise box["e"]
        return box.get("r")

    def submit(self, name, *args, callback=None, **kw):
        self.pending += 1
        self.q.put((name, args, kw, None, {}, callback or (lambda r, e: None)))


class ExcelProxy:
    """Looks like OfficeBridge, but every call goes through the background worker."""

    def __init__(self):
        self._w = ExcelWorker()

    @property
    def available(self):
        return self._w.bridge.available

    @property
    def dirty(self):
        return getattr(self._w.bridge, "dirty", False)

    @property
    def last_write(self):
        return getattr(self._w.bridge, "last_write", 0)

    @property
    def busy(self):
        return self._w.pending > 0

    def submit(self, name, *args, callback=None, **kw):
        self._w.submit(name, *args, callback=callback, **kw)

    def poll(self):
        out = []
        try:
            while True:
                out.append(self._w.results.get_nowait())
        except queue.Empty:
            pass
        return out

    def __getattr__(self, name):
        if name.startswith("__"):
            raise AttributeError(name)
        return lambda *a, **k: self._w.call(name, *a, **k)


# ============================================================== 8-bit sound effects
SFX_RATE = 22050
SFX_DIR = os.path.join(tempfile.gettempdir(), "notice_renamer_sfx")
SFX_DEFS = {
    "coin":    [(988, .07, "sq"), (1319, .22, "sq")],
    "sparkle": [(1568, .05, "sin"), (2093, .05, "sin"), (2637, .10, "sin")],
    "whoosh":  [("sweep", 600, 150, .18)],
    "rewind":  [(784, .06, "sq"), (659, .06, "sq"), (523, .06, "sq"), (392, .12, "sq")],
    "buzz":    [(110, .25, "saw")],
    "click":   [(1800, .02, "sq")],
    "powerup": [(392, .05, "sq"), (523, .05, "sq"), (659, .05, "sq"), (784, .05, "sq"), (1047, .12, "sq")],
    "levelup": [(523, .08, "sq"), (659, .08, "sq"), (784, .08, "sq"), (1047, .08, "sq"),
                (0, .04, "sq"), (784, .08, "sq"), (1047, .25, "sq")],
    "fanfare": [(523, .12, "sq"), (523, .12, "sq"), (523, .12, "sq"), (523, .35, "sq"),
                (415, .35, "sq"), (466, .35, "sq"), (523, .15, "sq"), (0, .08, "sq"),
                (466, .12, "sq"), (523, .6, "sq")],
}


def _tone(freq, dur, kind, vol=0.35):
    n = int(SFX_RATE * dur)
    out = []
    for i in range(n):
        t = i / SFX_RATE
        env = min(1.0, i / 200) * min(1.0, (n - i) / 600)
        if freq == 0:
            s = 0.0
        elif kind == "sin":
            s = math.sin(2 * math.pi * freq * t)
        elif kind == "saw":
            s = 2 * ((freq * t) % 1) - 1
        else:
            s = 1.0 if math.sin(2 * math.pi * freq * t) >= 0 else -1.0
        out.append(s * env * vol)
    return out


def _sweep(f0, f1, dur, vol=0.3):
    n = int(SFX_RATE * dur)
    out, ph = [], 0.0
    for i in range(n):
        ph += 2 * math.pi * (f0 + (f1 - f0) * i / n) / SFX_RATE
        out.append(math.sin(ph) * math.sin(math.pi * i / n) * vol)
    return out


def build_sfx():
    os.makedirs(SFX_DIR, exist_ok=True)
    paths = {}
    for name, notes in SFX_DEFS.items():
        p = os.path.join(SFX_DIR, name + ".wav")
        if not os.path.exists(p):
            smp = []
            for nt in notes:
                smp += _sweep(*nt[1:]) if nt[0] == "sweep" else _tone(*nt)
            with wave.open(p, "wb") as w:
                w.setnchannels(1)
                w.setsampwidth(2)
                w.setframerate(SFX_RATE)
                w.writeframes(b"".join(struct.pack("<h", int(max(-1, min(1, s)) * 32767)) for s in smp))
        paths[name] = p
    return paths


class SFX:
    def __init__(self, enabled=True):
        self.enabled = enabled and winsound is not None
        self.paths = {}
        if winsound is not None:
            threading.Thread(target=self._load, daemon=True).start()

    def _load(self):
        try:
            self.paths = build_sfx()
        except Exception:
            self.paths = {}

    def play(self, name):
        if self.enabled and name in self.paths:
            try:
                winsound.PlaySound(self.paths[name], winsound.SND_FILENAME | winsound.SND_ASYNC | winsound.SND_NODEFAULT)
            except Exception:
                pass


# ============================================================== End User License Agreement
# Edit LICENSOR / CONTACT to your firm's details. Bump EULA_VERSION whenever the text changes -
# every user is asked to accept again on next launch.
LICENSOR = "KPMG Partners Group Team"
CONTACT = "marcoechevarria@kpmg.com"
EULA_VERSION = "1.1"
EULA_DATE = "December 24, 2026"
# Release notes shown in the agreement and in Help > What's New. Add the newest version at the top.
VERSION_HISTORY = [
    ("7.1", "Dec 24, 2026", "📦 Final Package: gathers every renamed notice PDF into Asset Class \\ Jurisdiction folders (copy or move) with an index of all files; new filing option to file renames that way as you go."),
    ("7.0", "Dec 24, 2026", "Arrow-key workflow: ↓ / ↑ move through files, → skips, ← goes back, Enter renames - the file list keeps keyboard focus after every action (all remappable)."),
    ("6.9", "Dec 24, 2026", "Custom keyboard shortcuts: Settings > Shortcuts (or Help > Keyboard Shortcuts) - click Change and press any key combo; conflicts are caught; reset to defaults anytime."),
    ("6.8", "Dec 24, 2026", "Navigation pad: ◀ Prev · ⏭ Skip · Next ▶ sit side by side (on the Rename tab and under the preview), with shortcuts Alt+↑ / Alt+↓ (or Ctrl+← / Ctrl+→) and Ctrl+K to skip."),
    ("6.7", "Dec 24, 2026", "Dropdowns show a live suggestion list as you type (any part of the name); ↓/↑ to move, Enter / Tab / click to pick; clicking the arrow always shows the full list."),
    ("6.6", "Dec 24, 2026", "Reading a PDF never freezes the app: text is read in the background (you can keep skipping), OCR only runs on page 1 of scanned pages, and the timing readout shows when OCR was used."),
    ("6.5", "Dec 24, 2026", "File list navigation: arrow keys / clicks move instantly and only the file you stop on is drawn; read-ahead covers the next 4 files and the previous one; optional timing readout (Settings > General)."),
    ("6.4", "Dec 24, 2026", "Much snappier navigation: instant draft preview that sharpens a moment later, name-matching results remembered, the notice list only redraws when something changed, and the Intake form fills only when you open that tab."),
    ("6.3", "Dec 24, 2026", "Skip / Next are instant: the screen always gets priority over background PDF reading (background work pauses the moment you move), read-ahead waits until you stop, and a skipped file is never read at all."),
    ("6.2", "Dec 24, 2026", "No more pauses: Excel updates (Quick Update, status changes, bulk updates, links, auto-save) run in the background while you keep working; Bulk Log writes all rows in one Excel call."),
    ("6.1", "Dec 24, 2026", "One-click bulk status: right-click selected notices (or PDFs) > Set Status > Open / In Progress / Closed …; files can also be bulk-marked Pending / Skipped / Done. Undo supported."),
    ("6.0", "Dec 24, 2026", "Progress is saved: the tracker auto-saves in Excel a few seconds after each change (or on a timer, or off), and each folder remembers which files you Skipped or renamed between sessions."),
    ("5.9", "Dec 24, 2026", "File names are tidied automatically (extra spaces, empty ' - ' parts, CAP ID 0 dropped) so renames no longer stop with 'extra spaces'."),
    ("5.8", "Dec 24, 2026", "Smarter entity matching everywhere (Intake, Bulk Log, suggested names, Batch Rename): uses the client's file name as a clue, FEIN and account numbers in the letter, and best-match scoring against the Control Sheet; brand-new entities are pre-filled (name, asset class) and can be added to the Control Sheet in bulk."),
    ("5.7", "Dec 24, 2026", "➕ Bulk Log: select skipped PDFs and log them all as new tracker notices at once - set shared fields (e.g. Federal, Informational, Closed) once, while entity, Letter ID, dates and amounts are read from each PDF; review/edit, then send and rename in one step."),
    ("5.6", "Dec 24, 2026", "🧩 Bulk Update: select several notices (or PDFs) and set Status, Assigned To, Notice Type, Tax Type, Reason, POA, Flag, dates, notes and review notes in one step, with Undo. Excel writes pause recalculation for speed."),
    ("5.5", "Dec 24, 2026", "Even faster navigation: the next 2 files are pre-read and pre-drawn in the background, faster preview drawing (no image conversion), quicker list refresh."),
    ("5.4", "Dec 24, 2026", "Faster file navigation and Skip: the preview shows instantly and the PDF is read just after (skipped if you keep moving), PDF text is cached per file, Skip / status changes update one row instead of redrawing the whole list."),
    ("5.3", "Dec 24, 2026", "Batch Rename 5-20x faster: tracker match keys built once, word-set lookup for Notice #, reads pages 1-2 only, runs in the background with a progress bar and Cancel (window stays responsive)."),
    ("5.2", "Dec 24, 2026", "Dropdowns: type any part of a name (words in any order) and press Tab or Enter to take the best match and jump to the next field; Enter also moves to the next field in Intake and Edit Notice."),
    ("5.1", "Dec 24, 2026", "Rename tab: Jurisdiction filter (type to search), alongside Logged / Status / Tab / Flagged."),
    ("5.0", "Dec 24, 2026", "Rename tab filters: Logged (today / 7 days / 30 days / this month / not logged), Status, Tab and ⚑ Flagged, with a Logged column and newest-first sorting; one-click Clear."),
    ("4.9", "Dec 24, 2026", "Intake: asset class fills automatically (Control Sheet, or guessed from the entity name / tab); live Total Due (auto) field = Tax + Penalties + Interest - Payments/Credits on Intake and Edit Notice."),
    ("4.8", "Dec 24, 2026", "Speed: Excel reads/writes batched (screen updating paused, whole-row reads), PDF text and field extraction cached, faster entity matching, debounced search and preview redraws."),
    ("4.7", "Dec 24, 2026", "💡 Suggested file names: unmatched PDFs get a full name built automatically (next Notice #, state code, CAP ID, entity, asset-class abbreviation); Name Builder fills CAP ID and asset class as you type an entity or state; follow-up letters get a suffix automatically."),
    ("4.6", "Dec 24, 2026", "Quick Update on the Rename tab: change status, close the notice (sets Date Resolved), edit Resolution / Notes and add a review note while renaming - saved on its own or together with Rename."),
    ("4.5", "Dec 24, 2026", "📁 Renamed Files button: opens the folder where renamed PDFs go, and can gather files already renamed in place into that folder."),
    ("4.4", "Dec 24, 2026", "Matches the new tracker layout: Response Due column (intake writes it, Edit Notice edits it, deadlines read it), Asset Class column, Logged By removed. Dashboard adds Open $ by Asset Class."),
    ("4.3", "Dec 24, 2026", "📊 Dashboard tab: KPI cards, status / aging / tracker tab / notice type charts, top entities and upcoming deadlines - click any bar to filter the notice list. Notice Summary now covers every tracker tab."),
    ("4.2", "Dec 24, 2026", "🗺 Map tab: U.S. tile map that lights up the selected notice's jurisdiction, shades states by open notices or $ due, shows details on hover, and filters the notice list when you click a state."),
    ("4.1", "Dec 24, 2026", "Intake: CAP ID, FEIN, Asset Class, Return Type, POA, Flag and review note - new or changed entity details are saved to the Control Sheet on send. Payment entry removed from Edit Notice (Payments/Credits field stays)."),
    ("4.0", "Dec 24, 2026", "Payments (log + Payments/Credits that nets Total Due); Date Logged / Logged By; edit every tracker detail; Entities manager to add/update Control Sheet entities (CAP ID, FEIN, asset class) and move notices to the right tab; Letter ID column; autocomplete in dropdowns; blank amounts saved as 0."),
    ("3.9", "Dec 24, 2026", "Tutorial mode: guided tour that highlights each part of the app, with background and feature overview (Help > Tutorial)."),
    ("3.8", "Dec 24, 2026", "Edit Notice tab (change amounts, dates, status etc. on existing notices); Important flag and dated Review Notes; Sync file names with tracker; bulk find & replace in file names; F2 rename; quick suffix buttons."),
    ("3.7", "Dec 24, 2026", "License agreement now includes version history and a feedback section; Help > Send Feedback."),
    ("3.6", "Dec 24, 2026", "Subfolder view with Folder column/filter; Import Zips sorts into dated folders, scans download folders, opens zips inside zips; long file path support."),
    ("3.5", "Dec 24, 2026", "End user license agreement on first launch."),
    ("3.4", "Dec 24, 2026", "Import Zip with automatic Zip File Date; bulk file actions (set zip date, move, open, skip, batch-rename selected); Aptos font."),
    ("3.3", "Dec 24, 2026", "Automatic entity / CAP ID / asset class matching to the Control Sheet."),
    ("3.2", "Dec 24, 2026", "Automatic next Notice # (checked live against Excel)."),
    ("3.1", "Dec 24, 2026", "Multi-tab trackers (PE & Infra, Real Estate, Private Debt, Other Assets, Unassigned); intake routes by asset class."),
    ("3.0", "Dec 23, 2026", "New Notice Intake, batch rename, folder/tracker check, deadlines, auto-filing, tracker links, split/merge, Outlook drafts, sound effects."),
]


def version_history_text(limit=None):
    rows = VERSION_HISTORY[:limit] if limit else VERSION_HISTORY
    return "\n".join(f"  - v{v} ({d}): {note}" for v, d, note in rows)
EULA_TEXT = f"""NOTICE PDF RENAMER - END USER LICENSE AGREEMENT
Version {EULA_VERSION}  |  Effective {EULA_DATE}

Please read this agreement carefully. By clicking "I Accept" you agree to these terms. If you do not agree, click "Decline" and the application will close.

1. LICENSE GRANT
{LICENSOR} grants you a limited, non-exclusive, non-transferable, revocable license to use Notice PDF Renamer (the "Software") solely for authorized internal business purposes, such as organizing, renaming and logging tax notice documents for engagements you are assigned to.

2. RESTRICTIONS
You may not: (a) distribute, sell, sublicense or share the Software outside your organization; (b) give the Software to clients or other third parties; (c) modify, reverse engineer or redistribute it except as authorized by {LICENSOR}; (d) use it for any unlawful purpose or in breach of your organization's policies.

3. CONFIDENTIAL AND CLIENT DATA
The Software works with confidential client information (tax notices, entity names, identification numbers and amounts). You are responsible for handling that information in line with your organization's confidentiality, data protection and records retention policies. The Software processes files locally on your computer and in your own Excel and Outlook; it does not send data to the internet. Email drafts are created in Outlook but never sent automatically - you are responsible for reviewing recipients and content before sending.

4. YOUR RESPONSIBILITY TO REVIEW
Information read from PDFs (dates, amounts, IDs, entities, deadlines) and automatic matches are best-effort suggestions and may be incomplete or wrong. You must review all extracted data, file names, tracker entries and deadlines before relying on them. The Software does not provide tax, legal or accounting advice, and it does not replace professional judgment or required review procedures.

5. FILES AND RECORDS
The Software renames, moves, splits and merges files and writes to the tracker workbook. Keep appropriate backups. A rename log is kept in each working folder, and Undo is available for recent actions in the current session only.

6. OWNERSHIP
The Software is owned by {LICENSOR}. This agreement does not transfer ownership or any rights other than the license above.

7. THIRD-PARTY COMPONENTS
The Software includes open-source components, which are licensed under their own terms:
  - Python (PSF License); pywin32 (PSF License)
  - PyMuPDF (GNU AGPL v3.0 or commercial license from Artifex Software, Inc.)
  - Pillow (MIT-CMU / HPND License); openpyxl (MIT License)
  - Built with PyInstaller (GPL v2 with bootloader exception)
  - Optional: Tesseract OCR (Apache License 2.0)
Nothing in this agreement limits your rights under those licenses.

8. NO WARRANTY
THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NON-INFRINGEMENT.

9. LIMITATION OF LIABILITY
TO THE MAXIMUM EXTENT PERMITTED BY LAW, {LICENSOR.upper()} WILL NOT BE LIABLE FOR ANY INDIRECT, INCIDENTAL, SPECIAL OR CONSEQUENTIAL DAMAGES, OR FOR LOSS OF DATA, FILES OR PROFITS, ARISING FROM USE OF OR INABILITY TO USE THE SOFTWARE, INCLUDING MISSED DEADLINES OR INCORRECT ENTRIES.

10. TERMINATION
This license ends automatically if you breach these terms or leave the engagement or organization. On termination you must stop using and delete the Software.

11. UPDATES
{LICENSOR} may update the Software or this agreement. Continued use after an updated agreement is presented requires your acceptance of the new version.

12. VERSION HISTORY
Each release of the Software is numbered. When the Software or this agreement changes, the new version is listed here and in Help > What's New. If this agreement's version changes, you will be asked to accept it again.
Agreement version {EULA_VERSION}. Software releases:
{version_history_text()}

13. FEEDBACK AND PRODUCT IMPROVEMENT
Your feedback makes the Software better. Please email {CONTACT} with suggestions, feature requests, bugs or anything that slows you down (Help > Send Feedback opens a pre-filled email). Feedback is voluntary; by sending it you agree it may be used to improve the Software, with no obligation on either side. Please do not include client confidential information in feedback emails beyond what is needed to describe an issue - a screenshot with client details removed is ideal.

14. CONTACT
Questions about this agreement: {CONTACT}.

By clicking "I Accept", you confirm that you have read, understood and agree to this agreement.
"""


# ============================================================== main app
class RenamerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE} v{APP_VERSION}")
        try:
            base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
            self.iconbitmap(os.path.join(base, "renamer.ico"))
        except Exception:
            pass
        self.geometry("1650x940")
        self.minsize(1250, 720)

        self.cfg = load_config()
        self.folder = self.cfg.get("folder", "")
        self.tracker_path = self.cfg.get("tracker", "")
        self.records = []
        self.ref = {"entities": {}, "state_codes": {}, "asset_short": {}, "reasons": []}
        self.files, self.status = [], {}
        self.undo_stack = []          # list of batches; each batch = [(src, dst), ...]
        self.current = None
        self.doc = None
        self.page_no = 0
        self.rotation = 0
        self.zoom = self.cfg.get("zoom", 0)
        self._img = None
        self.selected_rec = None
        self.scores = {}
        self.pdf_text = ""
        self.streak = 0
        self._filling = False
        self.tip = None
        self.sfx = SFX(self.cfg["sound"])
        self.office = ExcelProxy()
        self.zip_dates = {}

        self._build_style()
        if not self._ensure_eula():
            self.destroy()
            sys.exit(0)
        self._build_menu()
        self._build_ui()
        self._bind_keys()
        self._refresh_shortcut_hint()

        if self.tracker_path and os.path.exists(self.tracker_path):
            self.reload_tracker(quiet=True)
        if self.folder and os.path.isdir(self.folder):
            self.load_folder(self.folder)
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(3000, self._autosave_tick)
        self.after(60, self._excel_poll)
        if not self.cfg.get("tutorial_done"):
            self.after(900, lambda: self.start_tutorial(first_run=True))

    # ------------------------------------------------------------ style / menu
    def _build_style(self):
        global UI_FONT
        try:
            fams = set(tkfont.families(self))
            UI_FONT = next((f for f in ("Aptos", "Aptos Display", "Segoe UI", "Arial") if f in fams), "Arial")
        except Exception:
            UI_FONT = "Arial"
        for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
            try:
                tkfont.nametofont(name).configure(family=UI_FONT, size=10)
            except Exception:
                pass
        st = ttk.Style(self)
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass
        st.configure(".", font=(UI_FONT, 10))
        st.configure("Treeview.Heading", background=GREEN, font=(UI_FONT, 10, "bold"))
        st.configure("Treeview", rowheight=22)
        st.configure("Header.TLabel", font=(UI_FONT, 11, "bold"))
        st.configure("Title.TLabel", font=(UI_FONT, 14, "bold"))
        st.configure("Accent.TButton", font=(UI_FONT, 10, "bold"), background=GREEN)
        st.map("Accent.TButton", background=[("active", "#9BD785")])
        st.configure("TNotebook.Tab", padding=(12, 4), font=(UI_FONT, 10, "bold"))

    # ------------------------------------------------------------ license agreement
    def _ensure_eula(self):
        acc = self.cfg.get("eula", {})
        if isinstance(acc, dict) and acc.get("version") == EULA_VERSION:
            return True
        self.withdraw()
        ok = self.show_eula(require=True)
        if ok:
            self.deiconify()
        return ok

    def show_eula(self, require=True):
        """require=True: first-run acceptance (Accept enabled after scrolling to the end). False: read-only view."""
        result = {"ok": False}
        win = tk.Toplevel(self)
        win.title(f"{APP_TITLE} - License Agreement")
        win.geometry("760x640")
        win.minsize(600, 460)
        if not require:
            win.transient(self)
        try:
            win.iconbitmap(os.path.join(getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__))), "renamer.ico"))
        except Exception:
            pass
        ttk.Label(win, text="End User License Agreement", style="Title.TLabel").pack(anchor="w", padx=12, pady=(10, 2))
        hint = ttk.Label(win, text="Scroll to the end to enable “I Accept”." if require else
                         self._eula_status_text(), foreground="#595959")
        hint.pack(anchor="w", padx=12)
        frame = ttk.Frame(win)
        frame.pack(fill="both", expand=True, padx=12, pady=8)
        txt = tk.Text(frame, wrap="word", font=(UI_FONT, 10), relief="solid", bd=1, padx=10, pady=8)
        sb = ttk.Scrollbar(frame, orient="vertical", command=txt.yview)
        bf = ttk.Frame(win)
        bf.pack(fill="x", padx=12, pady=(0, 10))
        agree_var = tk.BooleanVar(value=False)
        accept_btn = ttk.Button(bf, text="I Accept", style="Accent.TButton", state="disabled")
        chk = ttk.Checkbutton(bf, text="I have read and agree to the License Agreement", variable=agree_var, state="disabled")

        def update_buttons(*_):
            accept_btn.configure(state="normal" if agree_var.get() else "disabled")

        def on_scroll(first, last):
            sb.set(first, last)
            if float(last) >= 0.999 and require:
                chk.configure(state="normal")
                hint.configure(text="Tick the box and click “I Accept” to continue.")

        txt.configure(yscrollcommand=on_scroll)
        sb.pack(side="right", fill="y")
        txt.pack(fill="both", expand=True)
        txt.insert("1.0", EULA_TEXT)
        txt.tag_add("title", "1.0", "1.end")
        txt.tag_configure("title", font=(UI_FONT, 12, "bold"))
        txt.configure(state="disabled")

        def accept():
            self.cfg["eula"] = {"version": EULA_VERSION,
                                "accepted_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "user": os.environ.get("USERNAME") or os.environ.get("USER", "")}
            save_config(self.cfg)
            result["ok"] = True
            win.destroy()

        def decline():
            if require:
                messagebox.showinfo(APP_TITLE, "You need to accept the License Agreement to use the app. It will now close.", parent=win)
            win.destroy()

        if require:
            agree_var.trace_add("write", update_buttons)
            ttk.Button(bf, text="Decline", command=decline).pack(side="right")
            accept_btn.configure(command=accept)
            accept_btn.pack(side="right", padx=6)
            chk.pack(side="left")
            win.protocol("WM_DELETE_WINDOW", decline)
            win.after(300, lambda: on_scroll(*txt.yview()))   # short screens: enable if no scrolling is needed
        else:
            ttk.Button(bf, text="Close", command=win.destroy).pack(side="right")
        win.lift()
        win.focus_force()
        win.grab_set()
        self.wait_window(win)
        return result["ok"]

    def send_feedback(self):
        import urllib.parse
        subject = f"{APP_TITLE} v{APP_VERSION} - feedback"
        body = ("Hi,\n\nSuggestion / issue:\n\n\nWhat I was doing when it happened:\n\n\n"
                f"App version: {APP_VERSION}\nWindows user: {os.environ.get('USERNAME', '')}\n"
                "(Please remove any client confidential details.)\n")
        url = f"mailto:{CONTACT}?subject={urllib.parse.quote(subject)}&body={urllib.parse.quote(body)}"
        try:
            if self.office.available and self.cfg.get("outlook", True):
                self.office.outlook_draft(CONTACT, "", subject, body.replace("\n", "<br>"), None, "display")
            else:
                raise RuntimeError
        except Exception:
            try:
                import webbrowser
                webbrowser.open(url)
            except Exception:
                self.clipboard_clear()
                self.clipboard_append(CONTACT)
                messagebox.showinfo(APP_TITLE, f"Please email your feedback to {CONTACT} (address copied to clipboard).")

    def _eula_status_text(self):
        acc = self.cfg.get("eula", {})
        if isinstance(acc, dict) and acc.get("accepted_at"):
            return f"Version {acc.get('version')} accepted by {acc.get('user') or 'you'} on {acc.get('accepted_at')}."
        return "Not yet accepted."

    def _build_menu(self):
        mb = tk.Menu(self)
        m = tk.Menu(mb, tearoff=0)
        m.add_command(label="Choose PDF Folder…", command=self.choose_folder)
        m.add_command(label="Choose Tracker…", command=self.choose_tracker)
        m.add_separator()
        m.add_command(label="Reload Tracker", command=self.reload_tracker)
        m.add_command(label="Refresh Folder", command=lambda: self.load_folder(self.folder))
        m.add_command(label="Open Rename Log", command=self.open_log)
        m.add_separator()
        m.add_command(label="Exit", command=self.on_close)
        mb.add_cascade(label="File", menu=m)

        t = tk.Menu(mb, tearoff=0)
        t.add_command(label="Batch Auto-Rename…   Ctrl+B", command=self.batch_rename)
        t.add_command(label="Folder ↔ Tracker Check…", command=lambda: self.open_reports(0))
        t.add_command(label="Deadline Scan…", command=lambda: self.open_reports(3))
        t.add_separator()
        t.add_command(label="Split Current PDF…", command=self.split_pdf)
        t.add_command(label="Merge Selected PDFs…", command=self.merge_pdfs)
        t.add_separator()
        t.add_command(label="Sync File Names with Tracker…", command=lambda: self.sync_names(all_files=True))
        t.add_separator()
        t.add_command(label="🏢 Entities (Control Sheet)…", command=self.open_entities)
        t.add_command(label="🧩 Bulk Update Selected Notices…", command=lambda: self.bulk_update())
        t.add_command(label="↶ Undo Last Bulk Update", command=lambda: self.undo_bulk_update())
        t.add_separator()
        t.add_command(label="📁 Open Renamed Files Folder", command=self.open_renamed_folder)
        t.add_command(label="📦 Build Final Package (Asset Class \\ Jurisdiction)…", command=self.build_package)
        t.add_command(label="📦 Gather renamed files into \\Renamed…", command=self.gather_renamed)
        t.add_command(label="Find & Replace in File Names…", command=self.find_replace_names)
        t.add_separator()
        t.add_command(label="Update Tracker Links for All Named Files", command=self.update_all_links)
        t.add_command(label="Draft PG Escalation Email", command=self.draft_escalation)
        mb.add_cascade(label="Tools", menu=t)

        s = tk.Menu(mb, tearoff=0)
        s.add_command(label="Preferences…", command=self.open_settings)
        self.sound_menu_var = tk.BooleanVar(value=self.cfg["sound"])
        s.add_checkbutton(label="Sound Effects", variable=self.sound_menu_var, command=self._toggle_sound_menu)
        mb.add_cascade(label="Settings", menu=s)

        h = tk.Menu(mb, tearoff=0)
        h.add_command(label="⌨ Keyboard Shortcuts…", command=lambda: self.open_shortcuts())
        h.add_command(label="🎓 Tutorial / Guided Tour", command=self.start_tutorial)
        h.add_separator()
        h.add_command(label="What's New", command=lambda: messagebox.showinfo(
            f"{APP_TITLE} - What's New", f"You're on v{APP_VERSION}.\n\n" + version_history_text(5).replace("  - ", "• ")))
        h.add_command(label="Send Feedback…", command=self.send_feedback)
        h.add_command(label="License Agreement", command=lambda: self.show_eula(require=False))
        h.add_command(label="About", command=lambda: messagebox.showinfo(APP_TITLE, f"{APP_TITLE} v{APP_VERSION}\nState Notice Tracker companion.\n\nFeedback & suggestions: {CONTACT}"))
        mb.add_cascade(label="Help", menu=h)
        self.config(menu=mb)

    def _set_sound(self, on):
        self.cfg["sound"] = bool(on)
        self.sfx.enabled = self.cfg["sound"] and winsound is not None
        self.sound_menu_var.set(self.cfg["sound"])
        self.sound_var.set(self.cfg["sound"])

    def _toggle_sound_menu(self):
        self._set_sound(self.sound_menu_var.get())

    # ------------------------------------------------------------ layout
    def _build_ui(self):
        bar = ttk.Frame(self, padding=(8, 6))
        bar.pack(fill="x")
        ttk.Label(bar, text=APP_TITLE, style="Title.TLabel").pack(side="left", padx=(0, 16))
        ttk.Button(bar, text="📂 PDF Folder", command=self.choose_folder).pack(side="left")
        ttk.Button(bar, text="📊 Tracker", command=self.choose_tracker).pack(side="left", padx=4)
        ttk.Button(bar, text="⟳ Reload", command=self.reload_tracker).pack(side="left")
        zb = ttk.Menubutton(bar, text="📦 Import Zips")
        zm = tk.Menu(zb, tearoff=0)
        zm.add_command(label="Select zip file(s)…", command=self.import_zips)
        zm.add_command(label="Scan a folder for zips (e.g. DG download)…", command=lambda: self.import_zips(scan_folder=True))
        zb["menu"] = zm
        zb.pack(side="left", padx=(12, 4))
        ttk.Button(bar, text="📁 Renamed Files", command=self.open_renamed_folder).pack(side="left", padx=(0, 4))
        ttk.Button(bar, text="📦 Final Package", command=self.build_package).pack(side="left", padx=(0, 4))
        ttk.Button(bar, text="⚡ Batch Rename", command=self.batch_rename).pack(side="left", padx=(0, 4))
        ttk.Button(bar, text="🔎 Folder Check", command=lambda: self.open_reports(0)).pack(side="left")
        ttk.Button(bar, text="⏰ Deadlines", command=lambda: self.open_reports(3)).pack(side="left", padx=4)
        ttk.Button(bar, text="🏢 Entities", command=self.open_entities).pack(side="left", padx=(0, 4))
        ttk.Button(bar, text="⚙ Settings", command=self.open_settings).pack(side="left")
        ttk.Button(bar, text="🎓 Tutorial", command=self.start_tutorial).pack(side="left", padx=(4, 0))
        self.sound_var = tk.BooleanVar(value=self.cfg["sound"])
        ttk.Checkbutton(bar, text="🔊", variable=self.sound_var,
                        command=lambda: self._set_sound(self.sound_var.get())).pack(side="left", padx=6)
        self.path_lbl = ttk.Label(bar, text="", foreground="#595959")
        self.path_lbl.pack(side="right")
        self.save_lbl = tk.Label(bar, text="", font=(UI_FONT, 9))
        self.save_lbl.pack(side="right", padx=6)
        ttk.Button(bar, text="💾 Save Tracker", command=lambda: self.save_tracker()).pack(side="right", padx=(0, 4))

        panes = ttk.PanedWindow(self, orient="horizontal")
        panes.pack(fill="both", expand=True, padx=6, pady=(0, 4))

        # left: files
        left = ttk.Frame(panes, padding=4)
        ttk.Label(left, text="Files", style="Header.TLabel").pack(anchor="w")
        frow = ttk.Frame(left)
        frow.pack(fill="x", pady=2)
        ttk.Label(frow, text="Show:").pack(side="left")
        self.filter_var = tk.StringVar(value="All")
        cb = ttk.Combobox(frow, textvariable=self.filter_var, state="readonly", width=10,
                          values=["All", "Pending", "Named", "Renamed", "Skipped"])
        cb.pack(side="left", padx=4)
        cb.bind("<<ComboboxSelected>>", lambda e: self.refresh_file_list())
        self.count_lbl = ttk.Label(frow, text="")
        self.count_lbl.pack(side="right")
        frow2 = ttk.Frame(left)
        frow2.pack(fill="x", pady=(0, 2))
        self.sub_var = tk.BooleanVar(value=self.cfg.get("subfolders", True))
        ttk.Checkbutton(frow2, text="Include subfolders", variable=self.sub_var, command=self._toggle_subfolders).pack(side="left")
        ttk.Label(frow2, text="Folder:").pack(side="left", padx=(10, 2))
        self.folder_filter = tk.StringVar(value="All")
        self.folder_cb = ttk.Combobox(frow2, textvariable=self.folder_filter, state="readonly", width=18, values=["All"])
        self.folder_cb.pack(side="left", fill="x", expand=True)
        self.folder_cb.bind("<<ComboboxSelected>>", lambda e: self.refresh_file_list())
        self.file_tree = ttk.Treeview(left, columns=("file", "folder", "zip", "status"), show="headings", selectmode="extended")
        self.file_tree.heading("file", text="File")
        self.file_tree.heading("folder", text="Folder")
        self.file_tree.heading("zip", text="Zip Date")
        self.file_tree.heading("status", text="Status")
        self.file_tree.column("folder", width=95)
        self.file_tree.column("file", width=220)
        self.file_tree.column("zip", width=80, anchor="center")
        self.file_tree.column("status", width=70, anchor="center")
        self.file_tree.tag_configure("Renamed", background=GREY)
        self.file_tree.tag_configure("Named", background=GREEN_LT)
        self.file_tree.tag_configure("Skipped", foreground="#808080")
        self.file_tree.pack(fill="both", expand=True)
        self.file_tree.bind("<<TreeviewSelect>>", self.on_file_select)
        self.file_tree.bind("<Button-3>", self._file_menu_popup)
        self.file_tree.bind("<F2>", lambda e: self.rename_inline())
        self.file_tree.bind("<Control-a>", lambda e: (self.file_tree.selection_set(self.file_tree.get_children()), "break")[1])
        bulk = ttk.Frame(left)
        bulk.pack(fill="x", pady=(4, 0))
        self.sel_lbl = ttk.Label(bulk, text="", foreground="#595959")
        self.sel_lbl.pack(side="left")
        ttk.Button(bulk, text="Bulk Actions ▾", command=lambda: self._file_menu_popup(None)).pack(side="right")
        ttk.Button(bulk, text="📅 Set Zip Date", command=self.bulk_set_zip_date).pack(side="right", padx=4)
        ttk.Label(left, text="Ctrl/Shift-click (or Ctrl+A) to select several files, then right-click for bulk actions.",
                  foreground="#808080", wraplength=330).pack(anchor="w", pady=(2, 0))
        self.file_menu = tk.Menu(self, tearoff=0)
        self.file_menu.add_command(label="📅 Set Zip File Date…", command=self.bulk_set_zip_date)
        self.file_menu.add_command(label="📅 Clear Zip File Date", command=lambda: self.bulk_set_zip_date(clear=True))
        self.file_menu.add_separator()
        self.file_menu.add_command(label="✏ Rename this file…   F2", command=self.rename_inline)
        self.file_menu.add_command(label="🔄 Sync names with tracker…", command=self.sync_names)
        self.file_menu.add_command(label="🔤 Find & replace in names…", command=self.find_replace_names)
        self.file_menu.add_command(label="🧩 Bulk update their tracker notices…", command=self.bulk_update_from_files)
        self.file_menu.add_command(label="➕ Bulk log as NEW notices…", command=self.bulk_log)
        self.file_menu.add_separator()
        self.file_menu.add_command(label="⚡ Batch-rename selected", command=lambda: self.batch_rename(only=self._selected_files()))
        self.file_menu.add_command(label="Skip selected", command=self.bulk_skip)
        self.file_menu.add_command(label="Mark selected Pending", command=self.bulk_pending)
        fsm = tk.Menu(self.file_menu, tearoff=0)
        for st in ("Pending", "Skipped", "Named", "Renamed"):
            fsm.add_command(label={"Renamed": "Renamed (done)"}.get(st, st), command=lambda st=st: self.bulk_file_status(st))
        self.file_menu.add_cascade(label="Set file status ▸", menu=fsm)
        tsm = tk.Menu(self.file_menu, tearoff=0)
        for st in STATUSES:
            tsm.add_command(label=st, command=lambda st=st: self._files_tracker_status(st))
        self.file_menu.add_cascade(label="Set tracker Status of their notices ▸", menu=tsm)
        self.file_menu.add_separator()
        self.file_menu.add_command(label="Open selected in PDF viewer", command=self.bulk_open)
        self.file_menu.add_command(label="Move selected to folder…", command=self.bulk_move)
        self.file_menu.add_command(label="Merge selected into one PDF…", command=self.merge_pdfs)
        self.file_menu.add_separator()
        self.file_menu.add_command(label="Show folder in Explorer", command=lambda: self.folder and open_external(self.folder))
        panes.add(left, weight=1)

        # centre: viewer
        center = ttk.Frame(panes, padding=4)
        nav = ttk.Frame(center)
        nav.pack(fill="x")
        ttk.Button(nav, text="◀", width=3, command=lambda: self.goto_page(self.page_no - 1)).pack(side="left")
        self.page_lbl = ttk.Label(nav, text="Page – / –", width=12, anchor="center")
        self.page_lbl.pack(side="left")
        ttk.Button(nav, text="▶", width=3, command=lambda: self.goto_page(self.page_no + 1)).pack(side="left")
        ttk.Separator(nav, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Button(nav, text="－", width=3, command=lambda: self.set_zoom(self._eff_zoom() / 1.2)).pack(side="left")
        self.zoom_lbl = ttk.Label(nav, text="Fit", width=7, anchor="center")
        self.zoom_lbl.pack(side="left")
        ttk.Button(nav, text="＋", width=3, command=lambda: self.set_zoom(self._eff_zoom() * 1.2)).pack(side="left")
        ttk.Button(nav, text="Fit", command=lambda: self.set_zoom(0)).pack(side="left", padx=4)
        ttk.Button(nav, text="↻", width=3, command=self.rotate).pack(side="left")
        ttk.Button(nav, text="✂ Split", command=self.split_pdf).pack(side="left", padx=(8, 0))
        ttk.Button(nav, text="🔍 OCR", command=self.ocr_current).pack(side="left", padx=(4, 0))
        ttk.Button(nav, text="Open in Viewer", command=self.open_current).pack(side="right")
        pad = ttk.Frame(center)
        pad.pack(fill="x", side="bottom", pady=(4, 0))
        inner = ttk.Frame(pad)
        inner.pack()
        ttk.Button(inner, text="◀ Prev", width=9, command=lambda: self.step_file(-1)).pack(side="left")
        ttk.Button(inner, text="⏭ Skip", width=9, command=self.skip_current).pack(side="left", padx=3)
        ttk.Button(inner, text="✔ Rename", style="Accent.TButton", width=11, command=self.rename_current).pack(side="left", padx=3)
        ttk.Button(inner, text="Next ▶", width=9, command=lambda: self.step_file(1)).pack(side="left")
        cwrap = ttk.Frame(center)
        cwrap.pack(fill="both", expand=True, pady=(4, 0))
        self.canvas = tk.Canvas(cwrap, bg="#808080", highlightthickness=0)
        vs = ttk.Scrollbar(cwrap, orient="vertical", command=self.canvas.yview)
        hs = ttk.Scrollbar(cwrap, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        vs.pack(side="right", fill="y")
        hs.pack(side="bottom", fill="x")
        self.canvas.pack(fill="both", expand=True)
        self.canvas.bind("<Configure>", lambda e: self.zoom == 0 and self._debounce("render", 120, self.render_page))
        self.canvas.bind("<MouseWheel>", self.on_wheel)
        self.canvas.bind("<Button-4>", lambda e: self.canvas.yview_scroll(-3, "units"))
        self.canvas.bind("<Button-5>", lambda e: self.canvas.yview_scroll(3, "units"))
        panes.add(center, weight=3)

        # right: Rename | Intake
        right = ttk.Frame(panes, padding=4)
        self.nb = ttk.Notebook(right)
        self.nb.pack(fill="both", expand=True)
        self.tab_rename = ttk.Frame(self.nb, padding=6)
        self.tab_intake = ttk.Frame(self.nb, padding=6)
        self.nb.add(self.tab_rename, text="✎ Rename")
        self.nb.add(self.tab_intake, text="➕ New Notice Intake")
        self.tab_edit = ttk.Frame(self.nb, padding=6)
        self.nb.add(self.tab_edit, text="✎ Edit Notice")
        self.tab_map = ttk.Frame(self.nb, padding=6)
        self.nb.add(self.tab_map, text="🗺 Map")
        self.tab_dash = ttk.Frame(self.nb, padding=4)
        self.nb.add(self.tab_dash, text="📊 Dashboard")
        self._build_rename_tab(self.tab_rename)
        self._build_intake_tab(self.tab_intake)
        self._build_edit_tab(self.tab_edit)
        self._build_map_tab(self.tab_map)
        self._build_dash_tab(self.tab_dash)
        self.nb.bind("<<NotebookTabChanged>>", lambda e: self.after(50, lambda: (self._map_redraw(), self._dash_redraw())), add="+")
        self.nb.bind("<<NotebookTabChanged>>", lambda e: self.after(10, self._intake_catch_up), add="+")
        self._apply_intake_visibility()
        panes.add(right, weight=2)

        self.status_bar = ttk.Label(self, text="Ready", relief="sunken", anchor="w", padding=(6, 2))
        self.status_bar.pack(fill="x", side="bottom")
        self._update_path_label()

    def _build_rename_tab(self, p):
        ttk.Label(p, text="Match to Tracker", style="Header.TLabel").pack(anchor="w")
        srow = ttk.Frame(p)
        srow.pack(fill="x", pady=2)
        ttk.Label(srow, text="Search:").pack(side="left")
        self.search_var = tk.StringVar()
        self.search_entry = ttk.Entry(srow, textvariable=self.search_var)
        self.search_entry.pack(side="left", fill="x", expand=True, padx=4)
        self.search_var.trace_add("write", lambda *a: self._debounce("search", 160, lambda: self.refresh_matches(force=False)))
        self.hide_closed = tk.BooleanVar(value=self.cfg["hide_closed"])
        ttk.Checkbutton(srow, text="Hide Closed", variable=self.hide_closed, command=self.refresh_matches).pack(side="left")
        self.map_filter = ""
        self.map_filter_btn = tk.Button(srow, text="", relief="flat", bg="#FFD966", font=(UI_FONT, 9, "bold"),
                                        cursor="hand2", command=lambda: self.set_map_filter(""))
        self.dash_filter = None
        self.dash_filter_btn = tk.Button(srow, text="", relief="flat", bg="#9DC3E6", font=(UI_FONT, 9, "bold"),
                                         cursor="hand2", command=lambda: self.set_dash_filter(None))
        fr = ttk.Frame(p)
        fr.pack(fill="x", pady=(0, 2))
        ttk.Label(fr, text="Logged:").pack(side="left")
        self.f_logged = tk.StringVar(value="All")
        cbl = ttk.Combobox(fr, textvariable=self.f_logged, state="readonly", width=12,
                           values=["All", "Today", "Last 7 days", "Last 30 days", "This month", "Not logged"])
        cbl.pack(side="left", padx=(2, 8))
        ttk.Label(fr, text="Status:").pack(side="left")
        self.f_status = tk.StringVar(value="All")
        cbs = ttk.Combobox(fr, textvariable=self.f_status, state="readonly", width=13, values=["All", "All open"] + STATUSES)
        cbs.pack(side="left", padx=(2, 8))
        ttk.Label(fr, text="Tab:").pack(side="left")
        self.f_tab = tk.StringVar(value="All")
        self.f_tab_cb = ttk.Combobox(fr, textvariable=self.f_tab, state="readonly", width=12, values=["All"])
        self.f_tab_cb.pack(side="left", padx=(2, 8))
        ttk.Label(fr, text="Jurisdiction:").pack(side="left")
        self.f_juris = tk.StringVar(value="All")
        self.f_juris_cb = ttk.Combobox(fr, textvariable=self.f_juris, width=14, values=["All"])
        self.f_juris_cb.pack(side="left", padx=(2, 8))
        attach_autocomplete(self.f_juris_cb)
        self.f_juris_cb.bind("<<ComboboxSelected>>", lambda e: self.refresh_matches())
        self.f_juris_cb.bind("<Return>", lambda e: self.refresh_matches())
        self.f_juris_cb.bind("<FocusOut>", lambda e: self.refresh_matches())
        self.f_flag = tk.BooleanVar(value=False)
        ttk.Checkbutton(fr, text="⚑ only", variable=self.f_flag, command=self.refresh_matches).pack(side="left")
        ttk.Button(fr, text="Clear", width=6, command=self.clear_list_filters).pack(side="right")
        self.f_count = ttk.Label(fr, text="", foreground="#808080")
        self.f_count.pack(side="right", padx=6)
        for cb in (cbl, cbs, self.f_tab_cb):
            cb.bind("<<ComboboxSelected>>", lambda e: self.refresh_matches())
        mcols = ("score", "notice", "letter", "tab", "juris", "entity", "type", "total", "logged")
        self.match_tree = ttk.Treeview(p, columns=mcols, show="headings", height=9, selectmode="extended")
        for c, t, w, a in [("score", "★", 30, "center"), ("notice", "Notice #", 65, "center"), ("letter", "Letter ID", 110, "w"), ("tab", "Tab", 85, "w"),
                           ("juris", "Jurisdiction", 95, "w"), ("entity", "Client / Entity", 210, "w"),
                           ("type", "Notice Type", 120, "w"), ("total", "Total Due", 85, "e"),
                           ("logged", "Logged", 75, "center")]:
            self.match_tree.heading(c, text=t)
            self.match_tree.column(c, width=w, anchor=a)
        self.match_tree.tag_configure("suggest", background=AMBER)
        self.match_tree.tag_configure("closed", background=GREY)
        self.match_tree.tag_configure("high", foreground=RED)
        self.match_tree.tag_configure("flag", background="#F4B183")
        self.match_tree.pack(fill="x")
        self.match_tree.bind("<<TreeviewSelect>>", self.on_match_select)
        self.match_tree.bind("<Double-1>", lambda e: self.load_edit())
        self.detail_lbl = ttk.Label(p, text="", foreground="#595959", wraplength=600, justify="left")
        self.detail_lbl.pack(anchor="w", pady=(4, 2))
        self.deadline_lbl = tk.Label(p, text="", font=(UI_FONT, 10, "bold"), anchor="w")
        self.deadline_lbl.pack(fill="x", pady=(0, 2))
        qu = tk.LabelFrame(p, text=" Quick Update - this notice ", font=(UI_FONT, 9, "bold"), fg="#1F6E43", padx=6, pady=4)
        qu.pack(fill="x", pady=(0, 6))
        r1 = tk.Frame(qu)
        r1.pack(fill="x")
        tk.Label(r1, text="Status:").pack(side="left")
        self.qu_status = tk.StringVar()
        cb = ttk.Combobox(r1, textvariable=self.qu_status, values=STATUSES, width=15)
        cb.pack(side="left", padx=(2, 6))
        attach_autocomplete(cb)
        tk.Button(r1, text="✔ Close notice", bg="#C6E0B4", relief="flat", cursor="hand2",
                  command=self.quick_close).pack(side="left")
        self.qu_flag = tk.BooleanVar(value=False)
        tk.Checkbutton(r1, text="⚑ Important", variable=self.qu_flag, fg=RED).pack(side="left", padx=6)
        self.qu_with_rename = tk.BooleanVar(value=self.cfg.get("qu_with_rename", True))
        tk.Checkbutton(r1, text="Save with Rename", variable=self.qu_with_rename,
                       command=lambda: (self.cfg.__setitem__("qu_with_rename", self.qu_with_rename.get()), save_config(self.cfg))).pack(side="right")
        r2 = tk.Frame(qu)
        r2.pack(fill="x", pady=(3, 0))
        tk.Label(r2, text="Notes:", width=7, anchor="w").pack(side="left")
        self.qu_notes = tk.StringVar()
        ttk.Entry(r2, textvariable=self.qu_notes).pack(side="left", fill="x", expand=True)
        r3 = tk.Frame(qu)
        r3.pack(fill="x", pady=(3, 0))
        tk.Label(r3, text="Review:", width=7, anchor="w").pack(side="left")
        self.qu_review = tk.StringVar()
        ttk.Entry(r3, textvariable=self.qu_review).pack(side="left", fill="x", expand=True)
        tk.Button(r3, text="💾 Save", bg=GREEN, relief="flat", cursor="hand2", font=(UI_FONT, 9, "bold"),
                  command=lambda: self.quick_save()).pack(side="left", padx=(6, 0))
        self.qu_info = tk.Label(qu, text="", font=(UI_FONT, 8), fg="#808080", anchor="w")
        self.qu_info.pack(fill="x")
        self._qu_orig = {}

        ttk.Label(p, text="Name Builder", style="Header.TLabel").pack(anchor="w")
        grid = ttk.Frame(p)
        grid.pack(fill="x", pady=2)
        self.fields = {}
        for i, (key, label) in enumerate([("notice", "Notice #"), ("state", "State Code"), ("cap", "CAP ID"),
                                           ("entity", "Entity"), ("asset", "Asset Class"), ("suffix", "Suffix (optional)")]):
            ttk.Label(grid, text=label + ":").grid(row=i, column=0, sticky="w", pady=1)
            var = tk.StringVar()
            ttk.Entry(grid, textvariable=var).grid(row=i, column=1, sticky="ew", padx=4, pady=1)
            var.trace_add("write", lambda *a: self.build_from_fields())
            self.fields[key] = var
        grid.columnconfigure(1, weight=1)
        qs = ttk.Frame(p)
        qs.pack(fill="x")
        ttk.Label(qs, text="Quick suffix:", foreground="#595959").pack(side="left")
        for sx in QUICK_SUFFIXES:
            ttk.Button(qs, text=sx, command=lambda x=sx: self.fields["suffix"].set(x)).pack(side="left", padx=1)
        ttk.Button(qs, text="✖", width=3, command=lambda: self.fields["suffix"].set("")).pack(side="left", padx=1)

        src = ttk.Frame(p)
        src.pack(fill="x", pady=(6, 2))
        ttk.Button(src, text="💡 Suggest Name", command=lambda: self.suggest_name()).pack(side="right")
        ttk.Label(src, text="Name source:").pack(side="left")
        self.source_var = tk.StringVar(value="tracker")
        for val, txt in [("tracker", "Tracker (col W)"), ("fields", "Name Builder"), ("manual", "Manual")]:
            ttk.Radiobutton(src, text=txt, value=val, variable=self.source_var,
                            command=self.update_final_name).pack(side="left", padx=4)

        ttk.Label(p, text="Final File Name", style="Header.TLabel").pack(anchor="w", pady=(8, 0))
        self.final_var = tk.StringVar()
        self.final_entry = ttk.Entry(p, textvariable=self.final_var, font=(UI_FONT, 11))
        self.final_entry.pack(fill="x", pady=2)
        self.final_entry.bind("<Key>", lambda e: self.source_var.set("manual") if e.char else None)
        self.final_var.trace_add("write", lambda *a: self.validate())
        self.dest_lbl = ttk.Label(p, text="", foreground="#595959", wraplength=600)
        self.dest_lbl.pack(anchor="w")
        self.valid_lbl = ttk.Label(p, text="", wraplength=600, justify="left")
        self.valid_lbl.pack(anchor="w")

        btns = ttk.Frame(p)
        btns.pack(fill="x", pady=8)
        # navigation pad: everything you click repeatedly sits together
        ttk.Button(btns, text="◀ Prev", width=8, command=lambda: self.step_file(-1)).pack(side="left")
        ttk.Button(btns, text="✔ Rename  (Ctrl+Enter)", style="Accent.TButton", command=self.rename_current).pack(side="left", padx=2)
        ttk.Button(btns, text="⏭ Skip", width=8, command=self.skip_current).pack(side="left", padx=2)
        ttk.Button(btns, text="Next ▶", width=8, command=lambda: self.step_file(1)).pack(side="left", padx=(2, 12))
        ttk.Button(btns, text="↶ Undo", command=self.undo_last).pack(side="left")
        ttk.Button(btns, text="Copy Name", command=self.copy_name).pack(side="left", padx=4)
        self.shortcut_hint = ttk.Label(btns, text="", foreground="#808080", cursor="hand2")
        self.shortcut_hint.pack(side="right")
        self.shortcut_hint.bind("<Button-1>", lambda e: self.open_shortcuts())
        btn2 = ttk.Frame(p)
        btn2.pack(fill="x")
        ttk.Button(btn2, text="✉ Draft PG Escalation Email", command=self.draft_escalation).pack(side="left")
        ttk.Button(btn2, text="🔗 Update Link in Tracker", command=self.update_current_link).pack(side="left", padx=4)
        ttk.Button(btn2, text="✎ Edit Notice", command=self.load_edit).pack(side="left")
        ttk.Button(btn2, text="🧩 Bulk Update", command=lambda: self.bulk_update()).pack(side="left", padx=4)
        self.match_tree.bind("<Button-3>", self._match_menu)
        self.match_tree.bind("<Control-a>", lambda e: (self.match_tree.selection_set(self.match_tree.get_children()), "break")[1])

    def _build_intake_tab(self, p):
        top = ttk.Frame(p)
        top.pack(fill="x")
        ttk.Label(top, text="New Notice Intake", style="Header.TLabel").pack(side="left")
        ttk.Button(top, text="🔍 Read PDF", command=self.run_extraction).pack(side="right")
        ttk.Button(top, text="🔢 Next #", command=self.assign_next_notice).pack(side="right", padx=4)
        ttk.Label(p, text="Fields are read from the PDF - check every value before sending. "
                          "Green = found in the PDF (hover to see where).",
                  foreground="#595959", wraplength=600).pack(anchor="w", pady=(2, 6))
        g = ttk.Frame(p)
        g.pack(fill="x")
        self.iv, self.iw = {}, {}
        spec = [
            ("notice", "Notice #", None), ("status", "Status", STATUSES),
            ("entity", "Client / Entity", []), ("juris", "Jurisdiction", STATES),
            ("cap", "CAP ID", None), ("fein", "FEIN", None),
            ("asset", "Asset Class", ASSET_CLASSES), ("rtype", "Return Type", ["1065", "1120", "1120-S", "1040", "990"]),
            ("taxtype", "Tax Type", TAX_TYPES), ("type", "Notice Type", NOTICE_TYPES),
            ("reason", "Notice Reason", []), ("noticedate", "Notice Date", None),
            ("respond_by", "Respond By", None), ("taxyear", "Tax Year / Period", None),
            ("letter", "Letter ID / Notice Ref", None), ("acct", "State Account #", None),
            ("tax", "Tax Due (Refund)", None), ("penalty", "Penalties", None),
            ("interest", "Interest", None), ("assigned", "Assigned To", None),
            ("credits", "Payments/Credits", None), ("total_calc", "Total Due (auto)", None),
            ("zipdate", "Zip File Date", None),
            ("poa", "POA on File?", ["Yes", "No", "Pending", "N/A"]), ("tab", "Send to Tab", []),
            ("notes", "Notes", None), ("review", "Review Note", None),
        ]
        for i, (k, lbl, vals) in enumerate(spec):
            r, c = divmod(i, 2)
            ttk.Label(g, text=lbl + ":").grid(row=r, column=c * 2, sticky="w", padx=(0 if c == 0 else 10, 2), pady=2)
            var = tk.StringVar()
            if vals is not None:
                w = ttk.Combobox(g, textvariable=var, values=vals)
            else:
                w = tk.Entry(g, textvariable=var, relief="solid", bd=1, bg="white")
            w.grid(row=r, column=c * 2 + 1, sticky="ew", pady=2)
            self.iv[k], self.iw[k] = var, w
            var.trace_add("write", lambda *a: self._intake_changed())
        g.columnconfigure(1, weight=1)
        g.columnconfigure(3, weight=1)
        self.iv["status"].set("Open")
        self.iv["assigned"].set(self.cfg.get("last_assigned", ""))
        self._tab_manual = False
        self._ent_filled = None
        self._asset_guess = ""
        self.iw["total_calc"].configure(state="readonly", readonlybackground="#E2EFDA", font=(UI_FONT, 10, "bold"),
                                        takefocus=0)
        for k, w in self.iw.items():
            if isinstance(w, tk.Entry) and not isinstance(w, ttk.Entry):
                enter_moves_next(w)
        self.iw["tab"].bind("<<ComboboxSelected>>", lambda e: setattr(self, "_tab_manual", True))
        self.intake_flag = tk.BooleanVar(value=False)
        tk.Checkbutton(p, text="⚑ Flag as IMPORTANT", variable=self.intake_flag, font=(UI_FONT, 10, "bold"),
                       fg=RED).pack(anchor="w", pady=(4, 0))
        for w in self.iw.values():
            if isinstance(w, ttk.Combobox):
                attach_autocomplete(w)

        self.intake_total = ttk.Label(p, text="Total Due: –", font=(UI_FONT, 11, "bold"))
        self.intake_total.pack(anchor="w", pady=(8, 0))
        self.intake_deadline = tk.Label(p, text="", font=(UI_FONT, 10, "bold"), anchor="w")
        self.intake_deadline.pack(fill="x")
        ei = tk.Frame(p)
        ei.pack(fill="x")
        self.intake_entity_info = tk.Label(ei, text="", font=(UI_FONT, 9), anchor="w", justify="left")
        self.intake_entity_info.pack(side="left", fill="x", expand=True)
        ttk.Button(ei, text="🏢 Entity…", command=lambda: self.open_entities(self.iv["entity"].get().strip())).pack(side="right")
        self.intake_name = ttk.Label(p, text="File name: –", foreground="#595959", wraplength=600)
        self.intake_name.pack(anchor="w", pady=(2, 6))

        b = ttk.Frame(p)
        b.pack(fill="x", pady=4)
        ttk.Button(b, text="➕ Send to Tracker (Excel)", style="Accent.TButton", command=self.send_intake).pack(side="left")
        ttk.Button(b, text="✔ Send + Rename", command=lambda: self.send_intake(then_rename=True)).pack(side="left", padx=4)
        ttk.Button(b, text="Clear", command=self.clear_intake).pack(side="right")
        b2 = ttk.Frame(p)
        b2.pack(fill="x")
        ttk.Label(b2, text="No Excel link? Paste-safe copy:").pack(side="left")
        ttk.Button(b2, text="📋 Copy A–E", command=lambda: self.copy_intake_block("A")).pack(side="left", padx=4)
        ttk.Button(b2, text="📋 Copy H–Q", command=lambda: self.copy_intake_block("H")).pack(side="left")

    def _apply_intake_visibility(self):
        self.nb.tab(self.tab_intake, state="normal" if self.cfg["intake"] else "hidden")
        if hasattr(self, "tab_map"):
            self.nb.tab(self.tab_map, state="normal" if self.cfg.get("map", True) else "hidden")
        if hasattr(self, "tab_dash"):
            self.nb.tab(self.tab_dash, state="normal" if self.cfg.get("dashboard", True) else "hidden")

    # ------------------------------------------------------------ keyboard shortcuts (customisable)
    def _shortcut_actions(self):
        """id -> (label, function, default key, works while typing in a field)"""
        focus_search = lambda: (self.nb.select(self.tab_rename), self.search_entry.focus_set(), self.search_entry.select_range(0, "end"))
        return {
            "rename": ("Rename current file", self.rename_current, "<Control-Return>", True),
            "skip": ("Skip file", self.skip_current, "<Control-Key-k>", True),
            "next": ("Next file", lambda: self.step_file(1), "<Alt-Down>", True),
            "prev": ("Previous file", lambda: self.step_file(-1), "<Alt-Up>", True),
            "next2": ("Next file (alternate)", lambda: self.step_file(1), "<Control-Right>", False),
            "prev2": ("Previous file (alternate)", lambda: self.step_file(-1), "<Control-Left>", False),
            "arrow_down": ("Next file - arrow", lambda: self.step_file(1), "<Down>", False),
            "arrow_up": ("Previous file - arrow", lambda: self.step_file(-1), "<Up>", False),
            "arrow_right": ("Skip file - arrow", self.skip_current, "<Right>", False),
            "arrow_left": ("Previous file - arrow ←", lambda: self.step_file(-1), "<Left>", False),
            "enter_rename": ("Rename (Enter, when the file list has focus)", self.rename_current, "<Return>", False),
            "undo": ("Undo last rename / move", self.undo_last, "<Control-Key-z>", False),
            "close": ("Close notice (Quick Update)", self.quick_close, "", True),
            "qsave": ("Save Quick Update", lambda: self.quick_save(), "", True),
            "suggest": ("Suggest file name", lambda: self.suggest_name(), "", True),
            "search": ("Search notices", focus_search, "<Control-Key-f>", True),
            "batch": ("Batch rename", lambda: self.batch_rename(), "<Control-Key-b>", True),
            "bulk": ("Bulk update selected notices", lambda: self.bulk_update(), "", True),
            "intake": ("Go to New Notice Intake", lambda: self.cfg["intake"] and self.nb.select(self.tab_intake), "<Control-Key-i>", True),
            "edit": ("Edit selected notice", lambda: self.load_edit(), "<Control-Key-e>", True),
            "save": ("Save tracker", lambda: self.save_tracker(), "<Control-Key-s>", True),
            "pgdn": ("Next page of PDF", lambda: self.goto_page(self.page_no + 1), "<Next>", False),
            "pgup": ("Previous page of PDF", lambda: self.goto_page(self.page_no - 1), "<Prior>", False),
            "open": ("Open PDF in viewer", self.open_current, "", True),
            "ocr": ("OCR this page", self.ocr_current, "", True),
            "flag": ("Toggle ⚑ Important (Quick Update)", lambda: self.qu_flag.set(not self.qu_flag.get()), "", True),
        }

    def _key_map(self):
        acts = self._shortcut_actions()
        user = self.cfg.get("shortcuts", {}) or {}
        return {k: user.get(k, v[2]) for k, v in acts.items()}

    def _bind_keys(self):
        for seq in getattr(self, "_bound_seqs", []):
            try:
                self.unbind(seq)
            except Exception:
                pass
        self._bound_seqs = []
        acts = self._shortcut_actions()
        def typing():
            w = self.focus_get()
            return isinstance(w, (tk.Entry, ttk.Entry, tk.Text, ttk.Combobox, tk.Listbox)) or \
                (isinstance(w, ttk.Treeview) and w is not getattr(self, "file_tree", None))
        plain = {"<Down>", "<Up>", "<Left>", "<Right>", "<Return>", "<Next>", "<Prior>"}
        for k, seq in self._key_map().items():
            if not seq:
                continue
            label, fn, _, while_typing = acts[k]

            def handler(e, fn=fn, wt=while_typing, seq=seq, k=k):
                w = self.focus_get()
                if not wt and typing():
                    return None
                if seq in ("<Down>", "<Up>") and w is getattr(self, "file_tree", None):
                    return None                     # the file list moves itself (and loads the file you stop on)
                if k == "enter_rename" and w is not getattr(self, "file_tree", None):
                    return None
                if seq in plain and isinstance(w, (ttk.Button, tk.Button, ttk.Checkbutton, tk.Checkbutton,
                                                   ttk.Radiobutton, tk.Radiobutton, ttk.Notebook, ttk.Scale, tk.Scale)):
                    return None                     # arrows / Enter keep their normal job on tabs, buttons, options
                fn()
                return "break"
            try:
                self.bind(seq, handler)
                self._bound_seqs.append(seq)
            except tk.TclError:
                pass

    @staticmethod
    def _pretty_key(seq):
        if not seq:
            return "(none)"
        t = seq.strip("<>").replace("Key-", "")
        parts = t.split("-")
        names = {"Control": "Ctrl", "Return": "Enter", "Next": "PgDn", "Prior": "PgUp", "Up": "↑", "Down": "↓",
                 "Left": "←", "Right": "→", "space": "Space", "Escape": "Esc"}
        out = [names.get(p, p.upper() if len(p) == 1 else p) for p in parts]
        return "+".join(out)

    def _capture_key(self, parent):
        """Small dialog: press a key combination; returns a Tk event sequence (or None)."""
        res = {"seq": None}
        d = tk.Toplevel(parent)
        d.title("Press the new shortcut")
        d.geometry("380x140")
        d.transient(parent)
        ttk.Label(d, text="Press the key combination you want…\n(Esc to cancel, Backspace to clear)",
                  justify="center").pack(pady=(18, 6))
        lbl = ttk.Label(d, text="", font=(UI_FONT, 14, "bold"))
        lbl.pack()
        mods_only = {"Control_L", "Control_R", "Shift_L", "Shift_R", "Alt_L", "Alt_R", "Meta_L", "Meta_R", "Win_L", "Win_R"}

        def key(e):
            if e.keysym in mods_only:
                return "break"
            if e.keysym == "Escape":
                d.destroy()
                return "break"
            if e.keysym == "BackSpace" and not (e.state & 0x4):
                res["seq"] = ""
                d.destroy()
                return "break"
            mods = []
            if e.state & 0x4:
                mods.append("Control")
            if e.state & 0x20000 or e.state & 0x8:
                mods.append("Alt")
            if e.state & 0x1 and len(e.keysym) > 1:
                mods.append("Shift")             # letters already carry case
            ks = e.keysym
            if len(ks) == 1:
                ks = ks.lower() if not (e.state & 0x1) else ks.upper()
                seq = "<" + "".join(m + "-" for m in mods) + "Key-" + ks + ">"
            else:
                seq = "<" + "".join(m + "-" for m in mods) + ks + ">"
            if len(ks) == 1 and not mods:
                lbl.config(text="Use Ctrl or Alt with a letter")
                return "break"
            res["seq"] = seq
            lbl.config(text=self._pretty_key(seq))
            d.after(350, d.destroy)
            return "break"
        d.bind("<KeyPress>", key)
        d.focus_force()
        d.grab_set()
        self.wait_window(d)
        return res["seq"]

    def open_shortcuts(self, parent=None):
        acts = self._shortcut_actions()
        current = dict(self._key_map())
        win = tk.Toplevel(parent or self)
        win.title("Keyboard Shortcuts")
        win.geometry("620x600")
        win.transient(parent or self)
        ttk.Label(win, text="Keyboard Shortcuts", style="Header.TLabel").pack(anchor="w", padx=10, pady=(8, 0))
        ttk.Label(win, text="Double-click an action (or select it and click Change) and press the new key combination.",
                  foreground="#595959").pack(anchor="w", padx=10)
        tv = ttk.Treeview(win, columns=("action", "key"), show="headings", height=20)
        tv.heading("action", text="Action")
        tv.heading("key", text="Shortcut")
        tv.column("action", width=380)
        tv.column("key", width=180, anchor="center")
        tv.pack(fill="both", expand=True, padx=10, pady=6)

        def fill():
            tv.delete(*tv.get_children())
            for k, (label, _, _, _) in acts.items():
                tv.insert("", "end", iid=k, values=(label, self._pretty_key(current.get(k, ""))))

        def change(*_):
            sel = tv.selection()
            if not sel:
                return
            k = sel[0]
            seq = self._capture_key(win)
            if seq is None:
                return
            if seq:
                clash = [o for o, v in current.items() if v == seq and o != k]
                if clash:
                    if not messagebox.askyesno(APP_TITLE, f"{self._pretty_key(seq)} is already used for "
                                                          f"'{acts[clash[0]][0]}'. Move it to '{acts[k][0]}'?", parent=win):
                        return
                    current[clash[0]] = ""
            current[k] = seq
            fill()
            tv.selection_set(k)

        def reset():
            if messagebox.askyesno(APP_TITLE, "Reset all shortcuts to the defaults?", parent=win):
                for k, v in acts.items():
                    current[k] = v[2]
                fill()

        def save():
            defaults = {k: v[2] for k, v in acts.items()}
            self.cfg["shortcuts"] = {k: v for k, v in current.items() if v != defaults.get(k)}
            save_config(self.cfg)
            self._bind_keys()
            self._refresh_shortcut_hint()
            win.destroy()
            self.set_status("Keyboard shortcuts saved.")

        tv.bind("<Double-1>", change)
        fill()
        bf = ttk.Frame(win)
        bf.pack(fill="x", padx=10, pady=8)
        ttk.Button(bf, text="Change…", command=change).pack(side="left")
        ttk.Button(bf, text="Clear", command=lambda: tv.selection() and (current.__setitem__(tv.selection()[0], ""), fill())).pack(side="left", padx=4)
        ttk.Button(bf, text="Reset to defaults", command=reset).pack(side="left")
        ttk.Button(bf, text="Save", style="Accent.TButton", command=save).pack(side="right")
        ttk.Button(bf, text="Cancel", command=win.destroy).pack(side="right", padx=6)

    def _refresh_shortcut_hint(self):
        km = self._key_map()
        if hasattr(self, "shortcut_hint"):
            self.shortcut_hint.config(text=f"{self._pretty_key(km.get('prev'))} Prev  ·  {self._pretty_key(km.get('skip'))} Skip  ·  "
                                           f"{self._pretty_key(km.get('next'))} Next")

    def _debounce(self, key, ms, fn):
        jobs = self.__dict__.setdefault("_jobs", {})
        if jobs.get(key):
            try:
                self.after_cancel(jobs[key])
            except Exception:
                pass
        jobs[key] = self.after(ms, fn)

    def set_status(self, msg):
        self.status_bar.config(text=msg)

    def _update_path_label(self):
        f = self.folder or "(no folder)"
        t = os.path.basename(self.tracker_path) if self.tracker_path else "(no tracker)"
        self.path_lbl.config(text=f"Folder: {f}   |   Tracker: {t}  ({len(self.records)} notices)")

    # ------------------------------------------------------------ tracker
    def choose_tracker(self):
        p = filedialog.askopenfilename(title="Select State Notice Tracker", filetypes=[("Excel", "*.xlsx *.xlsm")])
        if p:
            self.tracker_path = p
            self.reload_tracker()

    def reload_tracker(self, quiet=False):
        if not self.tracker_path:
            if not quiet:
                messagebox.showinfo(APP_TITLE, "Select the tracker workbook first.")
            return
        try:
            self.records, self.ref, missing, blanks = load_tracker(self.tracker_path)
        except Exception as ex:
            self.sfx.play("buzz")
            messagebox.showerror(APP_TITLE, f"Could not read tracker:\n{ex}")
            return
        self.selected_rec = None
        self.office.reset_cache()
        set_combo_values(self.iw["entity"], sorted(self.ref["entities"]))
        set_combo_values(self.iw["reason"], self.ref["reasons"])
        set_combo_values(self.iw["tab"], self.ref.get("sheets", []))
        self.f_tab_cb.configure(values=["All"] + self.ref.get("sheets", []))
        self._juris_values = sorted({r.get("juris") or "(blank)" for r in self.records}, key=lambda x: (x == "(blank)", x.lower()))
        set_combo_values(self.f_juris_cb, ["All"] + self._juris_values)
        tabs = self.ref.get("sheets", [])
        msg = f"Loaded {len(self.records)} notices from {len(tabs)} tabs ({', '.join(tabs)}), {len(self.ref['entities'])} entities."
        if blanks:
            msg += f"  {blanks} rows have no cached File Name - save the workbook in Excel, then Reload."
        if missing:
            msg += f"  Columns not found: {', '.join(missing[:4])}{' …' if len(missing) > 4 else ''}"
        self.set_status(msg)
        self._update_path_label()
        self._mark_named_files()
        self.refresh_file_list()
        self.refresh_matches()

    def abs_path(self, rel):
        return os.path.join(self.folder, rel) if rel else ""

    def rel_path(self, path):
        """Relative path under the PDF folder if the file is visible in the list, else None."""
        try:
            rel = os.path.relpath(path, self.folder)
        except ValueError:
            return None
        if rel.startswith(".."):
            return None
        parts = rel.split(os.sep)
        if len(parts) > 1 and (not self.cfg.get("subfolders") or any(x in SKIP_DIRS for x in parts[:-1])):
            return None
        return rel

    def _known_names(self):
        return {r["filename"].lower() for r in self.records if r.get("filename")}

    # ------------------------------------------------------------ folder / files
    def choose_folder(self):
        p = filedialog.askdirectory(title="Select folder with notice PDFs", initialdir=self.folder or None)
        if p:
            self.current = None
            self.load_folder(p)

    def load_folder(self, folder):
        if not folder or not os.path.isdir(folder):
            return
        self.folder = folder
        self._load_zip_dates()
        if self.cfg.get("subfolders"):
            self.files = sorted([os.path.relpath(p, folder) for p in list_pdfs_recursive(folder)],
                                key=lambda r: (os.path.dirname(r).lower(), os.path.basename(r).lower()))
        else:
            self.files = sorted([f for f in os.listdir(lp(folder)) if f.lower().endswith(".pdf")], key=str.lower)
        old = self.status
        saved = self._load_saved_status()
        self.status = {f: old.get(f) or saved.get(f.lower(), "Pending") for f in self.files}
        self._mark_named_files()
        self._update_path_label()
        self.refresh_file_list()
        nf = len({os.path.dirname(f) for f in self.files})
        self.set_status(f"{len(self.files)} PDFs" + (f" in {nf} folder(s)." if self.cfg.get("subfolders") else " in folder."))
        self._refresh_folder_filter()
        if self.files and (not self.current or self.current not in self.files):
            self.select_file(self._first_pending() or self.files[0])

    def _mark_named_files(self):
        known = self._known_names()
        for f in self.files:
            if self.status.get(f) == "Pending" and os.path.basename(f).lower() in known:
                self.status[f] = "Named"

    def _first_pending(self):
        return next((f for f in self.files if self.status.get(f) == "Pending"), None)

    def refresh_file_list(self):
        self._debounce("savestatus", 400, self._save_status)
        self.file_tree.delete(*self.file_tree.get_children())
        flt = self.filter_var.get()
        fflt = self.folder_filter.get() if hasattr(self, "folder_filter") else "All"
        for f in self.files:
            s = self.status.get(f, "Pending")
            if flt != "All" and s != flt:
                continue
            d = os.path.dirname(f) or "(top)"
            if fflt != "All" and d != fflt:
                continue
            self.file_tree.insert("", "end", iid=f, values=(os.path.basename(f), d, self.zip_dates.get(f.lower(), ""), s), tags=(s,))
        pend = sum(1 for s in self.status.values() if s == "Pending")
        self.count_lbl.config(text=f"{pend} pending / {len(self.files)}")
        if self.current and self.file_tree.exists(self.current):
            self.file_tree.selection_set(self.current)
            self.file_tree.see(self.current)

    def _refresh_folder_filter(self):
        if not hasattr(self, "folder_cb"):
            return
        folders = sorted({os.path.dirname(f) or "(top)" for f in self.files}, key=str.lower)
        self.folder_cb.configure(values=["All"] + folders)
        if self.folder_filter.get() not in ["All"] + folders:
            self.folder_filter.set("All")

    def _toggle_subfolders(self):
        self.cfg["subfolders"] = self.sub_var.get()
        save_config(self.cfg)
        self.current = None
        self.load_folder(self.folder)

    def on_file_select(self, _e=None):
        sel = self.file_tree.selection()
        self.sel_lbl.config(text=f"{len(sel)} selected" if len(sel) > 1 else "")
        if len(sel) == 1 and sel[0] != self.current:
            f = sel[0]
            # arrow keys / fast clicks: only load the file you stop on
            self._debounce("treesel", 45, lambda: (self.file_tree.selection() == (f,) and f != self.current) and self.select_file(f))

    def select_file(self, fname, analyze_now=False):
        """Show the PDF straight away; read / match it a moment later (skipped if you move on quickly)."""
        self.__dict__["_nav_gen"] = self.__dict__.get("_nav_gen", 0) + 1     # cancel read-ahead in progress
        self.close_doc()
        self.current = fname
        self.page_no, self.rotation = 0, 0
        path = lp(os.path.join(self.folder, fname))
        import time as _t
        self._t0 = _t.perf_counter()
        try:
            with fg_lock():
                self.doc = fitz.open(path)
            self._t_open = (_t.perf_counter() - self._t0) * 1000
        except Exception as ex:
            self.doc = None
            self.canvas.delete("all")
            self.set_status(f"Cannot open {fname}: {ex}")
            return
        if self.file_tree.exists(fname) and self.file_tree.selection() != (fname,):
            self.file_tree.selection_set(fname)
            self.file_tree.see(fname)
        key0 = (os.path.normcase(os.path.join(self.folder, fname)), 0, round(self._eff_zoom(), 3), 0)
        if key0 in self.__dict__.get("_render_cache", {}):
            self._timed_render(fname)                     # already drawn in the background - show now
        else:
            self._debounce("draw", 25, lambda f=fname: f == self.current and self._timed_render(f))
        # clear the previous notice so nothing stale can be renamed while this one is being read
        self.selected_rec = None
        self._filling = True
        for v in self.fields.values():
            v.set("")
        self._filling = False
        self.source_var.set("manual")
        self.final_var.set(os.path.basename(fname))
        self.detail_lbl.config(text="Reading PDF…")
        self.set_status(f"Viewing {os.path.basename(fname)}  ({self.doc.page_count} pages)")
        if analyze_now:
            self._analyze_current(fname)
        else:
            self._debounce("analyze", 90, lambda f=fname: self._analyze_current(f))

    def _prefetch_next(self, fname, n=4):
        """Read and draw the next files in the background so moving on is instant."""
        visible = list(self.file_tree.get_children())
        if fname not in visible:
            return
        i = visible.index(fname)
        todo = visible[i + 1:i + 1 + n] + ([visible[i - 1]] if i > 0 else [])
        if not todo:
            return
        width = self.canvas.winfo_width()
        zoom_fixed = self.zoom
        ocr = self.cfg["ocr"]
        tcache = self.__dict__.setdefault("_text_cache", {})
        rcache = self.__dict__.setdefault("_render_cache", {})
        folder = self.folder

        gen = self.__dict__["_nav_gen"] = self.__dict__.get("_nav_gen", 0) + 1

        def stale():
            return self.__dict__.get("_nav_gen") != gen        # you moved on - stop

        def work():
            for f in todo:
                if stale():
                    return
                path = os.path.join(folder, f)
                d = None
                try:
                    mt = os.path.getmtime(lp(path))
                    tkey = (os.path.normcase(path), ocr)
                    need_text = not (tkey in tcache and tcache[tkey][0] == mt)   # plain text only - never OCR in the background
                    text = None
                    with bg_lock():
                        d = fitz.open(lp(path))
                    if need_text and not stale():
                        parts = []
                        for pg in range(min(3, d.page_count)):          # one page at a time, screen can cut in
                            with bg_lock():
                                parts.append(d[pg].get_text())
                        text = "\n".join(parts)
                        tcache[tkey] = (mt, text, "")
                    if not stale():
                        with bg_lock():
                            page = d[0]
                            z = round(zoom_fixed or max(0.2, (width - 20) / page.rect.width), 3)
                            rkey = (os.path.normcase(path), 0, z, 0)
                            if rkey not in rcache:
                                pix = page.get_pixmap(matrix=fitz.Matrix(z, z), alpha=False)
                                rcache[rkey] = (pix.width, pix.height, pix.tobytes("ppm"))
                    if text and not stale():
                        extract_fields(text, list(self.ref.get("entities", {})))   # warm the field cache (no lock needed)
                except Exception:
                    pass
                finally:
                    if d is not None:
                        try:
                            with bg_lock():
                                d.close()
                        except Exception:
                            pass

        threading.Thread(target=work, daemon=True).start()

    def _timed_render(self, fname):
        import time as _t
        t = _t.perf_counter()
        self.render_page(draft=True)
        self._t_draw = (_t.perf_counter() - t) * 1000

    def _show_timing(self, t_read, t_match, note=""):
        if self.cfg.get("show_timing"):
            self.set_status(f"⏱ open {getattr(self, '_t_open', 0):.0f} ms · draw {getattr(self, '_t_draw', 0):.0f} ms · "
                            f"read {t_read:.0f} ms{' (' + note + ')' if note else ''} (background) · match/fill {t_match:.0f} ms"
                            f"   ({os.path.basename(self.current or '')})")

    def _intake_catch_up(self):
        if getattr(self, "_intake_stale", None) and self._intake_stale == self.current and \
                self.nb.select() == str(self.tab_intake) and self.doc is not None:
            self._intake_stale = None
            self.run_extraction(quiet=True)

    def _pdf_text_cached(self, fname):
        path = os.path.join(self.folder, fname)
        try:
            mt = os.path.getmtime(lp(path))
        except OSError:
            mt = 0
        cache = self.__dict__.setdefault("_text_cache", {})
        key = (os.path.normcase(path), self.cfg["ocr"])
        hit = cache.get(key)
        if hit and hit[0] == mt:
            return hit[1], hit[2]
        with fg_lock():
            text, note = get_pdf_text(self.doc, 3, self.cfg["ocr"])
        if len(cache) > 400:
            cache.clear()
        cache[key] = (mt, text, note)
        return text, note

    def _text_cache_get(self, fname):
        path = os.path.join(self.folder, fname)
        try:
            mt = os.path.getmtime(lp(path))
        except OSError:
            mt = 0
        hit = self.__dict__.setdefault("_text_cache", {}).get((os.path.normcase(path), self.cfg["ocr"]))
        return (hit[1], hit[2]) if hit and hit[0] == mt else None

    def _analyze_current(self, fname):
        """Read the PDF text in the background (never freezes the screen), then match / fill on the screen thread."""
        if fname != self.current or self.doc is None:
            return
        hit = self._text_cache_get(fname)
        if hit is not None:
            self._analyze_with_text(fname, hit[0], hit[1], 0.0)
            return
        self._read_text_bg(fname, ocr=False)

    def ocr_current(self):
        """Run OCR on page 1 of the current (scanned) PDF in the background."""
        if not self.current or self.doc is None:
            return
        self.detail_lbl.config(text="Reading PDF… (OCR - a few seconds)")
        self.set_status("🔍 Running OCR on page 1…")
        self._read_text_bg(self.current, ocr=True)

    def _read_text_bg(self, fname, ocr=False):
        path = os.path.join(self.folder, fname)
        q = self.__dict__.setdefault("_ui_q", queue.Queue())

        def work():
            import time as _t
            t = _t.perf_counter()
            text, note, d = "", "", None
            try:
                mt = os.path.getmtime(lp(path))
                with bg_lock():
                    d = fitz.open(lp(path))
                parts = []
                for pg in range(min(3, d.page_count)):
                    if self.current != fname:
                        return                                  # you moved on - stop reading
                    with bg_lock():
                        t_ = d[pg].get_text()
                        if not t_.strip() and ocr and pg == 0:
                            try:
                                tp = d[pg].get_textpage_ocr(full=True)
                                t_ = d[pg].get_text(textpage=tp)
                                note = "OCR"
                            except Exception:
                                note = "OCR unavailable (install Tesseract-OCR)"
                    parts.append(t_)
                text = "\n".join(parts)
                self.__dict__.setdefault("_text_cache", {})[(os.path.normcase(path), self.cfg["ocr"])] = (mt, text, note)
            except Exception:
                pass
            finally:
                if d is not None:
                    try:
                        with bg_lock():
                            d.close()
                    except Exception:
                        pass
            q.put(("text", fname, text, note, (_t.perf_counter() - t) * 1000))

        threading.Thread(target=work, daemon=True).start()

    def _analyze_with_text(self, fname, text, ocr_note, t_read):
        if fname != self.current or self.doc is None:
            return
        import time as _t
        _ta = _t.perf_counter()
        self.pdf_text = text
        _tr = t_read
        if self.cfg["auto_suggest"]:
            self.auto_suggest()
        else:
            self.scores = {}
            self.refresh_matches()
            self.select_record(None)
        if self.cfg["intake"]:
            if self.nb.select() == str(self.tab_intake):
                self.run_extraction(quiet=True)
                self._intake_stale = None
            else:
                self._intake_stale = fname          # filled when you open the Intake tab
        if self.cfg.get("auto_name", True):
            self.suggest_name(quiet=True)
        note = ("  (scanned image - click 🔍 OCR to read it)" if self.cfg["ocr"] else "  (no text layer - scanned image)") \
            if not self.pdf_text.strip() else ""
        self._debounce("prefetch", 150, lambda f=fname: f == self.current and self._prefetch_next(f))
        self.after_idle(lambda: self._show_timing(_tr, (_t.perf_counter() - _ta) * 1000, ocr_note))
        if self.selected_rec is None and self.detail_lbl.cget("text").startswith("Reading PDF"):
            self.detail_lbl.config(text="No tracker notice selected - pick a ★ suggestion, search, or use New Notice Intake.")
        if not self.status_bar.cget("text").startswith(("Auto-matched", "💡")):
            self.set_status(f"Viewing {os.path.basename(fname)}  ({self.doc.page_count} pages){note}  {ocr_note}")

    def _focus_files(self):
        """Give the file list keyboard focus so the arrow keys keep working."""
        w = self.focus_get()
        if isinstance(w, (tk.Entry, ttk.Entry, tk.Text, ttk.Combobox)) and w is not getattr(self, "final_entry", None):
            return                                  # don't steal focus from a field you're typing in
        try:
            self.file_tree.focus_set()
            if self.current and self.file_tree.exists(self.current):
                self.file_tree.focus(self.current)
        except Exception:
            pass

    def step_file(self, d):
        visible = list(self.file_tree.get_children())
        if not visible:
            return
        i = visible.index(self.current) if self.current in visible else -1
        self.select_file(visible[max(0, min(len(visible) - 1, i + d))])
        self._focus_files()

    def close_doc(self):
        if self.doc is not None:
            try:
                with fg_lock():
                    self.doc.close()
            except Exception:
                pass
            self.doc = None

    # ------------------------------------------------------------ viewer
    def _eff_zoom(self):
        if self.zoom:
            return self.zoom
        if not self.doc:
            return 1.0
        page = self.doc[self.page_no]
        w = page.rect.height if self.rotation % 180 else page.rect.width
        return max(0.2, (self.canvas.winfo_width() - 20) / w)

    def set_zoom(self, z):
        self.zoom = 0 if z == 0 else max(0.3, min(5.0, z))
        self.zoom_lbl.config(text="Fit" if self.zoom == 0 else f"{int(self.zoom * 100)}%")
        self.render_page()

    def rotate(self):
        self.rotation = (self.rotation + 90) % 360
        self.render_page()

    def goto_page(self, n):
        if not self.doc:
            return
        n = max(0, min(self.doc.page_count - 1, n))
        if n != self.page_no:
            self.page_no = n
            self.render_page()
            self.canvas.yview_moveto(0)

    def render_page(self, draft=False):
        if not self.doc:
            return
        z = round(self._eff_zoom(), 3)
        if draft:
            key0 = (os.path.normcase(os.path.join(self.folder, self.current or "")), self.page_no, z, self.rotation)
            if key0 not in self.__dict__.get("_render_cache", {}):
                zd = round(z / 2, 3)               # quarter of the pixels -> about 4x faster, shown at 2x
                with fg_lock():
                    pix = self.doc[self.page_no].get_pixmap(matrix=fitz.Matrix(zd, zd).prerotate(self.rotation), alpha=False)
                    data, pw, ph = pix.tobytes("ppm"), pix.width * 2, pix.height * 2
                try:
                    self._img = tk.PhotoImage(data=data).zoom(2, 2)
                except Exception:
                    return self.render_page()
                self.canvas.delete("all")
                x = max(10, (self.canvas.winfo_width() - pw) // 2)
                self.canvas.create_image(x, 10, image=self._img, anchor="nw")
                self.canvas.configure(scrollregion=(0, 0, max(pw + 20, self.canvas.winfo_width()), ph + 20))
                self.page_lbl.config(text=f"Page {self.page_no + 1} / {self.doc.page_count}")
                f0 = self.current
                self._debounce("sharpen", 160, lambda: f0 == self.current and self.render_page())
                return
        key = (os.path.normcase(os.path.join(self.folder, self.current or "")), self.page_no, z, self.rotation)
        cache = self.__dict__.setdefault("_render_cache", {})
        hit = cache.get(key)
        if hit is None:
            with fg_lock():
                pix = self.doc[self.page_no].get_pixmap(matrix=fitz.Matrix(z, z).prerotate(self.rotation), alpha=False)
                hit = (pix.width, pix.height, pix.tobytes("ppm"))
            if len(cache) > 24:
                cache.clear()
            cache[key] = hit
        pw, ph, data = hit
        try:
            self._img = tk.PhotoImage(data=data)          # direct from PPM - no PIL conversion
        except Exception:
            self._img = ImageTk.PhotoImage(Image.open(io.BytesIO(data)))
        self.canvas.delete("all")
        x = max(10, (self.canvas.winfo_width() - pw) // 2)
        self.canvas.create_image(x, 10, image=self._img, anchor="nw")
        self.canvas.configure(scrollregion=(0, 0, max(pw + 20, self.canvas.winfo_width()), ph + 20))
        self.page_lbl.config(text=f"Page {self.page_no + 1} / {self.doc.page_count}")

    def on_wheel(self, e):
        if e.state & 0x0004:
            self.set_zoom(self._eff_zoom() * (1.1 if e.delta > 0 else 1 / 1.1))
        else:
            self.canvas.yview_scroll(int(-e.delta / 40), "units")

    def open_current(self):
        if self.current:
            open_external(self.abs_path(self.current))

    # ------------------------------------------------------------ matching
    def _match_index(self):
        """Normalized match keys for every tracker notice, built once and reused until the records change."""
        recs = self.records
        sig = (id(recs), len(recs), hash(tuple((r.get("letter"), r.get("acct"), r.get("entity"), r.get("juris"),
                                                  r.get("notice")) for r in recs)))
        idx = getattr(self, "_midx", None)
        if idx is not None and idx[0] == sig:
            return idx[1]
        rows, by_notice = [], {}
        ent_cache = {}
        for i, r in enumerate(recs):
            letter = norm(r.get("letter"))
            acct = norm(r.get("acct"))
            ent = r.get("entity") or ""
            if ent not in ent_cache:
                ek = entity_key(ent)
                ent_cache[ent] = (norm(ent), ek if len(ek) > 8 else "")
            en, ek = ent_cache[ent]
            rows.append((i, letter if len(letter) >= 5 else "", acct if len(acct) >= 5 else "", en, ek,
                         (r.get("juris") or "").upper()))
            n = str(r.get("notice", "")).strip()
            if n:
                by_notice.setdefault(n, []).append(i)
        data = {"rows": rows, "by_notice": by_notice}
        self._midx = (sig, data)
        return data

    def score_text(self, text, fname=""):
        idx = self._match_index()
        scores = {}
        ntext, utext, ktext = norm(text), text.upper(), entity_key(text)
        words = set(re.findall(r"[A-Za-z0-9]+", text))
        ent_hit = {}
        for i, letter, acct, en, ek, ju in idx["rows"]:
            s = 0
            if letter and letter in ntext:
                s += 10
            if acct and acct in ntext:
                s += 6
            if en:
                hit = ent_hit.get(en)
                if hit is None:
                    hit = en in ntext or (ek and ek in ktext)
                    ent_hit[en] = hit
                if hit:
                    s += 5
            if ju and ju in utext:
                s += 1
            if s:
                scores[i] = s
        for n, ids in idx["by_notice"].items():      # Notice # appearing as a whole word in the letter
            if len(n) >= 3 and n in words:
                for i in ids:
                    scores[i] = scores.get(i, 0) + 2
        m = re.match(r"\s*(\d{2,6})\b", fname or "")
        if m:
            for i in idx["by_notice"].get(m.group(1), []):
                scores[i] = scores.get(i, 0) + 4
        fk = entity_key(os.path.splitext(os.path.basename(fname or ""))[0])
        if len(fk) > 8:                               # entity name in the client's file name
            for i, letter, acct, en, ek, ju in idx["rows"]:
                if ek and ek in fk and not (en and ent_hit.get(en)):
                    scores[i] = scores.get(i, 0) + 5
        return scores

    def auto_suggest(self):
        self.scores = self.score_text(self.pdf_text, os.path.basename(self.current or "")) if self.records else {}
        self.search_var.set("")
        best = sorted(self.scores.items(), key=lambda kv: -kv[1])
        if best and best[0][1] >= 10 and (len(best) == 1 or best[0][1] > best[1][1]):
            self.select_record(best[0][0])
            self.sfx.play("sparkle")
            self.set_status(f"Auto-matched to notice {self.records[best[0][0]]['notice']} - confirm before renaming.")
        else:
            self.select_record(None)

    def refresh_matches(self, force=True):
        q = self.search_var.get().strip().lower()
        sig = (q, self.hide_closed.get(), self.map_filter, id(self.dash_filter), len(self.records), id(self.records),
               tuple(sorted((k, v) for k, v in self.scores.items() if v >= 5)),
               *(getattr(self, a).get() for a in ("f_logged", "f_status", "f_tab", "f_flag", "f_juris") if hasattr(self, a)))
        if not force and sig == getattr(self, "_list_sig", None):
            if self.selected_rec is not None and self.match_tree.exists(str(self.selected_rec)):
                self.match_tree.selection_set(str(self.selected_rec))
                self.match_tree.see(str(self.selected_rec))
            return
        self._list_sig = sig
        self.match_tree.delete(*self.match_tree.get_children())
        rows = []
        thr = to_float(self.cfg["escalate_threshold"])
        today = datetime.date.today()
        fl = self.f_logged.get() if hasattr(self, "f_logged") else "All"
        fs = self.f_status.get() if hasattr(self, "f_status") else "All"
        ft = self.f_tab.get() if hasattr(self, "f_tab") else "All"
        ff = self.f_flag.get() if hasattr(self, "f_flag") else False
        fj = (self.f_juris.get().strip() if hasattr(self, "f_juris") else "") or "All"
        if fj != "All" and hasattr(self, "_juris_values") and fj not in self._juris_values:
            fj = "All"
        want_closed = fs == "Closed"
        for i, r in enumerate(self.records):
            closed = r.get("status", "").lower() == "closed"
            if self.hide_closed.get() and closed and i not in self.scores and not want_closed \
                    and not (self.dash_filter and self.dash_filter[2]):
                continue
            if fs == "All open" and closed:
                continue
            if fs not in ("All", "All open") and r.get("status", "") != fs:
                continue
            if ft != "All" and r.get("_sheet") != ft:
                continue
            if fj != "All" and (r.get("juris") or "(blank)") != fj:
                continue
            if ff and not r.get("flag"):
                continue
            if fl != "All":
                ld = parse_date(r.get("logged"))
                if fl == "Not logged":
                    if ld:
                        continue
                elif not ld:
                    continue
                elif fl == "Today" and ld != today:
                    continue
                elif fl == "Last 7 days" and (today - ld).days > 6:
                    continue
                elif fl == "Last 30 days" and (today - ld).days > 29:
                    continue
                elif fl == "This month" and (ld.year, ld.month) != (today.year, today.month):
                    continue
            if self.map_filter and juris_code(r.get("juris")) != self.map_filter:
                continue
            if self.dash_filter and not self.dash_filter[1](r):
                continue
            if q:
                hay = " ".join(str(r.get(k, "")) for k in ("notice", "_sheet", "juris", "entity", "type", "letter", "acct", "cap")).lower()
                if not all(t in hay for t in q.split()):
                    continue
            rows.append((self.scores.get(i, 0), i, r, closed))
        if fl not in ("All", "Not logged"):
            rows.sort(key=lambda t: (-(parse_date(t[2].get("logged")) or datetime.date.min).toordinal(), t[2].get("notice", "")))
        else:
            rows.sort(key=lambda t: (-t[0], t[2].get("juris", ""), t[2].get("notice", "")))
        if hasattr(self, "f_count"):
            active = fl != "All" or fs != "All" or ft != "All" or ff or fj != "All"
            self.f_count.config(text=(f"{len(rows)} shown" + (" (filtered)" if active else "")))
        for sc, i, r, closed in rows[:250]:
            tags = ["suggest" if sc >= 5 else ("closed" if closed else ("flag" if r.get("flag") else ""))]
            if to_float(r.get("total")) > thr:
                tags.append("high")
            self.match_tree.insert("", "end", iid=str(i), tags=tags,
                                   values=(("★" if sc >= 5 else "") + ("⚑" if r.get("flag") else ""), r.get("notice"), r.get("letter", ""), r.get("_sheet", ""), r.get("juris"),
                                           r.get("entity"), r.get("type"), money(r.get("total")), r.get("logged", "")))
        if self.selected_rec is not None and self.match_tree.exists(str(self.selected_rec)):
            self.match_tree.selection_set(str(self.selected_rec))
        if hasattr(self, "map_canvas"):
            self._map_redraw()
        if hasattr(self, "dash_canvas"):
            self._dash_redraw()

    def clear_list_filters(self):
        self.f_logged.set("All")
        self.f_status.set("All")
        self.f_tab.set("All")
        self.f_juris.set("All")
        self.f_flag.set(False)
        self.search_var.set("")
        if self.map_filter:
            self.set_map_filter("")
        if self.dash_filter:
            self.set_dash_filter(None)
        self.refresh_matches()

    def on_match_select(self, _e=None):
        sel = self.match_tree.selection()
        if len(sel) > 1:
            self.set_status(f"{len(sel)} notices selected - click 🧩 Bulk Update (or right-click) to change them together.")
            return
        if sel and int(sel[0]) != self.selected_rec:
            self.select_record(int(sel[0]))

    def _respond_by(self):
        if not self.cfg["deadlines"] or not self.pdf_text:
            return None
        return extract_fields(self.pdf_text, list(self.ref.get("entities", {})))[0].get("respond_by")

    def select_record(self, i):
        self.selected_rec = i
        if hasattr(self, "map_canvas"):
            self.after_idle(self._map_redraw)
        if i is None:
            self.detail_lbl.config(text="No tracker notice selected - pick a ★ suggestion, search, or use New Notice Intake.")
            self._filling = True
            for v in self.fields.values():
                v.set("")
            self._filling = False
            self.source_var.set("manual")
            self.final_var.set(self.current or "")
            self._show_deadline(self.deadline_lbl, self._respond_by())
            self._qu_load(None)
            return
        r = self.records[i]
        if self.match_tree.exists(str(i)):
            self.match_tree.selection_set(str(i))
            self.match_tree.see(str(i))
        self.detail_lbl.config(text=(f"Notice {r.get('notice')} [{r.get('_sheet', '')} row {r.get('_row', '')}] | {r.get('status', '')} | {r.get('juris')} | "
                                     f"{r.get('type', '')} | Total {money(r.get('total'))} | "
                                     f"Letter ID: {r.get('letter') or '–'} | Escalate: {r.get('escalate') or '–'}"
                                     + (" | ⚑ IMPORTANT" if r.get("flag") else "")
                                     + (f"\nLatest review: {r['review'].splitlines()[0][:140]}" if r.get("review") else "")))
        stem = re.sub(r"\.pdf$", "", r.get("filename", ""), flags=re.I)
        parts = stem.split(" - ")
        state = parts[1] if len(parts) > 1 else ""
        ent = abbreviate_entity(r.get("entity"))
        cap = r.get("cap") if r.get("cap") not in ("", "0", "Entity not found") else ""
        prefix = " - ".join(x for x in [r.get("notice"), state, cap, ent] if x)
        asset = stem[len(prefix) + 3:] if stem.startswith(prefix) and len(stem) > len(prefix) + 3 else ""
        self._filling = True
        for k, v in [("notice", r.get("notice")), ("state", state), ("cap", cap), ("entity", ent),
                     ("asset", asset), ("suffix", "")]:
            self.fields[k].set(v or "")
        self._filling = False
        self.source_var.set("tracker" if r.get("filename") else "fields")
        self.update_final_name()
        self._show_deadline(self.deadline_lbl, self._respond_by())
        self._qu_load(r)

    # ------------------------------------------------------------ quick update (rename tab)
    def _qu_load(self, r):
        if not hasattr(self, "qu_status"):
            return
        r = r or {}
        self._qu_orig = {"status": r.get("status", ""), "notes": r.get("notes", ""), "flag": bool(r.get("flag"))}
        self.qu_status.set(self._qu_orig["status"])
        self.qu_notes.set(self._qu_orig["notes"])
        self.qu_flag.set(self._qu_orig["flag"])
        self.qu_review.set("")
        last = (r.get("review") or "").splitlines()[0][:90] if r.get("review") else ""
        self.qu_info.config(text=(f"Last review: {last}" if last else ("No review notes yet." if r else "Select a notice to update it.")))

    def _qu_dirty(self):
        return (self.qu_status.get().strip() != self._qu_orig.get("status", "")
                or self.qu_notes.get().strip() != (self._qu_orig.get("notes") or "").strip()
                or self.qu_flag.get() != self._qu_orig.get("flag", False)
                or bool(self.qu_review.get().strip()))

    def quick_close(self):
        if self.selected_rec is None:
            messagebox.showinfo(APP_TITLE, "Select the notice first.")
            return
        self.qu_status.set("Closed")
        if not self.qu_with_rename.get() or not self.current:
            self.quick_save()
        else:
            self.qu_info.config(text="Will be marked Closed (Date Resolved = today) when you click Rename - or click 💾 Save now.")

    def quick_save(self, quiet=False):
        if self.selected_rec is None:
            if not quiet:
                messagebox.showinfo(APP_TITLE, "Select the notice first.")
            return False
        if not self._qu_dirty():
            if not quiet:
                self.set_status("Nothing to update.")
            return False
        r = self.records[self.selected_rec]
        sheet, row = r.get("_sheet", SHEET_NAME), r.get("_row")
        updates = []
        st = self.qu_status.get().strip()
        if st and st != self._qu_orig.get("status"):
            updates.append((sheet, row, "Status", st))
            if st == "Closed" and not r.get("resolved"):
                updates.append((sheet, row, "Date Resolved", datetime.date.today()))
        notes = self.qu_notes.get().strip()
        if notes != (self._qu_orig.get("notes") or "").strip():
            updates.append((sheet, row, "Resolution / Notes", notes))
        if self.qu_flag.get() != self._qu_orig.get("flag", False):
            updates.append((sheet, row, "Flag", "Important" if self.qu_flag.get() else ""))
        note = self.qu_review.get().strip()
        if note:
            ini = self._initials(ask=True)
            entry = f"{datetime.date.today():%m/%d/%Y} {ini}: {note}".replace("  ", " ")
            updates.append((sheet, row, "Review Notes", entry + ("\n" + r["review"] if r.get("review") else "")))
        # update the app straight away; Excel is written in the background
        for sh_, row_, h, v in updates:
            k = COLS.get(h)
            if k:
                r[k] = v.strftime("%m/%d/%Y") if isinstance(v, datetime.date) else v

        def done(res, err):
            if err is not None:
                self.sfx.play("buzz")
                messagebox.showerror(APP_TITLE, f"Notice {r.get('notice')} was NOT updated in Excel:\n{err}")
                return
            self.office.submit("read_values", self.tracker_path, sheet, row, list(COLS),
                               callback=lambda fresh, e2: fresh and [r.__setitem__(COLS[h], v) for h, v in fresh.items()])
        self.office.submit("set_values", self.tracker_path, updates, callback=done)
        idx = self.selected_rec
        if not quiet:
            self.sfx.play("powerup" if st == "Closed" else "coin")
        self.refresh_matches()
        if idx is not None and idx == self.selected_rec:
            self._qu_load(r)
        what = "closed" if st == "Closed" and st != self._qu_orig.get("status") else "updated"
        self.set_status(f"Notice {r.get('notice')} {what} on '{sheet}' row {row}. Save the workbook in Excel when you're done.")
        return True

    def build_from_fields(self):
        if self._filling:
            return
        self._autofill_builder()
        if self.source_var.get() != "fields":
            self.source_var.set("fields")
        self.update_final_name()

    def _match_entity(self, text):
        """Control Sheet entity for a typed / abbreviated name (handles PG vs Partners Group, punctuation)."""
        ents = self.ref.get("entities", {})
        t = str(text or "").strip()
        if not t:
            return ""
        if t in ents:
            return t
        k = entity_key(t)
        hits = [e for e in ents if entity_key(e) == k or entity_key(abbreviate_entity(e)) == k]
        return hits[0] if len(hits) == 1 else ""

    def _autofill_builder(self):
        """As you type in the Name Builder, fill CAP ID / asset abbreviation from the entity and turn state names into codes."""
        f = self.fields
        ent = self._match_entity(f["entity"].get())
        self._filling = True
        try:
            if ent:
                info = self.ref.get("entities", {}).get(ent, {})
                if info.get("cap") and f["cap"].get().strip() in ("", getattr(self, "_auto_cap", "")):
                    f["cap"].set(info["cap"])
                    self._auto_cap = info["cap"]
                short = asset_short_for(info.get("asset", ""), self.ref)
                if short and f["asset"].get().strip() in ("", getattr(self, "_auto_asset", "")):
                    f["asset"].set(short)
                    self._auto_asset = short
            st = f["state"].get().strip()
            if len(st) > 4:
                code = state_code_for(st.title() if st.islower() else st, self.ref)
                if code and code != "??":
                    f["state"].set(code)
        finally:
            self._filling = False

    def suggest_name(self, quiet=False):
        """Build the most complete file name possible from the tracker, the PDF and the Control Sheet."""
        if not self.current:
            return
        f = self.fields
        text = self.pdf_text or ""
        filled, missing = [], []
        # 1) matched tracker notice: use its official name; add a suffix if the main PDF already exists
        if self.selected_rec is not None:
            r = self.records[self.selected_rec]
            name = r.get("filename", "")
            if name:
                dest = self.dest_dir_for()
                exists = dest and os.path.exists(lp(os.path.join(dest, name))) and \
                    os.path.normcase(os.path.join(dest, name)) != os.path.normcase(self.abs_path(self.current))
                if exists:   # the main notice PDF is already filed under this name -> this is a related document
                    self._filling = True
                    f["suffix"].set(detect_followup(text, os.path.basename(self.current)) or "Correspondence")
                    self._filling = False
                self.source_var.set("tracker")
                self.update_final_name()
                if not quiet:
                    self.set_status("💡 Using the tracker name" + (f" + suffix '{f['suffix'].get()}'" if f["suffix"].get() else "") + ".")
                return
        # 2) no tracker match: build from intake / PDF / Control Sheet
        iv = {k: v.get().strip() for k, v in self.iv.items()} \
            if self.cfg.get("intake") and hasattr(self, "iv") and not getattr(self, "_intake_stale", None) else {}
        ext = {} if iv.get("entity") or iv.get("juris") else extract_fields(text, list(self.ref.get("entities", {})))[0]
        notice = iv.get("notice") or self.next_notice()
        juris = iv.get("juris") or ext.get("juris", "")
        entity = self._match_entity(iv.get("entity") or "") or iv.get("entity") or \
            resolve_entity(text, self.current, self.ref.get("entities", {}), self.records, ext.get("entity", ""))[0]
        info = self.ref.get("entities", {}).get(entity, {})
        cap = iv.get("cap") or info.get("cap", "")
        asset = iv.get("asset") or info.get("asset", "")
        code = state_code_for(juris, self.ref)
        short = asset_short_for(asset, self.ref)
        sfx = ""
        vals = {"notice": notice, "state": code if code != "??" else "", "cap": cap, "entity": abbreviate_entity(entity),
                "asset": short, "suffix": sfx}
        self._filling = True
        for k, v in vals.items():
            f[k].set(v or "")
        self._filling = False
        self._auto_cap, self._auto_asset = cap, short
        for k, lbl in (("notice", "Notice #"), ("state", "state"), ("cap", "CAP ID"), ("entity", "entity"), ("asset", "asset class")):
            (filled if vals.get(k) else missing).append(lbl)
        self.source_var.set("fields")
        self.update_final_name()
        msg = "💡 Suggested name built from " + ("intake / " if iv else "") + "the PDF and Control Sheet"
        msg += f" - missing: {', '.join(missing)}." if missing else " - check it, then Rename (or Send + Rename on Intake)."
        self.set_status(msg)

    def _fields_name(self):
        f = {k: v.get().strip() for k, v in self.fields.items()}
        stem = " - ".join(x for x in [f["notice"], f["state"], f["cap"], f["entity"], f["asset"], f["suffix"]] if x)
        return tidy_name(stem + ".pdf") if stem else ""

    def update_final_name(self):
        src = self.source_var.get()
        if src == "tracker" and self.selected_rec is not None:
            name = tidy_name(self.records[self.selected_rec].get("filename", ""))
            suffix = self.fields["suffix"].get().strip()
            if name and suffix:
                name = re.sub(r"\.pdf$", "", name, flags=re.I) + f" - {suffix}.pdf"
            self.final_var.set(name)
        elif src == "fields":
            self.final_var.set(self._fields_name())
        self.validate()

    # ------------------------------------------------------------ destination / validation
    def dest_dir_for(self, rec=None, rel=None):
        root = self.cfg.get("filing_root") or self.folder
        mode = self.cfg["dest_mode"]
        if mode == "renamed":
            return os.path.join(root, "Renamed")
        if mode == "asset_juris":
            if rec is None and self.selected_rec is not None:
                rec = self.records[self.selected_rec]
            if rec and rec.get("juris"):
                return os.path.join(root, self._asset_folder(rec), safe_folder_name(rec["juris"]))
            return os.path.join(root, "Unassigned", "_Unmatched")
        if mode == "juris_entity":
            if rec is None and self.selected_rec is not None:
                rec = self.records[self.selected_rec]
            if rec and rec.get("juris") and rec.get("entity"):
                return os.path.join(root, safe_folder_name(rec["juris"]), safe_folder_name(abbreviate_entity(rec["entity"])))
            return os.path.join(root, "Renamed", "_Unmatched")
        rel = rel if rel is not None else self.current
        return os.path.dirname(self.abs_path(rel)) if rel else self.folder

    def validate(self):
        name = tidy_name(self.final_var.get())
        if name and not name.lower().endswith(".pdf"):
            name += ".pdf"
        dest = self.dest_dir_for() if self.folder else ""
        cur = self.abs_path(self.current) if self.current else ""
        issues = validate_name(name, dest, cur)
        if dest and cur and os.path.normcase(dest) != os.path.normcase(os.path.dirname(cur)):
            self.dest_lbl.config(text=f"→ will be filed to: {dest}")
        else:
            self.dest_lbl.config(text="")
        if issues:
            self.valid_lbl.config(text="⚠ " + " | ".join(issues), foreground=RED)
        else:
            self.valid_lbl.config(text="✔ Ready to rename", foreground=OK_GREEN)
        return not issues

    def copy_name(self):
        self.clipboard_clear()
        self.clipboard_append(self.final_var.get())
        self.set_status("File name copied to clipboard.")

    # ------------------------------------------------------------ rename / skip / undo
    def _move(self, src, dest_dir, new_name):
        os.makedirs(lp(dest_dir), exist_ok=True)
        dst = os.path.join(dest_dir, new_name)
        if os.path.exists(lp(dst)) and os.path.normcase(dst) != os.path.normcase(src):
            raise FileExistsError(f"'{new_name}' already exists in {dest_dir}")
        shutil.move(lp(src), lp(dst))
        return dst

    def rename_current(self):
        if not self.current:
            return
        new = self.final_var.get().strip()
        if new and not new.lower().endswith(".pdf"):
            new += ".pdf"
        if tidy_name(new) != new:
            new = tidy_name(new)
            self.final_var.set(new)
        if not self.validate():
            self.sfx.play("buzz")
            if not messagebox.askyesno(APP_TITLE, "The name has warnings:\n\n" + self.valid_lbl.cget("text") + "\n\nRename anyway?"):
                return
        dest_dir = self.dest_dir_for()
        if new == os.path.basename(self.current) and os.path.normcase(dest_dir) == os.path.normcase(os.path.dirname(self.abs_path(self.current))):
            self.set_status("Name unchanged.")
            return
        old_name = self.current
        src = os.path.join(self.folder, old_name)
        self.close_doc()
        try:
            dst = self._move(src, dest_dir, new)
        except Exception as ex:
            self.sfx.play("buzz")
            messagebox.showerror(APP_TITLE, f"Rename failed:\n{ex}")
            self.select_file(old_name)
            return
        rec = self.records[self.selected_rec] if self.selected_rec is not None else None
        if rec is not None and self.qu_with_rename.get() and self._qu_dirty():
            self.quick_save(quiet=True)
        self._log(src, dst, rec)
        self.undo_stack.append([(src, dst)])
        self._after_rename(old_name, dst)
        self._celebrate(f"{os.path.basename(old_name)} → {new}")
        if rec and self.cfg["fill_link"]:
            self._write_links([(rec["notice"], dst, rec.get("_sheet"))], quiet=True)
        self._advance()

    def _after_rename(self, old_name, dst):
        new_rel = self.rel_path(dst)
        zd = self.zip_dates.pop(old_name.lower(), None)
        if zd and new_rel:
            self.zip_dates[new_rel.lower()] = zd
        if zd is not None:
            self._save_zip_dates()
        if old_name in self.files:
            idx = self.files.index(old_name)
            if new_rel:
                self.files[idx] = new_rel
            else:
                self.files.pop(idx)
        self.status.pop(old_name, None)
        if new_rel:
            self.status[new_rel] = "Renamed"
        self.current = None
        self.refresh_file_list()

    def _celebrate(self, msg, n=1):
        before = self.streak
        self.streak += n
        if self.cfg["streaks"] and self.streak // 10 > before // 10:
            self.sfx.play("levelup")
            self.set_status(f"🆙 LEVEL {self.streak // 10}!  {self.streak} renamed this session  |  {msg}")
        else:
            self.sfx.play("coin")
            pre = f"🔥 Streak {self.streak}  |  " if self.cfg["streaks"] else ""
            self.set_status(f"{pre}Renamed: {msg}")

    def _advance(self):
        nxt = self._first_pending()
        if nxt and self.cfg["auto_advance"]:
            self.select_file(nxt)
            self.after_idle(self._focus_files)
        elif not nxt:
            self.canvas.delete("all")
            self.sfx.play("fanfare")
            messagebox.showinfo(APP_TITLE, f"🏆 Folder complete!  {self.streak} files renamed this session.")

    def _update_file_row(self, f):
        """Refresh one row of the file list (instead of rebuilding the whole list)."""
        self._debounce("savestatus", 400, self._save_status)
        if not self.file_tree.exists(f):
            return
        s_ = self.status.get(f, "Pending")
        flt = self.filter_var.get()
        if flt != "All" and s_ != flt:
            self.file_tree.delete(f)
        else:
            self.file_tree.item(f, values=(os.path.basename(f), os.path.dirname(f) or "(top)",
                                           self.zip_dates.get(f.lower(), ""), s_), tags=(s_,))
        pend = sum(1 for v in self.status.values() if v == "Pending")
        self.count_lbl.config(text=f"{pend} pending / {len(self.files)}")

    def skip_current(self):
        if self.current:
            self.after_idle(lambda: self.sfx.play("whoosh"))
            f = self.current
            visible = list(self.file_tree.get_children())
            i = visible.index(f) if f in visible else -1
            self.status[f] = "Skipped"
            nxt = visible[i + 1] if 0 <= i < len(visible) - 1 else None
            self._update_file_row(f)
            if nxt and self.file_tree.exists(nxt):
                self.select_file(nxt)
            else:
                self.step_file(1)
            self._focus_files()

    def undo_last(self):
        if not self.undo_stack:
            self.set_status("Nothing to undo.")
            return
        batch = self.undo_stack.pop()
        self.close_doc()
        errors = 0
        for src, dst in reversed(batch):
            try:
                os.makedirs(lp(os.path.dirname(src)), exist_ok=True)
                shutil.move(lp(dst), lp(src))
                self._log(dst, src, None, action="UNDO")
                try:
                    zd = self.zip_dates.pop(os.path.relpath(dst, self.folder).lower(), None)
                    if zd:
                        self.zip_dates[os.path.relpath(src, self.folder).lower()] = zd
                except ValueError:
                    pass
            except Exception:
                errors += 1
        self._save_zip_dates()
        self.sfx.play("buzz" if errors else "rewind")
        self.streak = max(0, self.streak - (len(batch) - errors))
        restored = [r for r in (self.rel_path(s) for s, _ in batch) if r]
        self.current = None
        for s, d in batch:
            r = self.rel_path(d)
            if r:
                self.status.pop(r, None)
        self.load_folder(self.folder)
        for f in restored:
            if f in self.status:
                self.status[f] = "Pending"
        self.refresh_file_list()
        if restored and restored[0] in self.files:
            self.select_file(restored[0])
        self.set_status(f"Undone {len(batch) - errors} rename(s)" + (f", {errors} failed" if errors else "") +
                        ". (Tracker links are not removed.)")

    def _log(self, src, dst, rec, action="RENAME"):
        log = os.path.join(self.folder, LOG_NAME)
        new_file = not os.path.exists(log)
        try:
            with open(log, "a", newline="", encoding="utf-8") as f:
                w = csv.writer(f)
                if new_file:
                    w.writerow(["Timestamp", "Action", "Original Name", "New Name", "New Folder", "Notice #", "User"])
                w.writerow([datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), action, os.path.basename(src),
                            os.path.basename(dst), os.path.dirname(dst), rec.get("notice", "") if rec else "",
                            os.environ.get("USERNAME") or os.environ.get("USER", "")])
        except Exception:
            pass

    def _renamed_root(self):
        root = self.cfg.get("filing_root") or self.folder
        mode = self.cfg.get("dest_mode", "same")
        if mode == "renamed":
            return os.path.join(root, "Renamed")
        if mode == "juris_entity":
            return root
        return None

    def _renamed_in_place(self):
        """Files renamed by the app (per the rename log) that still sit in the PDF folder tree."""
        log = os.path.join(self.folder or "", LOG_NAME)
        found = {}
        if not os.path.exists(log):
            return []
        try:
            with open(log, newline="", encoding="utf-8") as f:
                for row in csv.DictReader(f):
                    act = (row.get("Action") or "").upper()
                    p = os.path.join(row.get("New Folder") or "", row.get("New Name") or "")
                    if act in ("RENAME", "BATCH", "SYNC", "REPLACE"):
                        found[os.path.normcase(p)] = p      # undone/moved files drop out below (file no longer there)
        except Exception:
            return []
        out = []
        for p in found.values():
            if os.path.isfile(lp(p)) and os.path.normcase(os.path.basename(os.path.dirname(p))) != "renamed":
                try:
                    if not os.path.relpath(p, self.folder).startswith(".."):
                        out.append(p)
                except ValueError:
                    pass
        return out

    # ------------------------------------------------------------ final package: Asset Class \ Jurisdiction
    def _asset_folder(self, rec):
        a = (rec.get("assetclass") or "").strip()
        if not a or a in ("(not set)", "Not on Control Sheet"):
            a = (self.ref.get("entities", {}).get(rec.get("entity", ""), {}) or {}).get("asset", "") or ""
        if not a or a in ("(not set)", "Not on Control Sheet"):
            a = "Unassigned"
        return safe_folder_name(a)

    def build_package(self):
        if not self.records:
            messagebox.showinfo(APP_TITLE, "Load the tracker first.")
            return
        win = tk.Toplevel(self)
        win.title("Final Package - Asset Class \\ Jurisdiction")
        win.geometry("700x400")
        win.transient(self)
        ttk.Label(win, text="📦 Build the final package", style="Header.TLabel").pack(anchor="w", padx=12, pady=(10, 2))
        ttk.Label(win, text="Finds every PDF that has been renamed to its tracker file name (in your PDF folder and filing folder, "
                            "including subfolders) and organises them as:\n\n    Package folder \\ Asset Class \\ Jurisdiction \\ file.pdf\n\n"
                            "e.g.  Final Package \\ Private Equity \\ New York \\ 268 - NY - 2385 - PG Three Pillars, L.P. - PE.pdf",
                  foreground="#595959", justify="left", wraplength=660).pack(anchor="w", padx=12)
        fr = ttk.Frame(win, padding=12)
        fr.pack(fill="x")
        root_v = tk.StringVar(value=self.cfg.get("package_root") or os.path.join(self.cfg.get("filing_root") or self.folder or "", "Final Package"))
        ttk.Label(fr, text="Package folder:").grid(row=0, column=0, sticky="w")
        ttk.Entry(fr, textvariable=root_v, width=62).grid(row=0, column=1, sticky="ew", padx=4)
        ttk.Button(fr, text="Browse…", command=lambda: root_v.set(filedialog.askdirectory(parent=win) or root_v.get())).grid(row=0, column=2)
        fr.columnconfigure(1, weight=1)
        mode_v = tk.StringVar(value="move" if self.cfg.get("package_move") else "copy")
        ttk.Radiobutton(fr, text="Copy the files (originals stay where they are)", value="copy", variable=mode_v).grid(row=1, column=1, sticky="w", pady=(8, 0))
        ttk.Radiobutton(fr, text="Move the files (and update the tracker links)", value="move", variable=mode_v).grid(row=2, column=1, sticky="w")
        incl_closed = tk.BooleanVar(value=True)
        ttk.Checkbutton(fr, text="Include closed notices", variable=incl_closed).grid(row=3, column=1, sticky="w", pady=(6, 0))
        index_v = tk.BooleanVar(value=True)
        ttk.Checkbutton(fr, text="Write an index (Package Index.csv) listing every file", variable=index_v).grid(row=4, column=1, sticky="w")
        incl_extra = tk.BooleanVar(value=True)
        ttk.Checkbutton(fr, text="Include related documents (same name + suffix, e.g. '- Response', '- p2')", variable=incl_extra).grid(row=5, column=1, sticky="w")

        def go():
            root = root_v.get().strip()
            if not root:
                return
            self.cfg["package_root"], self.cfg["package_move"] = root, mode_v.get() == "move"
            save_config(self.cfg)
            win.destroy()
            self._run_package(root, mode_v.get() == "move", incl_closed.get(), index_v.get(), incl_extra.get())

        bf = ttk.Frame(win, padding=(12, 0))
        bf.pack(fill="x", pady=8)
        ttk.Button(bf, text="📦 Build Package", style="Accent.TButton", command=go).pack(side="left")
        ttk.Button(bf, text="Cancel", command=win.destroy).pack(side="left", padx=6)

    def _run_package(self, root, move, incl_closed, write_index, incl_extra):
        # map tracker file names -> record
        by_stem = {}
        for r in self.records:
            fn = tidy_name(r.get("filename", ""))
            if fn and (incl_closed or str(r.get("status", "")).lower() != "closed"):
                by_stem[fn[:-4].lower() if fn.lower().endswith(".pdf") else fn.lower()] = r
        roots = [p for p in self._search_roots()]
        root_n = os.path.normcase(os.path.abspath(root))
        plan, seen = [], set()
        for rt in roots:
            for p in list_pdfs_recursive(rt):
                if os.path.normcase(os.path.abspath(p)).startswith(root_n + os.sep):
                    continue                           # already inside the package
                stem = os.path.splitext(os.path.basename(p))[0].lower()
                rec = by_stem.get(stem)
                if rec is None and incl_extra and " - " in stem:
                    base = stem.rsplit(" - ", 1)[0]
                    rec = by_stem.get(base)
                if rec is None:
                    continue
                key = os.path.normcase(p)
                if key in seen:
                    continue
                seen.add(key)
                dest_dir = os.path.join(root, self._asset_folder(rec), safe_folder_name(rec.get("juris") or "No Jurisdiction"))
                plan.append((p, dest_dir, rec))
        if not plan:
            messagebox.showinfo(APP_TITLE, "No renamed PDFs were found that match tracker file names.\n"
                                           "Tip: use 🔄 Sync names first, then build the package.")
            return
        if not messagebox.askyesno(APP_TITLE, f"{'Move' if move else 'Copy'} {len(plan)} PDF(s) into\n{root}\n\n"
                                              f"organised by Asset Class \\ Jurisdiction?"):
            return
        q = queue.Queue()
        prog = tk.Toplevel(self)
        prog.title("Building package…")
        prog.geometry("480x110")
        prog.transient(self)
        ttk.Label(prog, text=f"{'Moving' if move else 'Copying'} {len(plan)} file(s)…").pack(anchor="w", padx=12, pady=(12, 4))
        pb = ttk.Progressbar(prog, maximum=len(plan), length=450)
        pb.pack(padx=12)

        def work():
            done, errs, rows = [], [], []
            for k, (src, dd, rec) in enumerate(plan):
                try:
                    os.makedirs(lp(dd), exist_ok=True)
                    dst = os.path.join(dd, os.path.basename(src))
                    if os.path.exists(lp(dst)):
                        if os.path.getsize(lp(dst)) == os.path.getsize(lp(src)):
                            if move:
                                os.remove(lp(src))      # identical copy already in the package
                            done.append((src, dst, rec, "already there"))
                            continue
                        dst = unique_path(dst)
                    (shutil.move if move else shutil.copy2)(lp(src), lp(dst))
                    done.append((src, dst, rec, "moved" if move else "copied"))
                except Exception as ex:
                    errs.append(f"{os.path.basename(src)}: {ex}")
                if k % 5 == 0:
                    q.put(("p", k + 1))
            if write_index:
                try:
                    with open(lp(os.path.join(root, "Package Index.csv")), "w", newline="", encoding="utf-8-sig") as f:
                        w = csv.writer(f)
                        w.writerow(["Asset Class", "Jurisdiction", "Notice #", "Client / Entity", "Status", "Notice Type",
                                    "Total Due", "File", "Path"])
                        for src, dst, rec, _ in sorted(done, key=lambda d: (os.path.dirname(d[1]).lower(), os.path.basename(d[1]).lower())):
                            w.writerow([self._asset_folder(rec), rec.get("juris", ""), rec.get("notice", ""), rec.get("entity", ""),
                                        rec.get("status", ""), rec.get("type", ""), rec.get("total", ""), os.path.basename(dst), dst])
                except Exception as ex:
                    errs.append(f"Index: {ex}")
            q.put(("done", done, errs))

        threading.Thread(target=work, daemon=True).start()

        def poll():
            try:
                while True:
                    m = q.get_nowait()
                    if m[0] == "p":
                        pb["value"] = m[1]
                    else:
                        prog.destroy()
                        self._package_done(root, move, m[1], m[2])
                        return
            except queue.Empty:
                pass
            self.after(80, poll)
        self.after(80, poll)

    def _package_done(self, root, move, done, errs):
        if move:
            links = [(rec["notice"], dst, rec.get("_sheet")) for src, dst, rec, how in done if how == "moved" and rec.get("notice")]
            if links and self.cfg.get("fill_link"):
                self._write_links(links, quiet=True)
            self.undo_stack.append([(src, dst) for src, dst, rec, how in done if how == "moved"])
            self.current = None
            self.load_folder(self.folder)
        by_asset = {}
        for src, dst, rec, how in done:
            by_asset[self._asset_folder(rec)] = by_asset.get(self._asset_folder(rec), 0) + 1
        summary = "\n".join(f"  {a}: {n}" for a, n in sorted(by_asset.items()))
        self.sfx.play("fanfare" if done else "buzz")
        messagebox.showinfo(APP_TITLE, f"📦 Package ready - {len(done)} file(s) {'moved' if move else 'copied'} to\n{root}\n\n{summary}"
                                       + (f"\n\n{len(errs)} problem(s):\n" + "\n".join(errs[:10]) if errs else ""))
        open_external(root)
        self.set_status(f"Final package built: {len(done)} file(s) in {root}" + (" (Ctrl+Z undoes the move)" if move else ""))

    def open_renamed_folder(self):
        if not self.folder:
            messagebox.showinfo(APP_TITLE, "Choose a PDF folder first.")
            return
        dest = self._renamed_root()
        if dest:
            os.makedirs(lp(dest), exist_ok=True)
            open_external(dest)
            self.set_status(f"Opened {dest}")
            return
        in_place = self._renamed_in_place()
        msg = ("Renamed files currently stay in the folder they came from (Settings > Filing > 'Stay in the same folder'), "
               f"so they're spread across your PDF folder.\n\n{len(in_place)} renamed file(s) found in place.\n\n"
               "Yes = gather them into one 'Renamed' folder now and send future renames there too\n"
               "No = just show the renamed files in the list (Show: Renamed)")
        ans = messagebox.askyesnocancel(APP_TITLE, msg)
        if ans is None:
            return
        if ans:
            self.cfg["dest_mode"] = "renamed"
            save_config(self.cfg)
            self.gather_renamed(files=in_place, confirm=False)
            dest = self._renamed_root()
            os.makedirs(lp(dest), exist_ok=True)
            open_external(dest)
        else:
            self.filter_var.set("Renamed")
            self.refresh_file_list()
            self.nb.select(self.tab_rename)

    def gather_renamed(self, files=None, confirm=True):
        if not self.folder:
            return
        files = self._renamed_in_place() if files is None else files
        dest = os.path.join(self.cfg.get("filing_root") or self.folder, "Renamed")
        if not files:
            messagebox.showinfo(APP_TITLE, "No renamed files found outside the Renamed folder (based on the rename log).")
            return
        if confirm and not messagebox.askyesno(APP_TITLE, f"Move {len(files)} renamed file(s) into\n{dest}?"):
            return
        self.close_doc()
        batch, errs = [], []
        for src in files:
            try:
                dst = self._move(src, dest, os.path.basename(src))
                batch.append((src, dst))
                self._log(src, dst, None, action="GATHER")
            except Exception as ex:
                errs.append(f"{os.path.basename(src)}: {ex}")
        if batch:
            self.undo_stack.append(batch)
            if self.cfg.get("fill_link"):
                by_name = {r["filename"].lower(): r for r in self.records if r.get("filename")}
                links = [(by_name[os.path.basename(d).lower()]["notice"], d, by_name[os.path.basename(d).lower()].get("_sheet"))
                         for _, d in batch if os.path.basename(d).lower() in by_name]
                self._write_links(links, quiet=True)
        self.current = None
        self.load_folder(self.folder)
        self.sfx.play("powerup" if batch else "buzz")
        self.set_status(f"Moved {len(batch)} renamed file(s) to {dest} (Ctrl+Z to undo).")
        if errs:
            messagebox.showwarning(APP_TITLE, "Some files couldn't be moved:\n\n" + "\n".join(errs[:15]))

    def open_log(self):
        p = os.path.join(self.folder or "", LOG_NAME)
        if os.path.exists(p):
            open_external(p)
        else:
            messagebox.showinfo(APP_TITLE, "No rename log in this folder yet.")

    # ------------------------------------------------------------ tracker links
    def _write_links(self, pairs, quiet=False):
        if not pairs:
            return 0
        def done(n, ex):
            if ex is None:
                if not quiet:
                    messagebox.showinfo(APP_TITLE, f"Updated {n} link(s) in the tracker.")
            elif not quiet:
                messagebox.showerror(APP_TITLE, f"Could not update tracker links:\n{ex}")
            else:
                self.set_status(f"Note: link not written to tracker ({str(ex).splitlines()[0]})")
        self.office.submit("set_links", self.tracker_path, pairs, self.cfg["link_style"], callback=done)
        return len(pairs)

    def _search_roots(self):
        return sorted({r for r in (self.folder, self.cfg.get("filing_root") or self.folder) if r and os.path.isdir(r)})

    def _find_file(self, name):
        for root in self._search_roots():
            for p in list_pdfs_recursive(root):
                if os.path.basename(p).lower() == name.lower():
                    return p
        return None

    def update_current_link(self):
        if self.selected_rec is None:
            messagebox.showinfo(APP_TITLE, "Select a tracker notice first.")
            return
        rec = self.records[self.selected_rec]
        path = self.abs_path(self.current) if self.current else None
        if not path and rec.get("filename"):
            path = self._find_file(rec["filename"])
        if not path:
            messagebox.showinfo(APP_TITLE, "Could not find a PDF for this notice.")
            return
        self._write_links([(rec["notice"], path, rec.get("_sheet"))])

    def update_all_links(self):
        if not self.tracker_path or not self.folder:
            messagebox.showinfo(APP_TITLE, "Load a tracker and a PDF folder first.")
            return
        found = {}
        for root in self._search_roots():
            for p in list_pdfs_recursive(root):
                found.setdefault(os.path.basename(p).lower(), p)
        pairs = [(r["notice"], found[r["filename"].lower()], r.get("_sheet")) for r in self.records
                 if r.get("filename") and r["filename"].lower() in found]
        if not pairs:
            messagebox.showinfo(APP_TITLE, "No named files found to link.")
            return
        if messagebox.askyesno(APP_TITLE, f"Write links for {len(pairs)} notices into the tracker's Link column?"):
            self._write_links(pairs)

    # ------------------------------------------------------------ deadlines
    def _show_deadline(self, lbl, d):
        if not d or not self.cfg["deadlines"]:
            lbl.config(text="", bg=self.cget("bg"))
            return
        days = (d - datetime.date.today()).days
        warn = int(self.cfg["deadline_days"])
        if days < 0:
            lbl.config(text=f"⏰ Respond by {d:%m/%d/%Y} - PAST DUE by {-days} days", bg=RED_LT, fg=RED)
        elif days <= warn:
            lbl.config(text=f"⏰ Respond by {d:%m/%d/%Y} - {days} days left", bg=AMBER, fg="#7F6000")
        else:
            lbl.config(text=f"Respond by {d:%m/%d/%Y} - {days} days left", bg=self.cget("bg"), fg=OK_GREEN)

    # ------------------------------------------------------------ intake
    def run_extraction(self, quiet=False):
        if not self.cfg["intake"]:
            return
        if not self.doc:
            if not quiet:
                messagebox.showinfo(APP_TITLE, "Open a PDF first.")
            return
        flds, ev = extract_fields(self.pdf_text, list(self.ref["entities"]))
        ent, how, conf, is_new = resolve_entity(self.pdf_text, self.current, self.ref.get("entities", {}), self.records,
                                               flds.get("entity", ""))
        if ent:
            flds["entity"], ev["entity"] = ent, (f"{how} ({conf}%)" if not is_new else f"{how} - check / add to Control Sheet")
        if not self.cfg["deadlines"]:
            flds.pop("respond_by", None)
        self.clear_intake()
        zd = self.zip_dates.get((self.current or "").lower())
        if zd:
            flds["zipdate"], ev["zipdate"] = zd, "From the imported zip / Set Zip Date"
        self._filling = True
        for k, v in flds.items():
            if k not in self.iv:
                continue
            if isinstance(v, datetime.date):
                v = v.strftime("%m/%d/%Y")
            elif isinstance(v, float):
                v = f"{v:,.2f}"
            self.iv[k].set(v)
        self._filling = False
        for k, w in self.iw.items():
            hit = k in ev and ev[k] != "Default"
            if isinstance(w, tk.Entry) and not isinstance(w, ttk.Entry):
                w.configure(bg=GREEN_LT if hit else "white")
            w.unbind("<Enter>")
            w.unbind("<Leave>")
            if k in ev:
                w.bind("<Enter>", lambda e, t=ev[k]: self._tip_show(e, t))
                w.bind("<Leave>", lambda e: self._tip_hide())
        self._intake_changed()
        if self.cfg.get("auto_number", True):
            self.assign_next_notice(quiet=True)
        found = sum(1 for k in ev if k in self.iv and ev[k] != "Default")
        if not quiet:
            self.sfx.play("sparkle" if found else "buzz")
            self.set_status(f"Read {found} fields from the PDF - please review." if self.pdf_text.strip()
                            else "No text in this PDF (scanned). Turn on OCR in Settings or type the fields.")

    def _tip_show(self, e, text):
        self._tip_hide()
        self.tip = tk.Toplevel(self)
        self.tip.wm_overrideredirect(True)
        self.tip.geometry(f"+{e.x_root + 12}+{e.y_root + 12}")
        tk.Label(self.tip, text=(text if "\n" in text else f"Found: {text[:160]}"), bg="#FFFFE0", relief="solid", bd=1,
                 font=(UI_FONT, 9), wraplength=420, justify="left").pack()

    def _tip_hide(self):
        if self.tip:
            self.tip.destroy()
            self.tip = None

    def next_notice(self):
        """Highest numeric Notice # across every tracker tab + 1 (also counts numbers sent this session)."""
        nums = [int(r["notice"]) for r in self.records if str(r.get("notice", "")).isdigit()]
        return str(max(nums + [0]) + 1)

    def assign_next_notice(self, quiet=False):
        n = self.next_notice()
        self._filling = True
        self.iv["notice"].set(n)
        self._filling = False
        self._auto_notice = n
        w = self.iw["notice"]
        if isinstance(w, tk.Entry) and not isinstance(w, ttk.Entry):
            w.configure(bg=AMBER)
        w.unbind("<Enter>")
        w.bind("<Enter>", lambda e: self._tip_show(e, "Next available number (highest Notice # on all tabs + 1). Re-checked against Excel when you send."))
        w.bind("<Leave>", lambda e: self._tip_hide())
        self._intake_changed()
        if not quiet:
            self.sfx.play("click")
            self.set_status(f"Assigned next Notice # {n}.")

    def suggest_tab(self, entity, asset=None):
        sheets = self.ref.get("sheets", [])
        asset = asset or self.ref.get("entities", {}).get(str(entity).strip(), {}).get("asset", "")
        tab = ASSET_TABS.get(asset)
        if tab in sheets:
            return tab
        if UNASSIGNED_TAB in sheets:
            return UNASSIGNED_TAB
        return SHEET_NAME if SHEET_NAME in sheets else (sheets[0] if sheets else "")

    def clear_intake(self):
        self._tab_manual = False
        self._auto_notice = None
        self._ent_filled = None
        self._asset_guess = ""
        if hasattr(self, "intake_flag"):
            self.intake_flag.set(False)
        self._filling = True
        for k, v in self.iv.items():
            v.set("Open" if k == "status" else (self.cfg.get("last_assigned", "") if k == "assigned" else ""))
        for w in self.iw.values():
            if isinstance(w, tk.Entry) and not isinstance(w, ttk.Entry):
                w.configure(bg="white")
        self._filling = False
        self._intake_changed()

    def _intake_values(self):
        return {k: v.get().strip() for k, v in self.iv.items()}

    def _intake_changed(self):
        if self._filling or not hasattr(self, "intake_name"):
            return
        v = self._intake_values()
        ents = self.ref.get("entities", {})
        canon = canonical_entity(v["entity"], ents)
        if canon and canon != v["entity"]:
            self._filling = True
            self.iv["entity"].set(canon)
            self._filling = False
            v["entity"] = canon
        info = ents.get(v["entity"]) if v["entity"] else None
        if info and self._ent_filled != v["entity"]:
            self._filling = True
            for k in ENTITY_FIELDS:
                self.iv[k].set(info.get(k, ""))
                v[k] = info.get(k, "")
            self._filling = False
            self._ent_filled = v["entity"]
        elif not info and self._ent_filled and self._ent_filled != v["entity"]:
            self._filling = True
            for k in ENTITY_FIELDS:
                self.iv[k].set("")
                v[k] = ""
            self._filling = False
            self._ent_filled = None
        if v["entity"] and (not v["asset"] or v["asset"] == self._asset_guess):
            g = guess_asset(v["entity"], v.get("tab", "")) if not (info and info.get("asset")) else ""
            if g and g != v["asset"]:
                self._filling = True
                self.iv["asset"].set(g)
                self._filling = False
                v["asset"] = g
            self._asset_guess = g
        if v["entity"]:
            if info:
                diff = [lbl for k, lbl in (("cap", "CAP ID"), ("fein", "FEIN"), ("asset", "Asset Class"), ("rtype", "Return Type"))
                        if v[k] and v[k] != (info.get(k) or "")]
                if diff:
                    self.intake_entity_info.config(text=f"✎ On the Control Sheet - you changed {', '.join(diff)}; you'll be asked to update the Control Sheet on send.", fg="#7F6000")
                else:
                    self.intake_entity_info.config(text="✔ On the Control Sheet - CAP ID, FEIN and asset class filled in.", fg=OK_GREEN)
            else:
                miss = [lbl for k, lbl in (("cap", "CAP ID"), ("fein", "FEIN"), ("asset", "Asset Class")) if not v[k]]
                self.intake_entity_info.config(
                    text="➕ New entity - it will be added to the Control Sheet on send."
                         + (" Asset class guessed from the name - check it." if v["asset"] and v["asset"] == self._asset_guess else "")
                         + (f" Still missing: {', '.join(miss)}." if miss else ""),
                    fg=RED if miss else OK_GREEN)
        else:
            self.intake_entity_info.config(text="")
        if not getattr(self, "_tab_manual", False):
            sug = self.suggest_tab(v["entity"], v["asset"])
            if sug and sug != v["tab"]:
                self._filling = True
                self.iv["tab"].set(sug)
                self._filling = False
                v["tab"] = sug
        tot = net_total(v)
        self._filling = True
        self.iv["total_calc"].set(money(tot))
        self._filling = False
        thr = to_float(self.cfg["escalate_threshold"])
        flag = "   ⚠ above escalation threshold" if tot > thr else ""
        self.intake_total.config(text=f"Total Due: {money(tot)}{flag}", foreground=RED if flag else "black")
        self._show_deadline(self.intake_deadline, parse_date(v["respond_by"]) if v["respond_by"] else None)
        tmp_ref = dict(self.ref)
        tmp_ref["entities"] = dict(ents)
        if v["entity"]:
            tmp_ref["entities"][v["entity"]] = {**(ents.get(v["entity"]) or {}), "cap": v["cap"], "asset": v["asset"]}
        name = tracker_style_name(v["notice"], v["juris"], v["entity"], tmp_ref)
        self.intake_name.config(text=f"File name: {name or '– (needs Notice #, Jurisdiction, Entity)'}")

    def _intake_row(self):
        v = self._intake_values()
        out = {}
        for k, h in INTAKE_TO_HEADER.items():
            val = v.get(k, "")
            if k in DATE_FIELDS:
                val = parse_date(val) if val else ""
            elif k in MONEY_FIELDS:
                val = to_float(val) if val else 0.0          # blank amount -> 0
            out[h] = val
        out["Date Logged"] = datetime.date.today()
        out["Logged By"] = self._initials(ask=True)
        if getattr(self, "intake_flag", None) is not None and self.intake_flag.get():
            out["Flag"] = "Important"
        if v.get("review"):
            out["Review Notes"] = f"{datetime.date.today():%m/%d/%Y} {out['Logged By']}: {v['review']}".replace("  ", " ")
        rb = parse_date(v["respond_by"]) if v["respond_by"] else None
        if rb:
            out["Response Due"] = rb
        return out

    def send_intake(self, then_rename=False):
        v = self._intake_values()
        missing = [lbl for k, lbl in [("notice", "Notice #"), ("entity", "Client / Entity"), ("juris", "Jurisdiction")] if not v[k]]
        if missing:
            self.sfx.play("buzz")
            messagebox.showwarning(APP_TITLE, "Please fill in: " + ", ".join(missing))
            return
        dup = [r for r in self.records if r.get("notice") == v["notice"]]
        if dup:
            where = ", ".join(sorted({r.get("_sheet", "") for r in dup}))
            if not messagebox.askyesno(APP_TITLE, f"Notice # {v['notice']} is already in the tracker ({where}). Add another row anyway?"):
                return
        if getattr(self, "_auto_notice", None) and v["notice"] == self._auto_notice:
            try:
                live = self.office.max_notice(self.tracker_path, self.ref.get("sheets", []))
                if live >= int(v["notice"]):
                    new_n = str(live + 1)
                    messagebox.showinfo(APP_TITLE, f"Notice # {v['notice']} was taken in Excel since the tracker was loaded.\n"
                                                   f"Using the next free number: {new_n}.")
                    self._filling = True
                    self.iv["notice"].set(new_n)
                    self._filling = False
                    v["notice"] = self._auto_notice = new_n
            except Exception:
                pass
        sheet = v["tab"] or self.suggest_tab(v["entity"])
        if sheet not in self.ref.get("sheets", []):
            self.sfx.play("buzz")
            messagebox.showwarning(APP_TITLE, f"'{sheet}' is not a tracker tab. Pick one in 'Send to Tab'.")
            return
        ents = self.ref.setdefault("entities", {})
        known = ents.get(v["entity"])
        ent_info = None
        if not known:
            miss = [lbl for k, lbl in (("cap", "CAP ID"), ("fein", "FEIN"), ("asset", "Asset Class")) if not v[k]]
            msg = f"'{v['entity']}' is new - add it to the Control Sheet with the CAP ID / FEIN / asset class you entered?"
            if miss:
                msg += f"\n\nStill blank: {', '.join(miss)} (you can fill these later in 🏢 Entities)."
            ans = messagebox.askyesnocancel(APP_TITLE, msg + "\n\nYes = add and send   No = send without adding   Cancel = go back")
            if ans is None:
                return
            if ans:
                ent_info = {"name": v["entity"], "cap": v["cap"], "fein": v["fein"], "asset": v["asset"], "rtype": v["rtype"],
                            "notes": f"Added {datetime.date.today():%m/%d/%Y} via app intake"}
        else:
            changed = {k: v[k] for k in ENTITY_FIELDS if v[k] and v[k] != (known.get(k) or "")}
            if changed:
                lines = "\n".join(f"  {k.upper()}: {known.get(k) or '(blank)'} → {val}" for k, val in changed.items())
                if messagebox.askyesno(APP_TITLE, f"Update the Control Sheet for '{v['entity']}'? This changes every notice for this entity.\n\n{lines}"):
                    ent_info = {**{k: known.get(k, "") for k, _ in CONTROL_COLS}, **changed, "name": v["entity"]}
        if ent_info:
            if re.fullmatch(r"\d{9}", ent_info.get("fein") or ""):
                ent_info["fein"] = ent_info["fein"][:2] + "-" + ent_info["fein"][2:]
            if ent_info.get("cap"):
                clash = [e for e, x in ents.items() if x.get("cap") == ent_info["cap"] and e != v["entity"]]
                if clash and not messagebox.askyesno(APP_TITLE, f"CAP ID {ent_info['cap']} is already used by:\n{clash[0]}\n\nUse it anyway?"):
                    return
            try:
                erow = self.office.save_entity(self.tracker_path, v["entity"] if known else "", ent_info)
            except Exception as ex:
                self.sfx.play("buzz")
                messagebox.showerror(APP_TITLE, f"Could not save the entity to the Control Sheet:\n{ex}")
                return
            ent_info["_row"] = erow
            ents[v["entity"]] = ent_info
            set_combo_values(self.iw["entity"], sorted(ents))
            set_combo_values(self.ew["entity"], sorted(ents))
        try:
            row, fname, _ = self.office.append_row(self.tracker_path, self._intake_row(), sheet)
        except Exception as ex:
            self.sfx.play("buzz")
            messagebox.showerror(APP_TITLE, f"Could not write to the tracker in Excel:\n{ex}\n\n"
                                            "Use the paste-safe Copy buttons instead.")
            return
        self.cfg["last_assigned"] = v["assigned"]
        fname = fname or tracker_style_name(v["notice"], v["juris"], v["entity"], self.ref)
        info = self.ref["entities"].get(v["entity"], {})
        rec = {"notice": v["notice"], "status": v["status"], "entity": v["entity"], "juris": v["juris"],
               "cap": info.get("cap", ""), "type": v["type"], "letter": v["letter"], "acct": v["acct"],
               "total": str(net_total(v)), "filename": fname, "_row": row, "_sheet": sheet,
               "logged": f"{datetime.date.today():%m/%d/%Y}", "loggedby": self.cfg.get("initials", ""),
               "respond": v["respond_by"]}
        try:
            for h, val in self.office.read_values(self.tracker_path, sheet, row, list(COLS)).items():
                rec[COLS[h]] = val
        except Exception:
            pass
        self.records.append(rec)
        self.sfx.play("powerup")
        self.refresh_matches()
        self.select_record(len(self.records) - 1)
        self.nb.select(self.tab_rename)
        self.set_status(f"Added notice {v['notice']} to '{sheet}' row {row}. Save the workbook in Excel when you're done.")
        if then_rename and self.current:
            self.rename_current()

    def copy_intake_block(self, start):
        """Paste-safe: A–E and H–Q are contiguous input-only blocks (F, G, R are formulas)."""
        row = self._intake_row()
        fmt = lambda x: x.strftime("%m/%d/%Y") if isinstance(x, datetime.date) else ("" if x == "" else str(x))
        if start == "A":
            cols = ["Notice #", "Status", "Zip File Date", "Client / Entity", "Jurisdiction"]
        else:
            cols = ["Tax Type", "Notice Date", "Tax Year / Period", "Notice Type", "Letter ID / Notice Ref",
                    "State Account Number", "Tax Due (Refund)", "Penalties", "Interest", "Payments/Credits"]
        self.clipboard_clear()
        self.clipboard_append("\t".join(fmt(row.get(c, "")) for c in cols))
        self.set_status(f"Copied {cols[0]} … {cols[-1]}. Click column {start} of the new tracker row and press Ctrl+V.")

    # ------------------------------------------------------------ escalation email
    def draft_escalation(self):
        if not self.cfg["outlook"]:
            messagebox.showinfo(APP_TITLE, "Outlook drafts are turned off in Settings.")
            return
        rec = self.records[self.selected_rec] if self.selected_rec is not None else None
        if not rec:
            messagebox.showinfo(APP_TITLE, "Select a tracker notice first.")
            return
        total = to_float(rec.get("total"))
        thr = to_float(self.cfg["escalate_threshold"])
        if total <= thr and str(rec.get("escalate", "")).upper() != "YES":
            if not messagebox.askyesno(APP_TITLE, f"Total {money(total)} is not above the {money(thr)} threshold and the "
                                                  "notice isn't flagged to escalate. Draft anyway?"):
                return
        rb = self._respond_by()
        att = self.abs_path(self.current) if self.current else (self._find_file(rec["filename"]) if rec.get("filename") else None)
        subj = f"[Notice Escalation] {rec.get('juris')} notice {rec.get('notice')} – {abbreviate_entity(rec.get('entity'))} – {money(total)}"
        rows = [("Notice #", rec.get("notice")), ("Entity", rec.get("entity")), ("Jurisdiction", rec.get("juris")),
                ("Notice Type", rec.get("type")), ("Letter ID / Ref", rec.get("letter")), ("Total Due", money(total)),
                ("Escalation Reason", rec.get("esc_reason") or f"Liability above {money(thr)}"),
                ("Respond By", rb.strftime("%m/%d/%Y") if rb else "See notice")]
        tbl = "".join(f"<tr><td style='padding:3px 10px;background:#E2EFDA;font-weight:bold;border:1px solid #999'>{a}</td>"
                      f"<td style='padding:3px 10px;border:1px solid #999'>{b or '–'}</td></tr>" for a, b in rows)
        html = (f"<div style='font-family:Aptos,Calibri,Arial;font-size:10pt'>Hi team,<br><br>We received the notice below, which meets "
                f"the escalation criteria. A copy is attached for your review.<br><br>"
                f"<table style='border-collapse:collapse'>{tbl}</table><br>"
                f"Proposed next steps: [add]<br><br>Please let us know if you have any questions.<br><br></div>")
        try:
            self.office.outlook_draft(self.cfg["pg_to"], self.cfg["pg_cc"], subj, html, att, self.cfg["draft_mode"])
            self.set_status("Escalation email drafted in Outlook (not sent). Log 'Date PG Notified' in the tracker once sent.")
        except Exception as ex:
            self.sfx.play("buzz")
            messagebox.showerror(APP_TITLE, f"Could not create Outlook draft:\n{ex}")

    # ------------------------------------------------------------ batch auto-rename
    def batch_rename(self, only=None):
        if not self.records or not self.files:
            messagebox.showinfo(APP_TITLE, "Load a tracker and a PDF folder first.")
            return
        if getattr(self, "_batch_running", False):
            return
        pending = [x for x in (only or self.files) if self.status.get(x) == "Pending"]
        if not pending:
            messagebox.showinfo(APP_TITLE, "No pending files to scan.")
            return
        self._match_index()                      # build keys once, on the main thread
        min_score = int(self.cfg["batch_min_score"])
        pages = max(1, int(self.cfg.get("batch_pages", 2)))
        use_ocr = bool(self.cfg.get("batch_ocr", False)) and self.cfg["ocr"]
        keep = self.current
        self.close_doc()
        q, cancel = queue.Queue(), threading.Event()
        paths = [(f, lp(self.abs_path(f))) for f in pending]

        # progress window
        win = tk.Toplevel(self)
        win.title("Batch Rename - scanning")
        win.geometry("520x150")
        win.transient(self)
        win.resizable(False, False)
        lbl = ttk.Label(win, text=f"Scanning {len(paths)} PDF(s) for strong tracker matches…")
        lbl.pack(anchor="w", padx=12, pady=(12, 4))
        pb = ttk.Progressbar(win, maximum=len(paths), length=490)
        pb.pack(padx=12)
        sub = ttk.Label(win, text="", foreground="#808080")
        sub.pack(anchor="w", padx=12, pady=4)
        ttk.Button(win, text="Cancel", command=cancel.set).pack(anchor="e", padx=12, pady=(0, 8))
        win.protocol("WM_DELETE_WINDOW", cancel.set)
        self._batch_running = True

        def worker():
            results = []
            for k, (f, p) in enumerate(paths):
                if cancel.is_set():
                    break
                try:
                    with bg_lock():
                        d = fitz.open(p)
                        text, _ = get_pdf_text(d, pages, use_ocr)
                        d.close()
                    sc = self.score_text(text, os.path.basename(f))
                    results.append((f, sc))
                except Exception:
                    results.append((f, None))
                if k % 3 == 0 or k == len(paths) - 1:
                    q.put(("progress", k + 1, f))
            q.put(("done", results, cancel.is_set()))

        threading.Thread(target=worker, daemon=True).start()

        def poll():
            try:
                while True:
                    msg = q.get_nowait()
                    if msg[0] == "progress":
                        pb["value"] = msg[1]
                        sub.config(text=f"{msg[1]} / {len(paths)}   {os.path.basename(msg[2])[:60]}")
                    else:
                        self._batch_running = False
                        try:
                            win.destroy()
                        except Exception:
                            pass
                        self._batch_finish(msg[1], msg[2], min_score, keep)
                        return
            except queue.Empty:
                pass
            self.after(80, poll)
        self.after(80, poll)

    def _batch_finish(self, results, cancelled, min_score, keep):
        existing = {os.path.basename(x).lower() for x in self.files}
        plan, claimed = [], set()
        for f, sc in results:
            if not sc:
                continue
            best = sorted(sc.items(), key=lambda kv: -kv[1])
            if best[0][1] < min_score or (len(best) > 1 and best[0][1] == best[1][1]):
                continue
            i = best[0][0]
            name = self.records[i].get("filename")
            if not name or i in claimed or name.lower() in existing:
                continue
            claimed.add(i)
            plan.append([True, f, name, i, best[0][1]])
        if keep and keep in self.files:
            self.select_file(keep)
        if cancelled:
            self.set_status(f"Batch scan cancelled after {len(results)} file(s); {len(plan)} match(es) found so far.")
        if not plan:
            self.sfx.play("buzz")
            self.set_status("Batch: no strong, unique matches found.")
            messagebox.showinfo(APP_TITLE, "No files had a strong, unique tracker match.\n"
                                           "Lower the minimum score in Settings > Batch, or rename manually.")
            return
        if not self.cfg["batch_confirm"]:
            self._run_batch(plan)
            return
        win = tk.Toplevel(self)
        win.title("Batch Auto-Rename - review")
        win.geometry("1150x540")
        win.transient(self)
        ttk.Label(win, text=f"{len(plan)} files matched. Click a row to include / exclude it.",
                  style="Header.TLabel").pack(anchor="w", padx=8, pady=6)
        tv = ttk.Treeview(win, columns=("use", "old", "new", "score"), show="headings")
        for c, t, w in [("use", "Use", 50), ("old", "Current Name", 380), ("new", "New Name", 600), ("score", "Score", 60)]:
            tv.heading(c, text=t)
            tv.column(c, width=w, anchor="center" if c in ("use", "score") else "w")
        for k, pl in enumerate(plan):
            tv.insert("", "end", iid=str(k), values=("☑", pl[1], pl[2], pl[4]))
        tv.pack(fill="both", expand=True, padx=8)

        def toggle(e):
            iid = tv.identify_row(e.y)
            if iid:
                pl = plan[int(iid)]
                pl[0] = not pl[0]
                tv.set(iid, "use", "☑" if pl[0] else "☐")
        tv.bind("<Button-1>", toggle)
        bf = ttk.Frame(win)
        bf.pack(fill="x", padx=8, pady=8)
        ttk.Button(bf, text="⚡ Rename Selected", style="Accent.TButton",
                   command=lambda: (win.destroy(), self._run_batch([x for x in plan if x[0]]))).pack(side="left")
        ttk.Button(bf, text="Cancel", command=win.destroy).pack(side="left", padx=6)

    def _run_batch(self, plan):
        if not plan:
            return
        self.close_doc()
        batch, links, errs = [], [], []
        for _, f, new, i, _ in plan:
            new = tidy_name(new)
            rec = self.records[i]
            src = self.abs_path(f)
            try:
                dst = self._move(src, self.dest_dir_for(rec, f), new)
            except Exception as ex:
                errs.append(f"{f}: {ex}")
                continue
            self._log(src, dst, rec, action="BATCH")
            batch.append((src, dst))
            links.append((rec["notice"], dst, rec.get("_sheet")))
            self._after_rename(f, dst)
        if batch:
            self.undo_stack.append(batch)
            self._celebrate(f"batch of {len(batch)} files (Ctrl+Z undoes the whole batch)", n=len(batch))
            if self.cfg["fill_link"]:
                self._write_links(links, quiet=True)
        if errs:
            self.sfx.play("buzz")
            messagebox.showwarning(APP_TITLE, f"{len(errs)} file(s) could not be renamed:\n\n" + "\n".join(errs[:15]))
        self._advance()

    # ------------------------------------------------------------ dashboard tab
    def _build_dash_tab(self, p):
        top = ttk.Frame(p)
        top.pack(fill="x")
        ttk.Label(top, text="Dashboard", style="Header.TLabel").pack(side="left")
        ttk.Label(top, text="Click a card or bar to filter the notice list · double-click to jump to it",
                  foreground="#808080").pack(side="left", padx=10)
        ttk.Button(top, text="⟳", width=3, command=lambda: self._dash_redraw()).pack(side="right")
        wrap = ttk.Frame(p)
        wrap.pack(fill="both", expand=True, pady=(4, 0))
        self.dash_canvas = tk.Canvas(wrap, bg="white", highlightthickness=0)
        sb = ttk.Scrollbar(wrap, orient="vertical", command=self.dash_canvas.yview)
        self.dash_canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.dash_canvas.pack(fill="both", expand=True)
        self.dash_canvas.bind("<Configure>", lambda e: self._dash_redraw())
        self.dash_canvas.bind("<MouseWheel>", lambda e: self.dash_canvas.yview_scroll(int(-e.delta / 40), "units"))
        self.dash_canvas.bind("<Leave>", lambda e: self._tip_hide())

    @staticmethod
    def _age_bucket(r, today):
        d = parse_date(r.get("noticedate"))
        if not d:
            return "No date"
        a = (today - d).days
        for lim, lab in ((30, "0–30"), (60, "31–60"), (90, "61–90"), (180, "91–180")):
            if a <= lim:
                return lab
        return "181+"

    def set_dash_filter(self, flt, jump=False):
        """flt: (label, predicate, include_closed) or None."""
        self.dash_filter = flt
        if flt:
            self.dash_filter_btn.config(text=f" 📊 {flt[0]} ✖ ")
            self.dash_filter_btn.pack(side="left", padx=(6, 0))
            self.sfx.play("click")
        else:
            self.dash_filter_btn.pack_forget()
        self.refresh_matches()
        n = len(self.match_tree.get_children())
        self.set_status(f"Notice list filtered: {flt[0]} ({n} shown)." if flt else "Dashboard filter cleared.")
        if jump and flt:
            self.nb.select(self.tab_rename)

    def _dash_redraw(self):
        if not hasattr(self, "dash_canvas") or not self.dash_canvas.winfo_ismapped():
            return
        cv = self.dash_canvas
        cv.delete("all")
        W = max(420, cv.winfo_width() - 4)
        today = datetime.date.today()
        warn = int(self.cfg.get("deadline_days", 14))
        thr = to_float(self.cfg.get("escalate_threshold", 10000))
        recs = self.records
        openr = [r for r in recs if str(r.get("status", "")).lower() != "closed"]
        is_open = lambda r: str(r.get("status", "")).lower() != "closed"
        rb = rec_due
        past = [r for r in openr if rb(r) and rb(r) < today]
        soon = [r for r in openr if rb(r) and 0 <= (rb(r) - today).days <= warn]
        flagged = [r for r in openr if r.get("flag")]
        esc = [r for r in openr if str(r.get("escalate", "")).upper() == "YES"]
        esc_nn = [r for r in esc if not r.get("pgdate")]
        dollars = sum(max(0.0, to_float(r.get("total"))) for r in openr)
        refunds = -sum(min(0.0, to_float(r.get("total"))) for r in openr)

        def bind(tag, label, pred, incl_closed=False):
            cv.tag_bind(tag, "<Button-1>", lambda e: self.set_dash_filter((label, pred, incl_closed)))
            cv.tag_bind(tag, "<Double-1>", lambda e: self.set_dash_filter((label, pred, incl_closed), jump=True))
            cv.tag_bind(tag, "<Enter>", lambda e: cv.configure(cursor="hand2"))
            cv.tag_bind(tag, "<Leave>", lambda e: cv.configure(cursor=""))

        y = 6
        # ---- KPI cards
        cards = [
            ("Open notices", f"{len(openr):,}", f"of {len(recs):,} total", "#1F6E43", "Open notices", is_open),
            ("$ due (open)", money(dollars).replace(".00", "") if dollars < 1e6 else f"${dollars / 1e6:,.2f}M",
             f"refunds/credits {money(refunds)}", "#1F6E43", "Open with $ due", lambda r: is_open(r) and to_float(r.get("total")) > 0),
            ("Past due", f"{len(past)}", "respond-by date passed", RED if past else "#808080", "Past due",
             lambda r: is_open(r) and bool(rb(r)) and rb(r) < today),
            (f"Due ≤ {warn} days", f"{len(soon)}", "respond-by coming up", "#B8860B" if soon else "#808080", f"Due within {warn} days",
             lambda r: is_open(r) and bool(rb(r)) and 0 <= (rb(r) - today).days <= warn),
            ("⚑ Flagged", f"{len(flagged)}", "marked Important", "#C55A11" if flagged else "#808080", "Flagged Important",
             lambda r: is_open(r) and bool(r.get("flag"))),
            ("Escalations", f"{len(esc)}", f"{len(esc_nn)} not yet sent to PG", RED if esc_nn else "#808080", "Escalate to PG",
             lambda r: is_open(r) and str(r.get("escalate", "")).upper() == "YES"),
            (f"Over {money(thr).replace('.00', '')}", f"{sum(1 for r in openr if to_float(r.get('total')) > thr)}", "open high-dollar notices",
             "#9C0006", f"Over {money(thr)}", lambda r: is_open(r) and to_float(r.get("total")) > thr),
            ("Closed", f"{len(recs) - len(openr):,}", "resolved notices", "#548235", "Closed notices",
             lambda r: not is_open(r)),
        ]
        per = 4
        cw = (W - 10 * (per + 1)) / per
        ch = 62
        for i, (title, big, sub, color, flabel, pred) in enumerate(cards):
            r_, c_ = divmod(i, per)
            x = 10 + c_ * (cw + 10)
            yy = y + r_ * (ch + 8)
            tag = f"card{i}"
            cv.create_rectangle(x, yy, x + cw, yy + ch, fill="#FAFAFA", outline="#D9D9D9", tags=(tag,))
            cv.create_rectangle(x, yy, x + 5, yy + ch, fill=color, outline=color, tags=(tag,))
            cv.create_text(x + 14, yy + 12, text=title, anchor="w", font=(UI_FONT, 9), fill="#595959", tags=(tag,))
            cv.create_text(x + 14, yy + 33, text=big, anchor="w", font=(UI_FONT, 16, "bold"), fill=color, tags=(tag,))
            cv.create_text(x + 14, yy + 52, text=sub, anchor="w", font=(UI_FONT, 8), fill="#808080", tags=(tag,))
            bind(tag, flabel, pred, incl_closed=(title == "Closed"))
        y += 2 * (ch + 8) + 10

        # ---- bar chart helper
        def bars(x, y, w, title, items, color, money_fmt=False, incl_closed=False, row_h=20):
            cv.create_text(x, y, text=title, anchor="w", font=(UI_FONT, 10, "bold"), fill="#1F6E43")
            y += 16
            vmax = max([v for _, v, _ in items] + [0]) or 1
            lab_w = min(130, w * 0.36)
            for k, (lab, v, pred) in enumerate(items):
                yy = y + k * row_h
                tag = f"b_{title}_{k}"
                cv.create_text(x + lab_w - 6, yy + row_h / 2, text=lab, anchor="e", font=(UI_FONT, 9), fill="#333333", tags=(tag,))
                bw = max(1, (w - lab_w - 70) * (v / vmax)) if v else 0
                cv.create_rectangle(x + lab_w, yy + 3, x + lab_w + w - lab_w - 70, yy + row_h - 3, fill="#F2F2F2", outline="", tags=(tag,))
                if bw:
                    cv.create_rectangle(x + lab_w, yy + 3, x + lab_w + bw, yy + row_h - 3, fill=color(lab) if callable(color) else color,
                                        outline="", tags=(tag,))
                txt = (f"${v / 1000:,.0f}k" if v >= 1000 else f"${v:,.0f}") if money_fmt else f"{v:,.0f}"
                cv.create_text(x + lab_w + bw + 4, yy + row_h / 2, text=txt, anchor="w", font=(UI_FONT, 8), fill="#595959", tags=(tag,))
                if pred is not None:
                    bind(tag, f"{title}: {lab}", pred, incl_closed)
            return y + len(items) * row_h + 14

        half = (W - 30) / 2
        lx, rx = 10, 20 + half
        # status (all notices)
        status_cols = {"Open": "#FFD966", "Open - Client": "#F4B183", "Open - State": "#B4A7D6", "In Progress": "#9DC3E6",
                       "Response Sent": "#A9D18E", "Awaiting State": "#BFBFBF", "Closed": "#548235"}
        st_items = [(s_, sum(1 for r in recs if r.get("status") == s_), (lambda r, s_=s_: r.get("status") == s_)) for s_ in STATUSES]
        y1 = bars(lx, y, half, "Notices by Status", st_items, lambda lab: status_cols.get(lab, "#9DC3E6"), incl_closed=True)
        # aging (open)
        buckets = ["0–30", "31–60", "61–90", "91–180", "181+", "No date"]
        ag_cols = {"0–30": "#A9D18E", "31–60": "#FFD966", "61–90": "#F4B183", "91–180": "#E06666", "181+": "#990000", "No date": "#BFBFBF"}
        ag_items = [(b, sum(1 for r in openr if self._age_bucket(r, today) == b),
                     (lambda r, b=b: is_open(r) and self._age_bucket(r, today) == b)) for b in buckets]
        y2 = bars(rx, y, half, "Open Notices by Age (days since notice date)", ag_items, lambda lab: ag_cols[lab])
        y = max(y1, y2)
        # tab $ and notice type
        tabs = self.ref.get("sheets", [])
        tb_items = [(t, sum(max(0.0, to_float(r.get("total"))) for r in openr if r.get("_sheet") == t),
                     (lambda r, t=t: is_open(r) and r.get("_sheet") == t)) for t in tabs]
        y1 = bars(lx, y, half, "Open $ Due by Tracker Tab", tb_items, "#44B3E1", money_fmt=True)
        types = NOTICE_TYPES + ["(none)"]
        ty_items = [(t, sum(1 for r in openr if (r.get("type") or "(none)") == t),
                     (lambda r, t=t: is_open(r) and (r.get("type") or "(none)") == t)) for t in types]
        ty_items = [x for x in ty_items if x[1]] or ty_items[:1]
        y2 = bars(rx, y, half, "Open Notices by Type", ty_items, "#B5E6A2")
        y = max(y1, y2)
        # top entities $
        ent = {}
        for r in openr:
            e = r.get("entity") or "(blank)"
            ent[e] = ent.get(e, 0.0) + max(0.0, to_float(r.get("total")))
        top_e = sorted(ent.items(), key=lambda kv: -kv[1])[:6]
        en_items = [((e[:28] + "…") if len(e) > 29 else e, v, (lambda r, e=e: is_open(r) and (r.get("entity") or "(blank)") == e))
                    for e, v in top_e]
        ac = {}
        for r in openr:
            a = r.get("assetclass") or "(not set)"
            ac[a] = ac.get(a, 0.0) + max(0.0, to_float(r.get("total")))
        ac_items = [(a, v, (lambda r, a=a: is_open(r) and (r.get("assetclass") or "(not set)") == a))
                    for a, v in sorted(ac.items(), key=lambda kv: -kv[1])]
        y1 = bars(lx, y, half, "Open $ Due by Asset Class", ac_items, "#1F6E43", money_fmt=True)
        y2 = bars(rx, y, half, "Top Entities by Open $", en_items, "#F4B183", money_fmt=True)
        y = max(y1, y2)
        rx_save, rx = rx, lx          # deadlines list goes full width under the charts
        y1 = y
        # upcoming deadlines list
        up = sorted([r for r in openr if rb(r) and (rb(r) - today).days <= 30], key=lambda r: rb(r))[:8]
        cv.create_text(rx, y, text="Upcoming Deadlines (next 30 days)", anchor="w", font=(UI_FONT, 10, "bold"), fill="#1F6E43")
        yy = y + 16
        if not up:
            cv.create_text(rx, yy + 10, text="Nothing due in the next 30 days (Response Due).", anchor="w",
                           font=(UI_FONT, 9), fill="#808080")
            yy += 24
        for k, r in enumerate(up):
            d = rb(r)
            days = (d - today).days
            col = RED if days < 0 else ("#B8860B" if days <= warn else "#333333")
            tag = f"dl{k}"
            txt = f"{d:%m/%d}  {('%dd late' % -days) if days < 0 else ('%dd' % days):>7}   #{r.get('notice')}  {r.get('juris', '')[:14]}  ·  {str(r.get('entity', ''))[:24]}"
            cv.create_text(rx, yy + 9, text=txt, anchor="w", font=(UI_FONT, 9), fill=col, tags=(tag,))
            idx = self.records.index(r)
            cv.tag_bind(tag, "<Button-1>", lambda e, i=idx: (self.select_record(i), self.load_edit(i)))
            cv.tag_bind(tag, "<Enter>", lambda e: cv.configure(cursor="hand2"))
            cv.tag_bind(tag, "<Leave>", lambda e: cv.configure(cursor=""))
            yy += 19
        y = max(y1, yy + 14)
        cv.create_text(10, y, text=f"As of {today:%m/%d/%Y} · {len(recs)} notices on {len(tabs)} tabs · deadlines from the Response Due column",
                       anchor="w", font=(UI_FONT, 8), fill="#A0A0A0")
        cv.configure(scrollregion=(0, 0, W, y + 20))

    # ------------------------------------------------------------ map tab
    def _build_map_tab(self, p):
        top = ttk.Frame(p)
        top.pack(fill="x")
        ttk.Label(top, text="Notices by Jurisdiction", style="Header.TLabel").pack(side="left")
        self.map_metric = tk.StringVar(value=self.cfg.get("map_metric", "count"))
        for val, txt in [("dollars", "$ due (open)"), ("count", "Open notices")]:
            ttk.Radiobutton(top, text=txt, value=val, variable=self.map_metric,
                            command=lambda: (self.cfg.__setitem__("map_metric", self.map_metric.get()), self._map_redraw())).pack(side="right", padx=4)
        ttk.Label(top, text="Shade by:").pack(side="right")
        self.map_canvas = tk.Canvas(p, bg="white", highlightthickness=0, height=430)
        self.map_canvas.pack(fill="both", expand=True, pady=(6, 0))
        self.map_canvas.bind("<Configure>", lambda e: self._map_redraw())
        self.map_canvas.bind("<Leave>", lambda e: self._tip_hide())
        self.map_info = tk.Label(p, text="", font=(UI_FONT, 10), anchor="w", justify="left", wraplength=620, bg="#F7F7F7",
                                 padx=8, pady=6)
        self.map_info.pack(fill="x", pady=(4, 0))
        ttk.Label(p, text="Click a state to filter the notice list (click again to clear). Double-click to filter and jump to the Rename tab.",
                  foreground="#808080", wraplength=620).pack(anchor="w", pady=(4, 0))

    def _map_stats(self):
        today = datetime.date.today()
        warn = int(self.cfg.get("deadline_days", 14))
        st = {}
        for r in self.records:
            code = juris_code(r.get("juris"))
            if not code:
                continue
            d = st.setdefault(code, {"open": 0, "closed": 0, "dollars": 0.0, "soon": 0, "flag": 0})
            if str(r.get("status", "")).lower() == "closed":
                d["closed"] += 1
                continue
            d["open"] += 1
            d["dollars"] += max(0.0, to_float(r.get("total")))
            if r.get("flag"):
                d["flag"] += 1
            rb = rec_due(r)
            if rb and (rb - today).days <= warn:
                d["soon"] += 1
        return st

    def _map_redraw(self):
        if not hasattr(self, "map_canvas") or not self.map_canvas.winfo_ismapped():
            return
        cv = self.map_canvas
        cv.delete("all")
        W, H = cv.winfo_width(), cv.winfo_height()
        if W < 50 or H < 50:
            return
        st = self._map_stats()
        metric = self.map_metric.get()
        vals = [(d["dollars"] if metric == "dollars" else d["open"]) for d in st.values()]
        vmax = max(vals + [0])
        cols, rows = 12, 9.4
        legend_h = 34
        size = max(18, min((W - 20) / cols, (H - 20 - legend_h) / rows))
        gap = max(2, size * 0.08)
        x0 = (W - cols * size) / 2
        y0 = 8
        sel_code = juris_code(self.records[self.selected_rec].get("juris")) if self.selected_rec is not None else ""

        def shade(v):
            if not v or vmax <= 0:
                return MAP_SHADES[0]
            idx = 1 + min(4, int((v / vmax) * 5 - 1e-9))
            return MAP_SHADES[idx]

        self._map_boxes = {}
        for code, (c, r) in TILE_LAYOUT.items():
            d = st.get(code, {"open": 0, "closed": 0, "dollars": 0.0, "soon": 0, "flag": 0})
            v = d["dollars"] if metric == "dollars" else d["open"]
            x, y = x0 + c * size, y0 + r * size
            fill = shade(v)
            outline, width = "#BFBFBF", 1
            if code == self.map_filter:
                outline, width = "#1F6E43", 3
            if code == sel_code:
                outline, width = "#FF8C00", 4
            tag = f"t_{code}"
            cv.create_rectangle(x + gap / 2, y + gap / 2, x + size - gap / 2, y + size - gap / 2, fill=fill,
                                outline=outline, width=width, tags=(tag,))
            dark = fill in ("#E06666", "#990000")
            fs = max(7, int(size * 0.24))
            cv.create_text(x + size / 2, y + size * 0.38, text=code, font=(UI_FONT, fs, "bold"),
                           fill="white" if dark else "#333333", tags=(tag,))
            if d["open"] or d["closed"]:
                sub = (f"${v / 1000:,.0f}k" if v >= 1000 else f"${v:,.0f}") if metric == "dollars" else str(d["open"])
                cv.create_text(x + size / 2, y + size * 0.7, text=sub, font=(UI_FONT, max(6, int(size * 0.18))),
                               fill="white" if dark else "#555555", tags=(tag,))
            if d["soon"]:
                cv.create_text(x + size - gap - 2, y + gap + 2, text="⏰", anchor="ne", font=(UI_FONT, max(6, int(size * 0.18))), tags=(tag,))
            if d["flag"]:
                cv.create_text(x + gap + 2, y + gap + 2, text="⚑", anchor="nw", fill="#9C0006", font=(UI_FONT, max(6, int(size * 0.18))), tags=(tag,))
            cv.tag_bind(tag, "<Enter>", lambda e, k=code: self._map_hover(e, k))
            cv.tag_bind(tag, "<Leave>", lambda e: self._tip_hide())
            cv.tag_bind(tag, "<Button-1>", lambda e, k=code: self.set_map_filter("" if self.map_filter == k else k))
            cv.tag_bind(tag, "<Double-1>", lambda e, k=code: (self.set_map_filter(k), self.nb.select(self.tab_rename)))
            cv.tag_bind(tag, "<Enter>", lambda e: cv.configure(cursor="hand2"), add="+")
        # legend
        ly = y0 + rows * size + 6
        lx = x0
        cv.create_text(lx, ly + 8, text="Fewer", anchor="w", font=(UI_FONT, 8), fill="#595959")
        lx += 40
        for i, col in enumerate(MAP_SHADES):
            cv.create_rectangle(lx, ly, lx + 26, ly + 16, fill=col, outline="#BFBFBF")
            if vmax and i:
                lo = vmax * (i - 1) / 5
                lab = (f"${lo / 1000:,.0f}k+" if lo >= 1000 else f"${lo:,.0f}+") if metric == "dollars" else f"{lo:.0f}+"
                cv.create_text(lx + 13, ly + 25, text=lab, font=(UI_FONT, 7), fill="#808080")
            lx += 30
        cv.create_text(lx + 4, ly + 8, text="More", anchor="w", font=(UI_FONT, 8), fill="#595959")
        cv.create_text(W - 10, ly + 8, text="⏰ due ≤ %d days   ⚑ flagged   orange = selected notice" % int(self.cfg.get("deadline_days", 14)),
                       anchor="e", font=(UI_FONT, 8), fill="#595959")
        # info line
        focus = sel_code or self.map_filter
        if focus:
            d = st.get(focus, {"open": 0, "closed": 0, "dollars": 0.0, "soon": 0, "flag": 0})
            self.map_info.config(text=f"{TILE_NAMES.get(focus, focus)} ({focus}):  {d['open']} open  ·  {d['closed']} closed  ·  "
                                      f"{money(d['dollars'])} due on open notices  ·  {d['soon']} due within "
                                      f"{int(self.cfg.get('deadline_days', 14))} days  ·  {d['flag']} flagged")
        else:
            tot_open = sum(d["open"] for d in st.values())
            tot_dol = sum(d["dollars"] for d in st.values())
            top = sorted(st.items(), key=lambda kv: -kv[1]["dollars"])[:3]
            self.map_info.config(text=f"All jurisdictions: {tot_open} open notices · {money(tot_dol)} due.  Largest: " +
                                      ", ".join(f"{k} {money(v['dollars'])}" for k, v in top))

    def _map_hover(self, e, code):
        d = self._map_stats().get(code, {"open": 0, "closed": 0, "dollars": 0.0, "soon": 0, "flag": 0})
        self._tip_show(e, f"{TILE_NAMES.get(code, code)}\nOpen: {d['open']}   Closed: {d['closed']}\n"
                          f"$ due (open): {money(d['dollars'])}\nDue within {int(self.cfg.get('deadline_days', 14))} days: {d['soon']}"
                          + (f"\nFlagged: {d['flag']}" if d["flag"] else ""))

    def set_map_filter(self, code):
        self.map_filter = code or ""
        if self.map_filter:
            self.map_filter_btn.config(text=f" 🗺 {self.map_filter} ✖ ")
            self.map_filter_btn.pack(side="left", padx=(6, 0))
            self.sfx.play("click")
        else:
            self.map_filter_btn.pack_forget()
        self.refresh_matches()
        self.set_status(f"Notice list filtered to {TILE_NAMES.get(code, code)}." if code else "Map filter cleared.")

    # ------------------------------------------------------------ tutorial / guided tour
    def _find_widget(self, text, root=None):
        """First widget whose text contains `text` (buttons, labels, checkboxes, menubuttons)."""
        root = root or self
        for w in root.winfo_children():
            try:
                t = str(w.cget("text"))
                if text in t:
                    return w
            except Exception:
                pass
            hit = self._find_widget(text, w)
            if hit is not None:
                return hit
        return None

    def _tour_steps(self):
        T = lambda txt: (lambda: self._find_widget(txt))
        A = lambda attr: (lambda: getattr(self, attr, None))
        tab = lambda name: (lambda: self.nb.select(getattr(self, name)))
        return [
            ("👋 Welcome to Notice PDF Renamer", None, None,
             "This short tour shows what the app is for and where everything is. It takes about 2 minutes.\n\n"
             "Use Next / Back (or the → ← keys). You can leave any time with Skip and restart from Help > Tutorial."),
            ("Background - why this app exists", None, None,
             "Clients send state and federal tax notices as zip files. Each notice must be logged in the State Notice Tracker "
             "(tabs by asset class: PE & Infra, Real Estate, Private Debt, Other Assets, Unassigned), saved with a standard file "
             "name, and watched for deadlines and escalations.\n\n"
             "Doing that by hand means unzipping, reading each letter, typing the details into Excel and renaming files one by one. "
             "This app does the heavy lifting: it reads the PDFs, matches them to the tracker, fills in the details, names the files "
             "and flags what needs attention. You stay in control - nothing is saved without your click."),
            ("The everyday workflow", None, None,
             "1. Import the client's zips  →  2. Open each PDF  →  3. Match it to a tracker notice (or log it as new)  →  "
             "4. Rename  →  5. Review, edit and flag  →  6. Run the folder and deadline checks.\n\nThe next steps point to each of these."),
            ("1. Pick your folder and tracker", T("📂 PDF Folder"), None,
             "📂 PDF Folder - the folder where your notice PDFs live.\n📊 Tracker - the State Notice Tracker workbook. "
             "⟳ Reload re-reads it after you save changes in Excel. Both are remembered next time."),
            ("Import zips", T("📦 Import Zips"), None,
             "Select zip files, or scan a whole folder (e.g. your DG download folder). The app reads the date from each zip name, "
             "sorts the PDFs into dated subfolders, opens zips inside zips, and remembers each file's Zip File Date for intake.\n\n"
             "Tip: save DG downloads to a short folder like C:\\DG to avoid long-path problems."),
            ("Your files", A("file_tree"), None,
             "Every PDF in the folder (and subfolders). Status shows Pending / Named / Renamed / Skipped; Zip Date shows the imported date.\n\n"
             "Select several with Ctrl/Shift-click or Ctrl+A, then right-click for bulk actions: set Zip File Date, batch-rename, "
             "sync names with the tracker, find & replace, move, merge, open. F2 renames one file."),
            ("Subfolders and folder filter", T("Include subfolders"), None,
             "Shows PDFs in subfolders too (like the dated zip folders). Use the Folder dropdown to focus on one batch."),
            ("PDF preview", A("canvas"), None,
             "The selected notice. Page with ◀ ▶ or PgUp/PgDn, zoom with ＋/－ or Ctrl+mouse wheel, rotate, split into separate PDFs, "
             "or open it in your normal PDF viewer."),
            ("2. Match to the tracker", A("match_tree"), tab("tab_rename"),
             "The app reads the letter and suggests the matching tracker notice (★, highlighted). It uses Letter ID, account number, "
             "entity name and Notice #. ⚑ = flagged Important; red amount = above the escalation threshold. "
             "Search by any detail. Double-click a notice to edit it."),
            ("3. Name and rename", A("final_entry"), tab("tab_rename"),
             "The final name comes from the tracker's File Name column (W) - or build it with the Name Builder, add a quick suffix "
             "(Response, Payment…), or type it. Green tick = ready. Click ✔ Rename or press Ctrl+Enter. Ctrl+Z undoes."),
            ("Escalations and links", T("✉ Draft PG Escalation Email"), tab("tab_rename"),
             "✉ creates an Outlook draft to PG with a summary table and the PDF attached (never sent automatically). "
             "🔗 writes a clickable link to the PDF into the tracker. ✎ Edit Notice opens the edit form."),
            ("New notices - Intake", A("tab_intake"), tab("tab_intake"),
             "For a notice that's not in the tracker yet. The app reads the PDF and fills the fields (green = found in the PDF - hover "
             "to see where), assigns the next Notice #, ties the entity to its CAP ID and asset class, and picks the right tab. "
             "Check every field, then Send to Tracker (or Send + Rename)."),
            ("Review and edit existing notices", A("tab_edit"), tab("tab_edit"),
             "Change amounts, dates, status and other details on a logged notice. Changed fields turn amber. Tick ⚑ Important to flag it, "
             "add a dated review note, then 💾 Save - only the changed cells are written, never formulas."),
            ("🗺 Map", A("map_canvas"), tab("tab_map"),
             "A U.S. tile map of your notices. The selected notice's state lights up with an orange border. States are shaded by "
             "open notices or $ due (switch at the top). Hover a state for Open / Closed / $ due / due in 14 days; click it to "
             "filter the notice list to that state (click again, or the yellow chip on the Rename tab, to clear)."),
            ("📊 Dashboard", A("dash_canvas"), tab("tab_dash"),
             "The full picture at a glance: open notices, $ due, past due and due-soon deadlines, flagged and escalations - then "
             "charts by status, age, tracker tab, notice type and asset class, the top entities and upcoming deadlines. Click any bar or card to "
             "filter the notice list (blue chip on the Rename tab clears it); double-click to jump straight to the list."),
            ("Batch rename", T("⚡ Batch Rename"), tab("tab_rename"),
             "Renames every pending file that has a strong, unique tracker match in one go - you approve the list first."),
            ("4. Checks", T("🔎 Folder Check"), None,
             "🔎 Folder Check: PDFs not in the tracker, tracker notices with no PDF, and duplicates (export to CSV).\n"
             "⏰ Deadlines: scans every PDF for respond-by dates and flags anything due soon or past due."),
            ("Settings", T("⚙ Settings"), None,
             "Turn any feature on or off: sounds, auto-suggest, intake, OCR, deadlines, where renamed files go, tracker links, "
             "Outlook drafts and PG emails, batch rules, and your initials for review notes."),
            ("Help and feedback", T("🔊"), None,
             "🔊 toggles the sound effects. The Help menu has this tutorial, What's New, keyboard shortcuts, the License Agreement, "
             "and Send Feedback - suggestions go straight to the app owner."),
            ("🎉 You're ready!", None, None,
             "Key shortcuts: Ctrl+Enter rename · Ctrl+Z undo · Alt+↓/↑ next/previous file · Ctrl+F search · Ctrl+B batch · "
             "Ctrl+I intake · F2 rename file.\n\nRemember: always review what the app reads from a PDF, and save the tracker in Excel "
             "after sending or editing notices."),
        ]

    def start_tutorial(self, first_run=False):
        self.end_tutorial()
        self.deiconify()
        self.lift()
        self._tour = {"i": 0, "steps": self._tour_steps(), "bars": [], "card": None, "first": first_run}
        self.bind("<Right>", lambda e: self._tour_go(1) if getattr(self, "_tour", None) else None)
        self.bind("<Left>", lambda e: self._tour_go(-1) if getattr(self, "_tour", None) else None)
        self._tour_show()

    def _tour_go(self, d):
        t = getattr(self, "_tour", None)
        if not t:
            return
        n = t["i"] + d
        if n >= len(t["steps"]):
            self.end_tutorial(done=True)
            return
        t["i"] = max(0, n)
        self.sfx.play("click")
        self._tour_show()

    def _tour_clear(self):
        t = getattr(self, "_tour", None)
        if not t:
            return
        for b in t["bars"]:
            try:
                b.destroy()
            except Exception:
                pass
        t["bars"] = []
        if t["card"] is not None:
            try:
                t["card"].destroy()
            except Exception:
                pass
            t["card"] = None

    def end_tutorial(self, done=False):
        if getattr(self, "_tour", None):
            self._tour_clear()
            self._tour = None
            self.unbind("<Right>")
            self.unbind("<Left>")
            self.cfg["tutorial_done"] = True
            save_config(self.cfg)
            if done:
                self.sfx.play("fanfare")
                self.set_status("Tutorial complete - restart it any time from Help > Tutorial.")

    def _tour_show(self):
        t = self._tour
        self._tour_clear()
        title, getw, prep, body = t["steps"][t["i"]]
        if prep:
            try:
                prep()
            except Exception:
                pass
        self.update_idletasks()
        target = None
        if getw:
            try:
                target = getw()
                if target is not None and not target.winfo_ismapped():
                    target = None
            except Exception:
                target = None
        # highlight frame (4 bars)
        if target is not None:
            x, y = target.winfo_rootx(), target.winfo_rooty()
            w, h = target.winfo_width(), target.winfo_height()
            pad, th = 4, 4
            for bx, by, bw, bh in [(x - pad, y - pad, w + 2 * pad, th), (x - pad, y + h + pad - th, w + 2 * pad, th),
                                   (x - pad, y - pad, th, h + 2 * pad), (x + w + pad - th, y - pad, th, h + 2 * pad)]:
                b = tk.Toplevel(self)
                b.overrideredirect(True)
                b.configure(bg="#FF8C00")
                b.geometry(f"{max(bw, 1)}x{max(bh, 1)}+{bx}+{by}")
                try:
                    b.attributes("-topmost", True)
                except Exception:
                    pass
                t["bars"].append(b)
        # callout card
        card = tk.Toplevel(self)
        card.overrideredirect(True)
        card.configure(bg="#1F6E43")
        try:
            card.attributes("-topmost", True)
        except Exception:
            pass
        inner = tk.Frame(card, bg="white", padx=14, pady=12)
        inner.pack(padx=3, pady=3)
        tk.Label(inner, text=f"Step {t['i'] + 1} of {len(t['steps'])}", bg="white", fg="#808080",
                 font=(UI_FONT, 9)).pack(anchor="w")
        tk.Label(inner, text=title, bg="white", fg="#1F6E43", font=(UI_FONT, 13, "bold"),
                 wraplength=420, justify="left").pack(anchor="w", pady=(2, 6))
        tk.Label(inner, text=body, bg="white", fg="#222222", font=(UI_FONT, 10), wraplength=420,
                 justify="left").pack(anchor="w")
        bar = tk.Frame(inner, bg="white")
        bar.pack(fill="x", pady=(12, 0))
        tk.Button(bar, text="Skip tour", relief="flat", bg="white", fg="#808080", cursor="hand2",
                  command=lambda: self.end_tutorial()).pack(side="left")
        last = t["i"] == len(t["steps"]) - 1
        tk.Button(bar, text="Finish 🎉" if last else "Next ▶", bg=GREEN, relief="flat", padx=12, cursor="hand2",
                  font=(UI_FONT, 10, "bold"), command=lambda: self._tour_go(1)).pack(side="right")
        if t["i"] > 0:
            tk.Button(bar, text="◀ Back", relief="flat", bg="#EDEDED", padx=10, cursor="hand2",
                      command=lambda: self._tour_go(-1)).pack(side="right", padx=6)
        dots = tk.Frame(inner, bg="white")
        dots.pack(pady=(8, 0))
        for k in range(len(t["steps"])):
            tk.Label(dots, text="●", bg="white", fg="#1F6E43" if k == t["i"] else "#D0D0D0",
                     font=(UI_FONT, 7)).pack(side="left")
        card.update_idletasks()
        cw, ch = card.winfo_reqwidth(), card.winfo_reqheight()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        if target is not None:
            x, y = target.winfo_rootx(), target.winfo_rooty()
            w, h = target.winfo_width(), target.winfo_height()
            cx, cy = x, y + h + 14                       # below
            if cy + ch > sh - 40:
                cy = y - ch - 14                         # above
            if cy < 10:
                cx, cy = x + w + 14, y                   # right
                if cx + cw > sw - 10:
                    cx = x - cw - 14                     # left
            cx = max(10, min(cx, sw - cw - 10))
            cy = max(10, min(cy, sh - ch - 40))
        else:
            cx = self.winfo_rootx() + (self.winfo_width() - cw) // 2
            cy = self.winfo_rooty() + (self.winfo_height() - ch) // 3
        card.geometry(f"+{cx}+{cy}")
        card.bind("<Right>", lambda e: self._tour_go(1))
        card.bind("<Left>", lambda e: self._tour_go(-1))
        card.bind("<Escape>", lambda e: self.end_tutorial())
        card.focus_force()
        t["card"] = card

    # ------------------------------------------------------------ edit existing notice
    def _build_edit_tab(self, p):
        top = ttk.Frame(p)
        top.pack(fill="x")
        self.edit_title = ttk.Label(top, text="Edit Notice", style="Header.TLabel")
        self.edit_title.pack(side="left")
        ttk.Button(top, text="⟲ Load selected notice", command=self.load_edit).pack(side="right")
        ttk.Label(p, text="Pick a notice on the Rename tab (or double-click it), change any field, add a review note, then Save. "
                          "Changed fields turn amber. Formula columns (CAP ID, FEIN, Total, File Name…) update by themselves.",
                  foreground="#595959", wraplength=600).pack(anchor="w", pady=(2, 6))
        g = ttk.Frame(p)
        g.pack(fill="x")
        self.ev, self.ew = {}, {}
        spec = [("notice", "Notice #", None), ("status", "Status", STATUSES),
                ("entity", "Client / Entity", []), ("juris", "Jurisdiction", STATES),
                ("taxtype", "Tax Type", TAX_TYPES), ("type", "Notice Type", NOTICE_TYPES),
                ("reason", "Notice Reason", []), ("noticedate", "Notice Date", None),
                ("taxyear", "Tax Year / Period", None), ("letter", "Letter ID / Notice Ref", None),
                ("acct", "State Account #", None), ("assigned", "Assigned To", None),
                ("tax", "Tax Due (Refund)", None), ("penalty", "Penalties", None),
                ("interest", "Interest", None), ("zipdate", "Zip File Date", None),
                ("credits", "Payments/Credits", None), ("total_calc", "Total Due (auto)", None),
                ("poa", "POA on File?", ["Yes", "No", "Pending", "N/A"]),
                ("resolved", "Date Resolved", None), ("paid", "Approved / Paid Date", None),
                ("pgdate", "Date PG Notified", None), ("pgby", "Notified By", None),
                ("thresh", "Threshold Exception", None), ("logged", "Date Logged", None),
                ("respond", "Response Due", None)]
        for i, (k, lbl, vals) in enumerate(spec):
            r, c = divmod(i, 2)
            ttk.Label(g, text=lbl + ":").grid(row=r, column=c * 2, sticky="w", padx=(0 if c == 0 else 10, 2), pady=2)
            var = tk.StringVar()
            w = ttk.Combobox(g, textvariable=var, values=vals) if vals is not None else tk.Entry(g, textvariable=var, relief="solid", bd=1, bg="white")
            w.grid(row=r, column=c * 2 + 1, sticky="ew", pady=2)
            self.ev[k], self.ew[k] = var, w
            var.trace_add("write", lambda *a: self._edit_changed())
        g.columnconfigure(1, weight=1)
        g.columnconfigure(3, weight=1)
        self.ew["total_calc"].configure(state="readonly", readonlybackground="#E2EFDA", font=(UI_FONT, 10, "bold"),
                                        takefocus=0)
        for k, w in self.ew.items():
            if isinstance(w, tk.Entry) and not isinstance(w, ttk.Entry):
                enter_moves_next(w)
        for w in self.ew.values():
            if isinstance(w, ttk.Combobox):
                attach_autocomplete(w)
        ent_row = tk.Frame(p)
        ent_row.pack(fill="x", pady=(4, 0))
        self.edit_entity_info = tk.Label(ent_row, text="", font=(UI_FONT, 9), anchor="w", justify="left")
        self.edit_entity_info.pack(side="left", fill="x", expand=True)
        ttk.Button(ent_row, text="🏢 Edit Entity / FEIN…", command=lambda: self.open_entities(self.ev["entity"].get().strip())).pack(side="right")
        ttk.Label(p, text="Resolution / Notes:").pack(anchor="w", pady=(6, 0))
        self.ev["notes"] = tk.StringVar()
        self.ew["notes"] = tk.Entry(p, textvariable=self.ev["notes"], relief="solid", bd=1, bg="white")
        self.ew["notes"].pack(fill="x")
        self.ev["notes"].trace_add("write", lambda *a: self._edit_changed())

        fl = ttk.Frame(p)
        fl.pack(fill="x", pady=(8, 2))
        self.flag_var = tk.BooleanVar(value=False)
        self.flag_chk = tk.Checkbutton(fl, text="⚑ Flag as IMPORTANT", variable=self.flag_var, font=(UI_FONT, 10, "bold"),
                                       fg=RED, command=self._edit_changed)
        self.flag_chk.pack(side="left")
        self.edit_total = ttk.Label(fl, text="", font=(UI_FONT, 10, "bold"))
        self.edit_total.pack(side="right")

        ttk.Label(p, text="Review Notes (newest first):", style="Header.TLabel").pack(anchor="w", pady=(6, 0))
        self.review_box = tk.Text(p, height=5, wrap="word", font=(UI_FONT, 9), relief="solid", bd=1, bg="#F7F7F7")
        self.review_box.pack(fill="x")
        self.review_box.configure(state="disabled")
        nr = ttk.Frame(p)
        nr.pack(fill="x", pady=(4, 0))
        ttk.Label(nr, text="Add review note:").pack(side="left")
        self.review_new = tk.StringVar()
        ttk.Entry(nr, textvariable=self.review_new).pack(side="left", fill="x", expand=True, padx=4)
        self.review_new.trace_add("write", lambda *a: self._edit_changed())

        self.edit_info = tk.Label(p, text="", font=(UI_FONT, 9), anchor="w", justify="left", wraplength=600)
        self.edit_info.pack(fill="x", pady=(6, 0))
        bb = ttk.Frame(p)
        bb.pack(fill="x", pady=6)
        ttk.Button(bb, text="💾 Save Changes to Tracker", style="Accent.TButton", command=self.save_edit).pack(side="left")
        ttk.Button(bb, text="↺ Revert", command=lambda: self.load_edit(self._edit_idx)).pack(side="left", padx=4)
        self._edit_idx = None
        self._edit_orig = {}

    def load_edit(self, idx=None):
        idx = self.selected_rec if idx is None else idx
        if idx is None:
            messagebox.showinfo(APP_TITLE, "Select a tracker notice first (Rename tab), then click ✎ Edit Notice.")
            return
        r = self.records[idx]
        self._edit_idx = idx
        self._filling = True
        set_combo_values(self.ew["entity"], sorted(self.ref.get("entities", {})))
        set_combo_values(self.ew["reason"], self.ref.get("reasons", []))
        self._edit_orig = {}
        for k in self.ev:
            val = r.get(k, "")
            if k in MONEY_FIELDS and val:
                val = f"{to_float(val):,.2f}"
            self._edit_orig[k] = val
            if k in MONEY_FIELDS and not val:
                val = "0.00"                                  # blank amount shown (and saved) as 0
            self.ev[k].set(val)
        self.flag_var.set(bool(r.get("flag")))
        self._edit_orig["_flag"] = bool(r.get("flag"))
        self.review_new.set("")
        self._filling = False
        self.review_box.configure(state="normal")
        self.review_box.delete("1.0", "end")
        self.review_box.insert("1.0", r.get("review") or "(no review notes yet)")
        self.review_box.configure(state="disabled")
        self.edit_title.config(text=f"Edit Notice {r.get('notice')}  -  {r.get('_sheet', '')} row {r.get('_row', '')}")
        self._edit_changed()
        self.nb.select(self.tab_edit)

    def _edit_vals(self):
        return {k: v.get().strip() for k, v in self.ev.items()}

    def _edit_changes(self):
        v = self._edit_vals()
        ch = {}
        for k, val in v.items():
            if k not in EDIT_TO_HEADER:
                continue
            o = self._edit_orig.get(k, "")
            if k in MONEY_FIELDS:
                if (to_float(val) if val else None) != (to_float(o) if o else None):
                    ch[k] = val
            elif k in EDIT_DATE_FIELDS:
                if parse_date(val) != parse_date(o) or (bool(val) != bool(o)):
                    ch[k] = val
            elif val != o:
                ch[k] = val
        return ch

    def _edit_changed(self):
        if self._filling or self._edit_idx is None or not hasattr(self, "edit_info"):
            return
        ch = self._edit_changes()
        for k, w in self.ew.items():
            if isinstance(w, tk.Entry) and not isinstance(w, ttk.Entry):
                w.configure(bg=AMBER if k in ch else "white")
        v = self._edit_vals()
        tot = net_total(v)
        self.edit_total.config(text=f"Total Due: {money(tot)}")
        if self.ev["total_calc"].get() != money(tot):
            self._filling = True
            self.ev["total_calc"].set(money(tot))
            self._filling = False
        info = self.ref.get("entities", {}).get(v["entity"])
        self.edit_entity_info.config(
            text=(f"CAP ID {info.get('cap') or '–'}  |  FEIN {info.get('fein') or '–'}  |  {info.get('asset') or 'no asset class'}"
                  if info else "⚠ Entity not on the Control Sheet - click Edit Entity to add it."),
            fg=OK_GREEN if info else RED)
        n = len(ch) + (self.flag_var.get() != self._edit_orig.get("_flag")) + bool(self.review_new.get().strip())
        msgs = [f"{n} change(s) to save." if n else "No changes."]
        if {"notice", "juris", "entity"} & set(ch):
            msgs.append("⚠ Notice # / Jurisdiction / Entity changed - the tracker File Name will change. "
                        "Use 🔄 Sync names with tracker afterwards to rename the PDF.")
        if v["entity"] and v["entity"] not in self.ref.get("entities", {}):
            msgs.append("⚠ Entity is not on the Control Sheet.")
        if ch.get("status") == "Closed" and not v["resolved"]:
            msgs.append("Tip: add a Date Resolved when closing a notice.")
        self.edit_info.config(text="\n".join(msgs), fg=RED if len(msgs) > 1 else "#595959")

    def save_edit(self):
        if self._edit_idx is None:
            return
        r = self.records[self._edit_idx]
        ch = self._edit_changes()
        v = self._edit_vals()
        sheet, row = r.get("_sheet", SHEET_NAME), r.get("_row")
        updates = []
        for k, val in ch.items():
            h = EDIT_TO_HEADER.get(k)
            if not h:
                continue
            if k in EDIT_DATE_FIELDS:
                d = parse_date(val) if val else None
                if val and not d:
                    self.sfx.play("buzz")
                    messagebox.showerror(APP_TITLE, f"Couldn't read the date in '{k}': {val}")
                    return
                val = d or ""
            elif k in MONEY_FIELDS:
                val = to_float(val) if val else 0.0
            updates.append((sheet, row, h, val))
        flag_now = self.flag_var.get()
        if flag_now != self._edit_orig.get("_flag"):
            updates.append((sheet, row, "Flag", "Important" if flag_now else ""))
        note = self.review_new.get().strip()
        if note:
            ini = self.cfg.get("initials") or ""
            if not ini:
                ini = simpledialog.askstring(APP_TITLE, "Your initials for review notes (saved for next time):", parent=self) or ""
                self.cfg["initials"] = ini.strip().upper()
                save_config(self.cfg)
                ini = self.cfg["initials"]
            entry = f"{datetime.date.today():%m/%d/%Y} {ini}: {note}".replace("  ", " ")
            updates.append((sheet, row, "Review Notes", entry + ("\n" + r["review"] if r.get("review") else "")))
        if not updates:
            self.set_status("No changes to save.")
            return
        if "notice" in ch and any(x.get("notice") == v["notice"] for i, x in enumerate(self.records) if i != self._edit_idx):
            if not messagebox.askyesno(APP_TITLE, f"Notice # {v['notice']} is already used on another row. Save anyway?"):
                return
        try:
            n = self.office.set_values(self.tracker_path, updates)
            fresh = self.office.read_values(self.tracker_path, sheet, row, list(COLS))
        except Exception as ex:
            self.sfx.play("buzz")
            messagebox.showerror(APP_TITLE, f"Could not save to the tracker in Excel:\n{ex}")
            return
        for h, val in fresh.items():
            r[COLS[h]] = val
        self.sfx.play("powerup")
        self.refresh_matches()
        self.load_edit(self._edit_idx)
        if self.selected_rec == self._edit_idx:
            self.select_record(self._edit_idx)
        self.set_status(f"Saved {n} field(s) for notice {r.get('notice')} on '{sheet}' row {row}. Save the workbook in Excel when you're done.")

    # ------------------------------------------------------------ initials / payments
    def _initials(self, ask=False):
        ini = (self.cfg.get("initials") or "").strip()
        if not ini and ask:
            ini = (simpledialog.askstring(APP_TITLE, "Your initials (used for Logged By and review notes):", parent=self) or "").strip().upper()
            if ini:
                self.cfg["initials"] = ini
                save_config(self.cfg)
        return ini

    # ------------------------------------------------------------ entities (Control Sheet)
    def open_entities(self, name=""):
        if not self.tracker_path:
            messagebox.showinfo(APP_TITLE, "Choose the tracker first.")
            return
        win = tk.Toplevel(self)
        win.title("Entities - Control Sheet")
        win.geometry("1180x620")
        win.transient(self)
        left = ttk.Frame(win, padding=6)
        left.pack(side="left", fill="both", expand=True)
        right = ttk.Frame(win, padding=8)
        right.pack(side="right", fill="y")
        sv = tk.StringVar()
        sr = ttk.Frame(left)
        sr.pack(fill="x")
        ttk.Label(sr, text="Search:").pack(side="left")
        ttk.Entry(sr, textvariable=sv).pack(side="left", fill="x", expand=True, padx=4)
        only_missing = tk.BooleanVar(value=False)
        ttk.Checkbutton(sr, text="Only names on notices but not on Control Sheet", variable=only_missing,
                        command=lambda: fill()).pack(side="left")
        tv = ttk.Treeview(left, columns=("cap", "name", "asset", "fein", "n"), show="headings")
        for c, t, w in [("cap", "CAP ID", 70), ("name", "Legal Entity", 380), ("asset", "Asset Class", 110), ("fein", "FEIN", 100), ("n", "# Notices", 70)]:
            tv.heading(c, text=t)
            tv.column(c, width=w, anchor="center" if c in ("cap", "n") else "w")
        tv.tag_configure("missing", background=RED_LT)
        tv.pack(fill="both", expand=True, pady=4)
        counts = {}
        for r in self.records:
            counts[r.get("entity", "")] = counts.get(r.get("entity", ""), 0) + 1

        def fill():
            tv.delete(*tv.get_children())
            q = sv.get().strip().lower()
            ents = self.ref.get("entities", {})
            rows = []
            if only_missing.get():
                for e, n in counts.items():
                    if e and e not in ents:
                        rows.append(("", e, "", "", n, True))
            else:
                for e, info in ents.items():
                    rows.append((info.get("cap", ""), e, info.get("asset", ""), info.get("fein", ""), counts.get(e, 0), False))
            for cap, e, a, f, n, miss in sorted(rows, key=lambda x: x[1].lower()):
                if q and q not in f"{cap} {e} {a} {f}".lower():
                    continue
                tv.insert("", "end", iid=e, values=(cap, e, a, f, n), tags=("missing",) if miss else ())
        sv.trace_add("write", lambda *a: fill())

        fv, orig = {}, {"name": ""}
        ttk.Label(right, text="Entity details", style="Header.TLabel").grid(row=0, column=0, columnspan=2, sticky="w")
        for i, (k, lbl) in enumerate(CONTROL_COLS, start=1):
            ttk.Label(right, text=lbl + ":").grid(row=i, column=0, sticky="w", pady=2)
            fv[k] = tk.StringVar()
            if k == "asset":
                w = ttk.Combobox(right, textvariable=fv[k], values=ASSET_CLASSES, width=40)
                attach_autocomplete(w)
            elif k == "rtype":
                w = ttk.Combobox(right, textvariable=fv[k], values=["1065", "1120", "1120-S", "1040", "990", "Not in trackers"], width=40)
                attach_autocomplete(w)
            else:
                w = ttk.Entry(right, textvariable=fv[k], width=43)
            w.grid(row=i, column=1, sticky="ew", pady=2)
        info_lbl = tk.Label(right, text="", font=(UI_FONT, 9), wraplength=360, justify="left", fg="#595959")
        info_lbl.grid(row=len(CONTROL_COLS) + 1, column=0, columnspan=2, sticky="w", pady=6)

        def load(e):
            orig["name"] = e if e in self.ref.get("entities", {}) else ""
            info = self.ref.get("entities", {}).get(e, {})
            for k, _ in CONTROL_COLS:
                fv[k].set(info.get(k, "") if info else (e if k == "name" else ""))
            n = counts.get(e, 0)
            info_lbl.config(text=(f"On the Control Sheet (row {info.get('_row')}). " if info else "Not on the Control Sheet yet - fill in and Save to add it. ")
                            + f"{n} notice(s) use this name.")

        def new():
            tv.selection_remove(tv.selection())
            load(sv.get().strip() if sv.get().strip() and sv.get().strip() not in self.ref.get("entities", {}) else "")
            orig["name"] = ""

        def save():
            info = {k: fv[k].get().strip() for k, _ in CONTROL_COLS}
            if not info["name"]:
                messagebox.showwarning(APP_TITLE, "Legal Entity is required.", parent=win)
                return
            if info["fein"] and not re.fullmatch(r"\d{2}-?\d{7}|[A-Za-z0-9\-]+", info["fein"]):
                if not messagebox.askyesno(APP_TITLE, f"FEIN '{info['fein']}' looks unusual. Save anyway?", parent=win):
                    return
            if re.fullmatch(r"\d{9}", info["fein"] or ""):
                info["fein"] = info["fein"][:2] + "-" + info["fein"][2:]
            ents = self.ref.setdefault("entities", {})
            if info["cap"]:
                clash = [e for e, x in ents.items() if x.get("cap") == info["cap"] and e != orig["name"]]
                if clash and not messagebox.askyesno(APP_TITLE, f"CAP ID {info['cap']} is already used by:\n{clash[0]}\n\nSave anyway?", parent=win):
                    return
            old = orig["name"]
            sheets = self.ref.get("sheets", [])
            try:
                row = self.office.save_entity(self.tracker_path, old, info)
                renamed = 0
                if old and old != info["name"]:
                    if messagebox.askyesno(APP_TITLE, f"Also rename '{old}' to '{info['name']}' on every notice ({counts.get(old, 0)})?", parent=win):
                        renamed = self.office.rename_entity(self.tracker_path, sheets, old, info["name"])
                elif not old and counts.get(info["name"], 0) == 0:
                    pass
            except Exception as ex:
                self.sfx.play("buzz")
                messagebox.showerror(APP_TITLE, f"Could not save to the Control Sheet:\n{ex}", parent=win)
                return
            if old and old != info["name"]:
                ents.pop(old, None)
                if renamed:
                    for r in self.records:
                        if r.get("entity") == old:
                            r["entity"] = info["name"]
            info["_row"] = row
            ents[info["name"]] = info
            # refresh affected notices from Excel (CAP ID, FEIN, file name recalc)
            affected = [r for r in self.records if r.get("entity") == info["name"]]
            for r in affected:
                try:
                    for h, val in self.office.read_values(self.tracker_path, r["_sheet"], r["_row"], list(COLS)).items():
                        r[COLS[h]] = val
                except Exception:
                    pass
            # offer to move notices to the tab for this asset class
            target = ASSET_TABS.get(info.get("asset", ""))
            movers = [r for r in affected if target and target in sheets and r.get("_sheet") != target]
            moved = 0
            if movers and messagebox.askyesno(APP_TITLE, f"{len(movers)} notice(s) for this entity are not on the '{target}' tab "
                                                         f"(e.g. on {movers[0].get('_sheet')}). Move them now?", parent=win):
                for r in sorted(movers, key=lambda x: (x["_sheet"], -x["_row"])):
                    try:
                        nr = self.office.move_row(self.tracker_path, r["_sheet"], r["_row"], target)
                        r["_sheet"], r["_row"] = target, nr
                        for h, val in self.office.read_values(self.tracker_path, target, nr, list(COLS)).items():
                            r[COLS[h]] = val
                        moved += 1
                    except Exception as ex:
                        messagebox.showwarning(APP_TITLE, f"Could not move notice {r.get('notice')}:\n{ex}", parent=win)
                        break
            set_combo_values(self.iw["entity"], sorted(ents))
            set_combo_values(self.ew["entity"], sorted(ents))
            counts.clear()
            for r in self.records:
                counts[r.get("entity", "")] = counts.get(r.get("entity", ""), 0) + 1
            self.sfx.play("powerup")
            fill()
            if tv.exists(info["name"]):
                tv.selection_set(info["name"])
                tv.see(info["name"])
            orig["name"] = info["name"]
            self.refresh_matches()
            self._intake_changed()
            if self._edit_idx is not None:
                self._edit_changed()
            msg = f"Saved '{info['name']}' to Control Sheet row {row}."
            if renamed:
                msg += f" Renamed on {renamed} notice(s)."
            if moved:
                msg += f" Moved {moved} notice(s) to {target}."
            msg += " Save the workbook in Excel, then use 🔄 Sync names to rename the PDFs."
            info_lbl.config(text=msg)
            self.set_status(msg)

        tv.bind("<<TreeviewSelect>>", lambda e: tv.selection() and load(tv.selection()[0]))
        bf = ttk.Frame(right)
        bf.grid(row=len(CONTROL_COLS) + 2, column=0, columnspan=2, sticky="w", pady=6)
        ttk.Button(bf, text="💾 Save to Control Sheet", style="Accent.TButton", command=save).pack(side="left")
        ttk.Button(bf, text="➕ New Entity", command=new).pack(side="left", padx=6)
        fill()
        if name:
            if tv.exists(name):
                tv.selection_set(name)
                tv.see(name)
                load(name)
            else:
                sv.set("")
                load(name)
                orig["name"] = ""

    def _pick_entity(self, parent, current, fname=""):
        """Small dialog: entity combobox with the best matches for this file at the top (partial typing works)."""
        ents = self.ref.get("entities", {})
        clue = clean_fname_entity(fname)
        cands = []
        for q_ in (current, clue):
            if q_:
                cands += [e for e in combo_matches(list(ents), " ".join(sorted(_ent_core(q_)))[:60]) if e not in cands][:6]
        res = {"v": None}
        d = tk.Toplevel(parent)
        d.title("Entity")
        d.transient(parent)
        d.geometry("620x170")
        ttk.Label(d, text=f"File: {os.path.basename(fname)}", foreground="#595959").pack(anchor="w", padx=10, pady=(8, 0))
        ttk.Label(d, text="Entity (type part of the name; best matches are listed first):").pack(anchor="w", padx=10)
        var = tk.StringVar(value=current or clue)
        cb = ttk.Combobox(d, textvariable=var, values=cands + [e for e in sorted(ents) if e not in cands], width=80)
        cb.pack(fill="x", padx=10, pady=4)
        attach_autocomplete(cb)
        cb.focus_set()
        cb.selection_range(0, "end")

        def ok(*_):
            res["v"] = var.get().strip()
            d.destroy()
        cb.bind("<Return>", lambda e: d.after(20, ok), add="+")
        bf = ttk.Frame(d)
        bf.pack(fill="x", padx=10, pady=6)
        ttk.Button(bf, text="OK", style="Accent.TButton", command=ok).pack(side="left")
        ttk.Button(bf, text="Cancel", command=d.destroy).pack(side="left", padx=6)
        ttk.Label(bf, text="A name not on the list is treated as a new entity.", foreground="#808080").pack(side="left", padx=10)
        d.bind("<Escape>", lambda e: d.destroy())
        d.grab_set()
        self.wait_window(d)
        return res["v"]

    # ------------------------------------------------------------ bulk log new notices (e.g. skipped informational letters)
    def bulk_log(self):
        files = self._selected_files()
        if not files:
            messagebox.showinfo(APP_TITLE, "Select the PDFs to log first. Tip: Show: Skipped, then Ctrl+A.")
            return
        known = self._known_names()
        files = [f for f in files if os.path.basename(f).lower() not in known]
        if not files:
            messagebox.showinfo(APP_TITLE, "All selected files already match tracker notices.")
            return
        if getattr(self, "_batch_running", False):
            return
        self.close_doc()
        ents = list(self.ref.get("entities", {}))
        q, cancel = queue.Queue(), threading.Event()
        paths = [(f, os.path.join(self.folder, f)) for f in files]
        tcache = self.__dict__.setdefault("_text_cache", {})
        ocr = self.cfg["ocr"]
        win = tk.Toplevel(self)
        win.title("Bulk Log - reading PDFs")
        win.geometry("520x140")
        win.transient(self)
        ttk.Label(win, text=f"Reading {len(paths)} PDF(s)…").pack(anchor="w", padx=12, pady=(12, 4))
        pb = ttk.Progressbar(win, maximum=len(paths), length=490)
        pb.pack(padx=12)
        ttk.Button(win, text="Cancel", command=cancel.set).pack(anchor="e", padx=12, pady=8)
        win.protocol("WM_DELETE_WINDOW", cancel.set)
        self._batch_running = True

        def worker():
            out = []
            for k, (f, p) in enumerate(paths):
                if cancel.is_set():
                    break
                try:
                    mt = os.path.getmtime(lp(p))
                    key = (os.path.normcase(p), ocr)
                    hit = tcache.get(key)
                    if hit and hit[0] == mt:
                        text = hit[1]
                    else:
                        with bg_lock():
                            d = fitz.open(lp(p))
                            text, note = get_pdf_text(d, 3, False)
                            d.close()
                        tcache[key] = (mt, text, note)
                    flds = extract_fields(text, ents)[0]
                except Exception:
                    flds, text = {}, ""
                out.append((f, flds, text))
                q.put(("p", k + 1))
            q.put(("done", out))

        threading.Thread(target=worker, daemon=True).start()

        def poll():
            try:
                while True:
                    m = q.get_nowait()
                    if m[0] == "p":
                        pb["value"] = m[1]
                    else:
                        self._batch_running = False
                        win.destroy()
                        if m[1]:
                            self._bulk_log_dialog(m[1])
                        return
            except queue.Empty:
                pass
            self.after(80, poll)
        self.after(80, poll)

    def _bulk_log_dialog(self, items):
        ents = self.ref.get("entities", {})
        sheets = self.ref.get("sheets", [])
        rows = []
        for f, fl, text in items:
            ent, how, conf, is_new = resolve_entity(text, f, ents, self.records, fl.get("entity", ""))
            info = ents.get(ent, {})
            asset = info.get("asset") or guess_asset(ent)
            rows.append({"use": True, "file": f, "entity": ent, "how": how, "conf": conf, "new": is_new or ent not in ents, "juris": fl.get("juris", ""), "letter": fl.get("letter", ""),
                         "acct": fl.get("acct", ""), "noticedate": fl.get("noticedate"), "respond": fl.get("respond_by"),
                         "taxyear": fl.get("taxyear", ""), "tax": fl.get("tax", 0.0) or 0.0, "penalty": fl.get("penalty", 0.0) or 0.0,
                         "interest": fl.get("interest", 0.0) or 0.0, "type": fl.get("type", ""), "taxtype": fl.get("taxtype", "Income"),
                         "asset": asset, "zipdate": self.zip_dates.get(f.lower(), "")})
        win = tk.Toplevel(self)
        win.title(f"Bulk Log - {len(rows)} new notice(s)")
        win.geometry("1250x700")
        win.transient(self)
        top = ttk.Frame(win, padding=8)
        top.pack(fill="x")
        ttk.Label(top, text="Shared fields - tick to apply to every file (overrides what was read from the PDF):",
                  style="Header.TLabel").grid(row=0, column=0, columnspan=6, sticky="w")
        spec = [("juris", "Jurisdiction", STATES), ("status", "Status", STATUSES), ("type", "Notice Type", NOTICE_TYPES),
                ("reason", "Notice Reason", self.ref.get("reasons", [])), ("taxtype", "Tax Type", TAX_TYPES),
                ("assigned", "Assigned To", sorted({r.get("assigned", "") for r in self.records if r.get("assigned")})),
                ("tab", "Send to Tab", ["(by asset class)"] + sheets), ("flag", "Flag", ["", "Important"]),
                ("notes", "Notes", None), ("review", "Review note", None)]
        use, val = {}, {}
        for i, (k, lbl, vals) in enumerate(spec):
            r_, c_ = divmod(i, 2)
            use[k] = tk.BooleanVar(value=k in ("status", "tab"))
            val[k] = tk.StringVar(value={"status": "Open", "tab": "(by asset class)"}.get(k, ""))
            ttk.Checkbutton(top, text=lbl, variable=use[k]).grid(row=r_ + 1, column=c_ * 3, sticky="w", padx=(0 if c_ == 0 else 16, 2), pady=1)
            if vals is not None:
                w = ttk.Combobox(top, textvariable=val[k], values=vals, width=34)
                attach_autocomplete(w)
            else:
                w = ttk.Entry(top, textvariable=val[k], width=37)
            w.grid(row=r_ + 1, column=c_ * 3 + 1, sticky="w", pady=1)
            val[k].trace_add("write", lambda *a, k=k: (use[k].set(True), refresh()))
        opt = ttk.Frame(win, padding=(8, 0))
        opt.pack(fill="x")
        rename_after = tk.BooleanVar(value=True)
        ttk.Checkbutton(opt, text="Rename the PDFs to their tracker names after logging", variable=rename_after).pack(side="left")
        add_new = tk.BooleanVar(value=True)
        ttk.Checkbutton(opt, text="Add new entities to the Control Sheet (asset class pre-filled)", variable=add_new).pack(side="left", padx=12)
        auto_close = tk.BooleanVar(value=False)
        ttk.Checkbutton(opt, text="Set Date Resolved = today when Status is Closed", variable=auto_close).pack(side="left", padx=12)
        ttk.Label(win, text="Each file (double-click Entity or Jurisdiction to change it; click Use to include / exclude):",
                  style="Header.TLabel").pack(anchor="w", padx=8, pady=(8, 2))
        cols = ("use", "notice", "file", "entity", "src", "juris", "letter", "total", "tab", "name")
        tv = ttk.Treeview(win, columns=cols, show="headings")
        for c, t, w in [("use", "Use", 40), ("notice", "Notice #", 65), ("file", "Current File", 190), ("entity", "Entity", 220),
                        ("src", "Matched by", 150),
                        ("juris", "Jurisdiction", 100), ("letter", "Letter ID", 110), ("total", "Total", 80), ("tab", "Tab", 95),
                        ("name", "New File Name", 330)]:
            tv.heading(c, text=t)
            tv.column(c, width=w, anchor="center" if c in ("use", "notice") else "w")
        tv.tag_configure("warn", foreground=RED)
        tv.tag_configure("new", background="#FFF2CC")
        tv.pack(fill="both", expand=True, padx=8)
        info = ttk.Label(win, text="", foreground="#595959")
        info.pack(anchor="w", padx=8)
        start = int(self.next_notice())

        def eff(rw):
            e = dict(rw)
            for k in ("juris", "type", "taxtype"):
                if use[k].get() and val[k].get().strip():
                    e[k] = val[k].get().strip()
            tabv = val["tab"].get().strip() if use["tab"].get() else "(by asset class)"
            e["tab"] = self.suggest_tab(e["entity"], e.get("asset")) if tabv in ("", "(by asset class)") else tabv
            return e

        def refresh():
            tv.delete(*tv.get_children())
            n = start
            warn = 0
            for k, rw in enumerate(rows):
                e = eff(rw)
                num = str(n) if rw["use"] else ""
                if rw["use"]:
                    n += 1
                tmp = dict(self.ref)
                tmp["entities"] = dict(ents)
                if e["entity"]:
                    tmp["entities"][e["entity"]] = {**(ents.get(e["entity"]) or {}), "asset": e.get("asset", "")}
                name = tracker_style_name(num, e["juris"], e["entity"], tmp) if num else ""
                bad = not e["entity"] or not e["juris"]
                warn += bad and rw["use"]
                tot = (rw["tax"] or 0) + (rw["penalty"] or 0) + (rw["interest"] or 0)
                tags = (("warn",) if bad else ()) + (("new",) if rw.get("new") and e["entity"] else ())
                src = ("➕ NEW - " if rw.get("new") and e["entity"] else "") + (rw.get("how") or "")
                tv.insert("", "end", iid=str(k), tags=tags,
                          values=("☑" if rw["use"] else "☐", num, os.path.basename(rw["file"]), e["entity"] or "(entity?)", src,
                                  e["juris"] or "(jurisdiction?)", rw["letter"], money(tot), e["tab"], name))
            nuse = sum(1 for r in rows if r["use"])
            nnew = len({r["entity"] for r in rows if r["use"] and r.get("new") and r["entity"]})
            info.config(text=f"{nuse} file(s) will be logged as notices {start}–{start + nuse - 1}." +
                             (f"  ⚠ {warn} missing entity or jurisdiction (red)." if warn else "") +
                             (f"  ➕ {nnew} new entit{'y' if nnew == 1 else 'ies'} (yellow) - added to the Control Sheet if ticked below." if nnew else ""))

        def on_click(e):
            iid, col = tv.identify_row(e.y), tv.identify_column(e.x)
            if iid and col == "#1":
                rows[int(iid)]["use"] = not rows[int(iid)]["use"]
                refresh()

        def on_dbl(e):
            iid, col = tv.identify_row(e.y), tv.identify_column(e.x)
            if not iid:
                return
            rw = rows[int(iid)]
            if col == "#4":
                v = self._pick_entity(win, rw["entity"], rw["file"])
                if v is not None:
                    rw["entity"] = v
                    rw["new"] = v not in ents
                    rw["how"] = "picked" if v in ents else "typed"
                    inf = ents.get(v, {})
                    rw["asset"] = inf.get("asset") or guess_asset(v)
            elif col == "#6":
                v = simpledialog.askstring(APP_TITLE, "Jurisdiction:", initialvalue=rw["juris"], parent=win)
                if v is not None:
                    hits = combo_matches(STATES, v)
                    rw["juris"] = hits[0] if hits and v.strip() not in STATES else v.strip()
            refresh()

        tv.bind("<Button-1>", on_click)
        tv.bind("<Double-1>", on_dbl)
        refresh()

        def apply():
            chosen = [r for r in rows if r["use"]]
            if not chosen:
                return
            today = datetime.date.today()
            ini = self._initials(ask=True)
            try:
                live = self.office.max_notice(self.tracker_path, sheets)
            except Exception as ex:
                messagebox.showerror(APP_TITLE, f"Could not reach the tracker in Excel:\n{ex}", parent=win)
                return
            n = max(live, start - 1) + 1
            if add_new.get():
                newbies = {}
                for rw in chosen:
                    if rw.get("new") and rw["entity"] and rw["entity"] not in ents:
                        newbies.setdefault(rw["entity"], rw.get("asset", ""))
                for name, asset in newbies.items():
                    info_ = {"name": name, "asset": asset, "notes": f"Added {today:%m/%d/%Y} via Bulk Log - verify CAP ID / FEIN"}
                    try:
                        info_["_row"] = self.office.save_entity(self.tracker_path, "", info_)
                        ents[name] = info_
                    except Exception as ex:
                        messagebox.showwarning(APP_TITLE, f"Couldn't add '{name}' to the Control Sheet:\n{ex}", parent=win)
                        break
                if newbies:
                    set_combo_values(self.iw["entity"], sorted(ents))
                    set_combo_values(self.ew["entity"], sorted(ents))
            plan = []
            for rw in chosen:
                e = eff(rw)
                st = val["status"].get().strip() if use["status"].get() else "Open"
                vals = {"Notice #": str(n), "Status": st or "Open", "Zip File Date": parse_date(rw["zipdate"]) or "",
                        "Date Logged": today, "Client / Entity": e["entity"], "Jurisdiction": e["juris"],
                        "Tax Type": e.get("taxtype", ""), "Notice Date": rw["noticedate"] or "", "Response Due": rw["respond"] or "",
                        "Tax Year / Period": rw["taxyear"], "Notice Type": e.get("type", ""),
                        "Letter ID / Notice Ref": rw["letter"], "State Account Number": rw["acct"],
                        "Tax Due (Refund)": rw["tax"] or 0.0, "Penalties": rw["penalty"] or 0.0, "Interest": rw["interest"] or 0.0,
                        "Payments/Credits": 0.0}
                for k, h in (("reason", "Notice Reason"), ("assigned", "Assigned To"), ("notes", "Resolution / Notes")):
                    if use[k].get() and val[k].get().strip():
                        vals[h] = val[k].get().strip()
                if use["flag"].get() and val["flag"].get().strip():
                    vals["Flag"] = "Important"
                if use["review"].get() and val["review"].get().strip():
                    vals["Review Notes"] = f"{today:%m/%d/%Y} {ini}: {val['review'].get().strip()}"
                if (st or "") == "Closed" and auto_close.get():
                    vals["Date Resolved"] = today
                plan.append((rw, e, vals))
                n += 1
            # write all rows in one pass (recalc paused once)
            wrote = []
            try:
                rows_ = self.office.append_rows(self.tracker_path, [(vals, e["tab"]) for rw, e, vals in plan])
                wrote = [(rw, e, vals, row) for (rw, e, vals), row in zip(plan, rows_)]
            except Exception as ex:
                self.sfx.play("buzz")
                messagebox.showerror(APP_TITLE, f"Stopped after {len(wrote)} notice(s):\n{ex}", parent=win)
            # read back names / CAP etc, add to memory
            new_recs = []
            for rw, e, vals, row in wrote:
                rec = {"notice": vals["Notice #"], "status": vals["Status"], "entity": e["entity"], "juris": e["juris"],
                       "letter": rw["letter"], "acct": rw["acct"], "type": e.get("type", ""), "_sheet": e["tab"], "_row": row,
                       "logged": f"{today:%m/%d/%Y}", "flag": vals.get("Flag", ""), "notes": vals.get("Resolution / Notes", "")}
                try:
                    for h, v in self.office.read_values(self.tracker_path, e["tab"], row, list(COLS)).items():
                        rec[COLS[h]] = v
                except Exception:
                    pass
                self.records.append(rec)
                new_recs.append((rw["file"], rec))
            win.destroy()
            renamed = 0
            if rename_after.get() and new_recs:
                pairs = [(f, rec["filename"]) for f, rec in new_recs if rec.get("filename")]
                renamed = self._rename_many(pairs, action="BULKLOG") if pairs else 0
            for f, rec in new_recs:
                if f in self.status and self.status.get(f) == "Skipped":
                    self.status[f] = "Named"
            self.sfx.play("levelup" if len(wrote) >= 10 else "powerup")
            self.refresh_file_list()
            self.refresh_matches()
            self.set_status(f"Logged {len(wrote)} new notice(s)" + (f", renamed {renamed} PDF(s)" if renamed else "") +
                            ". Save the workbook in Excel when you're done.")

        bf = ttk.Frame(win, padding=8)
        bf.pack(fill="x")
        ttk.Button(bf, text="➕ Log to Tracker", style="Accent.TButton", command=apply).pack(side="left")
        ttk.Button(bf, text="Cancel", command=win.destroy).pack(side="left", padx=6)

    # ------------------------------------------------------------ bulk update notices
    def _match_menu(self, e):
        iid = self.match_tree.identify_row(e.y)
        if iid and iid not in self.match_tree.selection():
            self.match_tree.selection_set(iid)
        m = tk.Menu(self, tearoff=0)
        n = len(self.match_tree.selection())
        m.add_command(label=f"🧩 Bulk update {n} notice(s)…", command=self.bulk_update)
        sm = tk.Menu(m, tearoff=0)
        for st in STATUSES:
            sm.add_command(label=st, command=lambda st=st: self.quick_bulk_status([int(x) for x in self.match_tree.selection()], st))
        m.add_cascade(label=f"Set Status ({n}) ▸", menu=sm)
        m.add_command(label="✔ Close selected notice(s)", command=lambda: self.quick_bulk_status([int(x) for x in self.match_tree.selection()], "Closed"))
        m.add_command(label="⚑ Flag selected as Important", command=lambda: self.bulk_update(preset={"flag": "Important"}))
        m.add_separator()
        m.add_command(label="✎ Edit (first selected)", command=lambda: self.load_edit(int(self.match_tree.selection()[0])) if self.match_tree.selection() else None)
        try:
            m.tk_popup(e.x_root, e.y_root)
        finally:
            m.grab_release()

    def bulk_update_from_files(self):
        files = self._selected_files()
        by_name = {}
        for i, r in enumerate(self.records):
            if r.get("filename"):
                by_name[r["filename"].lower()] = i
        idx = sorted({by_name[os.path.basename(f).lower()] for f in files if os.path.basename(f).lower() in by_name})
        if not idx:
            messagebox.showinfo(APP_TITLE, "None of the selected files match a tracker notice by file name yet.\n"
                                           "Rename them first (or use 🔄 Sync names).")
            return
        self.bulk_update(indices=idx)

    def bulk_update(self, indices=None, preset=None):
        if indices is None:
            indices = [int(x) for x in self.match_tree.selection()]
        if not indices:
            messagebox.showinfo(APP_TITLE, "Select one or more notices in the list (Ctrl/Shift-click, or Ctrl+A) first.")
            return
        preset = preset or {}
        recs = [self.records[i] for i in indices]
        win = tk.Toplevel(self)
        win.title(f"Bulk Update - {len(recs)} notice(s)")
        win.geometry("640x600")
        win.transient(self)
        ttk.Label(win, text=f"Update {len(recs)} notice(s)", style="Header.TLabel").pack(anchor="w", padx=10, pady=(8, 0))
        tabs_ = sorted({r.get("_sheet", "") for r in recs})
        ttk.Label(win, text="Notices: " + ", ".join(str(r.get("notice")) for r in recs[:12]) + (" …" if len(recs) > 12 else "")
                  + f"   |   Tabs: {', '.join(tabs_)}", foreground="#595959", wraplength=600).pack(anchor="w", padx=10)
        ttk.Label(win, text="Tick the fields to change - unticked fields are left as they are.",
                  foreground="#808080").pack(anchor="w", padx=10, pady=(2, 6))
        g = ttk.Frame(win, padding=(10, 0))
        g.pack(fill="x")
        spec = [("status", "Status", STATUSES), ("assigned", "Assigned To", sorted({r.get("assigned", "") for r in self.records if r.get("assigned")})),
                ("type", "Notice Type", NOTICE_TYPES), ("taxtype", "Tax Type", TAX_TYPES),
                ("reason", "Notice Reason", self.ref.get("reasons", [])), ("poa", "POA on File?", ["Yes", "No", "Pending", "N/A"]),
                ("flag", "Flag", ["Important", "(clear)"]), ("respond", "Response Due", None), ("resolved", "Date Resolved", None),
                ("zipdate", "Zip File Date", None), ("paid", "Approved / Paid Date", None)]
        use, val = {}, {}
        for i, (k, lbl, vals) in enumerate(spec):
            use[k] = tk.BooleanVar(value=k in preset)
            val[k] = tk.StringVar(value=preset.get(k, ""))
            ttk.Checkbutton(g, text=lbl, variable=use[k]).grid(row=i, column=0, sticky="w", pady=2)
            if vals is not None:
                w = ttk.Combobox(g, textvariable=val[k], values=vals, width=40)
                attach_autocomplete(w)
            else:
                w = ttk.Entry(g, textvariable=val[k], width=43)
            w.grid(row=i, column=1, sticky="ew", pady=2, padx=6)
            val[k].trace_add("write", lambda *a, k=k: use[k].set(True))
        g.columnconfigure(1, weight=1)
        ttk.Separator(win).pack(fill="x", padx=10, pady=6)
        nf = ttk.Frame(win, padding=(10, 0))
        nf.pack(fill="x")
        notes_v, review_v = tk.StringVar(), tk.StringVar()
        ttk.Label(nf, text="Add to Notes:").grid(row=0, column=0, sticky="w")
        ttk.Entry(nf, textvariable=notes_v).grid(row=0, column=1, sticky="ew", padx=6, pady=2)
        ttk.Label(nf, text="Add review note:").grid(row=1, column=0, sticky="w")
        ttk.Entry(nf, textvariable=review_v).grid(row=1, column=1, sticky="ew", padx=6, pady=2)
        nf.columnconfigure(1, weight=1)
        auto_res = tk.BooleanVar(value=True)
        ttk.Checkbutton(win, text="When closing, set Date Resolved to today if it's blank", variable=auto_res).pack(anchor="w", padx=10, pady=4)

        def apply():
            today = datetime.date.today()
            changes = {}
            for k, lbl, _ in spec:
                if use[k].get():
                    v = val[k].get().strip()
                    if k in ("respond", "resolved", "zipdate", "paid"):
                        d = parse_date(v) if v else ""
                        if v and not d:
                            messagebox.showerror(APP_TITLE, f"Couldn't read the date for {lbl}: {v}", parent=win)
                            return
                        v = d
                    if k == "flag":
                        v = "" if v in ("(clear)", "") else "Important"
                    changes[k] = v
            add_note, add_rev = notes_v.get().strip(), review_v.get().strip()
            if not changes and not add_note and not add_rev:
                messagebox.showinfo(APP_TITLE, "Tick at least one field (or add a note).", parent=win)
                return
            hdr = {"status": "Status", "assigned": "Assigned To", "type": "Notice Type", "taxtype": "Tax Type", "reason": "Notice Reason",
                   "poa": "POA on File?", "flag": "Flag", "respond": "Response Due", "resolved": "Date Resolved",
                   "zipdate": "Zip File Date", "paid": "Approved / Paid Date"}
            ini = self._initials(ask=bool(add_rev)) if add_rev else ""
            updates, undo = [], []
            for r in recs:
                sh, row = r.get("_sheet", SHEET_NAME), r.get("_row")
                for k, v in changes.items():
                    undo.append((sh, row, hdr[k], parse_date(r.get(k)) or r.get(k, "") if k in ("respond", "resolved", "zipdate", "paid") else r.get(k, ""), r, k))
                    updates.append((sh, row, hdr[k], v))
                if changes.get("status") == "Closed" and auto_res.get() and "resolved" not in changes and not r.get("resolved"):
                    undo.append((sh, row, "Date Resolved", "", r, "resolved"))
                    updates.append((sh, row, "Date Resolved", today))
                if add_note:
                    old = r.get("notes", "")
                    undo.append((sh, row, "Resolution / Notes", old, r, "notes"))
                    updates.append((sh, row, "Resolution / Notes", (old + " | " if old else "") + add_note))
                if add_rev:
                    old = r.get("review", "")
                    undo.append((sh, row, "Review Notes", old, r, "review"))
                    updates.append((sh, row, "Review Notes", f"{today:%m/%d/%Y} {ini}: {add_rev}" + ("\n" + old if old else "")))
            n = len(updates)

            def done(res, err):
                if err is not None:
                    self.sfx.play("buzz")
                    messagebox.showerror(APP_TITLE, f"The bulk update did NOT fully reach Excel:\n{err}")
            self.office.submit("set_values", self.tracker_path, updates, callback=done)
            # update memory directly (no per-row read-back -> fast)
            key_of = {v: k for k, v in hdr.items()}
            key_of.update({"Resolution / Notes": "notes", "Review Notes": "review"})
            for sh, row, h, v in updates:
                r = next((x for x in recs if x.get("_sheet") == sh and x.get("_row") == row), None)
                if r is not None:
                    r[key_of.get(h, h)] = v.strftime("%m/%d/%Y") if isinstance(v, datetime.date) else ("" if v is None else str(v))
            self._bulk_undo = undo
            win.destroy()
            self.sfx.play("powerup")
            self.refresh_matches()
            self.set_status(f"Bulk updated {len(recs)} notice(s) ({n} cells). Tools > Undo last bulk update if needed. "
                            "Save the workbook in Excel when you're done.")

        bf = ttk.Frame(win)
        bf.pack(fill="x", padx=10, pady=10)
        ttk.Button(bf, text=f"✔ Apply to {len(recs)} notice(s)", style="Accent.TButton", command=apply).pack(side="left")
        ttk.Button(bf, text="Cancel", command=win.destroy).pack(side="left", padx=6)

    def quick_bulk_status(self, indices, status, auto_resolved=True):
        """Set tracker Status for many notices in one Excel pass (Date Resolved = today when closing, if blank). Undo-able."""
        indices = [i for i in indices if 0 <= i < len(self.records)]
        if not indices:
            messagebox.showinfo(APP_TITLE, "Select one or more notices first (Ctrl/Shift-click or Ctrl+A).")
            return
        today = datetime.date.today()
        updates, undo = [], []
        for i in indices:
            r = self.records[i]
            sh, row = r.get("_sheet", SHEET_NAME), r.get("_row")
            if r.get("status") == status:
                continue
            undo.append((sh, row, "Status", r.get("status", ""), r, "status"))
            updates.append((sh, row, "Status", status))
            if status == "Closed" and auto_resolved and not r.get("resolved"):
                undo.append((sh, row, "Date Resolved", "", r, "resolved"))
                updates.append((sh, row, "Date Resolved", today))
        if not updates:
            self.set_status(f"All selected notices are already {status}.")
            return
        if len(indices) > 25 and not messagebox.askyesno(APP_TITLE, f"Set Status = {status} on {len(indices)} notices?"):
            return
        def done(res, err):
            if err is not None:
                self.sfx.play("buzz")
                messagebox.showerror(APP_TITLE, f"The status change did NOT reach Excel:\n{err}\n\nUse Tools > Undo Last Bulk Update to reset the app's view.")
        self.office.submit("set_values", self.tracker_path, updates, callback=done)
        for sh, row, h, v in updates:
            r = next((self.records[i] for i in indices if self.records[i].get("_sheet") == sh and self.records[i].get("_row") == row), None)
            if r is not None:
                r["status" if h == "Status" else "resolved"] = v.strftime("%m/%d/%Y") if isinstance(v, datetime.date) else v
        self._bulk_undo = undo
        self.sfx.play("powerup" if status == "Closed" else "coin")
        self.refresh_matches()
        n = len({(u[0], u[1]) for u in updates})
        self.set_status(f"Status set to {status} on {n} notice(s). Tools > Undo Last Bulk Update to reverse.")

    def _files_tracker_status(self, status):
        files = self._selected_files()
        by_name = {r["filename"].lower(): i for i, r in enumerate(self.records) if r.get("filename")}
        idx = sorted({by_name[os.path.basename(f).lower()] for f in files if os.path.basename(f).lower() in by_name})
        if not idx:
            messagebox.showinfo(APP_TITLE, "None of the selected files match a tracker notice by file name yet.")
            return
        self.quick_bulk_status(idx, status)

    def bulk_file_status(self, status):
        files = self._selected_files()
        for f in files:
            self.status[f] = status
        for f in files:
            self._update_file_row(f)
        if files:
            self.set_status(f"Marked {len(files)} file(s) {status}.")

    def undo_bulk_update(self):
        undo = getattr(self, "_bulk_undo", None)
        if not undo:
            messagebox.showinfo(APP_TITLE, "No bulk update to undo in this session.")
            return
        if not messagebox.askyesno(APP_TITLE, f"Put back the previous values for {len(undo)} cell(s)?"):
            return
        try:
            self.office.set_values(self.tracker_path, [(sh, row, h, v) for sh, row, h, v, _, _ in undo])
        except Exception as ex:
            messagebox.showerror(APP_TITLE, f"Undo failed:\n{ex}")
            return
        for sh, row, h, v, r, k in undo:
            r[k] = v.strftime("%m/%d/%Y") if isinstance(v, datetime.date) else ("" if v is None else str(v))
        self._bulk_undo = None
        self.sfx.play("rewind")
        self.refresh_matches()
        self.set_status("Bulk update undone.")

    # ------------------------------------------------------------ rename existing files
    def _rename_many(self, pairs, action="RENAME"):
        """pairs: [(rel, new_name)] renamed in place (same folder). Returns count."""
        self.close_doc()
        batch, links, errs = [], [], []
        by_name = {x["filename"].lower(): x for x in self.records if x.get("filename")}
        for rel, new in pairs:
            if not new.lower().endswith(".pdf"):
                new += ".pdf"
            new = tidy_name(new)
            src = self.abs_path(rel)
            issues = [i for i in validate_name(new, os.path.dirname(src), src) if "exists" not in i]
            if issues:
                errs.append(f"{os.path.basename(rel)}: {issues[0]}")
                continue
            try:
                dst = self._move(src, os.path.dirname(src), new)
            except Exception as ex:
                errs.append(f"{os.path.basename(rel)}: {ex}")
                continue
            self._log(src, dst, by_name.get(new.lower()), action=action)
            batch.append((src, dst))
            if new.lower() in by_name:
                rec = by_name[new.lower()]
                links.append((rec["notice"], dst, rec.get("_sheet")))
            self._after_rename(rel, dst)
        if batch:
            self.undo_stack.append(batch)
            if links and self.cfg["fill_link"]:
                self._write_links(links, quiet=True)
            self._celebrate(f"{len(batch)} file(s) renamed (Ctrl+Z undoes them)", n=len(batch))
        if errs:
            self.sfx.play("buzz")
            messagebox.showwarning(APP_TITLE, f"{len(errs)} file(s) not renamed:\n\n" + "\n".join(errs[:15]))
        self.refresh_file_list()
        return len(batch)

    def rename_inline(self):
        files = self._selected_files()
        if len(files) != 1:
            messagebox.showinfo(APP_TITLE, "Select one file to rename (or use Find & replace for several).")
            return
        rel = files[0]
        new = simpledialog.askstring(APP_TITLE, "New file name:", initialvalue=os.path.basename(rel), parent=self)
        if not new or new.strip() == os.path.basename(rel):
            return
        self._rename_many([(rel, new.strip())])
        nr = self.rel_path(os.path.join(os.path.dirname(self.abs_path(rel)), new.strip() if new.lower().endswith(".pdf") else new.strip() + ".pdf"))
        if nr in self.files:
            self.select_file(nr)

    def _preview_and_run(self, title, plan, action):
        """plan: [[use, rel, new]]"""
        if not plan:
            messagebox.showinfo(APP_TITLE, "Nothing to change.")
            return
        win = tk.Toplevel(self)
        win.title(title)
        win.geometry("1150x520")
        win.transient(self)
        ttk.Label(win, text=f"{len(plan)} file(s). Click a row to include / exclude it.", style="Header.TLabel").pack(anchor="w", padx=8, pady=6)
        tv = ttk.Treeview(win, columns=("use", "old", "new"), show="headings")
        for c, t, w in [("use", "Use", 50), ("old", "Current Name", 480), ("new", "New Name", 580)]:
            tv.heading(c, text=t)
            tv.column(c, width=w, anchor="center" if c == "use" else "w")
        for k, pl in enumerate(plan):
            tv.insert("", "end", iid=str(k), values=("☑" if pl[0] else "☐", os.path.basename(pl[1]), pl[2]))
        tv.pack(fill="both", expand=True, padx=8)

        def toggle(e):
            iid = tv.identify_row(e.y)
            if iid:
                plan[int(iid)][0] = not plan[int(iid)][0]
                tv.set(iid, "use", "☑" if plan[int(iid)][0] else "☐")
        tv.bind("<Button-1>", toggle)
        bf = ttk.Frame(win)
        bf.pack(fill="x", padx=8, pady=8)
        ttk.Button(bf, text="✔ Rename Selected", style="Accent.TButton",
                   command=lambda: (win.destroy(), self._rename_many([(x[1], x[2]) for x in plan if x[0]], action))).pack(side="left")
        ttk.Button(bf, text="Cancel", command=win.destroy).pack(side="left", padx=6)

    def sync_names(self, all_files=False):
        files = list(self.file_tree.get_children()) if all_files else (self._selected_files() or list(self.file_tree.get_children()))
        if not files or not self.records:
            messagebox.showinfo(APP_TITLE, "Load a tracker and a PDF folder first.")
            return
        by_num = {}
        for r in self.records:
            n = str(r.get("notice", ""))
            if n.isdigit() and r.get("filename"):
                by_num.setdefault(int(n), []).append(r)
        plan, unmatched = [], 0
        for rel in files:
            base = os.path.basename(rel)
            m = re.match(r"\s*(\d{1,6})\b", base)
            recs = by_num.get(int(m.group(1)), []) if m else []
            if len(recs) != 1:
                unmatched += 1
                continue
            target = recs[0]["filename"]
            stem_old = re.sub(r"\.pdf$", "", base, flags=re.I)
            last = stem_old.split(" - ")[-1].strip()
            if " - " in stem_old and SUFFIX_RX.match(last):
                target = re.sub(r"\.pdf$", "", target, flags=re.I) + f" - {last}.pdf"
            if target != base:
                plan.append([True, rel, target])
        self.set_status(f"Sync: {len(plan)} file(s) differ from the tracker name; {unmatched} couldn't be matched by Notice #.")
        if not plan:
            messagebox.showinfo(APP_TITLE, "All matched files already use their tracker names." +
                                (f"\n{unmatched} file(s) had no unique Notice # match." if unmatched else "") +
                                "\n\nTip: if you just changed the workbook, save it in Excel and click ⟳ Reload first.")
            return
        self._preview_and_run("Sync file names with tracker", plan, "SYNC")

    def find_replace_names(self):
        files = self._selected_files()
        if not files:
            messagebox.showinfo(APP_TITLE, "Select the files to change first (Ctrl/Shift-click, or Ctrl+A).")
            return
        win = tk.Toplevel(self)
        win.title("Find & replace in file names")
        win.geometry("520x230")
        win.transient(self)
        fv, rv, sv = tk.StringVar(), tk.StringVar(), tk.StringVar()
        cs = tk.BooleanVar(value=False)
        for i, (lbl, var) in enumerate([("Find:", fv), ("Replace with:", rv), ("…or add suffix:", sv)]):
            ttk.Label(win, text=lbl).grid(row=i, column=0, sticky="w", padx=8, pady=4)
            ttk.Entry(win, textvariable=var, width=45).grid(row=i, column=1, sticky="ew", padx=8, pady=4)
        ttk.Checkbutton(win, text="Match case", variable=cs).grid(row=3, column=1, sticky="w", padx=8)
        ttk.Label(win, text=f"Applies to {len(files)} selected file(s). You'll see a preview first.", foreground="#595959").grid(row=4, column=0, columnspan=2, sticky="w", padx=8, pady=4)

        def go():
            plan = []
            for rel in files:
                base = os.path.basename(rel)
                stem, ext = os.path.splitext(base)
                new = stem
                if fv.get():
                    flags = 0 if cs.get() else re.I
                    new = re.sub(re.escape(fv.get()), rv.get().replace("\\", "\\\\"), new, flags=flags)
                if sv.get().strip():
                    new = f"{new} - {sv.get().strip()}"
                new = re.sub(r"\s{2,}", " ", new).strip() + (ext or ".pdf")
                if new != base:
                    plan.append([True, rel, new])
            win.destroy()
            self._preview_and_run("Find & replace - preview", plan, "REPLACE")

        bf = ttk.Frame(win)
        bf.grid(row=5, column=0, columnspan=2, sticky="w", padx=8, pady=8)
        ttk.Button(bf, text="Preview", style="Accent.TButton", command=go).pack(side="left")
        ttk.Button(bf, text="Cancel", command=win.destroy).pack(side="left", padx=6)
        win.columnconfigure(1, weight=1)

    # ------------------------------------------------------------ zip import & bulk file actions
    def _zip_map_path(self):
        return os.path.join(self.folder, ZIP_DATES_NAME) if self.folder else ""

    def _load_zip_dates(self):
        self.zip_dates = {}
        try:
            with open(self._zip_map_path(), "r", encoding="utf-8") as f:
                self.zip_dates = {k.lower(): v for k, v in json.load(f).items()}
        except Exception:
            pass

    def _save_zip_dates(self):
        try:
            with open(self._zip_map_path(), "w", encoding="utf-8") as f:
                json.dump(self.zip_dates, f, indent=1)
        except Exception:
            pass

    def _selected_files(self):
        return [f for f in self.file_tree.selection() if f in self.files]

    def _file_menu_popup(self, e):
        if e is not None:
            iid = self.file_tree.identify_row(e.y)
            if iid and iid not in self.file_tree.selection():
                self.file_tree.selection_set(iid)
            x, y = e.x_root, e.y_root
        else:
            x, y = self.winfo_pointerx(), self.winfo_pointery()
        try:
            self.file_menu.tk_popup(x, y)
        finally:
            self.file_menu.grab_release()

    @staticmethod
    def _date_from_name(name):
        m = re.search(r"(20\d{2})[-_.]?(0[1-9]|1[0-2])[-_.]?(0[1-9]|[12]\d|3[01])", name)
        if m:
            return _mk_date(m.group(1), m.group(2), m.group(3))
        return parse_date(name)

    def _ask_date(self, title, prompt, default=None):
        d = default or datetime.date.today()
        s = simpledialog.askstring(title, prompt + "\n\nDate (MM/DD/YYYY):", initialvalue=d.strftime("%m/%d/%Y"), parent=self)
        if s is None:
            return None
        d = parse_date(s)
        if not d:
            self.sfx.play("buzz")
            messagebox.showerror(APP_TITLE, f"Couldn't read the date '{s}'.")
        return d

    def import_zips(self, scan_folder=False):
        if not self.folder:
            messagebox.showinfo(APP_TITLE, "Choose the PDF folder first - zips are extracted into it.")
            return
        if scan_folder:
            src = filedialog.askdirectory(title="Folder to scan for zip files (e.g. your DG download folder)")
            if not src:
                return
            paths = list_pdfs_recursive(src, skip=(ZIPS_DONE_DIR,), ext=".zip")
            if not paths:
                messagebox.showinfo(APP_TITLE, "No .zip files found in that folder.")
                return
        else:
            paths = list(filedialog.askopenfilenames(title="Select one or more zip files", filetypes=[("Zip files", "*.zip")]))
            if not paths:
                return
        plan = []
        for zp in paths:
            d = self._date_from_name(os.path.basename(zp)) or self._date_from_name(os.path.basename(os.path.dirname(zp))) \
                or datetime.date.fromtimestamp(os.path.getmtime(lp(zp)))
            plan.append([zp, d])
        plan.sort(key=lambda x: (x[1], os.path.basename(x[0]).lower()))

        win = tk.Toplevel(self)
        win.title("Import Zip Files")
        win.geometry("820x560")
        win.transient(self)
        ttk.Label(win, text=f"{len(plan)} zip file(s). Zip File Date is read from the zip name (or its folder / saved date) - edit if needed:",
                  style="Header.TLabel", wraplength=780).pack(anchor="w", padx=8, pady=6)
        outer = ttk.Frame(win)
        outer.pack(fill="both", expand=True, padx=8)
        cv = tk.Canvas(outer, highlightthickness=0)
        sb = ttk.Scrollbar(outer, orient="vertical", command=cv.yview)
        frame = ttk.Frame(cv)
        frame.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
        cv.create_window((0, 0), window=frame, anchor="nw")
        cv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        cv.pack(fill="both", expand=True)
        vars_ = []
        for i, (zp, d) in enumerate(plan):
            ttk.Label(frame, text=os.path.basename(zp), width=70).grid(row=i, column=0, sticky="w", pady=1)
            v = tk.StringVar(value=d.strftime("%m/%d/%Y"))
            ttk.Entry(frame, textvariable=v, width=12).grid(row=i, column=1, padx=8, pady=1)
            vars_.append(v)
        opts = ttk.Frame(win)
        opts.pack(fill="x", padx=8, pady=6)
        ttk.Label(opts, text="Where should the PDFs go?", style="Header.TLabel").pack(anchor="w")
        layout = tk.StringVar(value=self.cfg.get("zip_layout", "dated"))
        for val, txt in [("dated", "Sort into dated subfolders  (PDF folder\\2026-12-03\\)  - recommended"),
                         ("perzip", "One subfolder per zip  (short name: date + first words of the zip name)"),
                         ("flat", "Straight into the PDF folder")]:
            ttk.Radiobutton(opts, text=txt, value=val, variable=layout).pack(anchor="w", padx=12)
        nested = tk.BooleanVar(value=True)
        ttk.Checkbutton(opts, text="Also open zips found inside zips", variable=nested).pack(anchor="w", pady=(4, 0))
        archive = tk.BooleanVar(value=self.cfg.get("zip_archive", False))
        ttk.Checkbutton(opts, text=f"Move processed zips into  PDF folder\\{ZIPS_DONE_DIR}  afterwards", variable=archive).pack(anchor="w")

        def go():
            dates = []
            for v in vars_:
                dd = parse_date(v.get())
                if not dd:
                    self.sfx.play("buzz")
                    messagebox.showerror(APP_TITLE, f"Couldn't read the date '{v.get()}'.", parent=win)
                    return
                dates.append(dd)
            self.cfg["zip_layout"], self.cfg["zip_archive"] = layout.get(), archive.get()
            save_config(self.cfg)
            win.destroy()
            self._extract_zips([(p[0], dd) for p, dd in zip(plan, dates)], layout.get(), nested.get(), archive.get())

        bf = ttk.Frame(win)
        bf.pack(fill="x", padx=8, pady=8)
        ttk.Button(bf, text="📦 Extract", style="Accent.TButton", command=go).pack(side="left")
        ttk.Button(bf, text="Cancel", command=win.destroy).pack(side="left", padx=6)

    def _zip_dest(self, zp, d, layout):
        if layout == "dated":
            return os.path.join(self.folder, d.strftime("%Y-%m-%d"))
        if layout == "perzip":
            words = re.sub(r"[^A-Za-z0-9 ]+", " ", os.path.splitext(os.path.basename(zp))[0]).split()
            short = " ".join(words[:4])[:30].strip() or "zip"
            return os.path.join(self.folder, safe_folder_name(f"{d:%Y-%m-%d} {short}"))
        return self.folder

    def _extract_one(self, zf, d, dest, nested, counters, depth=0):
        for info in zf.infolist():
            if info.is_dir():
                continue
            base = os.path.basename(info.filename.replace("\\", "/"))
            low = base.lower()
            if not base or base.startswith("._") or "__macosx" in info.filename.lower():
                continue
            if low.endswith(".zip") and nested and depth < 2:
                try:
                    with zf.open(info) as raw:
                        inner = zipfile.ZipFile(io.BytesIO(raw.read()))
                    d2 = self._date_from_name(base) or d
                    self._extract_one(inner, d2, dest, nested, counters, depth + 1)
                    counters["nested"] += 1
                except Exception as ex:
                    counters["errs"].append(f"{base}: {ex}")
                continue
            if not low.endswith(".pdf"):
                counters["skipped"] += 1
                continue
            os.makedirs(lp(dest), exist_ok=True)
            out = unique_path(os.path.join(dest, base))
            with zf.open(info) as src, open(lp(out), "wb") as fh:
                shutil.copyfileobj(src, fh)
            try:
                key = os.path.relpath(out, self.folder).lower()
                self.zip_dates[key] = d.strftime("%m/%d/%Y")
            except ValueError:
                pass
            counters["files"].append(out)

    def _extract_zips(self, items, layout="dated", nested=True, archive=False):
        counters = {"files": [], "skipped": 0, "nested": 0, "errs": []}
        moved = 0
        for k, (zp, d) in enumerate(items):
            self.set_status(f"Extracting {k + 1}/{len(items)}: {os.path.basename(zp)}")
            self.update_idletasks()
            dest = self._zip_dest(zp, d, layout)
            try:
                with zipfile.ZipFile(lp(zp)) as z:
                    self._extract_one(z, d, dest, nested, counters)
            except Exception as ex:
                counters["errs"].append(f"{os.path.basename(zp)}: {ex}")
                continue
            if archive:
                try:
                    done = os.path.join(self.folder, ZIPS_DONE_DIR)
                    os.makedirs(lp(done), exist_ok=True)
                    shutil.move(lp(zp), lp(unique_path(os.path.join(done, os.path.basename(zp)))))
                    moved += 1
                except Exception as ex:
                    counters["errs"].append(f"Could not archive {os.path.basename(zp)}: {ex}")
        self._save_zip_dates()
        if layout != "flat" and not self.cfg.get("subfolders"):
            self.cfg["subfolders"] = True
            self.sub_var.set(True)
            save_config(self.cfg)
        self.current = None
        self.load_folder(self.folder)
        n = len(counters["files"])
        self.sfx.play("powerup" if n else "buzz")
        msg = f"Extracted {n} PDF(s) from {len(items)} zip(s)"
        if counters["nested"]:
            msg += f" (+{counters['nested']} zip(s) inside zips)"
        msg += "."
        if counters["skipped"]:
            msg += f" {counters['skipped']} non-PDF file(s) ignored."
        if moved:
            msg += f" {moved} zip(s) moved to {ZIPS_DONE_DIR}."
        self.set_status(msg)
        if counters["errs"]:
            messagebox.showwarning(APP_TITLE, "Some items could not be processed:\n\n" + "\n".join(counters["errs"][:20]))
        first = next((self.rel_path(p) for p in counters["files"] if self.rel_path(p) in self.files), None)
        if first:
            self.select_file(first)

    def bulk_set_zip_date(self, clear=False):
        files = self._selected_files()
        if not files:
            messagebox.showinfo(APP_TITLE, "Select one or more files in the list first (Ctrl/Shift-click, or Ctrl+A for all).")
            return
        d = None
        if not clear:
            existing = parse_date(self.zip_dates.get(files[0].lower(), ""))
            d = self._ask_date("Set Zip File Date", f"Set the Zip File Date for {len(files)} selected file(s).", existing)
            if not d:
                return
        for f in files:
            if clear:
                self.zip_dates.pop(f.lower(), None)
            else:
                self.zip_dates[f.lower()] = d.strftime("%m/%d/%Y")
        self._save_zip_dates()
        # write to the tracker for files already named/logged
        by_name = {r["filename"].lower(): r for r in self.records if r.get("filename")}
        bn = lambda f: os.path.basename(f).lower()
        updates = [(by_name[bn(f)].get("_sheet", SHEET_NAME), by_name[bn(f)].get("_row"), "Zip File Date", d if d else "")
                   for f in files if bn(f) in by_name]
        wrote = 0
        if updates:
            try:
                wrote = self.office.set_values(self.tracker_path, updates)
            except Exception as ex:
                messagebox.showwarning(APP_TITLE, f"Dates saved in the app, but the tracker wasn't updated:\n{ex}")
        self.refresh_file_list()
        for f in files:
            if self.file_tree.exists(f):
                self.file_tree.selection_add(f)
        if self.current in files and self.cfg["intake"]:
            self._filling = True
            self.iv["zipdate"].set(d.strftime("%m/%d/%Y") if d else "")
            self._filling = False
        self.sfx.play("coin")
        what = "Cleared" if clear else f"Set {d:%m/%d/%Y} as"
        self.set_status(f"{what} Zip File Date for {len(files)} file(s)"
                        + (f"; updated {wrote} tracker row(s) - save the workbook." if wrote else "; new notices pick it up at intake."))

    def bulk_skip(self):
        files = self._selected_files()
        for f in files:
            self.status[f] = "Skipped"
        if files:
            self.sfx.play("whoosh")
            for f in files:
                self._update_file_row(f)
            self.set_status(f"Skipped {len(files)} file(s).")

    def bulk_pending(self):
        files = self._selected_files()
        for f in files:
            self.status[f] = "Pending"
        if files:
            self.refresh_file_list()
            self.set_status(f"Marked {len(files)} file(s) Pending.")

    def bulk_open(self):
        files = self._selected_files()
        if len(files) > 10 and not messagebox.askyesno(APP_TITLE, f"Open {len(files)} PDFs in your PDF viewer?"):
            return
        for f in files:
            open_external(self.abs_path(f))

    def bulk_move(self):
        files = self._selected_files()
        if not files:
            return
        dest = filedialog.askdirectory(title=f"Move {len(files)} file(s) to…", initialdir=self.folder)
        if not dest:
            return
        self.close_doc()
        batch, errs = [], []
        for f in files:
            src = self.abs_path(f)
            if os.path.normcase(os.path.dirname(src)) == os.path.normcase(dest):
                continue
            try:
                dst = self._move(src, dest, os.path.basename(f))
                batch.append((src, dst))
                self._log(src, dst, None, action="MOVE")
                self.zip_dates.pop(f.lower(), None)
            except Exception as ex:
                errs.append(f"{f}: {ex}")
        if batch:
            self.undo_stack.append(batch)
            self._save_zip_dates()
        self.current = None
        self.load_folder(self.folder)
        self.set_status(f"Moved {len(batch)} file(s) to {dest} (Ctrl+Z to undo).")
        if errs:
            messagebox.showwarning(APP_TITLE, "Some files could not be moved:\n\n" + "\n".join(errs[:15]))

    # ------------------------------------------------------------ split / merge
    def _archive_original(self, path):
        if not self.cfg["keep_originals"]:
            os.remove(lp(path))
            return
        d = os.path.join(self.folder, ORIGINALS_DIR)
        os.makedirs(d, exist_ok=True)
        shutil.move(lp(path), lp(unique_path(os.path.join(d, os.path.basename(path)))))

    def split_pdf(self):
        if not self.doc or not self.current:
            messagebox.showinfo(APP_TITLE, "Open a PDF first.")
            return
        n = self.doc.page_count
        s = simpledialog.askstring(APP_TITLE, f"This PDF has {n} pages.\n\nEnter page ranges, e.g.  1-2, 3, 4-6\n"
                                              "(leave blank for one file per page):", parent=self)
        if s is None:
            return
        ranges = []
        try:
            if not s.strip():
                ranges = [(pg, pg) for pg in range(1, n + 1)]
            else:
                for part in s.split(","):
                    a, _, b = part.strip().partition("-")
                    a, b = int(a), int(b or a)
                    if not (1 <= a <= b <= n):
                        raise ValueError(part)
                    ranges.append((a, b))
        except ValueError:
            self.sfx.play("buzz")
            messagebox.showerror(APP_TITLE, "Couldn't read those page ranges.")
            return
        if not self.cfg["keep_originals"] and not messagebox.askyesno(APP_TITLE, "The original PDF will be deleted after splitting. Continue?"):
            return
        src = self.abs_path(self.current)
        stem = os.path.splitext(os.path.basename(self.current))[0]
        src_dir = os.path.dirname(src)
        made = []
        for a, b in ranges:
            out = fitz.open()
            out.insert_pdf(self.doc, from_page=a - 1, to_page=b - 1)
            label = f"p{a}" if a == b else f"p{a}-{b}"
            path = unique_path(os.path.join(src_dir, f"{stem} - {label}.pdf"))
            out.save(lp(path))
            out.close()
            made.append(self.rel_path(path) or os.path.basename(path))
        self.close_doc()
        self._archive_original(src)
        self.status.pop(self.current, None)
        self.sfx.play("powerup")
        self.current = None
        self.load_folder(self.folder)
        if made and made[0] in self.files:
            self.select_file(made[0])
        self.set_status(f"Split into {len(made)} files" + (" (original moved to _originals)" if self.cfg["keep_originals"] else ""))

    def merge_pdfs(self):
        sel = set(self.file_tree.selection())
        if len(sel) < 2:
            messagebox.showinfo(APP_TITLE, "Ctrl/Shift-click two or more files in the list, then choose Merge.")
            return
        order = [f for f in self.files if f in sel]
        default = os.path.splitext(os.path.basename(order[0]))[0] + " - merged"
        name = simpledialog.askstring(APP_TITLE, "Merge in this order:\n  " + "\n  ".join(order) +
                                      "\n\nName for the merged file:", initialvalue=default, parent=self)
        if not name:
            return
        if not name.lower().endswith(".pdf"):
            name += ".pdf"
        if not self.cfg["keep_originals"] and not messagebox.askyesno(APP_TITLE, "The source PDFs will be deleted after merging. Continue?"):
            return
        self.close_doc()
        out = fitz.open()
        for f in order:
            with fitz.open(lp(self.abs_path(f))) as d:
                out.insert_pdf(d)
        path = unique_path(os.path.join(os.path.dirname(self.abs_path(order[0])), name))
        out.save(lp(path))
        out.close()
        for f in order:
            self._archive_original(self.abs_path(f))
            self.status.pop(f, None)
        self.sfx.play("powerup")
        self.current = None
        self.load_folder(self.folder)
        if self.rel_path(path) in self.files:
            self.select_file(self.rel_path(path))
        self.set_status(f"Merged {len(order)} files into {os.path.basename(path)}")

    # ------------------------------------------------------------ reports
    def open_reports(self, tab=0):
        if not self.folder:
            messagebox.showinfo(APP_TITLE, "Choose a PDF folder first.")
            return
        if tab == 3 and not self.cfg["deadlines"]:
            messagebox.showinfo(APP_TITLE, "Deadline features are turned off in Settings.")
            return
        pdfs = sorted({p for root in self._search_roots() for p in list_pdfs_recursive(root)})
        known = self._known_names()
        by_name = {}
        for p in pdfs:
            by_name.setdefault(os.path.basename(p).lower(), []).append(p)

        win = tk.Toplevel(self)
        win.title("Folder ↔ Tracker Check")
        win.geometry("1250x620")
        nb = ttk.Notebook(win)
        nb.pack(fill="both", expand=True, padx=6, pady=6)

        def make_tab(title, cols, rows, tag_fn=None):
            fr = ttk.Frame(nb, padding=4)
            nb.add(fr, text=f"{title} ({len(rows)})")
            bar = ttk.Frame(fr)
            bar.pack(fill="x", side="bottom", pady=4)
            ttk.Button(bar, text="Export CSV", command=lambda: self._export(title, [c for c, _ in cols], rows)).pack(side="left")
            ttk.Label(bar, text="Double-click a file row to open it.", foreground="#808080").pack(side="left", padx=10)
            tv = ttk.Treeview(fr, columns=[c for c, _ in cols], show="headings")
            for c, w in cols:
                tv.heading(c, text=c)
                tv.column(c, width=w, anchor="w")
            tv.tag_configure("red", background=RED_LT)
            tv.tag_configure("amber", background=AMBER)
            for r in rows:
                tv.insert("", "end", values=r, tags=(tag_fn(r),) if tag_fn else ())
            sb = ttk.Scrollbar(fr, orient="vertical", command=tv.yview)
            tv.configure(yscrollcommand=sb.set)
            sb.pack(side="right", fill="y")
            tv.pack(fill="both", expand=True)
            tv.bind("<Double-1>", lambda e: self._open_from_report(tv))

        not_in = [(os.path.basename(p), os.path.dirname(p)) for p in pdfs if os.path.basename(p).lower() not in known]
        make_tab("PDFs not in Tracker", [("File", 520), ("Folder", 600)], not_in)

        hide_closed = self.hide_closed.get()
        missing = [(r["notice"], r.get("_sheet", ""), r.get("status", ""), r.get("juris", ""), r.get("entity", ""), r["filename"])
                   for r in self.records if r.get("filename") and r["filename"].lower() not in by_name
                   and not (hide_closed and r.get("status", "").lower() == "closed")]
        make_tab("Tracker Rows with No PDF", [("Notice #", 80), ("Tab", 100), ("Status", 100), ("Jurisdiction", 110),
                                              ("Client / Entity", 330), ("Expected File Name", 520)], missing)

        dups = []
        for name, paths in by_name.items():
            if len(paths) > 1:
                dups += [("Same name in 2+ folders", os.path.basename(p), os.path.dirname(p)) for p in paths]
        hashes = {}
        for k, p in enumerate(pdfs):
            if k % 20 == 0:
                self.set_status(f"Checking for duplicates… {k}/{len(pdfs)}")
                self.update_idletasks()
            try:
                hashes.setdefault(file_md5(p), []).append(p)
            except Exception:
                pass
        for paths in hashes.values():
            if len(paths) > 1:
                dups += [("Identical content", os.path.basename(p), os.path.dirname(p)) for p in paths]
        seen = {}
        for r in self.records:
            if r.get("filename"):
                seen.setdefault(r["filename"].lower(), []).append(r["notice"])
        for fn, ns in seen.items():
            if len(ns) > 1:
                dups.append(("Tracker: same file name on notices " + ", ".join(ns), fn, "(tracker)"))
        make_tab("Duplicates", [("Issue", 330), ("File", 450), ("Folder", 400)], dups)

        if self.cfg["deadlines"]:
            dl, warn, today = [], int(self.cfg["deadline_days"]), datetime.date.today()
            for k, p in enumerate(pdfs):
                if k % 10 == 0:
                    self.set_status(f"Scanning deadlines… {k}/{len(pdfs)}")
                    self.update_idletasks()
                try:
                    with fitz.open(p) as d:
                        text, _ = get_pdf_text(d, 2, False)
                except Exception:
                    continue
                fl, _ = extract_fields(text)
                rb = fl.get("respond_by")
                if rb:
                    dl.append((rb.strftime("%m/%d/%Y"), (rb - today).days, fl.get("juris", ""), os.path.basename(p), os.path.dirname(p)))
            dl.sort(key=lambda r: r[1])
            make_tab("Deadlines", [("Respond By", 100), ("Days Left", 80), ("Jurisdiction", 120), ("File", 480), ("Folder", 420)],
                     dl, lambda r: "red" if r[1] < 0 else ("amber" if r[1] <= warn else ""))
        self.set_status(f"Folder check complete: {len(pdfs)} PDFs scanned.")
        try:
            nb.select(min(tab, len(nb.tabs()) - 1))
        except tk.TclError:
            pass

    def _open_from_report(self, tv):
        sel = tv.selection()
        if not sel:
            return
        vals = list(tv.item(sel[0], "values"))
        for i in range(len(vals) - 1):
            p = os.path.join(str(vals[i + 1]), str(vals[i]))
            if os.path.isfile(p):
                open_external(p)
                return

    def _export(self, title, cols, rows):
        p = filedialog.asksaveasfilename(defaultextension=".csv", initialfile=f"{title}.csv", filetypes=[("CSV", "*.csv")])
        if p:
            with open(p, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f)
                w.writerow(cols)
                w.writerows(rows)
            self.set_status(f"Exported {len(rows)} rows to {p}")

    # ------------------------------------------------------------ settings
    def open_settings(self):
        win = tk.Toplevel(self)
        win.title("Preferences")
        win.geometry("640x660")
        win.transient(self)
        nb = ttk.Notebook(win)
        nb.pack(fill="both", expand=True, padx=8, pady=8)
        v = {}

        def tab(name):
            fr = ttk.Frame(nb, padding=10)
            nb.add(fr, text=name)
            return fr

        def chk(parent, key, text):
            v[key] = tk.BooleanVar(value=bool(self.cfg[key]))
            ttk.Checkbutton(parent, text=text, variable=v[key]).pack(anchor="w", pady=3)

        def ent(parent, key, text, width=40):
            row = ttk.Frame(parent)
            row.pack(fill="x", pady=3)
            ttk.Label(row, text=text, width=30).pack(side="left")
            v[key] = tk.StringVar(value=str(self.cfg[key]))
            ttk.Entry(row, textvariable=v[key], width=width).pack(side="left", fill="x", expand=True)

        def radio(parent, key, text, options):
            ttk.Label(parent, text=text, style="Header.TLabel").pack(anchor="w", pady=(8, 2))
            v[key] = tk.StringVar(value=self.cfg[key])
            for val, lbl in options:
                ttk.Radiobutton(parent, text=lbl, value=val, variable=v[key]).pack(anchor="w", padx=12)

        g = tab("General")
        chk(g, "sound", "🔊 Sound effects")
        chk(g, "streaks", "🔥 Streaks & level-ups")
        chk(g, "map", "🗺 Show the Map tab")
        chk(g, "dashboard", "📊 Show the Dashboard tab")
        chk(g, "auto_suggest", "Auto-suggest a tracker match when a PDF opens")
        chk(g, "auto_advance", "Jump to the next pending file after renaming")
        chk(g, "auto_name", "💡 Suggest a full file name automatically when a PDF opens")
        chk(g, "show_timing", "⏱ Show timing in the status bar (open / draw / read / match) - for troubleshooting speed")
        chk(g, "hide_closed", "Hide Closed notices in lists and reports")
        ttk.Button(g, text="🎓 Restart the tutorial", command=lambda: (win.destroy(), self.start_tutorial())).pack(anchor="w", pady=(6, 0))
        ent(g, "initials", "Your initials (for review notes):", 8)

        i = tab("Intake")
        chk(i, "intake", "Show the New Notice Intake tab (read fields from the PDF)")
        chk(i, "auto_number", "Auto-assign the next Notice # (highest on all tabs + 1)")
        chk(i, "ocr", "Allow OCR for scanned PDFs - on demand with the 🔍 OCR button (requires Tesseract-OCR)")
        chk(i, "deadlines", "Deadline extraction & warnings")
        ent(i, "deadline_days", "Warn when due within (days):", 8)

        f = tab("Filing")
        radio(f, "dest_mode", "Where renamed files go", [("same", "Stay in the same folder"),
                                                          ("renamed", "Move to a \\Renamed subfolder"),
                                                          ("juris_entity", "File into \\Jurisdiction\\Entity folders"),
                                                          ("asset_juris", "File into \\Asset Class\\Jurisdiction folders (final package layout)")])
        ent(f, "filing_root", "Filing root (blank = PDF folder):")
        ttk.Button(f, text="Browse…", command=lambda: v["filing_root"].set(filedialog.askdirectory(parent=win) or v["filing_root"].get())).pack(anchor="e")
        chk(f, "subfolders", "Show PDFs in subfolders of the PDF folder (e.g. dated zip folders)")
        chk(f, "keep_originals", "Split / merge: keep source PDFs in _originals (off = delete them)")

        x = tab("Excel & Outlook")
        radio(x, "autosave", "Save the tracker automatically", [("change", "A few seconds after each change (recommended)"),
                                                                  ("interval", "On a timer"), ("off", "Off - I'll press 💾 / Ctrl+S")])
        ent(x, "autosave_delay", "Seconds after a change:", 6)
        ent(x, "autosave_minutes", "Timer (minutes):", 6)
        chk(x, "fill_link", "Write the file link into the tracker's Link column after renaming")
        radio(x, "link_style", "Link style", [("hyperlink", "Clickable 'Open PDF' hyperlink"), ("path", "Plain file path")])
        ttk.Separator(x).pack(fill="x", pady=8)
        chk(x, "outlook", "Enable Outlook escalation drafts")
        ent(x, "escalate_threshold", "Escalation threshold ($):", 12)
        ent(x, "pg_to", "PG email To:")
        ent(x, "pg_cc", "PG email CC:")
        radio(x, "draft_mode", "Draft behaviour", [("display", "Open the draft on screen"), ("save", "Save quietly to the Drafts folder")])
        if not self.office.available:
            ttk.Label(x, text="pywin32 is not installed - Excel/Outlook features are unavailable.\n"
                              "Run:  py -m pip install pywin32   then rebuild.", foreground=RED).pack(anchor="w", pady=6)

        sc = tab("Shortcuts")
        ttk.Label(sc, text="Map your own keyboard shortcuts for renaming, skipping, moving between files and more.",
                  wraplength=520).pack(anchor="w", pady=(4, 8))
        ttk.Button(sc, text="⌨ Edit keyboard shortcuts…", command=lambda: self.open_shortcuts(win)).pack(anchor="w")
        b = tab("Batch")
        chk(b, "batch_confirm", "Show a review list before batch renaming")
        ent(b, "batch_min_score", "Minimum match score:", 8)
        ent(b, "batch_pages", "Pages to read per PDF:", 8)
        chk(b, "batch_ocr", "Use OCR during batch scans (much slower)")
        ttk.Label(b, text="Scoring: Letter ID +10, Account # +6, Entity name +5, Notice # in file name +4,\n"
                          "Notice # in text +2, Jurisdiction +1.  10 = at least a Letter ID match.",
                  foreground="#595959").pack(anchor="w", pady=6)

        def save():
            for k, var in v.items():
                val = var.get()
                if k in ("deadline_days", "batch_min_score", "batch_pages", "autosave_delay", "autosave_minutes"):
                    try:
                        val = int(val)
                    except ValueError:
                        val = DEFAULTS[k]
                elif k == "escalate_threshold":
                    val = to_float(val) or DEFAULTS[k]
                self.cfg[k] = val
            self._set_sound(self.cfg["sound"])
            self.hide_closed.set(self.cfg["hide_closed"])
            self._apply_intake_visibility()
            save_config(self.cfg)
            self.refresh_matches()
            self.validate()
            win.destroy()
            self.set_status("Settings saved.")

        bf = ttk.Frame(win)
        bf.pack(fill="x", padx=8, pady=(0, 8))
        ttk.Button(bf, text="Save", style="Accent.TButton", command=save).pack(side="right")
        ttk.Button(bf, text="Cancel", command=win.destroy).pack(side="right", padx=6)

    # ------------------------------------------------------------ close
    def _excel_poll(self):
        """Run callbacks for background Excel jobs on the screen thread; show a small 'working' hint."""
        try:
            q = self.__dict__.get("_ui_q")
            while q is not None and not q.empty():
                kind, fname, text, note, t_read = q.get_nowait()
                if kind == "text" and fname == self.current:
                    self._analyze_with_text(fname, text, note, t_read)
            for cb, res, err in self.office.poll():
                try:
                    cb(res, err)
                except Exception:
                    pass
            if hasattr(self, "save_lbl"):
                if self.office.busy:
                    self.save_lbl.config(text="⏳ updating Excel…", fg="#7F6000")
                elif self.save_lbl.cget("text").startswith("⏳"):
                    self.save_lbl.config(text="✔ Excel up to date", fg=OK_GREEN)
        finally:
            self.after(60, self._excel_poll)

    def _autosave_tick(self):
        try:
            mode = self.cfg.get("autosave", "change")
            ob = self.office
            if mode != "off" and getattr(ob, "dirty", False) and self.tracker_path:
                now = datetime.datetime.now().timestamp()
                due = (mode == "change" and now - getattr(ob, "last_write", now) >= int(self.cfg.get("autosave_delay", 5))) or \
                      (mode == "interval" and now - getattr(self, "_last_save", 0) >= 60 * int(self.cfg.get("autosave_minutes", 5)))
                if due and not getattr(self, "_batch_running", False) and not self.office.busy:
                    self.save_tracker(quiet=True)
        finally:
            self.after(3000, self._autosave_tick)

    def save_tracker(self, quiet=False):
        if getattr(self, "_saving", False):
            return
        self._saving = True
        self._last_save = datetime.datetime.now().timestamp()

        def done(res, err):
            self._saving = False
            if err is None:
                self.save_lbl.config(text=f"💾 Tracker saved {datetime.datetime.now():%I:%M %p}".replace(" 0", " "), fg=OK_GREEN)
                if not quiet:
                    self.set_status("Tracker saved in Excel.")
            else:
                self.save_lbl.config(text="⚠ Tracker not saved", fg=RED)
                if not quiet:
                    messagebox.showerror(APP_TITLE, f"Could not save the tracker:\n{err}")
        self.office.submit("save", self.tracker_path, callback=done)      # saves in the background

    # ---- remember Skipped / Renamed per folder
    def _status_path(self):
        return os.path.join(self.folder, STATUS_NAME) if self.folder else ""

    def _load_saved_status(self):
        try:
            with open(lp(self._status_path()), "r", encoding="utf-8") as f:
                return {k.lower(): v for k, v in json.load(f).items()}
        except Exception:
            return {}

    def _save_status(self):
        if not self.folder:
            return
        keep = {f.lower(): v for f, v in self.status.items() if v in ("Skipped", "Renamed")}
        try:
            with open(lp(self._status_path()), "w", encoding="utf-8") as f:
                json.dump(keep, f, indent=1)
        except Exception:
            pass

    def on_close(self):
        if self.tracker_path and (self.office.busy or self.office.dirty) and self.cfg.get("autosave", "change") != "off":
            try:
                self.set_status("Saving the tracker…")
                self.update_idletasks()
                self.office.save(self.tracker_path)        # waits for queued Excel jobs, then saves
            except Exception:
                pass
        self._save_status()
        self.close_doc()
        self.cfg.update({"folder": self.folder, "tracker": self.tracker_path, "zoom": self.zoom,
                         "hide_closed": self.hide_closed.get()})
        save_config(self.cfg)
        self.destroy()


if __name__ == "__main__":
    RenamerApp().mainloop()
