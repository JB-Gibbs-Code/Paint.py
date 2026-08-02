"""
Organizer.py
============
A desktop clone of the "Organizer v2.8" single-page HTML/JS app, built with
Python's standard-library tkinter (plus Pillow for the Paint tab's raster
graphics and PNG export).

FEATURES (mirrors the HTML version)
------------------------------------
  * Multiple tabs; each tab is one of: Excel (spreadsheet), Word (rich
    text), or Paint (raster canvas).
  * Tabs can be added, renamed, duplicated, deleted, and reordered
    (right-click a tab).
  * Excel tabs: editable grid, cell background fill colors + a shade
    slider to lighten/darken the last picked color, insert/delete rows
    and columns (right-click a row/column header), a format painter that
    copies fill colors from one range onto another.
  * Word tabs: bold/italic/underline, font family & size, text color,
    bulleted/numbered lists, alignment, clear formatting, and a format
    painter that copies character formatting.
  * Paint tabs: freehand draw, line, rectangle, ellipse, flood fill,
    eraser, text tool, rectangular select + copy/paste/move, adjustable
    brush size, a color palette with a shade slider, and "Save as PNG".
  * Undo / Redo, per tab.
  * File menu: Save All, Save Current, Export ".organizer" (JSON) file,
    Import ".organizer" file, Clear Current Tab, Clear All Tabs.
  * Autosaves every 30 seconds to a local JSON file (organizer_data.json,
    next to this script) plus Ctrl+S, mirroring the HTML version's use of
    localStorage + "Save Updated Copy".

Requires: Pillow  ->  pip install pillow
Optional (enables Open/Save As for Excel .xlsx and Word .docx/.doc files):
    openpyxl    ->  pip install openpyxl
    python-docx ->  pip install python-docx
    pywin32     ->  pip install pywin32   (legacy .doc only; also needs a
                                            locally installed copy of MS Word,
                                            which is driven via COM automation
                                            purely to convert .doc <-> .docx)
(csv/.txt import-export and Paint's PNG/JPG/BMP open & save work with no
extra packages beyond Pillow; the Excel/Word tabs' Open/Save As buttons
fall back to .csv / .txt respectively when openpyxl/python-docx aren't
installed, and the Word tab's .doc option simply doesn't appear unless
both python-docx and pywin32 are present.)

Known simplifications vs. the HTML original (documented rather than
hidden, in the same spirit as the HTML file's own inline caveats):
  * Word formatting is stored as one combined "look" per text run rather
    than independently-overlapping bold/italic/font/color tags, since
    tkinter Text tags don't merge conflicting font options. Toggling a
    style on a selection that already mixes several styles will make the
    whole selection uniform, rather than a per-character toggle.
  * Column/row resizing is done via a dialog (Insert/Delete/Set Size),
    not click-and-drag, to keep the grid implementation manageable.
"""

# ============================================================
# AUDIO PYTHON  — pin this program to the Python that has the
# audio packages (sounddevice, numpy, SpeechRecognition, pyttsx3)
# installed.  Windows may launch .py files with a different Python
# (e.g. 3.14) that has no audio packages; if so, relaunch ourselves
# with the right one BEFORE importing anything heavy.
#
# Set AUDIO_PYTHON to your audio Python's pythonw.exe (no console) or
# python.exe.  Leave as None / a missing path to use whatever Python
# opens the file (the relaunch is simply skipped in that case, so the
# program still starts normally on any machine).
#
# NOTE: This uses subprocess.Popen, NOT a shebang line — a shebang as
# the first line breaks double-click launching on Windows (py.exe reads
# it, fails to resolve the Unix path, and exits before any code runs).
# ============================================================
AUDIO_PYTHON = r"C:\Users\PC\AppData\Local\Programs\Python\Python312\pythonw.exe"

import sys as _sys, os as _os, subprocess as _sub
if AUDIO_PYTHON and _os.path.exists(AUDIO_PYTHON):
    if _os.path.normcase(_sys.executable) != _os.path.normcase(AUDIO_PYTHON):
        try:
            _sub.Popen([AUDIO_PYTHON] + _sys.argv)
            _sys.exit(0)
        except Exception:
            pass   # if relaunch fails, fall through and run under current Python
del _sys, _os, _sub

import base64
import calendar as pycalendar
import copy
import difflib
import io
import json
import math
import os
import shutil
import subprocess
import tempfile
import threading
import re
import string
from html.parser import HTMLParser
import sys
import time
import uuid
from datetime import date, datetime, timedelta
import tkinter as tk
from tkinter import ttk, filedialog, colorchooser, messagebox, simpledialog

try:
    from PIL import Image, ImageDraw, ImageFont, ImageGrab
    PIL_OK = True
except ImportError:
    PIL_OK = False

try:
    import fitz  # PyMuPDF
    FITZ_OK = True
except ImportError:
    FITZ_OK = False

try:
    import openpyxl
    from openpyxl.styles import PatternFill
    OPENPYXL_OK = True
except ImportError:
    OPENPYXL_OK = False

try:
    import docx  # python-docx
    from docx.shared import Pt, RGBColor
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

try:
    import win32com.client  # pywin32 -- drives a local, installed MS Word
    WIN32COM_OK = True
except ImportError:
    WIN32COM_OK = False

try:
    import win32clipboard  # pywin32 -- reads the "HTML Format" clipboard
                             # data that real Excel (and Sheets, etc.) puts
                             # alongside plain text on every copy, so a
                             # paste into the Excel tab can bring each
                             # cell's background color along with its text.
    WIN32CLIP_OK = True
except ImportError:
    WIN32CLIP_OK = False

# ── audio packages for the Chat tab's Voice button (all optional) ──────────
try:
    import speech_recognition as sr
    SR_OK = True
except Exception:
    sr = None
    SR_OK = False
try:
    import pyttsx3
    PYTTSX3_OK = True
except Exception:
    pyttsx3 = None
    PYTTSX3_OK = False
# sounddevice + numpy are the PREFERRED capture backend (ship wheels for
# current Python versions; PyAudio's official wheels stop at 3.12).
try:
    import sounddevice as _sd
    import numpy as _np
    SD_OK = True
except Exception:
    _sd = None
    _np = None
    SD_OK = False

# ── optional system-info packages for the BIOS/hardware report ──────────────
import platform as _platform
import socket as _socket
try:
    import psutil as _psutil
    PSUTIL_OK = True
except Exception:
    _psutil = None
    PSUTIL_OK = False
try:
    import wmi as _wmi_mod
    WMI_OK = True
except Exception:
    _wmi_mod = None
    WMI_OK = False

# ── optional OCR (image-to-text) for making pictures searchable ─────────────
# pytesseract is a thin wrapper around the separately-installed Tesseract
# engine (tesseract.exe). We auto-detect the engine at the usual Windows
# install paths so the user rarely has to configure anything.
try:
    import pytesseract as _pytess
    PYTESS_OK = True
except Exception:
    _pytess = None
    PYTESS_OK = False

def _locate_tesseract():
    """Point pytesseract at tesseract.exe. Returns True if the engine is
    usable. Tries PATH first, then the common UB-Mannheim install dirs."""
    if not PYTESS_OK:
        return False
    candidates = [
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        os.path.expanduser(r"~\AppData\Local\Programs\Tesseract-OCR\tesseract.exe"),
        os.path.expanduser(r"~\AppData\Local\Tesseract-OCR\tesseract.exe"),
    ]
    # If tesseract is already on PATH, pytesseract's default "tesseract" works.
    try:
        _pytess.get_tesseract_version()
        return True
    except Exception:
        pass
    for path in candidates:
        if os.path.exists(path):
            _pytess.pytesseract.tesseract_cmd = path
            try:
                _pytess.get_tesseract_version()
                return True
            except Exception:
                continue
    return False

TESSERACT_OK = _locate_tesseract()

# audio tuning (from GW Computer)
_SAMPLE_RATE       = 16000
_LISTEN_SECONDS    = 5
_CALIBRATE_SECONDS = 1.5
_SILENCE_MARGIN    = 2.5
_SILENCE_FLOOR     = 30.0
_WAKE_WORD         = "computer"
_WAKE_WORD_FUZZY   = 0.75
_TTS_RATE          = 180
_TTS_VOLUME        = 1.0


def _ensure_package(import_name, pip_name=None, timeout=60):
    """On-demand auto-install: try to import a package, and if it's
    missing, run one `pip install` for it before giving up. Deliberately
    NEVER called at startup/import time -- only from a button click, after
    the person has already agreed to wait, so a slow or absent internet
    connection can never delay the app's window from appearing. Always
    safe to call: if pip fails for any reason, this just returns False and
    every caller already has a graceful fallback for that."""
    import importlib
    try:
        importlib.import_module(import_name)
        return True
    except ImportError:
        pass
    try:
        subprocess.run([sys.executable, "-m", "pip", "install", "--quiet",
                         "--disable-pip-version-check", pip_name or import_name],
                        timeout=timeout, capture_output=True, check=False)
    except Exception:
        return False
    try:
        importlib.import_module(import_name)
        return True
    except ImportError:
        return False


def _ensure_package_interactive(parent, import_name, pip_name=None, feature_label=None):
    """Ask the person before installing anything (needs internet + a few
    seconds), then actually do it and refresh the matching *_OK flag. Used
    right before an Open/Save As that needs a package that isn't there
    yet, instead of blocking app startup for it."""
    pip_name = pip_name or import_name
    if not messagebox.askyesno(
            "Package needed",
            "%s requires the '%s' package, which isn't installed.\n\n"
            "Install it now with pip? This needs an internet connection "
            "and may take a few seconds." % (feature_label or import_name, pip_name)):
        return False
    parent.configure(cursor="watch")
    parent.update_idletasks()
    try:
        ok = _ensure_package(import_name, pip_name=pip_name)
    finally:
        parent.configure(cursor="")
    if not ok:
        messagebox.showerror("Install failed",
                              "Could not install '%s'. Check your internet connection, or install it "
                              "manually with:\n\"%s\" -m pip install %s" % (pip_name, sys.executable, pip_name))
    return ok


def _try_enable_openpyxl(parent, feature_label="This"):
    """If openpyxl isn't already available, offer to install it right now
    (see _ensure_package_interactive) and, if that succeeds, actually
    import it into this module so OPENPYXL_OK-gated code paths work for
    the rest of this run without needing a restart."""
    global OPENPYXL_OK, openpyxl, PatternFill
    if OPENPYXL_OK:
        return True
    if not _ensure_package_interactive(parent, "openpyxl", feature_label=feature_label):
        return False
    import openpyxl
    from openpyxl.styles import PatternFill
    OPENPYXL_OK = True
    return True


def _try_enable_docx(parent, feature_label="This"):
    """Same idea as _try_enable_openpyxl, for python-docx."""
    global DOCX_OK, docx, Pt, RGBColor
    if DOCX_OK:
        return True
    if not _ensure_package_interactive(parent, "docx", pip_name="python-docx", feature_label=feature_label):
        return False
    import docx
    from docx.shared import Pt, RGBColor
    DOCX_OK = True
    return True


def _try_enable_win32com(parent, feature_label="This"):
    """Same idea again, for pywin32 (also needs MS Word actually installed
    locally -- pip alone can't fix that part, so this can still leave
    WIN32COM_OK False even after a successful install)."""
    global WIN32COM_OK, win32com
    if WIN32COM_OK:
        return True
    if not _ensure_package_interactive(parent, "win32com.client", pip_name="pywin32", feature_label=feature_label):
        return False
    import win32com.client
    WIN32COM_OK = True
    return True


def _try_enable_win32clipboard(parent, feature_label="This"):
    """Same idea again, for the win32clipboard half of pywin32 -- this is
    what lets a paste into the Excel tab read the 'HTML Format' clipboard
    data Excel/Sheets/browsers put there, so background colors can come
    along with the text."""
    global WIN32CLIP_OK, win32clipboard
    if WIN32CLIP_OK:
        return True
    if not _ensure_package_interactive(parent, "win32clipboard", pip_name="pywin32", feature_label=feature_label):
        return False
    import win32clipboard
    WIN32CLIP_OK = True
    return True


_asked_win32clip_install = False


def _maybe_offer_win32clipboard_install(parent):
    """The first time a paste in the Excel tab looks like it came from
    OUTSIDE the app (not our own last copy) -- i.e. the moment cell colors
    would actually matter -- offer to install 'pywin32' if it's missing.
    Only asks once per run either way, so it never nags on every paste."""
    global _asked_win32clip_install
    if WIN32CLIP_OK or _asked_win32clip_install:
        return
    _asked_win32clip_install = True
    _try_enable_win32clipboard(parent, feature_label="Bringing cell background colors along when pasting from Excel/Sheets")


import csv as _csv_mod

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_OK = True
except ImportError:
    DND_OK = False

# --------------------------------------------------------------------------
# Constants
# --------------------------------------------------------------------------

APP_TITLE = "Gibbs Organizer - Groundworks"
STORAGE_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Gibbs_Organizer.json")
BACKUP_FILE = STORAGE_FILE + ".bak"
MAX_HISTORY = 50
AUTOSAVE_MS = 30000

DEFAULT_ROWS = 50
DEFAULT_COLS = 16
DEFAULT_COL_WIDTH = 10   # characters, for an Entry widget (legacy, unused after pixel-based resize)
DEFAULT_ROW_HEIGHT = 1
DEFAULT_COL_PX = 90
DEFAULT_ROW_PX = 24
HEADER_COL_PX = 44

PAINT_W, PAINT_H = 900, 550

PALETTE = [
    "", "#ffffff", "#000000", "#e03131", "#f08c00", "#ffd43b", "#40c057",
    "#1a73e8", "#7048e8", "#e64980", "#adb5bd", "#495057", "#a52a2a",
]

DEFAULT_FONT_FAMILY = "Segoe UI"
DEFAULT_FONT_SIZE = 11

# Common Windows TrueType filenames for the font-family names offered in
# pickers (Word tab's family combobox, Paint tab's text-tool font combobox).
# ImageFont.truetype() needs an actual filename, not just a display name.
FONT_FILE_MAP = {
    "Arial": "arial.ttf",
    "Segoe UI": "segoeui.ttf",
    "Times New Roman": "times.ttf",
    "Georgia": "georgia.ttf",
    "Courier New": "cour.ttf",
    "Comic Sans MS": "comic.ttf",
}

PAINT_TEXT_FONT_CHOICES = ["Arial", "Segoe UI", "Times New Roman", "Georgia", "Courier New", "Comic Sans MS"]
PAINT_TEXT_SIZE_CHOICES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 60, 72, 96]
# Same two lists, shared by the Word and PDF tabs' font pickers too (kept as
# a second name since "PAINT_..." is what this originated as, but it's the
# one common list every tab's font picker now offers).
TEXT_FONT_CHOICES = PAINT_TEXT_FONT_CHOICES
TEXT_SIZE_CHOICES = PAINT_TEXT_SIZE_CHOICES


def load_named_font(family, size):
    """Resolve a font-picker family name (see FONT_FILE_MAP) to an actual
    PIL TrueType font, with graceful fallbacks if that family isn't
    installed on this machine. Shared by the Paint and PDF tabs' text
    tools so picking "Arial" in either one means the same font file."""
    if not PIL_OK:
        return None
    candidates = []
    if family in FONT_FILE_MAP:
        candidates.append(FONT_FILE_MAP[family])
    candidates.append(family.replace(" ", "") + ".ttf")
    candidates.append("arial.ttf")
    for fname in candidates:
        try:
            return ImageFont.truetype(fname, max(1, int(size)))
        except Exception:
            continue
    return ImageFont.load_default()


# ---- date / US federal holiday utilities (ported from GW_ProjectTracker.py,
# used by the Calendar tab) ----
def is_payday(d):
    """Every-other Friday starting Friday, Jan 9, 2026 (same rule as the
    source Groundworks tracker)."""
    base = date(2026, 1, 9)
    if d < base or d.weekday() != 4:  # Friday
        return False
    return ((d - base).days % 14) == 0


def nth_weekday(year, month, weekday, n):
    """weekday: 0=Mon .. 6=Sun. e.g. nth_weekday(2026,1,0,3) -> 3rd Monday
    in Jan (MLK Day)."""
    c = pycalendar.Calendar(firstweekday=0)
    count = 0
    for d in c.itermonthdates(year, month):
        if d.month != month:
            continue
        if d.weekday() == weekday:
            count += 1
            if count == n:
                return d
    return None


def last_weekday(year, month, weekday):
    c = pycalendar.Calendar(firstweekday=0)
    last = None
    for d in c.itermonthdates(year, month):
        if d.month == month and d.weekday() == weekday:
            last = d
    return last


def observed(d):
    """Fixed-date holiday landing on Sat -> observed Friday; Sun -> observed Monday."""
    if d.weekday() == 5:
        return d - timedelta(days=1)
    if d.weekday() == 6:
        return d + timedelta(days=1)
    return d


def us_federal_holidays_for_year(year):
    h = {}
    h[observed(date(year, 1, 1))] = "New Year's Day"
    h[nth_weekday(year, 1, 0, 3)] = "Martin Luther King Jr. Day"
    h[nth_weekday(year, 2, 0, 3)] = "Presidents Day"
    h[last_weekday(year, 5, 0)] = "Memorial Day"
    h[observed(date(year, 6, 19))] = "Juneteenth"
    h[observed(date(year, 7, 4))] = "Independence Day"
    h[nth_weekday(year, 9, 0, 1)] = "Labor Day"
    h[nth_weekday(year, 10, 0, 2)] = "Columbus Day"
    h[observed(date(year, 11, 11))] = "Veterans Day"
    h[nth_weekday(year, 11, 3, 4)] = "Thanksgiving"
    h[observed(date(year, 12, 25))] = "Christmas Day"
    return {k: v for k, v in h.items() if k is not None}


def nice_time(dt):
    hour = dt.strftime("%I").lstrip("0") or "12"
    minute = dt.strftime("%M")
    ampm = dt.strftime("%p").lower()
    return "%s:%s%s" % (hour, minute, ampm)


# Seed reminders (from QC_Reminder.py) for the very first Groundworks tab a
# fresh install gets -- manually-added Groundworks tabs start empty, same as
# every other tab type starts blank.
SEED_REMINDERS = [
    {"id": "e0b3809d-bb56-4d8a-b796-4d0cd513778f", "datetime_iso": "2026-01-30T16:11:07.701624",
     "date": "2026-01-30", "time": "4:11pm",
     "description": "Remember to double check items get saved to shared folders in teams."},
    {"id": "e71e9991-3c84-42a4-93e0-44dac1250e93", "datetime_iso": "2026-01-30T16:11:52.694618",
     "date": "2026-01-30", "time": "4:11pm",
     "description": "remember, for revisions, make sure to check the pdfs before you attach and send, so you aren't sending old attachments."},
    {"id": "9537c04c-7136-407e-8028-4a303bc146f3", "datetime_iso": "2026-01-30T16:13:19.926499",
     "date": "2026-01-30", "time": "4:13pm",
     "description": "remembe to check that bizwiz notes, send to engineering, and completed, are all done in bizwiz."},
    {"id": "9de962a1-cb26-4d50-ad63-9e96e9289b9b", "datetime_iso": "2026-01-30T16:14:00.407205",
     "date": "2026-01-30", "time": "4:14pm",
     "description": "remember to push all projects through bizwiz, sometimes there are duplicates for electrical, those get pushed through too."},
]



def col_letter(idx):
    """0-based column index -> spreadsheet-style letters (A, B, ... Z, AA...)."""
    s = ""
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = string.ascii_uppercase[rem] + s
    return s


def _letters_to_col_index(letters):
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


_CELL_REF_RE = re.compile(r"[A-Za-z]+[0-9]+")
_SUM_RE = re.compile(r"SUM\(\s*([A-Za-z]+[0-9]+)\s*:\s*([A-Za-z]+[0-9]+)\s*\)", re.IGNORECASE)


def _parse_cell_ref(ref):
    m = re.match(r"^([A-Za-z]+)([0-9]+)$", ref)
    if not m:
        return None
    return int(m.group(2)) - 1, _letters_to_col_index(m.group(1))


def format_number(v):
    """Render a computed formula result the way a spreadsheet would: whole
    numbers with no trailing '.0', others trimmed to a reasonable precision."""
    if isinstance(v, str):
        return v
    try:
        f = float(v)
    except (TypeError, ValueError):
        return str(v)
    if f == int(f) and abs(f) < 1e15:
        return str(int(f))
    return ("%.6f" % f).rstrip("0").rstrip(".")


def default_cell_format():
    return {
        "numFormat": "General", "decimals": 2,
        "hAlign": "left", "vAlign": "center",
        "fontFamily": DEFAULT_FONT_FAMILY, "fontSize": 10, "bold": False, "italic": False,
        "underline": False, "fontColor": "#000000",
        "borderStyle": "thin", "borderColor": "#999999",
    }


def apply_number_format(value, fmt):
    """Render a cell's evaluated value according to its Number-tab format
    (General/Number/Currency/Percentage/Text), the way Excel's Format Cells
    dialog would."""
    numfmt = fmt.get("numFormat", "General")
    if numfmt == "Text":
        return str(value)
    try:
        f = float(value)
    except (TypeError, ValueError):
        return str(value)
    dec = int(fmt.get("decimals", 2))
    if numfmt == "Number":
        return "{:,.{}f}".format(f, dec)
    if numfmt == "Currency":
        return "${:,.{}f}".format(f, dec)
    if numfmt == "Percentage":
        return "{:.{}f}%".format(f * 100, dec)
    return format_number(f)


def evaluate_cell(tab, row, col, visiting=None):
    """Evaluate the cell at (row, col): plain text/numbers pass through as
    numbers where possible, and anything starting with '=' is evaluated as
    a formula (supporting +-*/, parentheses, other cell references, and
    SUM(a:b) ranges), recursively, with a circular-reference guard."""
    visiting = visiting or frozenset()
    key = (row, col)
    raw = tab.get("cells", {}).get("%d_%d" % (row, col), "")
    if not isinstance(raw, str) or not raw.startswith("="):
        if raw == "" or raw is None:
            return 0
        try:
            return float(raw)
        except (TypeError, ValueError):
            return raw
    if key in visiting:
        return "#CIRCULAR"
    return _evaluate_formula(raw[1:], tab, visiting | {key})


class _FormulaError(Exception):
    def __init__(self, code):
        super().__init__(code)
        self.code = code


def _evaluate_formula(expr, tab, visiting):
    def replace_sum(m):
        a, b = _parse_cell_ref(m.group(1)), _parse_cell_ref(m.group(2))
        if a is None or b is None:
            return "0"
        r0, c0 = a
        r1, c1 = b
        total = 0.0
        for r in range(min(r0, r1), max(r0, r1) + 1):
            for c in range(min(c0, c1), max(c0, c1) + 1):
                v = evaluate_cell(tab, r, c, visiting)
                if isinstance(v, str) and v.startswith("#"):
                    raise _FormulaError(v)
                try:
                    total += float(v)
                except (TypeError, ValueError):
                    pass
        return repr(total)

    def replace_ref(m):
        ref = _parse_cell_ref(m.group(0))
        if ref is None:
            return m.group(0)
        v = evaluate_cell(tab, ref[0], ref[1], visiting)
        if isinstance(v, str) and v.startswith("#"):
            raise _FormulaError(v)
        try:
            return repr(float(v))
        except (TypeError, ValueError):
            return "0"

    try:
        expr = _SUM_RE.sub(replace_sum, expr)
        expr = _CELL_REF_RE.sub(replace_ref, expr)
    except _FormulaError as fe:
        return fe.code

    try:
        result = eval(expr, {"__builtins__": {}}, {})
    except ZeroDivisionError:
        return "#DIV/0"
    except Exception:
        return "#ERROR"
    if isinstance(result, bool) or not isinstance(result, (int, float)):
        return "#ERROR"
    return result


def shade_color(hexcolor, amount):
    """Lighten (amount>0) or darken (amount<0) a hex color. amount in -100..100."""
    if not hexcolor:
        return hexcolor
    hexcolor = hexcolor.lstrip("#")
    if len(hexcolor) != 6:
        return "#" + hexcolor
    r, g, b = (int(hexcolor[i:i + 2], 16) for i in (0, 2, 4))
    amount = max(-100, min(100, amount)) / 100.0
    if amount >= 0:
        r = r + (255 - r) * amount
        g = g + (255 - g) * amount
        b = b + (255 - b) * amount
    else:
        r = r * (1 + amount)
        g = g * (1 + amount)
        b = b * (1 + amount)
    return "#%02x%02x%02x" % (int(r), int(g), int(b))


def new_tab_id_counter():
    n = [0]

    def _next():
        n[0] += 1
        return "tab_%d" % n[0]
    return _next


_next_tab_id = new_tab_id_counter()


def _safe_print(*args, **kwargs):
    """print(), but never raises. When launched via pythonw.exe (e.g. as
    organizer.pyw, to avoid a console window), sys.stdout/stderr are None
    on Windows -- a plain print() would crash before the GUI even opens."""
    try:
        print(*args, **kwargs)
    except Exception:
        pass


def make_default_tab(kind, name, seed_reminders=False):
    tab = {"id": _next_tab_id(), "type": kind, "name": name, "zoom": 1.0}
    if kind == "excel":
        tab.update(rows=DEFAULT_ROWS, cols=DEFAULT_COLS, cells={}, cellColors={})
    elif kind == "word":
        tab.update(content=[],                       # list of {"text": str, "style": {...}}
                   ruled_on=True,
                   ruled_line_color=DEFAULT_LINE_COLOR,
                   ruled_margin_color=DEFAULT_MARGIN_COLOR)
    elif kind == "paint":
        tab.update(image="",     # base64 PNG, empty means blank white canvas
                   canvas_w=PAINT_W, canvas_h=PAINT_H)
    elif kind == "pdf":
        tab.update(files=[],     # list of {"filename": str, "data": base64 PDF bytes}
                   selected=None)
    elif kind == "calendar":
        tab.update(cal_year=None, cal_month=None,     # None = show current month
                   events={},                          # {"YYYY-MM-DD": [event dicts]}
                   reminders=copy.deepcopy(SEED_REMINDERS) if seed_reminders else [])
    elif kind in ("atr", "chat"):
        pass   # state lives in app.data["gibbs"], not in the tab dict
    return tab


def default_tab_set():
    """Default tab layout. Groundworks calendar first, then ATR / Chat / Teach
    as the three Gibbs tabs, then the document/sheet/PDF/paint tabs."""
    return [
        make_default_tab("calendar", "Groundworks", seed_reminders=True),
        make_default_tab("atr",      "⏱ ATR"),
        make_default_tab("chat",     "💬 Gibbs"),
        make_default_tab("excel",    "Projects"),
        make_default_tab("word",     "Notes"),
        make_default_tab("pdf",      "PDF"),
        make_default_tab("paint",    "Paint"),
    ]


def bind_wheel_zoom(widget, zoom_in, zoom_out):
    """Bind Ctrl+scroll-wheel to zoom in/out on `widget`. Plain scrolling is
    left alone (still does normal scrolling) -- only Ctrl+wheel zooms, the
    same convention browsers and code editors use. Used by tabs (Excel,
    Word) where plain wheel is still needed for its usual job of scrolling
    cells/text. See bind_wheel_zoom_direct for Paint/PDF, where the wheel
    is a dedicated zoom control instead."""
    def on_wheel(event):
        delta = getattr(event, "delta", 0)
        if delta > 0:
            zoom_in()
        elif delta < 0:
            zoom_out()
        return "break"
    widget.bind("<Control-MouseWheel>", on_wheel)
    widget.bind("<Control-Button-4>", lambda e: (zoom_in(), "break")[-1])   # Linux scroll up
    widget.bind("<Control-Button-5>", lambda e: (zoom_out(), "break")[-1])  # Linux scroll down


def bind_wheel_zoom_direct(canvas, zoom_in, zoom_out):
    """Paint/PDF variant: plain scroll-wheel zooms in/out, no modifier
    needed (Bluebeam/CAD-style) -- panning lives on middle-mouse-drag
    instead (see bind_wheel_pan), so giving up plain-wheel scrolling here
    doesn't cost anything."""
    def on_wheel(event):
        delta = getattr(event, "delta", 0)
        if delta > 0:
            zoom_in()
        elif delta < 0:
            zoom_out()
        return "break"
    canvas.bind("<MouseWheel>", on_wheel)
    canvas.bind("<Button-4>", lambda e: (zoom_in(), "break")[-1])   # Linux scroll up
    canvas.bind("<Button-5>", lambda e: (zoom_out(), "break")[-1])  # Linux scroll down


def bind_wheel_pan(canvas):
    """Hold the middle mouse button and drag to pan a scrollable Canvas,
    using Tk's own scan_mark/scan_dragto (built exactly for this)."""
    canvas.bind("<Button-2>", lambda e: canvas.scan_mark(e.x, e.y), add="+")
    canvas.bind("<B2-Motion>", lambda e: canvas.scan_dragto(e.x, e.y, gain=1), add="+")


def pil_to_photoimage(img):
    """Convert a PIL Image to a tk.PhotoImage using Tk's own built-in PPM
    decoder, instead of Pillow's ImageTk bridge.

    Why: ImageTk.PhotoImage() depends on a Pillow C extension that must be
    compiled against a matching Tcl/Tk version. On some Python/Tcl-Tk/Pillow
    combinations -- most commonly a just-released Python version -- that
    bridge can fail or silently produce a blank image at runtime, with the
    failure swallowed by Tkinter's callback-exception handling (so drawing
    "does nothing" with no visible error, even though the pixels were drawn
    correctly). Feeding Tk a raw PPM blob sidesteps ImageTk entirely and
    only relies on Tk's own (very stable, decades-old) PPM support.
    """
    img = img.convert("RGB")
    w, h = img.size
    header = ("P6 %d %d 255\n" % (w, h)).encode("ascii")
    return tk.PhotoImage(width=w, height=h, data=header + img.tobytes())


def default_word_style():
    return {"family": DEFAULT_FONT_FAMILY, "size": DEFAULT_FONT_SIZE,
            "bold": False, "italic": False, "underline": False, "color": "#000000"}


# --------------------------------------------------------------------------
# Undo / Redo manager (keyed by tab id, kept out of the saved JSON)
# --------------------------------------------------------------------------

class UndoManager:
    def __init__(self):
        self.map = {}

    def _hist(self, tab_id):
        return self.map.setdefault(tab_id, {"undo": [], "redo": []})

    def push(self, tab):
        h = self._hist(tab["id"])
        h["undo"].append(copy.deepcopy(tab))
        if len(h["undo"]) > MAX_HISTORY:
            h["undo"].pop(0)
        h["redo"] = []

    def can_undo(self, tab_id):
        return bool(self._hist(tab_id)["undo"])

    def can_redo(self, tab_id):
        return bool(self._hist(tab_id)["redo"])

    def undo(self, tab):
        h = self._hist(tab["id"])
        if not h["undo"]:
            return None
        h["redo"].append(copy.deepcopy(tab))
        return h["undo"].pop()

    def redo(self, tab):
        h = self._hist(tab["id"])
        if not h["redo"]:
            return None
        h["undo"].append(copy.deepcopy(tab))
        return h["redo"].pop()

    def forget(self, tab_id):
        self.map.pop(tab_id, None)


# --------------------------------------------------------------------------
# Small modal helpers
# --------------------------------------------------------------------------

def ask_text(parent, title, message, initial=""):
    return simpledialog.askstring(title, message, initialvalue=initial, parent=parent)


def ask_confirm_delete(parent):
    val = simpledialog.askstring("Clear All Tabs", "Type DELETE to erase all tabs and saved data:", parent=parent)
    return bool(val) and val.strip().upper() == "DELETE"


# --------------------------------------------------------------------------
# EXCEL TAB WIDGET
# --------------------------------------------------------------------------

class FormatCellsDialog(tk.Toplevel):
    """A right-click "Format Cells..." dialog modeled on Excel's, covering
    Number / Alignment / Font / Border / Fill. Two things are intentionally
    different from Excel's version:
      - No rotation control on the Alignment tab (left out on request).
      - Border is one uniform style+color per cell, not four independent
        edges -- a plain Tk Entry widget only has a single border, so true
        per-edge control (like Excel's individual top/bottom/left/right
        buttons) isn't something this can reproduce. Applying "Border" to
        a range boxes every cell in it, which looks right for solid blocks
        but won't give a single outline around an irregular selection.
    """

    FONT_CHOICES = ["Segoe UI", "Arial", "Calibri", "Georgia", "Times New Roman",
                     "Courier New", "Verdana", "Comic Sans MS"]
    SIZE_CHOICES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36]

    def __init__(self, master, current_fmt, on_apply):
        super().__init__(master)
        self.title("Format Cells")
        self.resizable(False, False)
        self.transient(master.winfo_toplevel())
        self.fmt = dict(current_fmt)
        self.on_apply = on_apply

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=8, pady=8)
        self._build_number(nb)
        self._build_alignment(nb)
        self._build_font(nb)
        self._build_border(nb)
        self._build_fill(nb)

        btns = ttk.Frame(self)
        btns.pack(fill="x", padx=8, pady=(0, 8))
        ttk.Button(btns, text="OK", command=self._ok).pack(side="right", padx=2)
        ttk.Button(btns, text="Cancel", command=self.destroy).pack(side="right", padx=2)

        self.grab_set()

    # ---- Number ----
    def _build_number(self, nb):
        frame = ttk.Frame(nb, padding=10)
        nb.add(frame, text="Number")
        ttk.Label(frame, text="Category:").grid(row=0, column=0, sticky="w")
        self.num_category = tk.StringVar(value=self.fmt.get("numFormat", "General"))
        cats = ["General", "Number", "Currency", "Percentage", "Text"]
        lb = tk.Listbox(frame, height=len(cats), exportselection=False)
        for cat in cats:
            lb.insert("end", cat)
        lb.selection_set(cats.index(self.num_category.get()) if self.num_category.get() in cats else 0)
        lb.grid(row=1, column=0, sticky="nw", pady=4)
        lb.bind("<<ListboxSelect>>", lambda e: self._on_num_category(lb))
        self._num_listbox = lb

        ttk.Label(frame, text="Decimal places:").grid(row=0, column=1, sticky="w", padx=(20, 0))
        self.num_decimals = tk.IntVar(value=self.fmt.get("decimals", 2))
        self.dec_spin = ttk.Spinbox(frame, from_=0, to=8, textvariable=self.num_decimals, width=5,
                                     command=self._update_num_preview)
        self.dec_spin.grid(row=1, column=1, sticky="nw", padx=(20, 0), pady=4)

        ttk.Label(frame, text="Sample:").grid(row=2, column=0, sticky="w", pady=(10, 0))
        self.num_preview = ttk.Label(frame, text="", relief="solid", padding=4, width=20)
        self.num_preview.grid(row=3, column=0, columnspan=2, sticky="w")
        self._update_num_preview()

    def _on_num_category(self, lb):
        sel = lb.curselection()
        if sel:
            self.num_category.set(lb.get(sel[0]))
        self._update_num_preview()

    def _update_num_preview(self):
        try:
            fake = dict(self.fmt, numFormat=self.num_category.get(), decimals=int(self.num_decimals.get()))
            self.num_preview.configure(text=apply_number_format(1234.5, fake))
        except (tk.TclError, ValueError):
            pass

    # ---- Alignment ----
    def _build_alignment(self, nb):
        frame = ttk.Frame(nb, padding=10)
        nb.add(frame, text="Alignment")
        ttk.Label(frame, text="Horizontal:").grid(row=0, column=0, sticky="w")
        self.h_align = tk.StringVar(value=self.fmt.get("hAlign", "left"))
        ttk.Combobox(frame, textvariable=self.h_align, state="readonly", width=12,
                     values=["left", "center", "right"]).grid(row=0, column=1, sticky="w", padx=8, pady=4)
        ttk.Label(frame, text="Vertical:").grid(row=1, column=0, sticky="w")
        self.v_align = tk.StringVar(value=self.fmt.get("vAlign", "center"))
        ttk.Combobox(frame, textvariable=self.v_align, state="readonly", width=12,
                     values=["top", "center", "bottom"]).grid(row=1, column=1, sticky="w", padx=8, pady=4)
        ttk.Label(frame, text="(text rotation isn't available)", foreground="#777").grid(
            row=2, column=0, columnspan=2, sticky="w", pady=(10, 0))

    # ---- Font ----
    def _build_font(self, nb):
        frame = ttk.Frame(nb, padding=10)
        nb.add(frame, text="Font")
        ttk.Label(frame, text="Font:").grid(row=0, column=0, sticky="w")
        self.font_family = tk.StringVar(value=self.fmt.get("fontFamily", DEFAULT_FONT_FAMILY))
        ttk.Combobox(frame, textvariable=self.font_family, width=18,
                     values=self.FONT_CHOICES).grid(row=1, column=0, sticky="w", pady=4)

        ttk.Label(frame, text="Size:").grid(row=0, column=1, sticky="w", padx=(16, 0))
        self.font_size = tk.IntVar(value=self.fmt.get("fontSize", 10))
        ttk.Combobox(frame, textvariable=self.font_size, width=5,
                     values=self.SIZE_CHOICES).grid(row=1, column=1, sticky="w", padx=(16, 0), pady=4)

        self.font_bold = tk.BooleanVar(value=self.fmt.get("bold", False))
        self.font_italic = tk.BooleanVar(value=self.fmt.get("italic", False))
        self.font_underline = tk.BooleanVar(value=self.fmt.get("underline", False))
        row2 = ttk.Frame(frame)
        row2.grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Checkbutton(row2, text="Bold", variable=self.font_bold, command=self._update_font_preview).pack(side="left")
        ttk.Checkbutton(row2, text="Italic", variable=self.font_italic, command=self._update_font_preview).pack(side="left", padx=8)
        ttk.Checkbutton(row2, text="Underline", variable=self.font_underline, command=self._update_font_preview).pack(side="left")

        ttk.Label(frame, text="Color:").grid(row=3, column=0, sticky="w", pady=(10, 0))
        self.font_color = self.fmt.get("fontColor", "#000000")
        self.font_color_btn = tk.Button(frame, bg=self.font_color, width=4, command=self._pick_font_color)
        self.font_color_btn.grid(row=4, column=0, sticky="w")

        ttk.Label(frame, text="Preview:").grid(row=5, column=0, sticky="w", pady=(10, 0))
        self.font_preview = tk.Label(frame, text="AaBbYyZz", relief="solid", padx=10, pady=10)
        self.font_preview.grid(row=6, column=0, columnspan=2, sticky="w")

        for var in (self.font_family, self.font_size):
            pass
        self.font_family.trace_add("write", lambda *a: self._update_font_preview())
        self.font_size.trace_add("write", lambda *a: self._update_font_preview())
        self._update_font_preview()

    def _pick_font_color(self):
        rgb = colorchooser.askcolor(title="Font color", initialcolor=self.font_color)
        if rgb and rgb[1]:
            self.font_color = rgb[1]
            self.font_color_btn.configure(bg=self.font_color)
            self._update_font_preview()

    def _update_font_preview(self):
        try:
            weight = "bold" if self.font_bold.get() else "normal"
            slant = "italic" if self.font_italic.get() else "roman"
            size = int(self.font_size.get())
            font_spec = (self.font_family.get(), size, weight, slant)
            self.font_preview.configure(font=font_spec, fg=self.font_color)
            if self.font_underline.get():
                self.font_preview.configure(font=(self.font_family.get(), size, weight, slant, "underline"))
        except (tk.TclError, ValueError):
            pass

    # ---- Border ----
    def _build_border(self, nb):
        frame = ttk.Frame(nb, padding=10)
        nb.add(frame, text="Border")
        ttk.Label(frame, text="Style:").grid(row=0, column=0, sticky="w")
        self.border_style = tk.StringVar(value=self.fmt.get("borderStyle", "thin"))
        ttk.Combobox(frame, textvariable=self.border_style, state="readonly", width=10,
                     values=["none", "thin", "medium", "thick"]).grid(row=0, column=1, sticky="w", padx=8, pady=4)
        ttk.Label(frame, text="Color:").grid(row=1, column=0, sticky="w")
        self.border_color = self.fmt.get("borderColor", "#999999")
        self.border_color_btn = tk.Button(frame, bg=self.border_color, width=4, command=self._pick_border_color)
        self.border_color_btn.grid(row=1, column=1, sticky="w", padx=8, pady=4)
        ttk.Label(frame, text="Applies uniformly to all four sides of each\nselected cell (see note above about per-edge limits).",
                  foreground="#777").grid(row=2, column=0, columnspan=2, sticky="w", pady=(10, 0))

    def _pick_border_color(self):
        rgb = colorchooser.askcolor(title="Border color", initialcolor=self.border_color)
        if rgb and rgb[1]:
            self.border_color = rgb[1]
            self.border_color_btn.configure(bg=self.border_color)

    # ---- Fill ----
    def _build_fill(self, nb):
        frame = ttk.Frame(nb, padding=10)
        nb.add(frame, text="Fill")
        self.fill_color = self.fmt.get("fillColor", "")
        ttk.Label(frame, text="Background Color:").grid(row=0, column=0, sticky="w")
        swatches = ttk.Frame(frame)
        swatches.grid(row=1, column=0, sticky="w", pady=4)
        tk.Button(swatches, text="No Color", width=8, command=lambda: self._pick_fill("")).pack(side="left", padx=1)
        for color in PALETTE[1:]:
            tk.Button(swatches, bg=color, width=2, command=lambda c=color: self._pick_fill(c)).pack(side="left", padx=1)
        ttk.Button(frame, text="More Colors...", command=self._pick_fill_custom).grid(row=2, column=0, sticky="w", pady=(6, 0))
        ttk.Label(frame, text="Sample:").grid(row=3, column=0, sticky="w", pady=(10, 0))
        self.fill_preview = tk.Label(frame, text="", width=20, height=3, relief="solid",
                                      background=self.fill_color or "white")
        self.fill_preview.grid(row=4, column=0, sticky="w")

    def _pick_fill(self, color):
        self.fill_color = color
        self.fill_preview.configure(background=color or "white")

    def _pick_fill_custom(self):
        rgb = colorchooser.askcolor(title="Fill color")
        if rgb and rgb[1]:
            self._pick_fill(rgb[1])

    # ---- OK ----
    def _ok(self):
        new_fmt = {
            "numFormat": self.num_category.get(),
            "decimals": int(self.num_decimals.get()) if str(self.num_decimals.get()).strip() else 2,
            "hAlign": self.h_align.get(),
            "vAlign": self.v_align.get(),
            "fontFamily": self.font_family.get(),
            "fontSize": int(self.font_size.get()) if str(self.font_size.get()).strip() else 10,
            "bold": bool(self.font_bold.get()),
            "italic": bool(self.font_italic.get()),
            "underline": bool(self.font_underline.get()),
            "fontColor": self.font_color,
            "borderStyle": self.border_style.get(),
            "borderColor": self.border_color,
            "fillColor": self.fill_color,
        }
        self.destroy()
        self.on_apply(new_fmt)


def _read_html_clipboard():
    """Return the HTML sitting on the Windows clipboard right now (the
    "HTML Format" real Excel, Google Sheets, browsers, etc. all put there
    alongside plain text on every copy), or None if there isn't one --
    e.g. not on Windows, pywin32 not installed, or the last copy was plain
    text only (Notepad, etc.). Returns the WHOLE document (not just the
    Start/EndFragment slice) because Excel usually defines each cell's
    background color as a CSS class rule up in <head><style> (e.g.
    ".xl65 {background:#F8CBAD;}") rather than inline on the <td> itself,
    and that class table lives outside the fragment markers."""
    if not WIN32CLIP_OK:
        return None
    data = None
    # Tk's own clipboard_get() call, made right before this, can leave the
    # OS clipboard transiently held open for a moment -- retry briefly
    # rather than giving up on the first "access denied".
    for _ in range(5):
        try:
            win32clipboard.OpenClipboard()
        except Exception:
            time.sleep(0.05)
            continue
        try:
            fmt = win32clipboard.RegisterClipboardFormat("HTML Format")
            if win32clipboard.IsClipboardFormatAvailable(fmt):
                data = win32clipboard.GetClipboardData(fmt)
        except Exception:
            data = None
        finally:
            try:
                win32clipboard.CloseClipboard()
            except Exception:
                pass
        break
    if not data:
        return None
    if isinstance(data, bytes):
        data = data.decode("utf-8", errors="replace")
    return data


def _parse_html_class_colors(html):
    """Excel's clipboard HTML usually gives each cell's background color
    as a CSS class rule in a <style> block (e.g. ".xl65 {background:
    #F8CBAD;}") with the <td> itself just wearing class="xl65", rather
    than an inline style -- pull those class -> color rules out so cells
    that only carry a class attribute can still be colored."""
    colors = {}
    for block in re.findall(r"<style[^>]*>(.*?)</style>", html, re.I | re.S):
        for selectors, body in re.findall(r"([^{}]+)\{([^{}]*)\}", block):
            m = re.search(r"background(?:-color)?\s*:\s*([^;]+)", body, re.I)
            if not m:
                continue
            hexv = _ExcelHTMLTableParser._css_color_to_hex(m.group(1))
            if not hexv:
                continue
            for sel in selectors.split(","):
                sel = sel.strip()
                if sel.startswith("."):
                    colors[sel[1:]] = hexv
    return colors


class _ExcelHTMLTableParser(HTMLParser):
    """Pulls a grid of {"value", "color"} dicts out of the <table> markup
    Excel (and similar apps) put on the clipboard alongside plain text on
    every copy, so a paste can bring each cell's background color along
    with its text."""

    def __init__(self, class_colors=None):
        super().__init__()
        self.rows = []
        self._row = None
        self._in_cell = False
        self._cell_stack = []
        self._cell_text = []
        self._cell_color = ""
        self._cell_colspan = 1
        self.class_colors = class_colors or {}

    def handle_starttag(self, tag, attrs):
        if tag == "br":
            if self._in_cell:
                self._cell_text.append("\n")
            return
        if self._in_cell:
            self._cell_stack.append(tag)
        if tag == "tr":
            self._row = []
        elif tag in ("td", "th"):
            self._in_cell = True
            self._cell_stack = [tag]
            self._cell_text = []
            attrd = dict(attrs)
            self._cell_color = self._extract_color(attrd)
            try:
                self._cell_colspan = max(1, int(attrd.get("colspan", 1)))
            except (TypeError, ValueError):
                self._cell_colspan = 1

    def handle_startendtag(self, tag, attrs):
        self.handle_starttag(tag, attrs)

    def handle_endtag(self, tag):
        if tag == "br":
            return
        if self._in_cell:
            if self._cell_stack and self._cell_stack[-1] == tag:
                self._cell_stack.pop()
            if not self._cell_stack:
                text = re.sub(r"[ \t]+", " ", "".join(self._cell_text)).strip()
                if self._row is not None:
                    # A merged cell (colspan > 1) still occupies that many
                    # tab-separated slots in Excel's plain-text copy -- the
                    # real value only in the first slot, empty in the rest
                    # -- so mirror that here to keep columns lined up.
                    self._row.append({"value": text, "color": self._cell_color})
                    for _ in range(self._cell_colspan - 1):
                        self._row.append({"value": "", "color": self._cell_color})
                self._in_cell = False
        elif tag == "tr" and self._row is not None:
            self.rows.append(self._row)
            self._row = None

    def handle_data(self, data):
        if self._in_cell:
            self._cell_text.append(data)

    def _extract_color(self, attrs):
        style = attrs.get("style", "") or ""
        m = re.search(r"background(?:-color)?\s*:\s*([^;]+)", style, re.I)
        color = self._css_color_to_hex(m.group(1)) if m else ""
        if not color and attrs.get("bgcolor"):
            color = self._css_color_to_hex(attrs["bgcolor"])
        if not color and attrs.get("class"):
            for cls in attrs["class"].split():
                if cls in self.class_colors:
                    color = self.class_colors[cls]
                    break
        return color

    @staticmethod
    def _css_color_to_hex(value):
        value = value.strip()
        if not value or value.lower() in ("transparent", "none", "windowtext", "auto"):
            return ""
        if value.startswith("#"):
            hexv = value[1:]
            if len(hexv) == 3:
                hexv = "".join(ch * 2 for ch in hexv)
            return ("#" + hexv[:6]).lower() if len(hexv) >= 6 else ""
        m = re.match(r"rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)", value, re.I)
        if m:
            r, g, b = (int(x) for x in m.groups())
            return "#%02x%02x%02x" % (r, g, b)
        return ""



DEFAULT_LINE_COLOR = "#a9d3ee"
DEFAULT_MARGIN_COLOR = "#e05a5a"
ZOOM_MIN, ZOOM_MAX, ZOOM_STEP = 0.5, 3.0, 0.1

def _draw_revision_cloud(draw, bbox, color, bump=16, width=2):
    """Draw a classic CAD/markup-style revision cloud: a rectangle whose
    border is made of overlapping semicircular bumps, each bulging outward,
    rather than a plain straight-edged rectangle."""
    x0, y0, x1, y1 = bbox
    x0, x1 = sorted((x0, x1))
    y0, y1 = sorted((y0, y1))
    if x1 - x0 < bump or y1 - y0 < bump:
        bump = max(6, min(x1 - x0, y1 - y0) / 2)

    def bumps_along(p0, p1, fixed, horizontal, start_angle, end_angle):
        length = abs(p1 - p0)
        n = max(2, round(length / bump))
        step = (p1 - p0) / n
        half = abs(step) * 0.62
        for i in range(n):
            c = p0 + step * (i + 0.5)
            if horizontal:
                box = [c - half, fixed - bump / 2, c + half, fixed + bump / 2]
            else:
                box = [fixed - bump / 2, c - half, fixed + bump / 2, c + half]
            draw.arc(box, start_angle, end_angle, fill=color, width=width)

    bumps_along(x0, x1, y0, True, 180, 360)   # top edge, bulge upward
    bumps_along(x0, x1, y1, True, 0, 180)     # bottom edge, bulge downward
    bumps_along(y0, y1, x0, False, 90, 270)   # left edge, bulge leftward
    bumps_along(y0, y1, x1, False, -90, 90)   # right edge, bulge rightward


# --------------------------------------------------------------------------
# Shared "Bluebeam-style" measuring-tool helpers, used by both the Paint
# and PDF tabs. A tab's calibration is stored as measure_scale (real-world
# units per ON-SCREEN PIXEL, at zoom 1.0 / PDF's base render scale) plus
# measure_unit (whatever label the person typed, e.g. "ft"). Once set,
# every later 2-point measurement or typed shape dimension on that same
# tab reuses it automatically instead of asking again.
# --------------------------------------------------------------------------

def _rgb_tuple(hexcolor):
    hexcolor = (hexcolor or "").lstrip("#")
    return tuple(int(hexcolor[i:i + 2], 16) for i in (0, 2, 4)) if len(hexcolor) == 6 else (0, 0, 0)


_MEASURE_INPUT_RE = re.compile(r"^\s*([0-9]*\.?[0-9]+)\s*([A-Za-z\"'\u2032\u2033]*)\s*$")


def _parse_measurement_input(s):
    """'10 ft' -> (10.0, 'ft'); '3.5' -> (3.5, 'ft') [unit defaults to ft];
    '24in' -> (24.0, 'in'); "6'" -> (6.0, 'ft'); '8"' -> (8.0, 'in').
    Returns (None, None) if it can't make sense of the input at all."""
    if not s:
        return None, None
    m = _MEASURE_INPUT_RE.match(s)
    if not m:
        return None, None
    value = float(m.group(1))
    unit = (m.group(2) or "").strip()
    unit = {"'": "ft", "\u2032": "ft", '"': "in", "\u2033": "in"}.get(unit, unit)
    if not unit:
        unit = "ft"
    return value, unit


def _fmt_measurement(value):
    """Trim to at most 2 decimal places without leaving trailing zeros."""
    return ("%.2f" % value).rstrip("0").rstrip(".") or "0"


def _draw_dimension_annotation(draw, p1, p2, label, color, font=None):
    """A Bluebeam-style dimension line: the measured segment itself, small
    perpendicular ticks at each end, and the computed length centered on
    it with a white halo so it stays readable over any drawing content."""
    x0, y0 = p1
    x1, y1 = p2
    draw.line([x0, y0, x1, y1], fill=color, width=2)
    ang = math.atan2(y1 - y0, x1 - x0)
    tick = 7
    tdx, tdy = tick * math.sin(ang), tick * math.cos(ang)
    draw.line([x0 - tdx, y0 + tdy, x0 + tdx, y0 - tdy], fill=color, width=2)
    draw.line([x1 - tdx, y1 + tdy, x1 + tdx, y1 - tdy], fill=color, width=2)
    mx, my = (x0 + x1) / 2, (y0 + y1) / 2
    f = font or load_named_font("Arial", 14)
    try:
        bbox = draw.textbbox((mx, my), label, font=f, anchor="mm")
    except Exception:
        bbox = (mx - 4 * len(label), my - 8, mx + 4 * len(label), my + 8)
    pad = 3
    draw.rectangle([bbox[0] - pad, bbox[1] - pad, bbox[2] + pad, bbox[3] + pad], fill="white")
    try:
        draw.text((mx, my), label, fill=color, font=f, anchor="mm")
    except Exception:
        draw.text((bbox[0] + pad, bbox[1] + pad), label, fill=color, font=f)


def _resolve_measurement_label(tab, dist_px):
    """Shared calibrate-or-measure logic for the Measure tool, for a tab
    dict that has (or will get) 'measure_scale'/'measure_unit' keys.

    Returns (label, just_calibrated):
    - The very first time Measure is used on a tab, it asks what real-world
      distance that first 2-click line represents and stores the resulting
      scale -- but that first click-pair is purely for setting the scale,
      so it returns (None, True) and nothing gets drawn for it.
    - Every use after that returns (label, False), where label is the
      computed length ('12.4 ft') to actually draw.
    - Returns (None, False) if the distance was too small to bother with,
      or the person cancelled the one-time calibration prompt."""
    if dist_px < 2:
        return None, False
    scale = tab.get("measure_scale")
    if not scale:
        s = simpledialog.askstring(
            "Set Scale", "How long is this line in real life?\n(e.g. 10 ft, 3.5 m, 24 in, 6')")
        if not s:
            return None, False
        val, unit = _parse_measurement_input(s)
        if val is None or val <= 0:
            messagebox.showerror("Invalid", "Couldn't understand that measurement. Try something like '10 ft'.")
            return None, False
        tab["measure_scale"] = val / dist_px
        tab["measure_unit"] = unit
        return None, True
    unit = tab.get("measure_unit", "ft")
    return "%s %s" % (_fmt_measurement(dist_px * scale), unit), False


def _ask_shape_dimensions_dialog(parent, tab):
    """Shapes dialog shared by the Paint and PDF tabs: pick Square /
    Rectangle / Circle, then type exact dimensions -- in the tab's
    calibrated real-world unit if the Measure tool has been used on it,
    otherwise in raw pixels. Returns a pixel-space spec dict (kind +
    w/h, or kind + r) ready to draw, or None if cancelled."""
    scale = tab.get("measure_scale")
    unit_label = tab.get("measure_unit", "ft") if scale else "px"

    def to_px(v):
        return v / scale if scale else v

    top = tk.Toplevel(parent)
    top.title("Insert Shape")
    top.transient(parent.winfo_toplevel())
    top.grab_set()
    top.resizable(False, False)

    kind_var = tk.StringVar(value="rectangle")
    kind_row = ttk.Frame(top)
    kind_row.pack(fill="x", padx=10, pady=(10, 4))
    ttk.Label(kind_row, text="Shape:").pack(side="left")

    fields = ttk.Frame(top)
    fields.pack(fill="x", padx=10, pady=6)
    entries = {}

    def _refresh_fields():
        for w in fields.winfo_children():
            w.destroy()
        entries.clear()
        k = kind_var.get()
        if k == "square":
            ttk.Label(fields, text="Side (%s):" % unit_label).grid(row=0, column=0, sticky="w", pady=2)
            e = ttk.Entry(fields, width=10)
            e.grid(row=0, column=1, padx=6)
            entries["side"] = e
        elif k == "rectangle":
            ttk.Label(fields, text="Length L (%s):" % unit_label).grid(row=0, column=0, sticky="w", pady=2)
            e1 = ttk.Entry(fields, width=10)
            e1.grid(row=0, column=1, padx=6)
            ttk.Label(fields, text="Width W (%s):" % unit_label).grid(row=1, column=0, sticky="w", pady=2)
            e2 = ttk.Entry(fields, width=10)
            e2.grid(row=1, column=1, padx=6)
            entries["length"] = e1
            entries["width"] = e2
        else:
            circle_mode = tk.StringVar(value="radius")
            rb_row = ttk.Frame(fields)
            rb_row.grid(row=0, column=0, columnspan=2, sticky="w")
            ttk.Radiobutton(rb_row, text="Radius", value="radius", variable=circle_mode).pack(side="left")
            ttk.Radiobutton(rb_row, text="Diameter", value="diameter", variable=circle_mode).pack(
                side="left", padx=(8, 0))
            ttk.Label(fields, text="Value (%s):" % unit_label).grid(row=1, column=0, sticky="w", pady=2)
            e = ttk.Entry(fields, width=10)
            e.grid(row=1, column=1, padx=6)
            entries["circle_mode"] = circle_mode
            entries["circle_val"] = e

    for label, val in [("Square", "square"), ("Rectangle", "rectangle"), ("Circle", "circle")]:
        ttk.Radiobutton(kind_row, text=label, value=val, variable=kind_var,
                         command=_refresh_fields).pack(side="left", padx=4)
    _refresh_fields()

    result = {}

    def _on_ok():
        k = kind_var.get()
        try:
            if k == "square":
                s = to_px(float(entries["side"].get()))
                result.update(kind="rectangle", w=s, h=s)
            elif k == "rectangle":
                result.update(kind="rectangle",
                               w=to_px(float(entries["length"].get())),
                               h=to_px(float(entries["width"].get())))
            else:
                v = float(entries["circle_val"].get())
                if entries["circle_mode"].get() == "diameter":
                    v /= 2
                result.update(kind="circle", r=to_px(v))
        except (ValueError, KeyError):
            messagebox.showerror("Invalid input", "Please enter valid numbers.", parent=top)
            return
        top.destroy()

    btns = ttk.Frame(top)
    btns.pack(fill="x", padx=10, pady=(4, 10))
    ttk.Button(btns, text="OK", command=_on_ok).pack(side="left", padx=4)
    ttk.Button(btns, text="Cancel", command=top.destroy).pack(side="left", padx=4)

    top.wait_window()
    return result or None

class PaintCanvas(ttk.Frame):
    clipboard_image = None  # shared across all paint tabs, like a real clipboard
    prefer_internal_paste = False  # True right after Ctrl+C, so the very next
                                    # Ctrl+V uses that fresh in-app copy instead
                                    # of whatever stale image sits on the OS clipboard

    def __init__(self, master, app, tab):
        super().__init__(master)
        self.app = app
        self.tab = tab
        tab.setdefault("zoom", 1.0)
        tab.setdefault("canvas_w", PAINT_W)
        tab.setdefault("canvas_h", PAINT_H)
        self.canvas_w = tab["canvas_w"]
        self.canvas_h = tab["canvas_h"]
        self.mode = "draw"
        self.color = "#000000"
        self.shade_base = None
        self.size = 3
        self.last_xy = None
        self.start_xy = None
        self.select_bbox = None
        self.moving_image = None
        self.fp_armed = False
        self._stretch_src = None
        self._stretch_base = None
        self._stretch_anchor = None
        self._stretch_cur_bbox = None
        self._move_src = None
        self._move_base = None
        self._move_orig_bbox = None
        self._move_cur_bbox = None
        self._move_start_screen = None
        self._resize_kind = None
        self._resize_start_wh = None
        self._resize_start_screen = None
        self._pending_resize = None
        # Ghost paste: a snippet floating over the canvas, not yet committed.
        self._ghost_img = None
        self._ghost_tk = None
        self._ghost_screen_xy = None
        self.text_font_family_var = tk.StringVar(value="Arial")
        self.text_font_size_var = tk.IntVar(value=24)
        tab.setdefault("measure_scale", None)   # real-world units per pixel, once calibrated
        tab.setdefault("measure_unit", "ft")
        self.measure_pending = None             # first click's (x, y) while mid-measurement
        self._pending_shape = None              # dims for a typed-in shape, waiting to be placed
        self._prev_mode = None
        self._build()
        self._load_image()
        self.canvas.focus_set()

    def _build(self):
        # =================================================================
        # Unified MS-Paint-style ribbon.
        #
        # ROW 1 (ribbon): App controls merged directly into the ribbon as
        #   the leftmost groups, then paint groups flowing left→right:
        #
        #   [File] | [Edit] | [Selection] | [Tools] | [Brushes] | [Shapes] | [Colors] | [Zoom]
        #
        #   • "File" holds both the Organizer file ops AND the canvas image
        #     ops (open/save/rotate/flip/clear) so there's only one File.
        #   • "Edit" holds Undo, Redo, and the Organizer's Tools dropdown
        #     (Image-PDF Modifier) so they aren't lost.
        #   • Zoom packs left just like every other group — it ends up at
        #     the far right naturally because it's the last group.
        #
        # ROW 2 (toolbar_text): thin contextual info bar (font, scale,
        #   status) — stays as a second row to keep ribbon height sane.
        # =================================================================
        ribbon = ttk.Frame(self, relief="flat")
        ribbon.pack(side="top", fill="x")
        toolbar_text = ttk.Frame(self)
        toolbar_text.pack(side="top", fill="x")

        self.mode_var = tk.StringVar(value="draw")

        # ------------------------------------------------------------------
        # Helper: make a labeled ribbon group with a right-side separator.
        # Returns the body frame where widgets go.
        # ------------------------------------------------------------------
        def group(caption):
            g = ttk.Frame(ribbon)
            g.pack(side="left", fill="y", padx=(2, 0), pady=(2, 0))
            body = ttk.Frame(g)
            body.pack(side="top", fill="both", expand=True)
            ttk.Label(g, text=caption, foreground="#888", font=("", 7)).pack(side="bottom")
            ttk.Separator(ribbon, orient="vertical").pack(side="left", fill="y", padx=(2, 1), pady=3)
            return body

        def two_rows(body):
            r0 = ttk.Frame(body); r0.pack(side="top", anchor="w")
            r1 = ttk.Frame(body); r1.pack(side="top", anchor="w")
            return r0, r1

        def mode_btn(parent, label, val):
            rb = ttk.Radiobutton(parent, text=label, value=val,
                                 variable=self.mode_var, command=self._on_mode)
            rb.pack(side="left")
            return rb

        # ---- GROUP: File ------------------------------------------------
        # Organizer file ops + canvas image ops merged under one File menu.
        f0, f1 = two_rows(group("File"))

        # --- Organizer-level File menubutton (row 0) ---
        org_file_btn = ttk.Menubutton(f0, text="App")
        org_menu = tk.Menu(org_file_btn, tearoff=0)
        org_menu.add_command(label="Save All Tabs",
                             command=self.app.save_all)
        org_menu.add_command(label="Save Current Tab",
                             command=self.app.save_all)
        org_menu.add_command(label="Export .organizer",
                             command=self.app.export_organizer)
        org_menu.add_command(label="Import Organizer",
                             command=self.app.import_organizer)
        org_menu.add_separator()
        org_menu.add_command(label="Clear Current Tab",
                             command=self.app.clear_current)
        org_menu.add_command(label="Clear All Tabs",
                             command=self.app.clear_all)
        org_file_btn.configure(menu=org_menu)
        org_file_btn.pack(side="left", padx=(0, 2))

        # --- Canvas File menubutton (row 0) ---
        canvas_file_btn = ttk.Menubutton(f0, text="Canvas")
        canvas_menu = tk.Menu(canvas_file_btn, tearoff=0)
        canvas_menu.add_command(label="Open Image\u2026",    command=self._open_image)
        canvas_menu.add_command(label="Save As\u2026",       command=self._save_as_image)
        canvas_menu.add_separator()
        canvas_menu.add_command(label="\u21ba Rotate Left",  command=lambda: self._rotate_image(cw=False))
        canvas_menu.add_command(label="\u21bb Rotate Right", command=lambda: self._rotate_image(cw=True))
        canvas_menu.add_command(label="Flip Horizontal \u2194", command=lambda: self._flip_image(horizontal=True))
        canvas_menu.add_command(label="Flip Vertical \u2195",   command=lambda: self._flip_image(horizontal=False))
        canvas_menu.add_separator()
        canvas_menu.add_command(label="Clear Canvas",        command=self._clear_canvas)
        canvas_file_btn.configure(menu=canvas_menu)
        canvas_file_btn.pack(side="left")

        # --- Add Tab menubutton (row 1) ---
        add_btn = ttk.Menubutton(f1, text="Add Tab")
        add_menu = tk.Menu(add_btn, tearoff=0)
        add_menu.add_command(label="+ Calendar Tab", command=lambda: self.app.add_tab("calendar"))
        add_menu.add_command(label="+ Excel Tab",    command=lambda: self.app.add_tab("excel"))
        add_menu.add_command(label="+ Word Tab",     command=lambda: self.app.add_tab("word"))
        add_menu.add_command(label="+ PDF Tab",      command=lambda: self.app.add_tab("pdf"))
        add_menu.add_command(label="+ Paint Tab",    command=lambda: self.app.add_tab("paint"))
        add_btn.configure(menu=add_menu)
        add_btn.pack(side="left", padx=(0, 2))

        # --- Tools dropdown (row 1) ---
        tools_btn = ttk.Menubutton(f1, text="Tools")
        tools_menu = tk.Menu(tools_btn, tearoff=0)
        tools_menu.add_command(label="Image-PDF Modifier",
                               command=self.app.open_image_pdf_converter)
        tools_btn.configure(menu=tools_menu)
        tools_btn.pack(side="left")

        # ---- GROUP: Edit (Undo / Redo) ----------------------------------
        # These are LOCAL buttons inside the paint ribbon; the app's own
        # undo_btn/redo_btn are kept intact for non-paint tabs.
        # _update_undo_redo_buttons() also updates these via paint_undo_btn.
        e0, e1 = two_rows(group("Edit"))
        self._ribbon_undo_btn = ttk.Button(e0, text="\u21b6 Undo",
                                            command=self.app.do_undo, state="disabled")
        self._ribbon_undo_btn.pack(side="left")
        self._ribbon_redo_btn = ttk.Button(e1, text="\u21b7 Redo",
                                            command=self.app.do_redo, state="disabled")
        self._ribbon_redo_btn.pack(side="left")
        # Register with app so _update_undo_redo_buttons can sync both sets
        self.app._paint_ribbon_undo_btn = self._ribbon_undo_btn
        self.app._paint_ribbon_redo_btn = self._ribbon_redo_btn

        # ---- GROUP: Selection -------------------------------------------
        sel0, sel1 = two_rows(group("Selection"))
        mode_btn(sel0, "Select", "select")
        self.copy_btn = ttk.Button(sel0, text="Copy", width=5,
                                   command=self._copy_selection, state="disabled")
        self.copy_btn.pack(side="left", padx=(4, 1))
        self.paste_btn = ttk.Button(sel1, text="Paste", width=5,
                                    command=self._arm_paste,
                                    state="normal" if PaintCanvas.clipboard_image else "disabled")
        self.paste_btn.pack(side="left", padx=(0, 1))
        self.move_btn = ttk.Button(sel1, text="Move", width=5,
                                   command=self._arm_move, state="disabled")
        self.move_btn.pack(side="left", padx=1)
        self.clear_sel_btn = ttk.Button(sel1, text="Del", width=4,
                                        command=self._clear_selection, state="disabled")
        self.clear_sel_btn.pack(side="left", padx=1)

        # ---- GROUP: Tools -----------------------------------------------
        t0, t1 = two_rows(group("Tools"))
        mode_btn(t0, "Draw",   "draw")
        mode_btn(t0, "Fill",   "fill")
        mode_btn(t0, "Text",   "text")
        mode_btn(t0, "Eraser", "erase")
        self.fp_btn = ttk.Button(t1, text="\U0001F58C Pick", width=7,
                                 command=self._toggle_eyedropper)
        self.fp_btn.pack(side="left", padx=(0, 2))
        mode_btn(t1, "Highlight", "highlight")
        mode_btn(t1, "Cloud",     "cloud")
        mode_btn(t1, "Measure",   "measure")

        # ---- GROUP: Brushes ---------------------------------------------
        b0, b1 = two_rows(group("Brushes"))
        ttk.Label(b0, text="Size:").pack(side="left")
        self.size_var = tk.IntVar(value=3)
        ttk.Scale(b1, from_=1, to=40, orient="horizontal", variable=self.size_var,
                  command=lambda v: setattr(self, "size", int(float(v))),
                  length=90).pack(side="left")

        # ---- GROUP: Shapes ----------------------------------------------
        s0, s1 = two_rows(group("Shapes"))
        mode_btn(s0, "Line",      "line")
        mode_btn(s0, "Rectangle", "square")
        mode_btn(s1, "Ellipse",   "circle")
        ttk.Button(s1, text="Shapes\u2026", width=8,
                   command=self._open_shapes).pack(side="left", padx=(2, 0))

        # ---- GROUP: Colors ----------------------------------------------
        cbody = group("Colors")
        crows = ttk.Frame(cbody); crows.pack(side="left")
        c0 = ttk.Frame(crows); c0.pack(side="top", anchor="w")
        c1 = ttk.Frame(crows); c1.pack(side="top", anchor="w")
        swatches = PALETTE[1:]
        half = (len(swatches) + 1) // 2
        for row, chunk in ((c0, swatches[:half]), (c1, swatches[half:])):
            for c in chunk:
                b = tk.Button(row, bg=c, width=1, bd=1, relief="raised",
                              padx=0, pady=0, highlightthickness=0,
                              command=lambda c=c: self._pick_color(c))
                b.pack(side="left", padx=0, pady=0)
        cside = ttk.Frame(cbody); cside.pack(side="left", padx=(4, 0))
        ttk.Button(cside, text="Custom\u2026", width=7,
                   command=self._pick_custom_color).pack(side="top", anchor="w")
        shrow = ttk.Frame(cside); shrow.pack(side="top", anchor="w")
        ttk.Label(shrow, text="Shade:").pack(side="left")
        self.shade_var = tk.IntVar(value=0)
        self.shade_scale = ttk.Scale(shrow, from_=-100, to=100, orient="horizontal",
                                      variable=self.shade_var, command=self._on_shade, length=60)
        self.shade_scale.pack(side="left", padx=2)
        self.shade_scale.state(["disabled"])

        # ---- GROUP: Zoom (last group, ends up naturally at far right) ---
        z0, z1 = two_rows(group("Zoom"))
        ttk.Button(z0, text="\u2212", width=2, command=self.zoom_out).pack(side="left")
        self.zoom_label = ttk.Label(z0,
                                    text="%d%%" % round(self.tab.get("zoom", 1.0) * 100),
                                    width=5, anchor="center")
        self.zoom_label.pack(side="left")
        ttk.Button(z0, text="+", width=2, command=self.zoom_in).pack(side="left")
        ttk.Button(z1, text="Reset", command=self.zoom_reset).pack(side="left")

        # ---- ROW 2: contextual info (font, measure scale, status) ------
        ttk.Label(toolbar_text, text="Text font:").pack(side="left", padx=(4, 2))
        ttk.Combobox(toolbar_text, textvariable=self.text_font_family_var,
                     width=12, state="readonly",
                     values=PAINT_TEXT_FONT_CHOICES).pack(side="left")
        ttk.Label(toolbar_text, text="Sz:").pack(side="left", padx=(4, 2))
        ttk.Combobox(toolbar_text, textvariable=self.text_font_size_var,
                     width=4, state="readonly",
                     values=PAINT_TEXT_SIZE_CHOICES).pack(side="left", padx=(0, 4))

        ttk.Separator(toolbar_text, orient="vertical").pack(side="left", fill="y", pady=2)
        self.scale_label = ttk.Label(toolbar_text, text="", foreground="#555")
        self.scale_label.pack(side="left", padx=(4, 0))
        ttk.Button(toolbar_text, text="Reset Scale",
                   command=self._reset_measure_scale).pack(side="left", padx=(4, 0))
        self._update_scale_label()

        ttk.Separator(toolbar_text, orient="vertical").pack(side="left", fill="y", padx=(6, 0), pady=2)
        ttk.Label(toolbar_text,
                  text="  Tip: right-click+drag = select; corner handles = stretch",
                  foreground="#555").pack(side="left", padx=(2, 0))

        # Status label at far right of row 2 (mirrors the app status_var)
        self.app.status_var = getattr(self.app, "status_var", tk.StringVar(value="Ready."))
        ttk.Label(toolbar_text, textvariable=self.app.status_var,
                  foreground="#555").pack(side="right", padx=8)

        outer = ttk.Frame(self)
        outer.pack(side="top", fill="both", expand=True)
        _z0 = self.tab.get("zoom", 1.0)
        self.canvas = tk.Canvas(outer, background="#c8c8c8", cursor="crosshair",
                                 highlightthickness=1, highlightbackground="black")
        vbar = ttk.Scrollbar(outer, orient="vertical", command=self.canvas.yview)
        hbar = ttk.Scrollbar(outer, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vbar.set, xscrollcommand=hbar.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        vbar.grid(row=0, column=1, sticky="ns")
        hbar.grid(row=1, column=0, sticky="ew")
        outer.rowconfigure(0, weight=1)
        outer.columnconfigure(0, weight=1)
        bind_wheel_zoom_direct(self.canvas, self.zoom_in, self.zoom_out)
        bind_wheel_pan(self.canvas)

        if PIL_OK:
            self.image = Image.new("RGB", (self.canvas_w, self.canvas_h), "white")
            self.draw = ImageDraw.Draw(self.image)
            self.tkimg = pil_to_photoimage(self.image)
            self.img_item = self.canvas.create_image(0, 0, anchor="nw", image=self.tkimg)
        else:
            self.canvas.create_text(self.canvas_w // 2, self.canvas_h // 2,
                                     text="Pillow is not installed.\nRun: pip install pillow",
                                     fill="red")

        self._layout_canvas()
        self.canvas.configure(takefocus=1)
        self.canvas.bind("<Button-1>", self._on_down)
        self.canvas.bind("<B1-Motion>", self._on_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_up)
        self.canvas.bind("<Button-3>", self._on_select_down)
        self.canvas.bind("<B3-Motion>", self._on_select_drag)
        self.canvas.bind("<ButtonRelease-3>", self._on_select_up)
        self.canvas.bind("<Delete>", lambda e: self._clear_selection())
        self.canvas.bind("<BackSpace>", lambda e: self._clear_selection())
        # Ctrl+V pastes straight from the OS clipboard (e.g. a Snipping Tool
        # screenshot) if one is present, falling back to the app's own
        # internal "Paste" clipboard_image otherwise. Needs canvas focus,
        # so grab it on any click.
        self.canvas.bind("<Control-v>", self._paste_from_os_clipboard)
        self.canvas.bind("<Control-V>", self._paste_from_os_clipboard)
        self.canvas.bind("<Control-c>", lambda e: self._copy_selection())
        self.canvas.bind("<Control-C>", lambda e: self._copy_selection())
        self.canvas.bind("<Button-1>", lambda e: self.canvas.focus_set(), add="+")
        self.canvas.bind("<Button-3>", lambda e: self.canvas.focus_set(), add="+")
        self.canvas.bind("<Motion>", self._on_canvas_motion)
        self.canvas.bind("<Escape>", self._on_escape)

    def _refresh(self):
        zoom = self.tab.get("zoom", 1.0)
        if abs(zoom - 1.0) < 1e-6:
            page = self.image
        else:
            w, h = max(1, round(self.canvas_w * zoom)), max(1, round(self.canvas_h * zoom))
            page = self.image.resize((w, h), Image.NEAREST if zoom >= 1 else Image.LANCZOS)
        self.tkimg = pil_to_photoimage(page)
        self.canvas.itemconfig(self.img_item, image=self.tkimg)

    def _s2i(self, x, y):
        """Screen (canvas) coordinates -> image (raster) coordinates."""
        zoom = self.tab.get("zoom", 1.0)
        return x / zoom, y / zoom

    def _ec(self, event):
        """A mouse event's position in CANVAS coordinate space. Needed now
        that the paint canvas can scroll (once the drawing gets bigger
        than the visible viewport) -- event.x/event.y are relative to the
        visible window, not the scrolled canvas, so anything drawn or
        measured at the mouse position has to go through this first."""
        return self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)

    # ---- layout: sets the scrollable region to match the current canvas
    # (image) size at the current zoom, with a little extra margin so the
    # resize handles on the right/bottom edge are fully clickable even when
    # they sit right at the page boundary ----
    def _layout_canvas(self):
        zoom = self.tab.get("zoom", 1.0)
        w, h = self.canvas_w * zoom, self.canvas_h * zoom
        margin = 12
        self.canvas.configure(scrollregion=(0, 0, w + margin, h + margin))
        self._refresh()
        self._draw_canvas_resize_handles()

    def _resize_canvas_for_zoom(self):
        self.canvas.delete("selection_outline")
        self.canvas.delete("stretch_handle")
        self.select_bbox = None
        self.copy_btn.configure(state="disabled")
        self.clear_sel_btn.configure(state="disabled")
        self.move_btn.configure(state="disabled")
        self._layout_canvas()

    def zoom_in(self):
        self.tab["zoom"] = round(min(ZOOM_MAX, self.tab.get("zoom", 1.0) + ZOOM_STEP), 2)
        self.zoom_label.configure(text="%d%%" % round(self.tab["zoom"] * 100))
        self._resize_canvas_for_zoom()
        self.app.mark_dirty()

    def zoom_out(self):
        self.tab["zoom"] = round(max(ZOOM_MIN, self.tab.get("zoom", 1.0) - ZOOM_STEP), 2)
        self.zoom_label.configure(text="%d%%" % round(self.tab["zoom"] * 100))
        self._resize_canvas_for_zoom()
        self.app.mark_dirty()

    def zoom_reset(self):
        self.tab["zoom"] = 1.0
        self.zoom_label.configure(text="100%")
        self._resize_canvas_for_zoom()
        self.app.mark_dirty()

    def _on_mode(self):
        self.mode = self.mode_var.get()

    def _pick_color(self, c):
        self.color = c
        self.shade_base = c
        self.shade_var.set(0)
        self.shade_scale.state(["!disabled"])

    def _pick_custom_color(self):
        rgb = colorchooser.askcolor(title="Custom color")
        if rgb and rgb[1]:
            self._pick_color(rgb[1])

    def _on_shade(self, _val):
        if self.shade_base:
            self.color = shade_color(self.shade_base, int(float(self.shade_var.get())))

    def _toggle_eyedropper(self):
        self.fp_armed = not self.fp_armed
        self.fp_btn.configure(text="\U0001F58C Picking..." if self.fp_armed else "\U0001F58C Eyedropper")

    def _push_undo(self):
        """Sync the live raster into tab['image'] before snapshotting, so the
        undo checkpoint reflects what's actually on screen right now (not
        whatever was last captured at a tab switch)."""
        self.capture()
        self.app.push_undo(self.tab)

    # ---- drawing ----
    def _on_down(self, event):
        if not PIL_OK:
            return
        self.canvas.focus_set()
        zoom = self.tab.get("zoom", 1.0)
        cx, cy = self._ec(event)
        x, y = self._s2i(cx, cy)
        if self.fp_armed:
            try:
                self.color = "#%02x%02x%02x" % self.image.getpixel((int(x), int(y)))
            except Exception:
                pass
            self.fp_armed = False
            self.fp_btn.configure(text="\U0001F58C Eyedropper")
            return
        self.start_xy = (x, y)
        self.last_xy = (x, y)
        if self.mode in ("draw", "erase", "fill", "text", "line", "square", "circle", "cloud", "highlight"):
            self._push_undo()
        if self.mode == "draw" or self.mode == "erase":
            color = "white" if self.mode == "erase" else self.color
            r = max(1, self.size // 2)
            self.draw.ellipse([x - r, y - r, x + r, y + r], fill=color)
            sr = max(1, r * zoom)
            self.canvas.create_oval(cx - sr, cy - sr, cx + sr, cy + sr,
                                     fill=color, outline=color, tags="livestroke")
        elif self.mode == "highlight":
            self._highlight_stroke((x, y), (x, y))
        elif self.mode == "fill":
            try:
                ImageDraw.floodfill(self.image, (int(x), int(y)), self._rgb(self.color), thresh=30)
            except Exception:
                pass
            self._refresh()
        elif self.mode == "text":
            txt = simpledialog.askstring("Text tool", "Enter text:")
            if txt:
                font = self._load_font(self.text_font_family_var.get(), int(self.text_font_size_var.get()))
                self.draw.text((x, y), txt, fill=self.color, font=font)
                self._refresh()
        elif self.mode == "measure":
            if self.measure_pending is None:
                self.measure_pending = (x, y)
            else:
                p1 = self.measure_pending
                self.measure_pending = None
                self.canvas.delete("preview")
                self._finalize_measure(p1, (x, y))
        elif self.mode == "shape_place" and self._pending_shape:
            self._place_pending_shape((x, y))
        elif self.mode == "select":
            self._on_select_down(event)
        self.app.mark_dirty()

    def _load_font(self, family, size):
        """Resolve a font-picker family name to an actual TrueType font
        file for PIL, with graceful fallbacks if that family isn't
        installed on this machine."""
        return load_named_font(family, size)

    def _rgb(self, hexcolor):
        return _rgb_tuple(hexcolor)

    def _on_drag(self, event):
        if not PIL_OK:
            return
        zoom = self.tab.get("zoom", 1.0)
        cx, cy = self._ec(event)
        x, y = self._s2i(cx, cy)
        if self.mode in ("draw", "erase") and self.last_xy:
            color = "white" if self.mode == "erase" else self.color
            self.draw.line([self.last_xy, (x, y)], fill=color, width=self.size)
            lx, ly = self.last_xy
            self.canvas.create_line(lx * zoom, ly * zoom, cx, cy, fill=color,
                                     width=max(1, self.size * zoom), capstyle=tk.ROUND, smooth=True, tags="livestroke")
            self.last_xy = (x, y)
        elif self.mode == "highlight" and self.last_xy:
            self._highlight_stroke(self.last_xy, (x, y))
            self.last_xy = (x, y)
        elif self.mode in ("line", "square", "circle", "cloud") and self.start_xy:
            self.canvas.delete("preview")
            x0, y0 = self.start_xy[0] * zoom, self.start_xy[1] * zoom
            width = max(1, round(self.size * zoom))
            if self.mode == "line":
                self.canvas.create_line(x0, y0, cx, cy, fill=self.color, width=width, tags="preview")
            elif self.mode == "square":
                self.canvas.create_rectangle(x0, y0, cx, cy, outline=self.color,
                                              width=max(1, round(self.size * zoom / 2)), tags="preview")
            elif self.mode == "circle":
                self.canvas.create_oval(x0, y0, cx, cy, outline=self.color,
                                         width=max(1, round(self.size * zoom / 2)), tags="preview")
            elif self.mode == "cloud":
                self.canvas.create_rectangle(x0, y0, cx, cy, outline=self.color,
                                              dash=(4, 2), width=2, tags="preview")
        elif self.mode == "select":
            self._on_select_drag(event)

    def _on_up(self, event):
        if not PIL_OK:
            return
        zoom = self.tab.get("zoom", 1.0)
        cx, cy = self._ec(event)
        x, y = self._s2i(cx, cy)
        self.canvas.delete("preview")
        if self.mode in ("draw", "erase") and self.start_xy:
            self._refresh()
            self.canvas.delete("livestroke")
        elif self.mode in ("line", "square", "circle", "cloud") and self.start_xy:
            x0, y0 = self.start_xy
            width = max(1, self.size // 2)
            if self.mode == "line":
                self.draw.line([x0, y0, x, y], fill=self.color, width=self.size)
            elif self.mode == "square":
                self.draw.rectangle([min(x0, x), min(y0, y), max(x0, x), max(y0, y)],
                                     outline=self.color, width=width)
            elif self.mode == "circle":
                self.draw.ellipse([min(x0, x), min(y0, y), max(x0, x), max(y0, y)],
                                   outline=self.color, width=width)
            elif self.mode == "cloud":
                _draw_revision_cloud(self.draw, (x0, y0, x, y), self.color, width=max(1, self.size // 3))
            self._refresh()
        elif self.mode == "select":
            self._on_select_up(event)
        self.last_xy = None

    def _on_escape(self, _event=None):
        """Esc cancels whatever click-based action is mid-flight (a
        Measure tool waiting on its second click, or a typed Shape waiting
        to be placed) WITHOUT deselecting the tool itself -- Measure stays
        the active tool, and the very next click just starts a fresh
        2-click measurement from scratch. Also clears any stray drag
        preview/live-stroke leftovers as a defensive catch-all."""
        if self.measure_pending is not None:
            self.measure_pending = None
        if self._pending_shape is not None:
            self._pending_shape = None
            if self.mode == "shape_place":
                self.mode = self._prev_mode or "select"
                self.mode_var.set(self.mode)
        self.start_xy = None
        self.last_xy = None
        self.canvas.delete("preview")
        self.canvas.delete("livestroke")

    def _on_canvas_motion(self, event):
        """Mouse moving with NO button held -- only matters for the
        Measure and Shapes tools, which are click-click (not click-drag):
        this is what draws the live rubber-band line/distance readout, or
        the live outline of a shape following the cursor before it's
        placed."""
        if self.mode == "measure" and self.measure_pending is not None:
            cx, cy = self._ec(event)
            zoom = self.tab.get("zoom", 1.0)
            x0, y0 = self.measure_pending[0] * zoom, self.measure_pending[1] * zoom
            self.canvas.delete("preview")
            self.canvas.create_line(x0, y0, cx, cy, fill=self.color, width=2, dash=(4, 2), tags="preview")
            x, y = self._s2i(cx, cy)
            dist_px = math.hypot(x - self.measure_pending[0], y - self.measure_pending[1])
            scale = self.tab.get("measure_scale")
            if scale:
                unit = self.tab.get("measure_unit", "ft")
                txt = "%s %s" % (_fmt_measurement(dist_px * scale), unit)
            else:
                txt = "%.0f px (click to set scale)" % dist_px
            self.canvas.create_text((x0 + cx) / 2, (y0 + cy) / 2 - 10, text=txt, fill=self.color, tags="preview")
        elif self.mode == "shape_place" and self._pending_shape:
            cx, cy = self._ec(event)
            zoom = self.tab.get("zoom", 1.0)
            spec = self._pending_shape
            self.canvas.delete("preview")
            if spec["kind"] == "circle":
                r = spec["r"] * zoom
                self.canvas.create_oval(cx - r, cy - r, cx + r, cy + r, outline=self.color, dash=(4, 2), tags="preview")
            else:
                w, h = spec["w"] * zoom, spec["h"] * zoom
                self.canvas.create_rectangle(cx, cy, cx + w, cy + h, outline=self.color, dash=(4, 2), tags="preview")

    # ---- highlighter: translucent strokes composited over whatever's
    # already there, rather than plain-overwriting like the Draw tool ----
    def _highlight_stroke(self, p1, p2):
        overlay = Image.new("RGBA", self.image.size, (0, 0, 0, 0))
        odraw = ImageDraw.Draw(overlay)
        rgba = self._rgb(self.color) + (90,)
        width = max(10, self.size * 3)
        r = width / 2
        if p1 == p2:
            odraw.ellipse([p1[0] - r, p1[1] - r, p1[0] + r, p1[1] + r], fill=rgba)
        else:
            odraw.line([p1, p2], fill=rgba, width=int(width))
            for pt in (p1, p2):
                odraw.ellipse([pt[0] - r, pt[1] - r, pt[0] + r, pt[1] + r], fill=rgba)
        self.image = Image.alpha_composite(self.image.convert("RGBA"), overlay).convert("RGB")
        self.draw = ImageDraw.Draw(self.image)
        self._refresh()

    # ---- measure: click one point, click a second point. The first time
    # this is used on a tab, it asks what real-world distance that line
    # represents and remembers the resulting scale; every measurement
    # after that (on this same tab) is labeled automatically with no
    # further asking -- "live on-screen dimensioning". ----
    def _finalize_measure(self, p1, p2):
        dist_px = math.hypot(p2[0] - p1[0], p2[1] - p1[1])
        label, just_calibrated = _resolve_measurement_label(self.tab, dist_px)
        if just_calibrated:
            self._update_scale_label()
            self.app.mark_dirty()
            return
        if label is None:
            return
        self._push_undo()
        _draw_dimension_annotation(self.draw, p1, p2, label, self.color, font=load_named_font("Arial", 14))
        self._refresh()
        self._update_scale_label()
        self.app.mark_dirty()

    def _update_scale_label(self):
        scale = self.tab.get("measure_scale")
        if scale:
            unit = self.tab.get("measure_unit", "ft")
            self.scale_label.configure(text="Scale set: 1 px = %s %s" % (_fmt_measurement(scale), unit))
        else:
            self.scale_label.configure(text="Scale: not set")

    def _reset_measure_scale(self):
        self.tab["measure_scale"] = None
        self._update_scale_label()
        self.app.mark_dirty()

    # ---- shapes: type exact dimensions (in the calibrated unit, once
    # Measure has been used -- otherwise in pixels), then click once on the
    # canvas to place it. Square/rectangle anchor at the click as their
    # top-left corner; circles are centered on the click. ----
    def _open_shapes(self):
        spec = self._ask_shape_dimensions()
        if not spec:
            return
        self._pending_shape = spec
        self._prev_mode = self.mode
        self.mode = "shape_place"
        messagebox.showinfo("Place shape", "Click on the canvas to place the shape.")

    def _place_pending_shape(self, pt):
        spec = self._pending_shape
        self._pending_shape = None
        self._push_undo()
        x, y = pt
        width = max(1, self.size // 2)
        if spec["kind"] == "circle":
            r = spec["r"]
            self.draw.ellipse([x - r, y - r, x + r, y + r], outline=self.color, width=width)
        else:
            w, h = spec["w"], spec["h"]
            self.draw.rectangle([x, y, x + w, y + h], outline=self.color, width=width)
        self._refresh()
        self.mode = self._prev_mode or "select"
        self.mode_var.set(self.mode)
        self.app.mark_dirty()

    def _ask_shape_dimensions(self):
        return _ask_shape_dimensions_dialog(self, self.tab)

    # ---- window selection (always available via right-click, regardless
    # of the active left-click drawing tool). self.select_bbox is stored in
    # IMAGE (raster) coordinates throughout, since that's what Copy/Move/
    # Delete Selection ultimately operate on; screen-space conversions
    # (via zoom) happen only where something is actually drawn on the canvas. ----
    def _on_select_down(self, event):
        if not PIL_OK:
            return
        self.canvas.focus_set()
        self.canvas.delete("preview")
        self.canvas.delete("stretch_handle")
        cx, cy = self._ec(event)
        x, y = self._s2i(cx, cy)
        self.select_bbox = (x, y, x, y)

    def _on_select_drag(self, event):
        if not PIL_OK or not self.select_bbox:
            return
        zoom = self.tab.get("zoom", 1.0)
        x0, y0, _, _ = self.select_bbox
        cx, cy = self._ec(event)
        x, y = self._s2i(cx, cy)
        self.select_bbox = (x0, y0, x, y)
        self.canvas.delete("preview")
        self.canvas.create_rectangle(x0 * zoom, y0 * zoom, cx, cy,
                                      outline="#1a73e8", dash=(4, 2), tags="preview")

    def _on_select_up(self, event):
        if not PIL_OK or not self.select_bbox:
            return
        zoom = self.tab.get("zoom", 1.0)
        self.canvas.delete("preview")
        x0, y0, x1, y1 = self.select_bbox
        x0, y0, x1, y1 = min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1)
        self.canvas.delete("selection_outline")
        if (x1 - x0) * zoom < 3 and (y1 - y0) * zoom < 3:
            # a right-click with essentially no drag -- treat as "deselect"
            self.select_bbox = None
            self.canvas.delete("stretch_handle")
            self.copy_btn.configure(state="disabled")
            self.clear_sel_btn.configure(state="disabled")
            self.move_btn.configure(state="disabled")
            return
        self.select_bbox = (int(x0), int(y0), int(x1), int(y1))
        self.canvas.create_rectangle(x0 * zoom, y0 * zoom, x1 * zoom, y1 * zoom, outline="#1a73e8", dash=(4, 2),
                                      width=2, tags="selection_outline")
        self.copy_btn.configure(state="normal")
        self.clear_sel_btn.configure(state="normal")
        self._draw_stretch_handles()

    # ---- stretch selection (drag a corner handle to resize the selected
    # pixels in place, MS Paint-style -- the resized content overwrites
    # whatever's underneath at the new size/position) ----
    def _draw_stretch_handles(self):
        self.canvas.delete("stretch_handle")
        if not self.select_bbox:
            return
        zoom = self.tab.get("zoom", 1.0)
        x0, y0, x1, y1 = self.select_bbox
        hs = 5  # handle half-size, in screen pixels
        for corner, (ix, iy) in (("tl", (x0, y0)), ("tr", (x1, y0)), ("bl", (x0, y1)), ("br", (x1, y1))):
            sx, sy = ix * zoom, iy * zoom
            hid = self.canvas.create_rectangle(sx - hs, sy - hs, sx + hs, sy + hs,
                                                fill="#1a73e8", outline="white", tags="stretch_handle")
            self.canvas.tag_bind(hid, "<Button-1>", lambda e, corner=corner: self._stretch_press(e, corner))
        # Center crosshair -- click-drag it (or anywhere on it) to move the
        # whole selection around the canvas, MS Paint-style.
        cx, cy = (x0 + x1) / 2 * zoom, (y0 + y1) / 2 * zoom
        r = 9
        move_ids = [
            self.canvas.create_oval(cx - r, cy - r, cx + r, cy + r, outline="#1a73e8", width=2,
                                     fill="white", tags="stretch_handle"),
            self.canvas.create_line(cx - r, cy, cx + r, cy, fill="#1a73e8", width=2, tags="stretch_handle"),
            self.canvas.create_line(cx, cy - r, cx, cy + r, fill="#1a73e8", width=2, tags="stretch_handle"),
        ]
        for hid in move_ids:
            self.canvas.tag_bind(hid, "<Button-1>", self._movehandle_press)
            self.canvas.tag_bind(hid, "<Enter>", lambda e: self.canvas.configure(cursor="fleur"))
            self.canvas.tag_bind(hid, "<Leave>", lambda e: self.canvas.configure(cursor="crosshair"))

    # ---- resize the whole canvas/page (drag the little squares on the
    # page's right edge, bottom edge, or bottom-right corner) -- always
    # visible regardless of tool/selection, just like MS Paint's page
    # handles. Growing pads with white; shrinking crops from the right
    # and/or bottom, keeping the top-left corner fixed in place. ----
    def _draw_canvas_resize_handles(self):
        self.canvas.delete("canvas_resize_handle")
        zoom = self.tab.get("zoom", 1.0)
        w, h = self.canvas_w * zoom, self.canvas_h * zoom
        hs = 5
        specs = [("right", w, h / 2, "sb_h_double_arrow"),
                 ("bottom", w / 2, h, "sb_v_double_arrow"),
                 ("corner", w, h, "size_nw_se")]
        for kind, sx, sy, cursor in specs:
            hid = self.canvas.create_rectangle(sx - hs, sy - hs, sx + hs, sy + hs,
                                                fill="#ffffff", outline="#1a73e8", width=2,
                                                tags="canvas_resize_handle")
            self.canvas.tag_bind(hid, "<Button-1>", lambda e, k=kind: self._canvas_resize_press(e, k))
            self.canvas.tag_bind(hid, "<Enter>", lambda e, c=cursor: self.canvas.configure(cursor=c))
            self.canvas.tag_bind(hid, "<Leave>", lambda e: self.canvas.configure(cursor="crosshair"))

    def _canvas_resize_press(self, event, kind):
        self._resize_kind = kind
        self._resize_start_wh = (self.canvas_w, self.canvas_h)
        self._resize_start_screen = self._ec(event)
        self._pending_resize = None
        self.canvas.bind("<B1-Motion>", self._canvas_resize_drag, add=False)
        self.canvas.bind("<ButtonRelease-1>", self._canvas_resize_release, add=False)
        return "break"

    def _canvas_resize_drag(self, event):
        zoom = self.tab.get("zoom", 1.0)
        sx0, sy0 = self._resize_start_screen
        cx, cy = self._ec(event)
        dx, dy = (cx - sx0) / zoom, (cy - sy0) / zoom
        w0, h0 = self._resize_start_wh
        new_w, new_h = w0, h0
        if self._resize_kind in ("right", "corner"):
            new_w = max(20, int(round(w0 + dx)))
        if self._resize_kind in ("bottom", "corner"):
            new_h = max(20, int(round(h0 + dy)))
        self._pending_resize = (new_w, new_h)
        self.canvas.delete("preview")
        self.canvas.create_rectangle(0, 0, new_w * zoom, new_h * zoom, outline="#1a73e8",
                                      dash=(4, 2), width=2, tags="preview")

    def _canvas_resize_release(self, event):
        if self._pending_resize:
            self._apply_canvas_resize(*self._pending_resize)
        self._pending_resize = None
        self.canvas.delete("preview")
        self.canvas.bind("<B1-Motion>", self._on_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_up)

    def _apply_canvas_resize(self, new_w, new_h):
        if not PIL_OK:
            return
        new_w, new_h = max(20, int(new_w)), max(20, int(new_h))
        if new_w == self.canvas_w and new_h == self.canvas_h:
            return
        self._push_undo()
        new_img = Image.new("RGB", (new_w, new_h), "white")
        new_img.paste(self.image.crop((0, 0, min(self.canvas_w, new_w), min(self.canvas_h, new_h))), (0, 0))
        self.image = new_img
        self.draw = ImageDraw.Draw(self.image)
        self.canvas_w, self.canvas_h = new_w, new_h
        self.tab["canvas_w"], self.tab["canvas_h"] = new_w, new_h
        self.select_bbox = None
        self.canvas.delete("selection_outline")
        self.canvas.delete("stretch_handle")
        self.copy_btn.configure(state="disabled")
        self.clear_sel_btn.configure(state="disabled")
        self.move_btn.configure(state="disabled")
        self._layout_canvas()
        self.app.mark_dirty()

    def _stretch_press(self, event, corner):
        if not self.select_bbox:
            return "break"
        x0, y0, x1, y1 = self.select_bbox
        self._stretch_src = self.image.crop(self.select_bbox)
        # The OPPOSITE corner stays fixed in place while dragging.
        anchor_map = {"tl": (x1, y1), "tr": (x0, y1), "bl": (x1, y0), "br": (x0, y0)}
        self._stretch_anchor = anchor_map[corner]
        self._push_undo()
        self._stretch_base = self.image.copy()
        ImageDraw.Draw(self._stretch_base).rectangle(self.select_bbox, fill="white")
        self._stretch_cur_bbox = self.select_bbox
        self.canvas.delete("selection_outline")
        self.canvas.bind("<B1-Motion>", self._stretch_drag, add=False)
        self.canvas.bind("<ButtonRelease-1>", self._stretch_release, add=False)
        return "break"

    def _stretch_drag(self, event):
        if self._stretch_src is None or self._stretch_base is None:
            return
        ax, ay = self._stretch_anchor
        cx, cy = self._ec(event)
        x, y = self._s2i(cx, cy)
        nx0, nx1 = sorted((ax, x))
        ny0, ny1 = sorted((ay, y))
        w, h = max(1, int(round(nx1 - nx0))), max(1, int(round(ny1 - ny0)))
        nx0, ny0 = int(round(nx0)), int(round(ny0))
        self._stretch_cur_bbox = (nx0, ny0, nx0 + w, ny0 + h)
        resized = self._stretch_src.resize((w, h), Image.NEAREST)
        preview = self._stretch_base.copy()
        preview.paste(resized, (nx0, ny0))
        zoom = self.tab.get("zoom", 1.0)
        if abs(zoom - 1.0) < 1e-6:
            page = preview
        else:
            pw, ph = max(1, round(self.canvas_w * zoom)), max(1, round(self.canvas_h * zoom))
            page = preview.resize((pw, ph), Image.NEAREST if zoom >= 1 else Image.LANCZOS)
        self.tkimg = pil_to_photoimage(page)
        self.canvas.itemconfig(self.img_item, image=self.tkimg)
        self.canvas.delete("preview")
        self.canvas.create_rectangle(nx0 * zoom, ny0 * zoom, (nx0 + w) * zoom, (ny0 + h) * zoom,
                                      outline="#1a73e8", dash=(4, 2), tags="preview")

    def _stretch_release(self, event):
        if self._stretch_src is not None and self._stretch_cur_bbox is not None:
            x0, y0, x1, y1 = self._stretch_cur_bbox
            w, h = max(1, x1 - x0), max(1, y1 - y0)
            resized = self._stretch_src.resize((w, h), Image.LANCZOS)
            self.image = self._stretch_base.copy()
            self.image.paste(resized, (x0, y0))
            self.draw = ImageDraw.Draw(self.image)
            self.select_bbox = (x0, y0, x1, y1)
            self.app.mark_dirty()
        self._stretch_src = None
        self._stretch_base = None
        self._stretch_cur_bbox = None
        self.canvas.bind("<B1-Motion>", self._on_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_up)
        self.canvas.delete("preview")
        self._refresh()
        if self.select_bbox:
            zoom = self.tab.get("zoom", 1.0)
            x0, y0, x1, y1 = self.select_bbox
            self.canvas.create_rectangle(x0 * zoom, y0 * zoom, x1 * zoom, y1 * zoom, outline="#1a73e8",
                                          dash=(4, 2), width=2, tags="selection_outline")
            self._draw_stretch_handles()

    # ---- move selection by dragging its center crosshair handle ----
    def _movehandle_press(self, event):
        if not self.select_bbox:
            return "break"
        self._move_src = self.image.crop(self.select_bbox)
        self._move_base = self.image.copy()
        ImageDraw.Draw(self._move_base).rectangle(self.select_bbox, fill="white")
        self._move_orig_bbox = self.select_bbox
        self._move_cur_bbox = self.select_bbox
        self._move_start_screen = self._ec(event)
        self._push_undo()
        self.canvas.delete("selection_outline")
        self.canvas.delete("stretch_handle")
        self.canvas.bind("<B1-Motion>", self._movehandle_drag, add=False)
        self.canvas.bind("<ButtonRelease-1>", self._movehandle_release, add=False)
        return "break"

    def _movehandle_drag(self, event):
        if self._move_src is None or self._move_base is None:
            return
        zoom = self.tab.get("zoom", 1.0)
        sx0, sy0 = self._move_start_screen
        cx, cy = self._ec(event)
        dx, dy = (cx - sx0) / zoom, (cy - sy0) / zoom
        ox0, oy0, ox1, oy1 = self._move_orig_bbox
        w, h = ox1 - ox0, oy1 - oy0
        nx0, ny0 = int(round(ox0 + dx)), int(round(oy0 + dy))
        self._move_cur_bbox = (nx0, ny0, nx0 + w, ny0 + h)
        preview = self._move_base.copy()
        preview.paste(self._move_src, (nx0, ny0))
        if abs(zoom - 1.0) < 1e-6:
            page = preview
        else:
            pw, ph = max(1, round(self.canvas_w * zoom)), max(1, round(self.canvas_h * zoom))
            page = preview.resize((pw, ph), Image.NEAREST if zoom >= 1 else Image.LANCZOS)
        self.tkimg = pil_to_photoimage(page)
        self.canvas.itemconfig(self.img_item, image=self.tkimg)
        self.canvas.delete("preview")
        self.canvas.create_rectangle(nx0 * zoom, ny0 * zoom, (nx0 + w) * zoom, (ny0 + h) * zoom,
                                      outline="#1a73e8", dash=(4, 2), tags="preview")

    def _movehandle_release(self, event):
        if self._move_src is not None and self._move_cur_bbox is not None:
            x0, y0, x1, y1 = self._move_cur_bbox
            self.image = self._move_base.copy()
            self.image.paste(self._move_src, (x0, y0))
            self.draw = ImageDraw.Draw(self.image)
            self.select_bbox = (x0, y0, x1, y1)
            self.app.mark_dirty()
        self._move_src = None
        self._move_base = None
        self._move_cur_bbox = None
        self._move_orig_bbox = None
        self.canvas.bind("<B1-Motion>", self._on_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_up)
        self.canvas.delete("preview")
        self._refresh()
        if self.select_bbox:
            zoom = self.tab.get("zoom", 1.0)
            x0, y0, x1, y1 = self.select_bbox
            self.canvas.create_rectangle(x0 * zoom, y0 * zoom, x1 * zoom, y1 * zoom, outline="#1a73e8",
                                          dash=(4, 2), width=2, tags="selection_outline")
            self._draw_stretch_handles()

    # ---- copy / paste / move ----
    def _copy_selection(self):
        if not self.select_bbox:
            return
        PaintCanvas.clipboard_image = self.image.crop(self.select_bbox)
        PaintCanvas.prefer_internal_paste = True
        self.paste_btn.configure(state="normal")
        self.move_btn.configure(state="normal")

    def _clear_selection(self):
        """Erase everything inside the selected window in one shot (windowed
        erase), rather than needing to trace over it with the brush."""
        if not self.select_bbox:
            return
        self._push_undo()
        self.draw.rectangle(self.select_bbox, fill="white")
        self._refresh()
        self.app.mark_dirty()

    def _arm_paste(self):
        if not PaintCanvas.clipboard_image:
            return
        self._start_ghost_paste(PaintCanvas.clipboard_image)

    def _arm_move(self):
        if not self.select_bbox:
            return
        self.moving_image = self.image.crop(self.select_bbox)
        self._push_undo()
        blank = Image.new("RGB", (self.select_bbox[2] - self.select_bbox[0], self.select_bbox[3] - self.select_bbox[1]), "white")
        self.image.paste(blank, (self.select_bbox[0], self.select_bbox[1]))
        self._refresh()
        self.canvas.delete("selection_outline")
        self.canvas.delete("stretch_handle")
        self.canvas.bind("<Button-1>", self._do_move_click, add=False)

    def _do_move_click(self, event):
        if self.moving_image:
            x, y = self._s2i(*self._ec(event))
            self.image.paste(self.moving_image, (int(x), int(y)))
            self._refresh()
            self.app.mark_dirty()
        self.moving_image = None
        self.select_bbox = None
        self.copy_btn.configure(state="disabled")
        self.clear_sel_btn.configure(state="disabled")
        self.move_btn.configure(state="disabled")
        self.canvas.bind("<Button-1>", self._on_down)

    def _clear_canvas(self):
        if not PIL_OK:
            return
        self._push_undo()
        self.draw.rectangle([0, 0, self.canvas_w, self.canvas_h], fill="white")
        self._refresh()
        self.app.mark_dirty()

    def _save_as_image(self):
        if not PIL_OK:
            return
        path = filedialog.asksaveasfilename(
            title="Save canvas as", defaultextension=".png",
            filetypes=[("PNG image", "*.png"), ("JPEG image", "*.jpg *.jpeg"), ("Bitmap image", "*.bmp")])
        if not path:
            return
        ext = os.path.splitext(path)[1].lower()
        try:
            if ext in (".jpg", ".jpeg"):
                self.image.convert("RGB").save(path, "JPEG")
            elif ext == ".bmp":
                self.image.convert("RGB").save(path, "BMP")
            else:
                self.image.save(path, "PNG")
        except Exception as e:
            messagebox.showerror("Save failed", "Could not save this file:\n%s" % e)
            return
        messagebox.showinfo("Saved", "Canvas saved to:\n" + path)

    def _open_image(self):
        if not PIL_OK:
            return
        path = filedialog.askopenfilename(
            title="Open image into Paint tab",
            filetypes=[("Image files", "*.png *.jpg *.jpeg *.bmp"), ("All files", "*.*")])
        if not path:
            return
        try:
            opened = Image.open(path).convert("RGB")
        except Exception as e:
            messagebox.showerror("Open failed", "Could not open this image:\n%s" % e)
            return
        self._place_opened_image(opened)

    def _place_opened_image(self, opened):
        """Drop a freshly-opened image file onto the canvas by resizing the
        canvas itself to match the image's own dimensions (mirroring how a
        real Paint "Open" replaces both the canvas contents AND its size).
        Unlike a Paste, this intentionally wipes whatever was already on
        the canvas."""
        self._push_undo()
        self.canvas_w, self.canvas_h = opened.width, opened.height
        self.tab["canvas_w"], self.tab["canvas_h"] = self.canvas_w, self.canvas_h
        self.image = opened.copy()
        self.draw = ImageDraw.Draw(self.image)
        self.select_bbox = None
        self.canvas.delete("selection_outline")
        self.canvas.delete("stretch_handle")
        self.copy_btn.configure(state="disabled")
        self.clear_sel_btn.configure(state="disabled")
        self.move_btn.configure(state="disabled")
        self._layout_canvas()
        self.app.mark_dirty()

    # ---- Image group: rotate / flip (MS Paint-style whole-canvas ops) ----
    def _reset_selection_state(self):
        """Any whole-canvas transform invalidates an active selection."""
        self.select_bbox = None
        self.canvas.delete("selection_outline")
        self.canvas.delete("stretch_handle")
        self.copy_btn.configure(state="disabled")
        self.clear_sel_btn.configure(state="disabled")
        self.move_btn.configure(state="disabled")

    def _rotate_image(self, cw=True):
        """Rotate the whole canvas 90 degrees (clockwise or counter-clockwise),
        swapping the canvas dimensions like MS Paint does."""
        if not PIL_OK:
            return
        self._push_undo()
        _T = getattr(Image, "Transpose", Image)   # Pillow 9/10 compatibility
        self.image = self.image.transpose(_T.ROTATE_270 if cw else _T.ROTATE_90)
        self.draw = ImageDraw.Draw(self.image)
        self.canvas_w, self.canvas_h = self.image.width, self.image.height
        self.tab["canvas_w"], self.tab["canvas_h"] = self.canvas_w, self.canvas_h
        self._reset_selection_state()
        self._layout_canvas()
        self.app.mark_dirty()

    def _flip_image(self, horizontal=True):
        """Mirror the whole canvas horizontally or vertically."""
        if not PIL_OK:
            return
        self._push_undo()
        _T = getattr(Image, "Transpose", Image)
        self.image = self.image.transpose(
            _T.FLIP_LEFT_RIGHT if horizontal else _T.FLIP_TOP_BOTTOM)
        self.draw = ImageDraw.Draw(self.image)
        self._reset_selection_state()
        self._refresh()
        self.app.mark_dirty()

    def _paste_image_at(self, img, xy):
        """Commit `img` into the raster at `xy` (image-space), cropping
        anything outside the canvas, and leave the region selected. This is
        the FINAL step of a paste -- see _start_ghost_paste for the floating
        preview that precedes it."""
        x, y = int(xy[0]), int(xy[1])
        w = min(img.width, self.canvas_w - x)
        h = min(img.height, self.canvas_h - y)
        if w <= 0 or h <= 0:
            return
        if (w, h) != (img.width, img.height):
            img = img.crop((0, 0, w, h))
        self._push_undo()
        self.image.paste(img, (x, y))
        self.draw = ImageDraw.Draw(self.image)
        self._refresh()
        self.app.mark_dirty()
        self.select_bbox = (x, y, x + w, y + h)
        self.canvas.delete("selection_outline")
        zoom = self.tab.get("zoom", 1.0)
        self.canvas.create_rectangle(x * zoom, y * zoom, (x + w) * zoom, (y + h) * zoom,
                                      outline="#1a73e8", dash=(4, 2), width=2, tags="selection_outline")
        self.copy_btn.configure(state="normal")
        self.clear_sel_btn.configure(state="normal")
        self.move_btn.configure(state="normal")
        self._draw_stretch_handles()

    # ---- ghost paste: the pasted snippet FLOATS above the drawing and is
    # drawn only on the Tk canvas, so whatever is underneath stays fully
    # intact until a left-click finalizes the placement. Escape cancels. ----
    def _start_ghost_paste(self, img):
        if not PIL_OK or img is None:
            return
        self._ghost_img = img.copy()
        self._draw_ghost(0, 0)
        self.canvas.bind("<Motion>", self._ghost_motion)
        self.canvas.bind("<Button-1>", self._ghost_commit)
        self.canvas.bind("<Escape>", self._ghost_cancel)
        self.canvas.configure(cursor="fleur")
        self.canvas.focus_set()
        try:
            self.app.status_var.set("Paste: move to position, click to place, Esc to cancel.")
        except Exception:
            pass

    def _draw_ghost(self, cx, cy):
        self.canvas.delete("ghost_paste")
        if self._ghost_img is None:
            return
        zoom = self.tab.get("zoom", 1.0)
        w = max(1, round(self._ghost_img.width * zoom))
        h = max(1, round(self._ghost_img.height * zoom))
        if abs(zoom - 1.0) < 1e-6:
            display = self._ghost_img
        else:
            display = self._ghost_img.resize((w, h), Image.NEAREST if zoom >= 1 else Image.LANCZOS)
        self._ghost_tk = pil_to_photoimage(display)
        self.canvas.create_image(cx, cy, anchor="nw", image=self._ghost_tk, tags="ghost_paste")
        self.canvas.create_rectangle(cx, cy, cx + w, cy + h, outline="#1a73e8",
                                      dash=(4, 2), width=2, tags="ghost_paste")
        self._ghost_screen_xy = (cx, cy)

    def _ghost_motion(self, event):
        if self._ghost_img is None:
            return
        cx, cy = self._ec(event)
        self._draw_ghost(cx, cy)

    def _ghost_commit(self, event):
        img = self._ghost_img
        if img is None:
            self._ghost_cancel(event)
            return
        cx, cy = self._ec(event)
        x, y = self._s2i(cx, cy)
        self._ghost_img = None
        self.canvas.delete("ghost_paste")
        self._restore_normal_bindings()
        self._paste_image_at(img, (int(x), int(y)))

    def _ghost_cancel(self, event=None):
        self._ghost_img = None
        self.canvas.delete("ghost_paste")
        self._restore_normal_bindings()
        self._refresh()

    def _restore_normal_bindings(self):
        self.canvas.configure(cursor="crosshair")
        self.canvas.bind("<Motion>", self._on_canvas_motion)
        self.canvas.bind("<Button-1>", self._on_down)
        self.canvas.bind("<Button-1>", lambda e: self.canvas.focus_set(), add="+")
        self.canvas.bind("<Escape>", self._on_escape)
        try:
            self.app.status_var.set("Ready.")
        except Exception:
            pass

    def _paste_from_os_clipboard(self, _event=None):
        """Ctrl+V: if a selection was just Ctrl+C'd in THIS app, that fresh
        copy wins over whatever is sitting on the OS clipboard. Otherwise
        prefer a real image on the OS clipboard (e.g. a just-taken Snipping
        Tool screenshot), falling back to the app's own clipboard_image.
        The snippet floats as a ghost -- nothing is written into the drawing
        until the placement click."""
        if not PIL_OK:
            return
        img = None
        if PaintCanvas.prefer_internal_paste and PaintCanvas.clipboard_image:
            img = PaintCanvas.clipboard_image
        else:
            grabbed = None
            try:
                grabbed = ImageGrab.grabclipboard()
            except Exception:
                grabbed = None
            if isinstance(grabbed, Image.Image):
                img = grabbed.convert("RGB")
            elif PaintCanvas.clipboard_image:
                img = PaintCanvas.clipboard_image
        PaintCanvas.prefer_internal_paste = False
        if img is not None:
            self._start_ghost_paste(img)

    # ---- serialize / load ----
    def _load_image(self):
        if not PIL_OK:
            return
        b64 = self.tab.get("image") or ""
        if b64:
            try:
                raw = base64.b64decode(b64)
                loaded = Image.open(io.BytesIO(raw)).convert("RGB")
                self.image = Image.new("RGB", (self.canvas_w, self.canvas_h), "white")
                self.image.paste(loaded, (0, 0))
                self.draw = ImageDraw.Draw(self.image)
                self._refresh()
            except Exception:
                pass

    def capture(self):
        if not PIL_OK:
            return
        buf = io.BytesIO()
        self.image.save(buf, format="PNG")
        self.tab["image"] = base64.b64encode(buf.getvalue()).decode("ascii")
        self.tab["canvas_w"], self.tab["canvas_h"] = self.canvas_w, self.canvas_h

def _conv_images_to_pdf(image_paths, out_pdf, page_size=None, margin_pt=18, progress=None):
    """Combine images into one PDF. page_size=None -> each page matches its image."""
    doc = fitz.open()
    total = len(image_paths)
    for i, path in enumerate(image_paths, 1):
        img = Image.open(path)
        try:
            from PIL import ImageOps
            img = ImageOps.exif_transpose(img)
        except Exception:
            pass
        if img.mode not in ("RGB", "L"):
            img = img.convert("RGB")

        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=92)
        buf.seek(0)
        img_w, img_h = img.size

        if page_size is None:
            pw, ph = img_w * 72.0 / 96.0, img_h * 72.0 / 96.0
            page = doc.new_page(width=pw, height=ph)
            rect = fitz.Rect(0, 0, pw, ph)
        else:
            pw, ph = page_size
            if img_w > img_h and pw < ph:      # auto-rotate for landscape images
                pw, ph = ph, pw
            page = doc.new_page(width=pw, height=ph)
            avail_w, avail_h = pw - 2 * margin_pt, ph - 2 * margin_pt
            scale = min(avail_w / img_w, avail_h / img_h)
            draw_w, draw_h = img_w * scale, img_h * scale
            x0 = (pw - draw_w) / 2
            y0 = (ph - draw_h) / 2
            rect = fitz.Rect(x0, y0, x0 + draw_w, y0 + draw_h)

        page.insert_image(rect, stream=buf.getvalue())
        img.close()
        if progress:
            progress(i, total)

    doc.save(out_pdf)
    doc.close()
    return out_pdf


def _conv_pdf_to_images(pdf_path, out_dir, fmt="JPG", dpi=200, page_range=None, progress=None):
    """Render PDF pages to images. Returns list of files written."""
    fmt = fmt.upper()
    ext = {"JPG": "jpg", "PNG": "png", "BMP": "bmp", "TIFF": "tif", "WEBP": "webp"}[fmt]
    pil_fmt = {"JPG": "JPEG", "PNG": "PNG", "BMP": "BMP", "TIFF": "TIFF", "WEBP": "WEBP"}[fmt]

    doc = fitz.open(pdf_path)
    n_pages = doc.page_count
    pages = page_range if page_range else range(n_pages)
    pages = [p for p in pages if 0 <= p < n_pages]
    base = os.path.splitext(os.path.basename(pdf_path))[0]
    zoom = dpi / 72.0
    mat = fitz.Matrix(zoom, zoom)

    written = []
    total = len(pages)
    for idx, pno in enumerate(pages, 1):
        pix = doc.load_page(pno).get_pixmap(matrix=mat, alpha=False)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        out_file = os.path.join(out_dir, "%s_page%d.%s" % (base, pno + 1, ext))
        if pil_fmt == "JPEG":
            img.save(out_file, pil_fmt, quality=92)
        else:
            img.save(out_file, pil_fmt)
        written.append(out_file)
        if progress:
            progress(idx, total)
    doc.close()
    return written


def _conv_parse_page_range(text, max_pages):
    """'1-3,5,7-9' -> zero-based page indices. Empty/'all' -> None (all pages)."""
    text = text.strip().lower()
    if not text or text == "all":
        return None
    pages = set()
    for part in text.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            a, b = int(a), int(b)
            if a > b:
                a, b = b, a
            pages.update(range(a - 1, b))
        else:
            pages.add(int(part) - 1)
    return sorted(p for p in pages if 0 <= p < max_pages)

class ImagePdfConverterWindow(tk.Toplevel):
    """The Image <-> PDF converter, embedded as a fly-out tool window."""

    def __init__(self, master):
        super().__init__(master)
        self.title("Image \u2194 PDF Converter")
        self.geometry("720x560")
        self.minsize(640, 500)
        # Closing with the X destroys only this window; Organizer stays open.
        self.protocol("WM_DELETE_WINDOW", self.destroy)

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=8, pady=8)

        self.tab_i2p = ttk.Frame(nb)
        self.tab_p2i = ttk.Frame(nb)
        nb.add(self.tab_i2p, text="  Images \u2192 PDF  ")
        nb.add(self.tab_p2i, text="  PDF \u2192 Images  ")

        self._build_images_to_pdf_tab()
        self._build_pdf_to_images_tab()

        bottom = ttk.Frame(self)
        bottom.pack(fill="x", padx=8, pady=(0, 8))
        self.progress = ttk.Progressbar(bottom, mode="determinate")
        self.progress.pack(side="left", fill="x", expand=True)
        self.status = ttk.Label(bottom, text="Ready", width=32, anchor="e")
        self.status.pack(side="right", padx=(8, 0))

    # ---- Tab 1: Images -> PDF ----
    def _build_images_to_pdf_tab(self):
        f = self.tab_i2p

        top = ttk.Frame(f)
        top.pack(fill="x", padx=10, pady=(10, 4))
        ttk.Button(top, text="Add Images...", command=self.add_images).pack(side="left")
        ttk.Button(top, text="Remove Selected", command=self.remove_selected).pack(side="left", padx=6)
        ttk.Button(top, text="Clear All", command=lambda: self.listbox.delete(0, "end")).pack(side="left")
        ttk.Button(top, text="Move Up", command=lambda: self.move_item(-1)).pack(side="right")
        ttk.Button(top, text="Move Down", command=lambda: self.move_item(1)).pack(side="right", padx=6)

        mid = ttk.Frame(f)
        mid.pack(fill="both", expand=True, padx=10, pady=4)
        self.listbox = tk.Listbox(mid, selectmode="extended", activestyle="dotbox")
        sb = ttk.Scrollbar(mid, orient="vertical", command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=sb.set)
        self.listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        opts = ttk.LabelFrame(f, text="PDF Options")
        opts.pack(fill="x", padx=10, pady=4)
        ttk.Label(opts, text="Page size:").grid(row=0, column=0, sticky="w", padx=8, pady=6)
        self.page_size_var = tk.StringVar(value="Fit to image (no resize)")
        ttk.Combobox(opts, textvariable=self.page_size_var, values=list(_CONVERTER_PAGE_SIZES),
                     state="readonly", width=28).grid(row=0, column=1, sticky="w", pady=6)

        ttk.Button(f, text="Convert to PDF...", command=self.run_images_to_pdf)\
            .pack(pady=(4, 10))

    def add_images(self):
        paths = filedialog.askopenfilenames(
            parent=self, title="Select images",
            filetypes=[("Image files", " ".join("*" + e for e in _CONVERTER_IMAGE_EXTS)),
                       ("All files", "*.*")])
        for p in paths:
            self.listbox.insert("end", p)

    def remove_selected(self):
        for i in reversed(self.listbox.curselection()):
            self.listbox.delete(i)

    def move_item(self, delta):
        sel = self.listbox.curselection()
        if len(sel) != 1:
            return
        i = sel[0]
        j = i + delta
        if 0 <= j < self.listbox.size():
            item = self.listbox.get(i)
            self.listbox.delete(i)
            self.listbox.insert(j, item)
            self.listbox.selection_set(j)

    def run_images_to_pdf(self):
        paths = list(self.listbox.get(0, "end"))
        if not paths:
            messagebox.showwarning("No images", "Add at least one image first.", parent=self)
            return
        out_pdf = filedialog.asksaveasfilename(
            parent=self, title="Save PDF as", defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")])
        if not out_pdf:
            return
        page_size = _CONVERTER_PAGE_SIZES[self.page_size_var.get()]
        self._run_task(lambda cb: _conv_images_to_pdf(paths, out_pdf, page_size, progress=cb),
                       done_msg=lambda r: "Saved PDF:\n%s" % r)

    # ---- Tab 2: PDF -> Images ----
    def _build_pdf_to_images_tab(self):
        f = self.tab_p2i

        src = ttk.LabelFrame(f, text="Source PDF")
        src.pack(fill="x", padx=10, pady=(10, 4))
        self.pdf_var = tk.StringVar()
        ttk.Entry(src, textvariable=self.pdf_var).pack(side="left", fill="x",
                                                       expand=True, padx=(8, 4), pady=8)
        ttk.Button(src, text="Browse...", command=self.pick_pdf).pack(side="right", padx=8, pady=8)

        dst = ttk.LabelFrame(f, text="Output Folder")
        dst.pack(fill="x", padx=10, pady=4)
        self.outdir_var = tk.StringVar()
        ttk.Entry(dst, textvariable=self.outdir_var).pack(side="left", fill="x",
                                                          expand=True, padx=(8, 4), pady=8)
        ttk.Button(dst, text="Browse...", command=self.pick_outdir).pack(side="right", padx=8, pady=8)

        opts = ttk.LabelFrame(f, text="Image Options")
        opts.pack(fill="x", padx=10, pady=4)

        ttk.Label(opts, text="Format:").grid(row=0, column=0, sticky="w", padx=8, pady=6)
        self.fmt_var = tk.StringVar(value="JPG")
        ttk.Combobox(opts, textvariable=self.fmt_var, values=_CONVERTER_OUT_FORMATS,
                     state="readonly", width=8).grid(row=0, column=1, sticky="w", pady=6)

        ttk.Label(opts, text="DPI:").grid(row=0, column=2, sticky="w", padx=(20, 8))
        self.dpi_var = tk.StringVar(value="200")
        ttk.Combobox(opts, textvariable=self.dpi_var,
                     values=["72", "96", "150", "200", "300", "600"],
                     width=8).grid(row=0, column=3, sticky="w")

        ttk.Label(opts, text="Pages:").grid(row=1, column=0, sticky="w", padx=8, pady=(0, 8))
        self.pages_var = tk.StringVar(value="all")
        ttk.Entry(opts, textvariable=self.pages_var, width=22)\
            .grid(row=1, column=1, columnspan=2, sticky="w", pady=(0, 8))
        ttk.Label(opts, text='e.g. "all" or "1-3,5,8-10"').grid(
            row=1, column=3, sticky="w", pady=(0, 8))

        ttk.Button(f, text="Convert to Images", command=self.run_pdf_to_images)\
            .pack(pady=(8, 10))

    def pick_pdf(self):
        p = filedialog.askopenfilename(parent=self, title="Select PDF",
                                       filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")])
        if p:
            self.pdf_var.set(p)
            if not self.outdir_var.get():
                self.outdir_var.set(os.path.dirname(p))

    def pick_outdir(self):
        d = filedialog.askdirectory(parent=self, title="Select output folder")
        if d:
            self.outdir_var.set(d)

    def run_pdf_to_images(self):
        pdf_path = self.pdf_var.get().strip()
        out_dir = self.outdir_var.get().strip()
        if not pdf_path or not os.path.isfile(pdf_path):
            messagebox.showwarning("No PDF", "Pick a valid PDF file first.", parent=self)
            return
        if not out_dir or not os.path.isdir(out_dir):
            messagebox.showwarning("No folder", "Pick a valid output folder.", parent=self)
            return
        try:
            dpi = int(self.dpi_var.get())
        except ValueError:
            messagebox.showwarning("Bad DPI", "DPI must be a whole number.", parent=self)
            return
        try:
            with fitz.open(pdf_path) as d:
                n = d.page_count
            pages = _conv_parse_page_range(self.pages_var.get(), n)
            if pages is not None and not pages:
                messagebox.showwarning("Bad page range",
                                       "No valid pages in that range (PDF has %d pages)." % n,
                                       parent=self)
                return
        except ValueError:
            messagebox.showwarning("Bad page range",
                                   'Use "all" or something like "1-3,5,8-10".', parent=self)
            return

        fmt = self.fmt_var.get()
        self._run_task(
            lambda cb: _conv_pdf_to_images(pdf_path, out_dir, fmt, dpi, pages, progress=cb),
            done_msg=lambda r: "Wrote %d image(s) to:\n%s" % (len(r), out_dir))

    # ---- threaded runner ----
    def _run_task(self, task, done_msg):
        """Run a conversion on a worker thread so the UI stays responsive."""
        self.progress["value"] = 0
        self.status.config(text="Working...")

        def cb(done, total):
            self.after(0, lambda: (
                self.progress.configure(maximum=total, value=done),
                self.status.config(text="%d / %d" % (done, total))))

        def worker():
            try:
                result = task(cb)
                self.after(0, lambda: (
                    self.status.config(text="Done"),
                    messagebox.showinfo("Finished", done_msg(result), parent=self)))
            except tk.TclError:
                pass  # window was closed mid-conversion
            except Exception as e:
                self.after(0, lambda e=e: (
                    self.status.config(text="Error"),
                    messagebox.showerror("Conversion failed", str(e), parent=self)))

        threading.Thread(target=worker, daemon=True).start()


# ══════════════════════════════════════════════════════════════════════════════
#  STANDALONE HOST  —  wraps a single tab widget in its own window with its own
#  JSON storage. Provides the small app-facing API the tab widget expects
#  (mark_dirty, push_undo, do_undo/redo, data, save_all, capture_current, etc.)
#  so the tab class runs unchanged, without the full multi-tab Organizer.
# ══════════════════════════════════════════════════════════════════════════════

_HOST_STORAGE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "paint_data.json")
_HOST_BACKUP  = _HOST_STORAGE + ".bak"
_HOST_TABKIND = "paint"
_HOST_TITLE   = "Gibbs Paint"

_HostBase = TkinterDnD.Tk if DND_OK else tk.Tk


class StandaloneApp(_HostBase):
    def __init__(self):
        super().__init__()
        self.title(_HOST_TITLE)
        self.geometry("1200x800")
        self.undo_mgr = UndoManager()
        self.dirty = False
        self.current_widget = None
        self.status_var = tk.StringVar(value="Ready.")

        self.data = self._load()
        # a standalone app holds exactly ONE tab
        self.tab = self.data["tabs"][0]
        # engine-backed apps (chat, atr) keep their brain data under "gibbs"
        self.data.setdefault("gibbs", {})
        # voice engine is only created for apps that need it
        self.voice = None

        # toolbar: Save + Undo/Redo + status
        bar = ttk.Frame(self)
        bar.pack(side="top", fill="x")
        ttk.Button(bar, text="Save", command=lambda: self.save_all()).pack(side="left", padx=3, pady=3)
        self.undo_btn = ttk.Button(bar, text="Undo", command=self.do_undo, state="disabled")
        self.undo_btn.pack(side="left", padx=2)
        self.redo_btn = ttk.Button(bar, text="Redo", command=self.do_redo, state="disabled")
        self.redo_btn.pack(side="left", padx=2)
        ttk.Label(bar, textvariable=self.status_var, foreground="#555").pack(side="right", padx=8)

        self.workspace = ttk.Frame(self)
        self.workspace.pack(side="top", fill="both", expand=True)

        self.current_widget = PaintCanvas(self.workspace, self, self.tab)
        self.current_widget.pack(fill="both", expand=True)

        self.bind_all("<Control-s>", lambda e: self.save_all())
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(AUTOSAVE_MS, self._autosave_tick)
        self._update_undo_redo_buttons()

    # ---- storage ----
    def _load(self):
        for path in (_HOST_STORAGE, _HOST_BACKUP):
            if os.path.exists(path):
                try:
                    with open(path, "r", encoding="utf-8") as f:
                        data = json.load(f)
                    if data.get("tabs"):
                        return data
                except Exception:
                    continue
        return {"tabs": [make_default_tab(_HOST_TABKIND, _HOST_TITLE, seed_reminders=True)]}

    def save_all(self, show_toast=True):
        try:
            self.capture_current()
        except Exception:
            pass
        try:
            if os.path.exists(_HOST_STORAGE):
                shutil.copy2(_HOST_STORAGE, _HOST_BACKUP)
        except Exception:
            pass
        tmp = _HOST_STORAGE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(self.data, f, indent=2)
        os.replace(tmp, _HOST_STORAGE)
        self.dirty = False
        self.status_var.set("Saved.")

    def _autosave_tick(self):
        if self.dirty:
            self.save_all(show_toast=False)
            self.status_var.set("Autosaved.")
        self.after(AUTOSAVE_MS, self._autosave_tick)

    def _on_close(self):
        try:
            self.save_all(show_toast=False)
        except Exception:
            pass
        self.destroy()

    # ---- app API the tab widget calls ----
    def mark_dirty(self):
        self.dirty = True
        self.status_var.set("Unsaved changes...")

    def capture_current(self):
        if self.current_widget is not None and hasattr(self.current_widget, "capture"):
            self.current_widget.capture()

    def push_undo(self, tab):
        self.undo_mgr.push(tab)
        self._update_undo_redo_buttons()

    def do_undo(self):
        tab = self.tab
        snap = self.undo_mgr.undo(tab)
        if snap is not None:
            self._replace_tab(snap)
        self._update_undo_redo_buttons()

    def do_redo(self):
        tab = self.tab
        snap = self.undo_mgr.redo(tab)
        if snap is not None:
            self._replace_tab(snap)
        self._update_undo_redo_buttons()

    def _replace_tab(self, snap):
        # swap tab data and rebuild the widget in place
        self.data["tabs"][0] = snap
        self.tab = snap
        if self.current_widget is not None:
            self.current_widget.destroy()
        self.current_widget = PaintCanvas(self.workspace, self, self.tab)
        self.current_widget.pack(fill="both", expand=True)
        self.mark_dirty()

    def _update_undo_redo_buttons(self):
        tid = self.tab.get("id")
        try:
            self.undo_btn.configure(state="normal" if self.undo_mgr.can_undo(tid) else "disabled")
            self.redo_btn.configure(state="normal" if self.undo_mgr.can_redo(tid) else "disabled")
        except Exception:
            pass

    # ---- no-op / stub methods for features that only exist in the full app ----
    def add_tab(self, *a, **k):
        messagebox.showinfo(_HOST_TITLE, "This standalone app has a single tab.")

    def show_tab(self, *a, **k):
        pass

    def update_word_count(self, *a, **k):
        pass

    def export_organizer(self):
        """Save this app's data to a chosen .organizer (JSON) file."""
        self.capture_current()
        path = filedialog.asksaveasfilename(
            title="Export", defaultextension=".organizer",
            filetypes=[("Organizer file", "*.organizer"), ("JSON", "*.json"), ("All", "*.*")])
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(self.data, f, indent=2)
            messagebox.showinfo("Export", "Saved to:\n%s" % path)
        except Exception as ex:
            messagebox.showerror("Export failed", str(ex))

    def import_organizer(self):
        """Load this app's data from a chosen .organizer (JSON) file."""
        path = filedialog.askopenfilename(
            title="Import",
            filetypes=[("Organizer file", "*.organizer"), ("JSON", "*.json"), ("All", "*.*")])
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if not data.get("tabs"):
                messagebox.showerror("Import failed", "No tabs found in that file.")
                return
            self.data = data
            self.tab = self.data["tabs"][0]
            self.data.setdefault("gibbs", {})
            self._rebuild_widget()
            self.mark_dirty()
        except Exception as ex:
            messagebox.showerror("Import failed", str(ex))

    def clear_current(self):
        if not messagebox.askyesno("Clear", "Reset this tab to blank? (This can't be undone.)"):
            return
        self.data["tabs"][0] = make_default_tab(_HOST_TABKIND, _HOST_TITLE)
        self.tab = self.data["tabs"][0]
        self._rebuild_widget()
        self.mark_dirty()

    def clear_all(self):
        self.clear_current()

    def _rebuild_widget(self):
        if self.current_widget is not None:
            self.current_widget.destroy()
        self.current_widget = PaintCanvas(self.workspace, self, self.tab)
        self.current_widget.pack(fill="both", expand=True)

    def open_image_pdf_converter(self):
        try:
            ImagePdfConverterWindow(self)
        except Exception as ex:
            messagebox.showinfo("Converter", "Image/PDF converter unavailable:\n%s" % ex)


def main():
    pass
    app = StandaloneApp()
    app.mainloop()


def _crash_report(exc_type, exc_value, exc_tb):
    import traceback
    msg = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
    try:
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                               "paint_crash.txt"), "w", encoding="utf-8") as f:
            f.write(msg)
    except Exception:
        pass
    try:
        from tkinter import messagebox as _mb
        _mb.showerror("Unexpected error", str(exc_value))
    except Exception:
        pass


if __name__ == "__main__":
    sys.excepthook = _crash_report
    main()
