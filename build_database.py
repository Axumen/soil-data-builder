#!/usr/bin/env python3
"""
Build a relational SQLite database from the lab Excel worksheets.

Discovery:
  Searches the workspace AND one level of subfolders for *.xlsx files whose name
  matches:  {BH id}-{number1} - {Test id}{number}.xlsx
  e.g.  BH-01 - NMC1.xlsx,  BH-1 - LLPL1.xlsx,  BH-02 - GSA1.xlsx

  * number1 (the borehole number) may be zero-padded ("01") or not ("1") and is
    normalised to a zero-padded id (BH-01, BH-02, ...).
  * Test ids recognised: NMC (natural moisture content), LLPL (liquid/plastic
    limits) and GSA (grain-size analysis: gravel / sand / fines %).

Extracted values:
  * NMC  -> nmc_pct
  * LLPL -> ll, pl, pi
  * GSA  -> gravel_pct, sand_pct, fines_pct, uscs, description,
            main_classification ('cohesive' = SILT/CLAY, 'cohesionless' = SAND/GRAVEL,
            from the capitalized main soil word in the description), and the
            gradation values d10_mm, d30_mm, d50_mm, d60_mm, cu, cc.
  The ll/pl/pi columns hold a number, or the literal text 'NP', 'insufficient sample',
  'no recovery', 'no penetration', 'visual description only' or '*' when the source
  table says so. A '-' in the source (decided: not tested) is written literally as
  '-'; a true blank stays empty (undecided). Any other value in an LL/PL/PI cell is
  REJECTED (not stored) and reported in the `notes` column as 'unaccepted value'.
  The GSA index table's water content / gravel / sand / fines / USCS cells may also
  carry '*' or '-'; those markers are preserved too (_num_or_marker), while genuine
  Excel errors are discarded.

D-values and Cu / Cc (GSA SHT A / SHT B):
  D10, D30, D50, D60 are INTERPOLATED log-linearly from the measured
  (diameter, % passing) series. The template's own formulas are NOT used: they fit
  one straight line between only the coarsest and finest sieves and evaluate it
  wherever asked, which extrapolates without limit and yields impossible answers
  (BH-01 ss-1: D10 = 4.63 mm although 94.85% passes the #4, giving D10 > D50 and
  Cu < 1). Cu = D60/D10 and Cc = D30^2/(D10*D60); when D10 cannot be placed, Cu and
  Cc are not calculated either.

  Interpolation is used whenever the measured series brackets the target percentage.
  A small overshoot past the finest measured point is tolerated (_GSA_D_TOL = 2
  percentage points), i.e. for D10: #200 passing < 10% interpolates, 10-12%
  extrapolates, and > 12% is REFUSED. Refused values are written as the literal '-'
  (deliberately not calculable), which is distinct from a blank (no sieve data at
  all). Never extrapolated beyond that tolerance.

  Note when querying: SQLite sorts text above numbers, so `WHERE cu > 1` also matches
  the '-' rows. Guard numeric comparisons with
  `AND typeof(cu) IN ('real','integer')`.

Merging (a sample may appear in several files):
  * a real (numeric) value beats a missing value / text token (e.g. 'NP');
  * when two values disagree and one comes from GSA, GSA wins;
  * conflicts are recorded in the `notes` column.

Outputs:
  * soil_samples_by_depth.csv, cell_map.csv
    (+ soil_investigation.db, schema.sql when the SQLite files are asked for)
"""

import csv
import glob
import itertools
import os
import re
import shutil
import sqlite3
import sys
import tempfile
import time

import openpyxl

# optional: only needed to merge the per-borehole PDFs after export
try:
    from pypdf import PdfReader, PdfWriter
except Exception:                       # pragma: no cover - optional dependency
    PdfReader = PdfWriter = None

OUT_DB = "soil_investigation.db"
OUT_SCHEMA = "schema.sql"
OUT_CSV = "soil_samples_by_depth.csv"
OUT_CELLMAP = "cell_map.csv"                 # field -> source file/sheet/cell (for the CSV->GSA import)
OUT_DIR_NAME = "Soil Data"                   # default output folder name

# boring-log extraction is a SEPARATE product: its own files, never merged into
# the NMC / LLPL / GSA database above.
OUT_BL_DB = "boring_log.db"
OUT_BL_CSV = "boring_log_samples.csv"

# the GSA + boring-log merge is a SEPARATE product too. Its CSV is a deliverable,
# so it goes to the merged folder (next to the exe) under a readable name; the
# optional .db stays in the output folder with the other working files.
OUT_MERGED_DB = "merged_soil_investigation.db"
OUT_MERGED_XLSX = "Summary of Field and Laboratory Test Results.xlsx"

EXTRACTED_TESTS = ("NMC", "LLPL", "GSA")

SAMPLE_CODE_RE = re.compile(r"^(ss|cs|uds)-(\d+)$", re.IGNORECASE)

# {BH id}-{number1} - {Test id}{number}.xlsx   (number1 may be "01" or "1")
FILE_PATTERN = re.compile(
    r"^(?P<prefix>[A-Za-z]+)-(?P<bnum>\d+)\s*-\s*(?P<test>[A-Za-z]+)(?P<tnum>\d+)\.xlsx$",
    re.IGNORECASE,
)

# Boring-log workbook -> export ALL its sheets.  e.g. 'BH-01 - Boring Log.xlsx'
BORING_LOG_PATTERN = re.compile(
    r"^(?P<prefix>[A-Za-z]+)-(?P<bnum>\d+)\s*-\s*Boring Log\.xlsx$",
    re.IGNORECASE,
)

# UCT workbook -> export ONLY its 'graph' sheet. 'UCT' comes right after the
# borehole id, then what was tested and the sample, in any words:
#   'BH-01 - UCT ROCK cs-09.xlsx', 'BH-01 - UCT UDS uds-01.xlsx',
#   'BH-01 - UCT BASALT cs-11.xlsx', 'BH-01 - UCT ROCK cs-9 Latest.xlsx'
# Not 'BH-01 - xUCT ...': an x in front marks a file that is set aside. The blank
# template, 'BH-xx - UCT ROCK cs-xx Latest.xlsx', is skipped too: xx is no number.
UCT_PATTERN = re.compile(
    r"^(?P<prefix>[A-Za-z]+)-(?P<bnum>\d+)\s*-\s*UCT(?=[\s_.-]|ROCK)(?P<rest>[^\\/]*)\.xlsx$",
    re.IGNORECASE,
)
# The sample in the rest of a UCT name: the first ss / cs / uds code with a number
# ('cs-09', 'uds-01', 'cs9', 'CS - 11'), not part of a longer word.
UCT_SAMPLE = re.compile(r"(?<![A-Za-z])(?P<stype>ss|cs|uds)\s*-?\s*(?P<snum>\d+)", re.IGNORECASE)
# The sample's depth, optional, in brackets after it: '(1.00-2.00)' or '(1.00)'
# ('(1.00 m - 2.00 m)', '(1.00 to 2.00)' too). The numbers need their decimals, so
# a Windows copy's '(2)' is not taken for a depth. It tells apart two files of the
# same sample number (cs-1 and cs-01) and orders them, shallowest first.
UCT_DEPTH = re.compile(
    r"\(\s*(?P<top>\d+\.\d+)\s*m?\s*"
    r"(?:(?:-|\u2013|\u2014|~|to)\s*(?P<bottom>\d+\.\d+)\s*m?\s*)?\)",
    re.IGNORECASE)

# Text tokens allowed in the ll/pl/pi columns instead of a number. A long phrase can
# be split across the ll/pl/pi cells, so its individual words are matched too.
_LLPL_PHRASES = (
    "insufficient sample",
    "no recovery",
    "no penetration",
    "visual description only",
)
_LLPL_WORDS = frozenset(w for p in _LLPL_PHRASES for w in p.split())

# single-cell markers accepted verbatim (written straight through to the CSV)
_LLPL_MARKS = ("*",)


def get_base_dir():
    """Folder to search / write to: the .exe's folder when frozen, else this script's."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def default_out_dir():
    """Default output folder: '<exe dir>/Soil Data'."""
    return os.path.join(get_base_dir(), OUT_DIR_NAME)


def default_merged_dir():
    """Default folder for the merged results (the per-borehole 'BH-X.pdf' files
    and the field + lab summary CSV): the exe's own folder, i.e. next to the
    borehole folders rather than inside the output folder."""
    return get_base_dir()


def _connect(db_path, write_db):
    """SQLite connection for a build. The reports are made from SQL queries, so a
    database is always needed; without `write_db` it lives in memory only and no
    .db file is written (an old one is left as it is)."""
    if not write_db:
        return sqlite3.connect(":memory:")
    db_path = _long_path(db_path)
    if os.path.exists(db_path):
        os.remove(db_path)
    return sqlite3.connect(db_path)


# Windows refuses paths of MAX_PATH (260) characters or more unless they are
# written in their '\\?\' form; deep project folders reach that easily.
_LONG_PATH = 240


def _long_path(path):
    r"""`path` in the form Windows accepts past 260 characters ('\\?\X:\...'),
    when it is that long; unchanged otherwise, and on other systems."""
    if os.name != "nt":
        return path
    p = os.path.abspath(path)
    if len(p) < _LONG_PATH or p.startswith("\\\\?\\"):
        return path
    if p.startswith("\\\\"):                          # \\server\share\...
        return "\\\\?\\UNC\\" + p[2:]
    return "\\\\?\\" + p


def _open_csv_for_write(path):
    """open() for writing a CSV, with a clear message when Excel has it open or
    the folder cannot be found. Long paths are written in their long form."""
    try:
        return open(_long_path(path), "w", newline="", encoding="utf-8")
    except PermissionError:
        raise RuntimeError("%s is open in another program (Excel?) - close it and "
                           "run again" % path) from None
    except FileNotFoundError as e:
        folder = os.path.dirname(os.path.abspath(path))
        if not os.path.isdir(_long_path(folder)):
            why = "the folder does not exist"
        else:
            why = "Windows could not create the file there (%s)" % (e.strerror or e)
        raise RuntimeError("Could not write %s in %s: %s. The full path is %d characters "
                           "long; if the folder is deep, choose a shorter output / merged "
                           "folder." % (os.path.basename(path), folder, why,
                                        len(os.path.abspath(path)))) from None


def _trim_path(path, sep):
    """Drop the spaces and dots that end a folder name, as Windows does when it
    creates the folder ('Results ' -> 'Results') but not when it opens a file in
    it: left in, the file cannot be found."""
    head, tail = (path[:2], path[2:]) if path[1:2] == ":" else ("", path)
    return head + sep.join(p if p in ("", ".", "..") else (p.rstrip(" .") or p)
                           for p in tail.split(sep))


def _norm(path):
    """Normalise a folder typed or pasted into the window or the command line:
    without surrounding spaces or quotes (Explorer's 'Copy as path' adds them),
    in this platform's separator, and on Windows without the spaces or dots that
    end a folder name."""
    if not path:
        return path
    path = path.strip().strip('"').strip("'").strip()
    if not path:
        return path
    path = os.path.normpath(path)
    return _trim_path(path, os.sep) if os.name == "nt" else path


# ----------------------------------------------------------------------------
# Workbook loading with recalculation
#
# Many lab workbooks are produced by tools that write formulas without computing
# them, so openpyxl's cached values are stale (e.g. a sample name built with
# CONCAT reads as 'ss-' instead of 'ss-7'). We let Excel recalculate a copy once
# (cached on disk by path+mtime) and read values from that.
# ----------------------------------------------------------------------------
_RECALC_MEMO = {}

# one shared Excel instance for the whole run (creating one per file is slow)
_EXCEL_APP = None


def _excel_app():
    """Return the shared Excel.Application, creating it on first use."""
    global _EXCEL_APP
    if _EXCEL_APP is None:
        import win32com.client
        app = win32com.client.DispatchEx("Excel.Application")
        app.Visible = False
        app.DisplayAlerts = False
        try:
            app.AskToUpdateLinks = False
        except Exception:
            pass
        _EXCEL_APP = app
    return _EXCEL_APP


def _excel_quit():
    """Quit the shared Excel instance if one is running (safe to call always)."""
    global _EXCEL_APP
    app, _EXCEL_APP = _EXCEL_APP, None
    if app is not None:
        try:
            app.Quit()
        except Exception:
            pass


def _recalc_dir():
    d = os.path.join(tempfile.gettempdir(), "soildb_recalc")
    os.makedirs(d, exist_ok=True)
    return d


def _recalculated_path(src):
    """Path to a recalculated copy of `src` (Excel), cached by path+mtime.
    Falls back to `src` when Excel/pywin32 is unavailable or anything fails."""
    src = os.path.abspath(src)
    if src in _RECALC_MEMO:
        return _RECALC_MEMO[src]

    result = src
    try:
        import hashlib

        mtime = os.path.getmtime(src)
        key = hashlib.md5(("%s|%s" % (src, mtime)).encode("utf-8")).hexdigest()[:12]
        dst = os.path.join(_recalc_dir(), "%s_%s" % (key, os.path.basename(src)))
        if not os.path.exists(dst):
            excel = _excel_app()
            wb = None
            try:
                wb = excel.Workbooks.Open(src, ReadOnly=True)
                # 'Calculation' can only be set once a workbook is open
                excel.Calculation = -4105            # xlCalculationAutomatic
                excel.CalculateFullRebuild()
                wb.SaveCopyAs(dst)
            finally:
                if wb is not None:
                    try:
                        wb.Close(False)
                    except Exception:
                        pass
        if os.path.exists(dst) and os.path.getsize(dst) > 0:
            result = dst
    except Exception:
        result = src

    _RECALC_MEMO[src] = result
    return result


# Excel's error values, as openpyxl reads them from a cell
EXCEL_ERRORS = frozenset(("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!",
                          "#N/A", "#GETTING_DATA", "#SPILL!", "#CALC!", "#FIELD!",
                          "#BLOCKED!", "#CONNECT!", "#BUSY!", "#UNKNOWN!", "#PYTHON!"))

# {source path: [sheet!cell, ...]} - cells the recalculation turned into an error,
# read as last saved in the workbook instead
_RECALC_RESTORED = {}


def is_excel_error(v):
    return isinstance(v, str) and v.strip().upper() in EXCEL_ERRORS


def _load_wb(path, data_only=True):
    """Load a workbook for reading, recalculating formulas first where possible.

    The recalculation runs in a hidden Excel of its own, without the user's
    add-ins and without the other workbooks open. A formula that needs them (an
    add-in function, INDIRECT into another workbook, ...) then comes out as an
    error such as #NAME? or #REF!, although the user's Excel shows its value. Such
    a cell is read as last saved in the workbook instead (when that is not an
    error too)."""
    src = os.path.abspath(path)
    used = _recalculated_path(path)
    wb = openpyxl.load_workbook(used, data_only=data_only)
    if data_only and os.path.abspath(used) != src:
        _restore_errors(wb, src)
    return wb


def restored_notes(paths):
    """Report lines for the workbooks among `paths` that had cells read as last
    saved because Excel's recalculation turned them into errors."""
    out = []
    for p in paths:
        cells = _RECALC_RESTORED.get(os.path.abspath(p))
        if cells:
            out.append("%s: %d formula cell(s) the recalculation could not compute "
                       "(%s%s) read as last saved in Excel"
                       % (os.path.basename(p), len(cells), ", ".join(cells[:3]),
                          ", ..." if len(cells) > 3 else ""))
    return out


def _restore_errors(wb, src):
    errors = [(ws.title, c.coordinate) for ws in wb.worksheets
              for row in ws.iter_rows() for c in row if is_excel_error(c.value)]
    restored = []
    if errors:
        try:
            saved = openpyxl.load_workbook(src, data_only=True)
        except Exception:
            saved = None
        for sheet, coord in errors if saved is not None else ():
            try:
                v = saved[sheet][coord].value
            except KeyError:
                continue
            if v is not None and not is_excel_error(v):
                wb[sheet][coord].value = v
                restored.append("%s!%s" % (sheet, coord))
    if restored:
        _RECALC_RESTORED[src] = restored
    else:
        _RECALC_RESTORED.pop(src, None)


# ----------------------------------------------------------------------------
# Schema
# ----------------------------------------------------------------------------
SCHEMA_SQL = """
PRAGMA foreign_keys = ON;

CREATE TABLE boreholes (
    borehole_id  TEXT PRIMARY KEY,           -- 'BH-01' (zero-padded)
    project_name TEXT,
    client       TEXT,
    location     TEXT,
    source_file  TEXT
);

CREATE TABLE samples (
    sample_id     INTEGER PRIMARY KEY AUTOINCREMENT,
    borehole_id   TEXT NOT NULL REFERENCES boreholes(borehole_id),
    sample_code   TEXT NOT NULL,             -- 'ss-1', 'cs-2', 'uds-1'
    sample_type   TEXT NOT NULL CHECK (sample_type IN ('SS','CS','UDS')),
    sample_number INTEGER NOT NULL,
    depth_from_m  REAL,                      -- NULL for qualifier-only samples
    depth_to_m    REAL,
    UNIQUE (borehole_id, sample_code)
);

CREATE TABLE index_properties (
    index_property_id INTEGER PRIMARY KEY AUTOINCREMENT,
    sample_id         INTEGER NOT NULL REFERENCES samples(sample_id),
    nmc_pct           REAL,                  -- NMC
    ll                NUMERIC,               -- LLPL: number, or 'NP'/'insufficient sample'/'no recovery'/'no penetration'
    pl                NUMERIC,
    pi                NUMERIC,
    uscs              TEXT,                  -- USCS classification (from GSA index table)
    description       TEXT,                  -- soil description (from GSA index table)
    gravel_pct        REAL,                  -- GSA
    sand_pct          REAL,
    fines_pct         REAL,
    d10_mm            NUMERIC,               -- GSA sieve sheets: computed, or '-' when
    d30_mm            NUMERIC,               --   it would need extrapolation past the data
    d50_mm            NUMERIC,               --   (see _d_at / _GSA_D_TOL)
    d60_mm            NUMERIC,
    cu                NUMERIC,               -- Cu = D60/D10   ('-' when D10 unknown)
    cc                NUMERIC,               -- Cc = D30^2/(D10*D60)   ('-' when D10 unknown)
    main_classification TEXT,                -- 'cohesive' (SILT/CLAY) | 'cohesionless' (SAND/GRAVEL)
    notes             TEXT,                  -- merge-conflict notes
    nmc_source        TEXT,
    atterberg_source  TEXT,
    gsa_source        TEXT,
    UNIQUE (sample_id)
);

CREATE INDEX idx_samples_borehole ON samples(borehole_id);
CREATE INDEX idx_samples_depth    ON samples(depth_from_m, depth_to_m);

CREATE VIEW v_index_properties AS
SELECT
    b.borehole_id,
    s.sample_code,
    s.sample_type,
    s.sample_number,
    s.depth_from_m,
    s.depth_to_m,
    ip.nmc_pct,
    ip.ll,
    ip.pl,
    ip.pi,
    ip.uscs,
    ip.description,
    ip.gravel_pct,
    ip.sand_pct,
    ip.fines_pct,
    ip.d10_mm,
    ip.d30_mm,
    ip.d50_mm,
    ip.d60_mm,
    ip.cu,
    ip.cc,
    ip.main_classification,
    ip.notes
FROM samples s
JOIN boreholes b           ON b.borehole_id = s.borehole_id
LEFT JOIN index_properties ip ON ip.sample_id = s.sample_id
-- boreholes in natural order (P-20 before P-145): prefix, then number
ORDER BY substr(b.borehole_id, 1, instr(b.borehole_id, '-')),
         CAST(substr(b.borehole_id, instr(b.borehole_id, '-') + 1) AS INTEGER),
         (s.depth_from_m IS NULL), s.depth_from_m, s.depth_to_m, s.sample_number;
"""


# ----------------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------------
def to_float(x):
    if x is None:
        return None
    if isinstance(x, (int, float)):
        return float(x)
    s = str(x).strip()
    if s in ("", "-", "#VALUE!", "#DIV/0!", "#NUM!"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _num_or_marker(cell):
    """A numeric value rounded to 2 dp, or a marker cell kept verbatim.

    GSA index cells (water content, and the LL/PL/PI cells) may carry '-' ("not
    tested") or '*' ("see the note") instead of a number. A plain to_float() treats
    '-' as no value and fails on '*', silently dropping both - so the marker is
    preserved as text and written straight through to the CSV.
    """
    if cell is None:
        return None
    if isinstance(cell, (int, float)):
        return round(float(cell), 2)
    s = str(cell).strip()
    if s == "":
        return None
    if s == "-" or s in _LLPL_MARKS:
        return s
    try:
        return round(float(s), 2)
    except ValueError:
        return None                            # incl. #VALUE!/#DIV/0!/#NUM!


def parse_depth(depth):
    """Parse a depth cell into (from_m, to_m).

    'x.xx-y.yy' -> (from, to); a single value 'x.xx' -> (from, None) because some
    GSA templates record only the top of the interval; anything else -> (None, None).
    """
    if not isinstance(depth, str):
        return None, None
    s = depth.strip()
    if "-" in s:
        a, b = s.split("-", 1)
        fa, fb = to_float(a), to_float(b)
        if fa is None or fb is None:
            return None, None
        return fa, fb
    v = to_float(s)
    if v is None:
        return None, None
    return v, None


def norm_sample(code):
    """Return (sample_type, sample_number) from 'ss-1' / 'cs-2' / 'uds-1'."""
    m = SAMPLE_CODE_RE.match(code.strip())
    return m.group(1).upper(), int(m.group(2))


def _pick_sheet(ws_names, preferred):
    low = [n.lower() for n in ws_names]
    for p in preferred:
        if p.lower() in low:
            return ws_names[low.index(p.lower())]
    return ws_names[0]


def _llpl_value(cell, issues, where):
    """Validate one LL/PL/PI cell value.

    Accepted: a number, 'NP', '-' (decided: not tested), '*' or one of
    _LLPL_PHRASES, or a true blank (undecided -> None). Anything else, including
    Excel formula errors, is rejected (an issue is recorded) and stored as None.

    Matching is case-insensitive, but the phrase is stored with the CASE WRITTEN IN
    THE SHEET ('No Recovery' stays 'No Recovery'); only runs of whitespace are
    collapsed. 'NP' is the one canonical form (any case -> 'NP').
    """
    if cell is None:
        return None                           # true blank: undecided
    if isinstance(cell, (int, float)):
        return round(float(cell), 2)
    s = str(cell).strip()
    if s == "":
        return None                           # true blank: undecided
    if s == "-":
        return "-"                            # decided: not tested
    if s in _LLPL_MARKS:
        return s                              # e.g. '*', written straight through
    try:
        return round(float(s), 2)
    except ValueError:
        pass
    disp = " ".join(s.split())                # source casing preserved
    key = disp.lower()
    if key == "np":
        return "NP"
    if key in _LLPL_PHRASES:
        return disp
    issues.append("%s: unaccepted value %r" % (where, s))
    return None


def _parse_llpl_triplet(llc, plc, pic):
    """Validate the three LL/PL/PI cells of the GSA index table.

    Accepted cell content: a number, 'NP', '-' (decided: not tested), '*' or one of
    _LLPL_PHRASES (possibly split across the cells, e.g. 'insufficient' in LL and
    'sample' in PL), or a true blank (undecided -> None). Anything else is rejected
    and reported.

    Returns (ll, pl, pi, issues).
    """
    issues = []
    per = []
    fragments = []                # [(column index, text)] for phrases split across cells

    def classify(cell, where):
        if cell is None:
            per.append(None)                 # true blank: undecided
            return
        if isinstance(cell, (int, float)):
            per.append(round(float(cell), 2))
            return
        s = str(cell).strip()
        if s == "":
            per.append(None)                 # true blank: undecided
            return
        if s == "-":
            per.append("-")                  # decided: not tested
            return
        if s in _LLPL_MARKS:
            per.append(s)                    # e.g. '*' - kept in its own column
            return
        try:
            per.append(round(float(s), 2))
            return
        except ValueError:
            pass
        disp = " ".join(s.split())           # source casing preserved
        t = disp.lower()
        if t == "np":
            per.append("NP")
            return
        if t in _LLPL_PHRASES:
            per.append(disp)                 # a complete phrase stays in its OWN column
            return
        if t and all(w in _LLPL_WORDS for w in t.split()):
            # a fragment: it may join with the neighbouring cell(s), e.g.
            # 'insufficient' in LL + 'sample' in PL -> 'insufficient sample'
            per.append(None)
            fragments.append((len(per) - 1, disp))
            return
        issues.append("%s: unaccepted value %r" % (where, s))
        per.append(None)

    for i, cell in enumerate((llc, plc, pic)):
        classify(cell, ("ll", "pl", "pi")[i])

    if fragments:
        joined = " ".join(d for _, d in fragments)   # each part's own casing
        for phrase in _LLPL_PHRASES:
            if joined.lower() == phrase:
                per[fragments[0][0]] = joined        # in the first cell that held a part
                return per[0], per[1], per[2], issues
        issues.append("LL/PL/PI: unaccepted text %r" % joined)
    return per[0], per[1], per[2], issues


# ----------------------------------------------------------------------------
# File discovery
# ----------------------------------------------------------------------------
def discover(base_dir=None):
    base_dir = _norm(base_dir) or get_base_dir()
    patterns = (
        os.path.join(base_dir, "*.xlsx"),
        os.path.join(base_dir, "*", "*.xlsx"),   # one level of subfolders
    )
    found = []
    for path in itertools.chain.from_iterable(glob.glob(p) for p in patterns):
        path = _norm(path)
        m = FILE_PATTERN.match(os.path.basename(path))
        if not m:
            continue
        bh = "%s-%02d" % (m.group("prefix").upper(), int(m.group("bnum")))
        found.append(dict(
            bh=bh,
            test=m.group("test").upper(),
            num=int(m.group("tnum")),
            path=path,
        ))
    found.sort(key=lambda f: (bh_sort_key(f["bh"]), f["test"], f["num"]))
    return found


# ----------------------------------------------------------------------------
# PDF export (Excel -> PDF via Excel COM)
# ----------------------------------------------------------------------------
def discover_pdf_targets(base_dir=None):
    """Workbooks to export:
      * 'BH-X - Boring Log.xlsx'         -> export ALL sheets
      * 'BH-X - GSA<k>.xlsx'             -> export ONLY the 'GRAPH' sheet
      * 'BH-X - UCT <...> cs-<n>.xlsx'   -> export ONLY the 'graph' sheet
        (UCT ROCK, UCT UDS uds-<n>, UCT BASALT, ...)

    Each target carries its borehole id so the per-borehole PDFs can be merged,
    and `sheet`: the one sheet to export (None = all sheets).
    """
    base_dir = _norm(base_dir) or get_base_dir()
    patterns = (
        os.path.join(base_dir, "*.xlsx"),
        os.path.join(base_dir, "*", "*.xlsx"),   # one level of subfolders
    )
    targets = []
    for path in itertools.chain.from_iterable(glob.glob(p) for p in patterns):
        path = _norm(path)
        name = os.path.basename(path)
        mb = BORING_LOG_PATTERN.match(name)
        if mb:
            bh = "%s-%02d" % (mb.group("prefix").upper(), int(mb.group("bnum")))
            targets.append(dict(path=path, kind="boring", bh=bh, num=0, sheet=None,
                                label=bh + " - Boring Log"))
            continue
        mu = UCT_PATTERN.match(name)
        if mu:
            bh = "%s-%02d" % (mu.group("prefix").upper(), int(mu.group("bnum")))
            rest = mu.group("rest")
            ms = UCT_SAMPLE.search(rest)
            sample = "%s-%d" % (ms.group("stype").lower(), int(ms.group("snum"))) if ms else ""
            md = UCT_DEPTH.search(rest, ms.end() if ms else 0)
            if md:
                top, bottom = md.group("top"), md.group("bottom")
                depth = "%s-%s" % (top, bottom) if bottom else top
                depth_key = (float(top), float(bottom or top))
            else:
                depth, depth_key = "", ()
            targets.append(dict(path=path, kind="uct", bh=bh, sheet="graph",
                                num=int(ms.group("snum")) if ms else 0, sample=sample,
                                depth=depth, depth_key=depth_key,
                                label=os.path.splitext(name)[0]))
            continue
        mg = FILE_PATTERN.match(name)
        if mg and mg.group("test").upper() == "GSA":
            bh = "%s-%02d" % (mg.group("prefix").upper(), int(mg.group("bnum")))
            targets.append(dict(path=path, kind="gsa", bh=bh, sheet="GRAPH",
                                num=int(mg.group("tnum")),
                                label=os.path.splitext(name)[0]))
    # boring log first, then GSA1, GSA2, ..., then UCT by sample number (merge order)
    targets.sort(key=_pdf_merge_order)
    return targets


def _pdf_merge_order(t):
    return (bh_sort_key(t["bh"]), PDF_KINDS.index(t["kind"])) + _in_kind_order(t)


def _in_kind_order(t):
    """Order within a file type: GSA by number, UCT by sample number, then depth
    (cs-1 at 1.00 m before cs-1 at 5.00 m; no depth first)."""
    return (t["num"], t.get("depth_key", ()), t["path"])


# File types the PDF export handles, in merge order, and their display names.
PDF_KINDS = ("boring", "gsa", "uct")
PDF_KIND_NAMES = {"boring": "boring log", "gsa": "GSA", "uct": "UCT"}
_PDF_KIND_ALIASES = {"boring": "boring", "boringlog": "boring", "boring-log": "boring",
                     "boring_log": "boring", "log": "boring", "bl": "boring",
                     "gsa": "gsa",
                     "uct": "uct", "uctrock": "uct", "uct-rock": "uct", "uct_rock": "uct",
                     "rock": "uct", "ucs": "uct"}

NO_PDF_TARGETS = ("No workbooks to export: no 'BH-X - Boring Log.xlsx', "
                  "'BH-X - GSA<number>.xlsx' or 'BH-X - UCT ... .xlsx' "
                  "files found in:\n%s")


def bh_sort_key(bh):
    """Natural order for borehole ids: by prefix, then by number, so 'P-20' comes
    before 'P-145' and 'BH-09' before 'BH-10' (plain text order gets the first
    wrong once numbers reach three digits)."""
    m = re.match(r"^([A-Za-z]+)-(\d+)$", str(bh))
    return (m.group(1).upper(), int(m.group(2)), "") if m else (str(bh).upper(), -1, str(bh))


def bh_id(text):
    """Normalised borehole id: 'bh-7', 'BH-07', ' BH - 7 ' -> 'BH-07'; None if not one."""
    m = re.match(r"^\s*([A-Za-z]+)\s*-\s*(\d+)\s*$", str(text or ""))
    return "%s-%02d" % (m.group(1).upper(), int(m.group(2))) if m else None


def pdf_file_label(target):
    """Short name of an export target: 'Boring Log', 'GSA1', 'UCT cs-9',
    'UCT cs-1 (1.00-2.00)', ..."""
    if target["kind"] == "boring":
        return "Boring Log"
    if target["kind"] == "uct":
        return " ".join(x for x in ("UCT", target["sample"],
                                    "(%s)" % target["depth"] if target.get("depth") else "") if x)
    return "GSA%d" % target["num"]


def pdf_borehole_groups(base_dir=None):
    """The boreholes the PDF export found, for choosing which ones to export.

    [{key: (folder, bh), folder, bh, targets: [...]}] in borehole order, each with
    its workbooks in merge order. The same BH id in two folders is two entries,
    just as it becomes two separate merged PDFs.
    """
    groups = {}
    for t in discover_pdf_targets(base_dir):
        groups.setdefault((os.path.dirname(t["path"]), t["bh"]), []).append(t)
    return [dict(key=k, folder=k[0], bh=k[1], targets=v)
            for k, v in sorted(groups.items(),
                               key=lambda kv: (bh_sort_key(kv[0][1]), kv[0][0]))]


def _merge_pdfs(pdf_paths, out_path):
    """Merge PDFs in the given order into `out_path`; returns the page count."""
    if PdfReader is None or PdfWriter is None:
        raise RuntimeError("pypdf is not installed (pip install pypdf)")
    writer = PdfWriter()
    try:
        for p in pdf_paths:
            for page in PdfReader(p).pages:
                writer.add_page(page)
        with open(out_path, "wb") as f:
            writer.write(f)
        return len(writer.pages)
    finally:
        writer.close()


def _com_error_text(e):
    """Excel's own message from a COM error ('Document not saved. ...'), else str(e)."""
    info = getattr(e, "excepinfo", None)
    if info and len(info) > 2 and info[2]:
        return str(info[2]).strip()
    return str(e)


def _file_locked(path):
    """True when `path` exists but cannot be opened for writing. On Windows that
    almost always means another program (e.g. a PDF viewer) has it open, and Excel
    then fails with the uninformative 'Document not saved'."""
    if not os.path.exists(path):
        return False
    try:
        with open(path, "r+b"):
            return False
    except PermissionError:
        return True
    except OSError:
        return False


# PDF printers a refused sheet is laid out for, in order of preference.
PDF_PRINTERS = ("Adobe PDF", "Microsoft Print to PDF")


def _pdf_printers():
    """The installed PDF_PRINTERS as [(printer, Excel's name for it)], e.g.
    ('Adobe PDF', 'Adobe PDF on Ne01:'); empty when none is (or not on Windows)."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"Software\Microsoft\Windows NT\CurrentVersion\Devices") as k:
            found = []
            for device in PDF_PRINTERS:
                try:
                    value = winreg.QueryValueEx(k, device)[0]     # 'winspool,Ne01:'
                except OSError:
                    continue
                port = str(value).split(",")[-1].strip()
                if port:
                    found.append((device, "%s on %s" % (device, port)))
            return found
    except Exception:
        return []


_PRINTER_BEFORE = None    # Excel's printer before _use_pdf_printer switched it


def _use_pdf_printer():
    """Lay out every sheet of this export for a PDF printer rather than whatever
    printer Excel has (some printers cannot take a template's page setup, and
    Excel then refuses to save the PDF): Adobe PDF, else Microsoft Print to PDF.
    Excel still writes the PDF itself. Returns the report line; _restore_printer()
    sets Excel's printer back."""
    global _PRINTER_BEFORE
    try:
        excel = _excel_app()
        before = excel.ActivePrinter
    except Exception:
        return "as set in Excel"
    problems = []
    for device, name in _pdf_printers():
        try:
            excel.ActivePrinter = name
        except Exception as e:
            problems.append("'%s': %s" % (name, _com_error_text(e)))
            continue
        _PRINTER_BEFORE = before
        return "%s%s  (Excel's own, %s, is set back afterwards)" % (
            name, "" if not problems else " - " + "; ".join(problems), before)
    return "%s - %s" % (before, "; ".join(problems) if problems else
                        "no PDF printer installed (%s)" % " or ".join(
                            "'%s'" % p for p in PDF_PRINTERS))


def _restore_printer():
    """Set Excel's printer back to what it was before _use_pdf_printer()."""
    global _PRINTER_BEFORE
    before, _PRINTER_BEFORE = _PRINTER_BEFORE, None
    if before and _EXCEL_APP is not None:
        try:
            _EXCEL_APP.ActivePrinter = before
        except Exception:
            pass


def _print_titles_name(sh):
    """The sheet's 'Print_Titles' name (Page Layout > Print Titles), or None.
    Changing the name, unlike sheet.PageSetup, works on a protected sheet."""
    try:
        for n in sh.Parent.Names:
            sheet, _, name = str(n.Name).rpartition("!")
            if name.lower() == "print_titles" and \
                    sheet.strip("'").replace("''", "'").lower() == str(sh.Name).lower():
                return n
    except Exception:
        pass
    return None


_TITLE_ROWS = re.compile(r"(?:'(?:[^']|'')*'|[^,=']+)!\$?\d+:\$?\d+")


def _export_sheet(sh, path, notes=None):
    """Export one sheet to PDF, laid out for the printer the export uses (Adobe
    PDF, else Microsoft Print to PDF: see _use_pdf_printer). When Excel refuses it
    ('Document not saved'), try again, one step further each time, the steps that
    change the least first: laid out for the other PDF printer and then for
    Excel's own printer (some printers cannot take a template's page setup),
    printed with Microsoft Print to PDF, copied into a new workbook, without the
    columns repeated on every page, and without any print titles. The workbook is
    open read-only and never saved, and the printer is set back afterwards; what
    worked goes into `notes`. If nothing works, the error lists every attempt,
    whether the sheet prints when its print area is ignored (a test only, not
    kept), and the printer."""
    try:
        sh.ExportAsFixedFormat(0, path)               # 0 = xlTypePDF
        return
    except Exception as e:
        first = _com_error_text(e)
    tried = []
    excel = getattr(sh, "Application", None)
    try:
        printer = excel.ActivePrinter                 # the one the export uses
    except Exception:
        printer = None

    def note(text):
        if notes is not None:
            notes.append("sheet '%s' %s" % (sh.Name, text))

    def failed(what, e):
        err = _com_error_text(e)
        tried.append("%s: %s" % (what, "same error" if err == first else err))

    def attempt(what, change, why):
        try:
            change()
            sh.ExportAsFixedFormat(0, path)
        except Exception as e:
            failed(what, e)
            return False
        note("%s: %s" % (what, why))
        return True

    def switch(name):
        try:
            excel.ActivePrinter = name
            return True
        except Exception as e:
            failed("switching to '%s'" % name, e)
            return False

    printers = _pdf_printers()
    others = [name for _, name in printers]
    if _PRINTER_BEFORE:
        others.append(_PRINTER_BEFORE)
    others = [n for i, n in enumerate(others) if n != printer and n not in others[:i]]
    on = ""
    try:
        # 1: laid out for the other printers: Adobe PDF, Microsoft Print to PDF,
        #    then Excel's own
        why = "'%s' could not lay it out" % printer if printer else "Excel could not lay it out"
        for name in others:
            if switch(name) and attempt("laid out for '%s'" % name, lambda: None, why):
                return

        # 2: printed with Microsoft Print to PDF (Adobe PDF would print PostScript)
        for device, name in printers:
            if device == "Microsoft Print to PDF" and switch(name):
                try:
                    if os.path.exists(path):
                        os.remove(path)
                    sh.PrintOut(PrintToFile=True, PrToFileName=path)
                    for _ in range(50):               # the driver may lag
                        if os.path.exists(path) and os.path.getsize(path):
                            break
                        time.sleep(0.2)
                    if not (os.path.exists(path) and os.path.getsize(path)):
                        raise RuntimeError("no file was written")
                    note("printed with '%s': Excel could not save it as PDF itself"
                         % name)
                    return
                except Exception as e:
                    failed("printed with '%s'" % name, e)
        if printer and others:
            switch(printer)                           # back to the export's printer

        # 3: a copy in a new workbook
        try:
            sh.Copy()                                 # into a new workbook
            nb = excel.ActiveWorkbook
            try:
                nb.Worksheets(1).ExportAsFixedFormat(0, path)
            finally:
                nb.Close(False)
            note("printed from a copy in a new workbook%s: Excel could not print it "
                 "in its own workbook" % on)
            return
        except Exception as e:
            failed("copied to a new workbook" + on, e)

        # 4-5: fewer print titles (these change the PDF: the last resort)
        titles = _print_titles_name(sh)
        if titles is not None:
            refers = str(titles.RefersTo)
            rows = ",".join(_TITLE_ROWS.findall(refers))
            if rows and "=" + rows != refers:
                def no_columns():
                    titles.RefersTo = "=" + rows
                if attempt("printed without its repeated columns (%s)%s"
                           % (refers.lstrip("="), on),
                           no_columns, "Excel could not print it with them"):
                    return
            if attempt("printed without its print titles" + on, titles.Delete,
                       "Excel could not print it with them"):
                return
    finally:
        if printer and others:
            try:
                excel.ActivePrinter = printer
            except Exception:
                pass

    probe = os.path.join(tempfile.mkdtemp(prefix="soildb_probe_"), "probe.pdf")
    try:
        sh.ExportAsFixedFormat(0, probe, IgnorePrintAreas=True)
        tried.append("ignoring its print area (a test only): prints")
    except Exception as e:
        failed("ignoring its print area (a test only)", e)
    finally:
        shutil.rmtree(os.path.dirname(probe), ignore_errors=True)
    if printer:
        tried.append("printer: %s" % printer)
    if not printers:
        tried.append("no PDF printer installed (%s)" % " or ".join(
            "'%s'" % p for p in PDF_PRINTERS))
    raise RuntimeError("%s [tried %s]" % (first, "; ".join(tried)))


def _export_sheets_separately(wb, pdf_path, notes=None):
    """Fallback when exporting a workbook's sheets together fails: export each
    visible sheet on its own, then join the ones that worked into `pdf_path`.

    One sheet Excel cannot print - typically a blank leftover template page or a
    broken print area - makes the all-sheets export fail as a whole with 'Document
    not saved'; this way the other sheets still reach the PDF.

    Returns [(sheet name, reason)] for the sheets left out. Raises if no sheet
    could be exported.
    """
    tmp = tempfile.mkdtemp(prefix="soildb_pdf_")
    try:
        parts, skipped = [], []
        for i, sh in enumerate(wb.Sheets, start=1):
            if sh.Visible not in (-1, True):     # hidden: never exported anyway
                continue
            part = os.path.join(tmp, "%03d.pdf" % i)
            try:
                _export_sheet(sh, part, notes)
                parts.append(part)
            except Exception as e:
                skipped.append((sh.Name, _com_error_text(e)))
        if not parts:
            raise RuntimeError("no sheet could be exported (%s)" % "; ".join(
                "sheet '%s': %s" % s for s in skipped))
        _merge_pdfs(parts, pdf_path)
        return skipped
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def _export_workbook_pdf(src, pdf_path, only_sheet=None, notes=None):
    """Export one workbook to PDF using the locally installed Excel (COM).

    Returns [(sheet name, reason)] for any sheet that had to be left out of the
    PDF; an empty list means the export is complete. Anything worth knowing about
    how it was printed is added to `notes`.
    """
    if _file_locked(pdf_path):
        raise RuntimeError("%s is open in another program (a PDF viewer?) - close "
                           "it and export again" % os.path.basename(pdf_path))
    excel = _excel_app()
    wb = None
    try:
        wb = excel.Workbooks.Open(src, ReadOnly=True)
        if only_sheet:
            ws = None
            for s in wb.Worksheets:
                if s.Name.strip().lower() == only_sheet.lower():
                    ws = s
                    break
            if ws is None:
                raise ValueError("sheet %r not found" % only_sheet)
            _export_sheet(ws, pdf_path, notes)
            return []
        try:
            wb.ExportAsFixedFormat(0, pdf_path)      # whole workbook, all sheets
            return []
        except Exception:
            return _export_sheets_separately(wb, pdf_path, notes)
    finally:
        if wb is not None:
            try:
                wb.Close(False)
            except Exception:
                pass


def export_pdf(base_dir=None, out_dir=None, merge=True, boreholes=None,
               merge_kinds=None, merged_dir=None, only=None, progress=None):
    """Export boring-log workbooks (all sheets), GSA workbooks (GRAPH sheet only)
    and UCT workbooks (graph sheet only) to PDF into the output folder.

    Each workbook gets its own PDF in `out_dir`, then - when `merge` is on - the
    PDFs belonging to the same borehole (same folder + BH id) are combined into one
    '<BH id>.pdf' in `merged_dir` (default: the exe's folder). A borehole with only
    one PDF to merge gets no merged file.

    `boreholes` limits the export to some boreholes: BH ids ('BH-07', 'bh-7') and/or
    (folder, BH id) keys from pdf_borehole_groups(). None exports every borehole.
    `merge_kinds` chooses what the merged PDFs contain and in which order: any of
    'boring', 'gsa' and 'uct', listed first to last (None = all three, in that
    order). Within a type, GSA files go by number and UCT files by sample number.
    The individual PDFs are exported either way.

    `only` re-exports some workbooks (paths), e.g. the ones that failed last time:
    the chosen boreholes' other workbooks are not exported again, their PDFs from
    the last export are merged as they are. An empty list only re-merges.

    Each borehole is merged as soon as its own workbooks are done. `progress`, if
    given, is called with a dict per step, so a window can show the export live:
      {"event": "plan", "boreholes": [...], "total": n, "merge": bool, "again": bool}
      {"event": "file", "path": p, "state": "running"|"done"|"partial"|"failed",
       "skipped": [(sheet, reason)] (partial), "error": text (failed)}
      {"event": "merge", "key": (folder, bh), "state": "done"|"failed"|"none",
       "path", "pages", "without": [labels] (done), "error" (failed), "reason" (none)}
      {"event": "log", "line": text}   - each line of the report, as written

    Returns a text report of the exports.
    """
    base_dir = _norm(base_dir) or get_base_dir()
    out_dir = _norm(out_dir) or default_out_dir()
    merged_dir = _norm(merged_dir) or default_merged_dir()
    targets = all_targets = discover_pdf_targets(base_dir)
    if not targets:
        return NO_PDF_TARGETS % base_dir

    # ---- what goes into the merged PDFs, in the order given ----
    kinds, bad = [], []
    for k in (PDF_KINDS if merge_kinds is None else merge_kinds):
        token = str(k).strip().lower().replace(" ", "")
        if not token:
            continue
        if token in _PDF_KIND_ALIASES:
            if _PDF_KIND_ALIASES[token] not in kinds:
                kinds.append(_PDF_KIND_ALIASES[token])
        else:
            bad.append(str(k).strip())
    if bad:
        return "Unknown merge type(s): %s - use: %s." % (", ".join(bad), ", ".join(PDF_KINDS))

    # ---- which boreholes ----
    def key_of(t):
        return (os.path.dirname(t["path"]), t["bh"])

    all_keys = {key_of(t) for t in targets}
    missing = []
    if boreholes is not None:
        want_keys, want_ids = set(), set()
        for b in boreholes:
            if isinstance(b, (tuple, list)):
                want_keys.add((_norm(b[0]), b[1]))
            elif str(b).strip():
                i = bh_id(b)
                if i:
                    want_ids.add(i)
                else:
                    missing.append(str(b).strip())
        missing = sorted(want_ids - {t["bh"] for t in targets}, key=bh_sort_key) + missing
        targets = [t for t in targets if t["bh"] in want_ids or key_of(t) in want_keys]

    # a BH id found in more than one folder is shown with its folder name
    folders_per_id = {}
    for f, b in all_keys:
        folders_per_id.setdefault(b, set()).add(f)

    def bh_name(key):
        f, b = key
        return "%s (%s)" % (b, os.path.basename(f) or "root") \
            if len(folders_per_id[b]) > 1 else b

    chosen = sorted({key_of(t) for t in targets}, key=lambda k: (bh_sort_key(k[1]), k[0]))
    L = ["=== PDF export ===",
         "  search:    %s" % base_dir,
         "  output:    %s" % out_dir,
         "  boreholes: %s" % ("all %d" % len(all_keys) if len(chosen) == len(all_keys)
                              else "%s  (%d of %d)" % (", ".join(map(bh_name, chosen)),
                                                       len(chosen), len(all_keys)))]
    if missing:
        L.append("  not found: %s" % ", ".join(missing))
    L.append("  merge:     %s" % (" + ".join(PDF_KIND_NAMES[k] for k in kinds)
                                  + " into BH-X.pdf" if merge and kinds else "off"))
    if merge and kinds:
        L.append("  merged to: %s" % merged_dir)
    redo = None if only is None else {_norm(p) for p in only}
    if redo is not None:
        again = [os.path.basename(t["path"]) for t in targets if t["path"] in redo]
        L.append("  re-export: %s  (the other PDFs as last exported)"
                 % (", ".join(again) if again else "none - merge only"))
    if not targets:
        L.append("Nothing to export: none of the chosen boreholes were found.")
        return "\n".join(L)

    def emit(event, **info):
        if progress is not None:
            info["event"] = event
            progress(info)

    def say(line):
        L.append(line)
        emit("log", line=line)

    for line in L:
        emit("log", line=line)
    os.makedirs(out_dir, exist_ok=True)
    merging = bool(merge and kinds)

    # File names are worked out over EVERY workbook found, not only the chosen
    # ones, so a borehole's PDFs get the same names whichever boreholes are
    # exported (and a re-export finds the PDFs of the last one). The same workbook
    # name in two folders would export to the same PDF, the second overwriting the
    # first (and the first borehole's merged PDF would then pick up the other
    # folder's pages): a name already taken by another folder gets that folder's
    # name added. Case-insensitive, as Windows file names are. The merged PDFs
    # alike: the first folder's BH-01 is 'BH-01.pdf', another's 'BH-01 (folder).pdf'.
    pdf_paths, stem_folder = {}, {}
    for t in all_targets:
        stem = os.path.splitext(os.path.basename(t["path"]))[0]
        folder = os.path.dirname(t["path"])
        if stem_folder.setdefault(stem.lower(), folder) != folder:
            stem = "%s (%s)" % (stem, os.path.basename(folder) or "root")
        pdf_paths[t["path"]] = os.path.join(out_dir, stem + ".pdf")
    merged_paths, merged_folder = {}, {}
    for f, b in sorted(all_keys, key=lambda k: (bh_sort_key(k[1]), k[0])):
        stem = b
        if merged_folder.setdefault(b, f) != f:
            stem = "%s (%s)" % (b, os.path.basename(f) or "root")
        merged_paths[(f, b)] = os.path.join(merged_dir, stem + ".pdf")

    groups = {}                        # (folder, bh) -> its targets, in merge order
    for t in targets:
        groups.setdefault(key_of(t), []).append(t)
    order = sorted(groups, key=lambda k: (bh_sort_key(k[1]), k[0]))
    emit("plan", merge=merging, again=redo is not None,
         total=sum(redo is None or t["path"] in redo for t in targets),
         boreholes=[dict(key=k, name=bh_name(k),
                         merged=os.path.basename(merged_paths[k]),
                         to_merge=sum(t["kind"] in kinds for t in groups[k]) if merging else 0,
                         files=[dict(path=t["path"], name=os.path.basename(t["path"]),
                                     label=pdf_file_label(t), kind=t["kind"],
                                     pdf=pdf_paths[t["path"]],
                                     export=redo is None or t["path"] in redo)
                                for t in groups[k]])
                    for k in order])

    ok = failed = partial = 0
    M = []                             # the merge section, reported after the exports
    merged_n = merge_failed = 0
    if merging:
        os.makedirs(merged_dir, exist_ok=True)
    if any(redo is None or t["path"] in redo for t in targets):
        say("  printer:   %s" % _use_pdf_printer())
    try:
        for k in order:
            produced, lost = [], []    # this borehole's PDFs / workbooks without one
            for t in groups[k]:
                pdf_path = pdf_paths[t["path"]]
                if redo is not None and t["path"] not in redo:
                    # not exported this time: its PDF from the last export is used
                    if os.path.exists(pdf_path):
                        produced.append((t, pdf_path))
                    else:
                        lost.append(t)
                    continue
                name = os.path.basename(t["path"])
                scope = "%s sheet only" % t["sheet"] if t["sheet"] else "all sheets"
                emit("file", path=t["path"], state="running")
                notes = []
                try:
                    skipped = _export_workbook_pdf(t["path"], pdf_path, only_sheet=t["sheet"],
                                                   notes=notes)
                except Exception as e:
                    failed += 1
                    lost.append(t)
                    msg = _com_error_text(e)
                    say("  FAILED %s: %s" % (name, msg))
                    emit("file", path=t["path"], state="failed", error=msg)
                    continue
                ok += 1
                produced.append((t, pdf_path))
                say("  exported %s  (%s) -> %s" % (name, scope, os.path.basename(pdf_path)))
                for note in notes:
                    say("    note: %s" % note)
                for sheet, reason in skipped:
                    say("    ! sheet '%s' left out: %s" % (sheet, reason))
                partial += bool(skipped)
                emit("file", path=t["path"], state="partial" if skipped else "done",
                     skipped=skipped)

            if not merging:
                continue
            # ---- merge this borehole's PDFs right away ----
            bh = k[1]
            items = sorted((x for x in produced if x[0]["kind"] in kinds),
                           key=lambda x: (kinds.index(x[0]["kind"]),) + _in_kind_order(x[0]))
            without = [t for t in lost if t["kind"] in kinds]
            if len(items) < 2:
                why = ("1 PDF" if items else "no PDF of the chosen types" if produced
                       else "no PDF exported")
                M.append("  %s: %s - nothing to merge" % (bh, why))
                emit("merge", key=k, state="none", reason=why)
                continue
            merged_path = merged_paths[k]
            try:
                if _file_locked(merged_path):
                    raise RuntimeError("%s is open in another program (a PDF viewer?) "
                                       "- close it and export again"
                                       % os.path.basename(merged_path))
                pages = _merge_pdfs([p for _, p in items], merged_path)
            except Exception as e:
                merge_failed += 1
                M.append("  MERGE FAILED %s: %s" % (bh, e))
                emit("merge", key=k, state="failed", error=str(e))
                continue
            merged_n += 1
            M.append("  merged %d PDF(s) -> %s  (%d pages: %s)" % (
                len(items), os.path.basename(merged_path), pages,
                ", ".join(os.path.basename(p) for _, p in items)))
            if without:
                M.append("    ! without %s: not exported"
                         % ", ".join(os.path.basename(t["path"]) for t in without))
            emit("merge", key=k, state="done", path=merged_path, pages=pages,
                 without=[pdf_file_label(t) for t in without])
    finally:
        _restore_printer()
        _excel_quit()

    say("Exported %d, failed %d." % (ok, failed))
    if partial:
        say("  %d workbook(s) exported with sheets left out (!): Excel could not "
            "export those sheets, typically a blank leftover template page or a "
            "broken print area - check them in the workbook. The other sheets "
            "were exported one by one, so any header/footer page numbers count "
            "each sheet separately." % partial)
    if merge and not kinds:
        say("")
        say("Merge skipped: no file type chosen for the merged PDFs.")
    elif merge:
        say("")
        say("=== Merge per borehole (%s) ===" % " + ".join(PDF_KIND_NAMES[k] for k in kinds))
        for line in M:
            say(line)
        say("Merged %d borehole PDF(s), failed %d." % (merged_n, merge_failed))
    return "\n".join(L)


# ----------------------------------------------------------------------------
# Parsers  (each returns a list of contribution dicts keyed by sample code)
# ----------------------------------------------------------------------------
def parse_nmc(path):
    """NMC sheet: 6-sample summary blocks -> {code, depth_from, depth_to, nmc}."""
    wb = _load_wb(path)
    ws = wb[_pick_sheet(wb.sheetnames, ("nmc",))]
    out = []
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        r = row[0].row
        for col in ("B", "D", "F", "H", "J", "L"):
            code = ws[f"{col}{r}"].value
            if not (isinstance(code, str) and SAMPLE_CODE_RE.match(code.strip())):
                continue
            code = code.strip()
            d0, d1 = parse_depth(ws[f"{col}{r + 1}"].value)
            if d0 is None or d1 is None:
                continue                       # e.g. "no sample" -> no data
            wc = _num_or_marker(ws[f"{col}{r + 8}"].value)
            out.append(dict(code=code, depth_from=d0, depth_to=d1, nmc=wc))
    return out


def parse_llpl(path):
    """LLPL sheet: sample column-groups -> {code, ll, pl, pi, issues}."""
    wb = _load_wb(path)
    ws = wb[_pick_sheet(wb.sheetnames, ("Data",))]
    out = []
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        label = row[0].value
        if not (isinstance(label, str) and "LIQUID LIMIT TEST" in label):
            continue
        r = row[0].row
        for col in ("B", "F", "J", "N", "R"):
            snum = to_float(ws[f"{col}{r}"].value)
            if snum is None:
                continue
            issues = []
            ll = _llpl_value(ws[f"{col}{r + 11}"].value, issues, "ll")
            pl = _llpl_value(ws[f"{col}{r + 20}"].value, issues, "pl")
            pi = round(ll - pl, 2) if (isinstance(ll, (int, float))
                                       and isinstance(pl, (int, float))) else None
            out.append(dict(code=f"ss-{int(snum)}", ll=ll, pl=pl, pi=pi,
                            issues=issues or None))
    return out


_GSA_HEADER_KEYS = {
    "SAMPLE NAME": "code",
    "DEPTH": "depth",
    "WATER CONTENT": "nmc",
    "LL": "ll",
    "PL": "pl",
    "PI": "pi",
    "USCS": "uscs",
    "DESCRIPTION": "description",
    "GRAVEL": "gravel",
    "SAND": "sand",
    "FINES": "fines",
}

# GSA GRAPH index-table columns that may be written back from the compiled CSV
_GSA_WRITABLE_FIELDS = ("depth", "nmc", "ll", "pl", "pi", "uscs", "description")


def _cell(ws, col_map, field, row):
    col = col_map.get(field)
    if col is None:
        return None
    return ws[f"{col}{row}"].value


def _text_cell(ws, col_map, field, row, issues):
    """A text cell of the index table; an Excel error (a formula Excel could not
    compute, in the saved workbook too) is left out and noted in `issues`."""
    v = _cell(ws, col_map, field, row)
    if is_excel_error(v):
        issues.append("%s: %s in %s!%s%d - left blank (check the formula there)"
                      % (field, v.strip(), ws.title, col_map[field], row))
        return None
    return v


def _gsa_header_col_map(ws, hdr_row):
    col_map = {}
    for c in ws[hdr_row]:
        if isinstance(c.value, str):
            lab = c.value.strip().upper()
            for key, field in _GSA_HEADER_KEYS.items():
                if lab == key or lab.startswith(key):
                    col_map[field] = c.column_letter
    return col_map


def _parse_gsa_index_table(wb):
    """Parse the 'INDEX PROPERTY TESTS' table (usually in the GRAPH sheet).

    Columns read: sample name, depth, water content, LL, PL, PI, USCS, description,
    gravel, sand, fines. LL/PL/PI may hold 'NP', 'insufficient sample',
    'no recovery' or 'no penetration' -> written literally into ll/pl/pi.
    """
    out = []
    for name in wb.sheetnames:
        ws = wb[name]
        title_row = None
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
            for c in row:
                if isinstance(c.value, str) and "INDEX PROPERTY" in c.value.upper():
                    title_row = c.row
                    break
            if title_row:
                break
        if title_row is None:
            continue
        col_map = _gsa_header_col_map(ws, title_row + 1)
        if not col_map:
            continue

        for row in ws.iter_rows(min_row=title_row + 2, max_row=ws.max_row):
            r = row[0].row
            code = _cell(ws, col_map, "code", r)
            if code is None or str(code).strip() == "":
                break
            if not (isinstance(code, str) and SAMPLE_CODE_RE.match(code.strip())):
                continue
            code = code.strip()

            d0, d1 = parse_depth(_cell(ws, col_map, "depth", r))
            ll, pl, pi, issues = _parse_llpl_triplet(
                _cell(ws, col_map, "ll", r),
                _cell(ws, col_map, "pl", r),
                _cell(ws, col_map, "pi", r),
            )
            uscs = _text_cell(ws, col_map, "uscs", r, issues)
            desc = _text_cell(ws, col_map, "description", r, issues)

            cells = {}
            for fld in _GSA_WRITABLE_FIELDS:
                col = col_map.get(fld)
                if col:
                    cells[fld] = "%s%d" % (col, r)

            out.append(dict(
                code=code, depth_from=d0, depth_to=d1,
                nmc=_num_or_marker(_cell(ws, col_map, "nmc", r)),
                ll=ll, pl=pl, pi=pi,
                gravel=_num_or_marker(_cell(ws, col_map, "gravel", r)),
                sand=_num_or_marker(_cell(ws, col_map, "sand", r)),
                fines=_num_or_marker(_cell(ws, col_map, "fines", r)),
                uscs=(uscs.strip() if isinstance(uscs, str) else None),
                description=(desc.strip() if isinstance(desc, str) else None),
                issues=issues or None,
                cells=cells or None,
                sheet=name,
            ))
    return out


_GSA_D_TOL = 2.0        # % passing of extrapolation allowed past the measured range


def _gsa_gradation(ws, hdr_row):
    """[(diameter_mm, pct_passing), ...] per sample block, coarsest first.

    Reads the 'Diameter (mm)' / '% Passing' column pair of each block (C/F, H/K,
    M/P on the standard template).

    The template derives its D-values from a SINGLE straight line fitted between
    only the coarsest and finest sieves, then evaluates that line wherever asked
    - extrapolating with no restriction.  On a curved gradation that produces
    impossible answers (D10 = 4.63 mm on a sample where 94.85% passes the #4, so
    D10 > D50 and Cu < 1).  We take the measured series and interpolate it
    properly instead.

    Rows are walked down while the diameter keeps decreasing, which stops at the
    helper block further down the sheet: its columns also hold numbers (10, 76.2,
    0.425 ...) that would otherwise be mistaken for sieve sizes.  A row with no
    diameter is skipped rather than terminating the walk, so a populated
    hydrometer block below #200 joins the series automatically.
    """
    diam_cols, pass_cols = [], []
    for c in ws[hdr_row]:
        v = c.value.strip() if isinstance(c.value, str) else None
        if v == "Diameter (mm)":
            diam_cols.append(c.column)
        elif v == "% Passing":
            pass_cols.append(c.column)

    blocks = []
    for dcol, pcol in zip(diam_cols, pass_cols):
        series, prev = [], None
        for r in range(hdr_row + 1, ws.max_row + 1):
            d = to_float(ws.cell(row=r, column=dcol).value)
            if d is None or d <= 0:
                continue
            if prev is not None and d >= prev:
                break                       # sieve sizes must keep decreasing
            prev = d
            p = to_float(ws.cell(row=r, column=pcol).value)
            if p is not None and 0 < p <= 100:
                series.append((d, p))
        blocks.append(series)
    return blocks


def _d_at(pct, series, tol=_GSA_D_TOL):
    """Diameter (mm) at `pct` % passing, log-linearly interpolated.

    Returns None when `pct` lies outside the measured range by more than `tol`
    percentage points - exactly the case where the template extrapolates and
    invents a value.  Interpolation is safe whenever the series brackets `pct`;
    a small overshoot past the finest measured point is tolerated (e.g. #200
    passing 10-12% for D10).
    """
    if len(series) < 2:
        return None
    if pct > series[0][1]:
        if pct - series[0][1] > tol:
            return None
        a, b = series[0], series[1]
    elif pct < series[-1][1]:
        if series[-1][1] - pct > tol:
            return None
        a, b = series[-2], series[-1]
    else:
        a = b = None
        for i in range(len(series) - 1):
            if series[i][1] >= pct >= series[i + 1][1]:
                a, b = series[i], series[i + 1]
                break
        if a is None:
            return None
    d1, p1 = a
    d2, p2 = b
    if p1 == p2 or d1 <= 0 or d2 <= 0:
        return None
    frac = (pct - p1) / float(p2 - p1)
    return round(d1 * (d2 / d1) ** frac, 4)


def _parse_gsa_sieves(wb):
    """Gravel / sand / fines + D10, D30, D50, D60, Cu, Cc from the SHT A / SHT B tables."""
    out = []
    for name in wb.sheetnames:
        if "graph" in name.lower():
            continue
        ws = wb[name]

        sample_row = depth_row = sieve_hdr_row = None
        sieve_rows = {}  # {"#4": row, "#200": row}
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
            a = row[0].value
            if isinstance(a, str):
                al = a.strip().lower()
                if "sample no" in al:
                    sample_row = row[0].row
                elif "depth" in al:
                    depth_row = row[0].row
                elif "sieve" in al:
                    sieve_hdr_row = row[0].row
                elif a.strip() in ("#4", "#200"):
                    sieve_rows[a.strip()] = row[0].row

        if sample_row is None or depth_row is None or sieve_hdr_row is None:
            continue

        passing_cols = []
        for c in ws[sieve_hdr_row]:
            if isinstance(c.value, str) and c.value.strip() == "% Passing":
                passing_cols.append(c.column_letter)

        grads = _gsa_gradation(ws, sieve_hdr_row)

        for i, code_col in enumerate(("E", "I", "N")):
            code = ws[f"{code_col}{sample_row}"].value
            if not (isinstance(code, str) and SAMPLE_CODE_RE.match(code.strip())):
                continue
            code = code.strip()
            d0, d1 = parse_depth(ws[f"{code_col}{depth_row}"].value)
            if i >= len(passing_cols):
                continue
            pc = passing_cols[i]
            p4 = to_float(ws[f"{pc}{sieve_rows['#4']}"].value) if "#4" in sieve_rows else None
            p200 = to_float(ws[f"{pc}{sieve_rows['#200']}"].value) if "#200" in sieve_rows else None
            gravel = round(100 - p4, 2) if p4 is not None else None
            fines = round(p200, 2) if p200 is not None else None
            sand = round(p4 - p200, 2) if (p4 is not None and p200 is not None) else None

            series = grads[i] if i < len(grads) else []
            d10 = _d_at(10, series)
            d30 = _d_at(30, series)
            d50 = _d_at(50, series)
            d60 = _d_at(60, series)

            cu = cc = None
            if d10 is not None and d60:
                cu = round(d60 / d10, 4)
                if d30 is not None and d10 * d60:
                    cc = round(d30 ** 2 / (d10 * d60), 4)

            # No note is recorded when a D-value cannot be placed: the '-' in the
            # column already says so, and fines_pct shows why.
            issues = []

            def keep(v):
                """A value, or '-' when a series exists but it cannot be computed."""
                if v is not None:
                    return v
                return "-" if series else None

            out.append(dict(code=code, depth_from=d0, depth_to=d1,
                            gravel=gravel, sand=sand, fines=fines,
                            d10=keep(d10), d30=keep(d30),
                            d50=keep(d50), d60=keep(d60),
                            cu=keep(cu), cc=keep(cc),
                            issues=issues))
    return out


def _main_classification(desc):
    """Cohesive (SILT/CLAY) or cohesionless (SAND/GRAVEL), from the capitalized
    (main) soil word in a description. Returns None when no such word is found."""
    if not isinstance(desc, str):
        return None
    for tok in re.findall(r"[A-Za-z]+", desc):
        if tok != tok.upper() or len(tok) < 4:
            continue                    # only all-caps words are main constituents
        if tok in ("GRAVEL", "SAND"):
            return "cohesionless"
        if tok in ("SILT", "CLAY"):
            return "cohesive"
    return None


# Consistency described from the corrected SPT N-value (Terzaghi & Peck ranges).
# Bounds are INCLUSIVE upper limits, which is what the boring logs themselves use -
# e.g. cohesionless N = 10 is still 'Loose', cohesive N = 4 is still 'Soft'.
_CONSISTENCY_RANGES = {
    "cohesionless": ((3, "Very loose"), (10, "Loose"), (30, "Medium dense"),
                     (50, "Dense"), (None, "Very dense")),
    "cohesive": ((1, "Very soft"), (4, "Soft"), (8, "Medium stiff"),
                 (15, "Stiff"), (30, "Very stiff"), (None, "Hard")),
}


def _consistency_from_n(classification, n):
    """Consistency from a cohesive/cohesionless classification and the corrected N.

    cohesionless: <=3 very loose | 4-10 loose | 11-30 medium dense | 31-50 dense | >50 very dense
    cohesive    : <=1 very soft  | 2-4 soft   | 5-8 medium stiff   | 9-15 stiff   | 16-30 very stiff | >30 hard

    Returns None when there is no classification, no N-value, or the N-value is a
    text marker rather than a number.
    """
    ranges = _CONSISTENCY_RANGES.get(classification)
    if not ranges or not isinstance(n, (int, float)):
        return None
    for limit, label in ranges:
        if limit is None or n <= limit:
            return label
    return None


def parse_gsa(path):
    """GSA workbook -> contributions.

    Uses the INDEX PROPERTY TESTS table (GRAPH sheet) as the main source and adds
    the sieve-derived values (gravel / sand / fines and D10 / D30 / D50 / D60 /
    Cu / Cc) from the SHT A / SHT B sheets. If the index table is absent, the
    sieve-derived row is used on its own.
    """
    wb = _load_wb(path)
    rows = _parse_gsa_index_table(wb)
    d_by_code = {r["code"]: r for r in _parse_gsa_sieves(wb)}

    seen = set()
    for r in rows:
        s = d_by_code.get(r["code"])
        if s:
            for f in ("d10", "d30", "d50", "d60", "cu", "cc"):
                r[f] = s.get(f)
            r["issues"] = (r.get("issues") or []) + (s.get("issues") or [])
        seen.add(r["code"])

    for r in d_by_code.values():
        if r["code"] not in seen:
            rows.append(r)
    return rows


# ----------------------------------------------------------------------------
# Merging
# ----------------------------------------------------------------------------
def _desc_vals(uniq):
    parts = []
    for v, lst in uniq.items():
        tests = sorted({t for t, _ in lst})
        parts.append("%s [%s]" % (v, "/".join(tests)))
    return " vs ".join(parts)


def _desc_pairs(uniq):
    parts = []
    for (f, t), lst in uniq.items():
        tests = sorted({x for x, _ in lst})
        parts.append("%s-%s [%s]" % (f, t, "/".join(tests)))
    return " vs ".join(parts)


def _pick(field, cands, notes):
    """cands: [(value, test, source)] non-null. Prefer a number; GSA wins on conflict."""
    if not cands:
        return None
    numeric = [c for c in cands if isinstance(c[0], (int, float))]
    if numeric and len(numeric) < len(cands):
        dropped = sorted({str(c[0]) for c in cands if not isinstance(c[0], (int, float))})
        notes.append("%s: kept numeric value over '%s'" % (field, "', '".join(dropped)))
    pool = numeric if numeric else cands
    uniq = {}
    for v, t, s in pool:
        uniq.setdefault(v, []).append((t, s))
    if len(uniq) == 1:
        return list(uniq)[0]
    gsa = [c for c in pool if c[1] == "GSA"]
    if gsa:
        notes.append("%s conflict (%s); kept GSA value %s" %
                     (field, _desc_vals(uniq), gsa[0][0]))
        return gsa[0][0]
    notes.append("%s conflict (%s); kept first value %s" %
                 (field, _desc_vals(uniq), pool[0][0]))
    return pool[0][0]


def _src_of(cs, test):
    srcs = sorted({c["source"] for c in cs if c["test"] == test})
    return "; ".join(srcs) or None


def merge_sample(bh, code, cs):
    notes = []

    # --- depth, prefer a complete interval; GSA wins on conflict ---
    all_pairs = [(c["depth_from"], c.get("depth_to"), c["test"], c["source"])
                 for c in cs if c.get("depth_from") is not None]
    complete = [p for p in all_pairs if p[1] is not None]
    pairs = complete if complete else all_pairs
    depth_from = depth_to = None
    if pairs:
        uniq = {}
        for f, t, test, src in pairs:
            uniq.setdefault((f, t), []).append((test, src))
        if len(uniq) == 1:
            depth_from, depth_to = list(uniq)[0]
        else:
            gsa = [p for p in pairs if p[2] == "GSA"]
            if gsa:
                depth_from, depth_to = gsa[0][0], gsa[0][1]
                notes.append("depth conflict (%s); kept GSA" % _desc_pairs(uniq))
            else:
                depth_from, depth_to = pairs[0][0], pairs[0][1]
                notes.append("depth conflict (%s); kept first" % _desc_pairs(uniq))

    # --- value fields (numeric + text) ---
    fields = {}
    for field in ("nmc", "ll", "pl", "pi", "gravel", "sand", "fines",
                  "d10", "d30", "d50", "d60", "cu", "cc",
                  "uscs", "description"):
        cands = [(c[field], c["test"], c["source"]) for c in cs if c.get(field) is not None]
        fields[field] = _pick(field, cands, notes)

    # --- validation issues raised by the parsers (unaccepted LL/PL/PI values) ---
    for c in cs:
        for iss in (c.get("issues") or []):
            notes.append("%s: %s" % (c["source"], iss))

    main_classification = _main_classification(fields["description"])

    return dict(
        bh=bh, code=code,
        depth_from=depth_from, depth_to=depth_to,
        nmc=fields["nmc"], ll=fields["ll"], pl=fields["pl"], pi=fields["pi"],
        gravel=fields["gravel"], sand=fields["sand"], fines=fields["fines"],
        d10=fields["d10"], d30=fields["d30"], d50=fields["d50"], d60=fields["d60"],
        cu=fields["cu"], cc=fields["cc"],
        uscs=fields["uscs"], description=fields["description"],
        main_classification=main_classification,
        notes="; ".join(notes) or None,
        nmc_source=_src_of(cs, "NMC"),
        atterberg_source=_src_of(cs, "LLPL"),
        gsa_source=_src_of(cs, "GSA"),
    )


# ----------------------------------------------------------------------------
# Build
# ----------------------------------------------------------------------------
def build(base_dir=None, include=None, out_dir=None, write_db=False):
    base_dir = _norm(base_dir) or get_base_dir()
    out_dir = _norm(out_dir) or default_out_dir()
    include = set(include) if include else set(EXTRACTED_TESTS)
    include = {t.upper() for t in include}

    os.makedirs(out_dir, exist_ok=True)
    db_path = os.path.join(out_dir, OUT_DB)
    schema_path = os.path.join(out_dir, OUT_SCHEMA)
    csv_path = os.path.join(out_dir, OUT_CSV)

    conn = _connect(db_path, write_db)
    conn.executescript(SCHEMA_SQL)

    files = discover(base_dir)

    # collect contributions from the enabled tests
    contribs = []
    skipped = []
    cell_map_rows = []
    for f in files:
        if f["test"] not in include:
            skipped.append(f)
            continue
        source = os.path.basename(f["path"])
        if f["test"] == "NMC":
            for r in parse_nmc(f["path"]):
                r.update(test="NMC", source=source, bh=f["bh"])
                contribs.append(r)
        elif f["test"] == "LLPL":
            for r in parse_llpl(f["path"]):
                r.update(test="LLPL", source=source, bh=f["bh"])
                contribs.append(r)
        elif f["test"] == "GSA":
            for r in parse_gsa(f["path"]):
                r.update(test="GSA", source=source, bh=f["bh"])
                for fld, cell in (r.get("cells") or {}).items():
                    cell_map_rows.append(dict(
                        borehole_id=f["bh"], sample_code=r["code"], field=fld,
                        source_file=f["path"], sheet=r.get("sheet"), cell=cell))
                contribs.append(r)

    # group by (bh, code) and merge
    by_sample = {}
    for c in contribs:
        by_sample.setdefault((c["bh"], c["code"]), []).append(c)
    merged = [merge_sample(bh, code, cs) for (bh, code), cs in sorted(by_sample.items())]

    # boreholes
    all_bh = sorted({m["bh"] for m in merged})
    for bh in all_bh:
        srcs = sorted({c["source"] for c in contribs if c["bh"] == bh})
        conn.execute("INSERT INTO boreholes (borehole_id, source_file) VALUES (?, ?)",
                     (bh, "; ".join(srcs)))

    # samples + index_properties
    for m in merged:
        stype, snum = norm_sample(m["code"])
        cur = conn.execute(
            """INSERT INTO samples
               (borehole_id, sample_code, sample_type, sample_number,
                depth_from_m, depth_to_m)
               VALUES (?,?,?,?,?,?)""",
            (m["bh"], m["code"], stype, snum, m["depth_from"], m["depth_to"]),
        )
        sid = cur.lastrowid
        conn.execute(
            """INSERT INTO index_properties
               (sample_id, nmc_pct, ll, pl, pi, uscs, description,
                gravel_pct, sand_pct, fines_pct,
                d10_mm, d30_mm, d50_mm, d60_mm, cu, cc,
                main_classification,
                notes, nmc_source, atterberg_source, gsa_source)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (sid, m["nmc"], m["ll"], m["pl"], m["pi"], m["uscs"], m["description"],
             m["gravel"], m["sand"], m["fines"],
             m["d10"], m["d30"], m["d50"], m["d60"], m["cu"], m["cc"],
             m["main_classification"],
             m["notes"],
             m["nmc_source"], m["atterberg_source"], m["gsa_source"]),
        )

    conn.commit()

    # CSV
    with _open_csv_for_write(csv_path) as f:
        writer = csv.writer(f)
        writer.writerow([
            "borehole_id", "sample_code", "sample_type", "sample_number",
            "depth_from_m", "depth_to_m", "nmc_pct", "ll", "pl", "pi",
            "uscs", "description",
            "gravel_pct", "sand_pct", "fines_pct",
            "d10_mm", "d30_mm", "d50_mm", "d60_mm", "cu", "cc",
            "main_classification", "notes",
        ])
        for row in conn.execute("SELECT * FROM v_index_properties"):
            writer.writerow(row)

    if write_db:
        with open(_long_path(schema_path), "w", encoding="utf-8") as f:
            f.write(SCHEMA_SQL.lstrip())

    # cell map (for the CSV -> GSA import) - persist field -> source file/sheet/cell
    cell_map_path = os.path.join(out_dir, OUT_CELLMAP)
    with _open_csv_for_write(cell_map_path) as f:
        writer = csv.writer(f)
        writer.writerow(["borehole_id", "sample_code", "field",
                         "source_file", "sheet", "cell"])
        for r in sorted(cell_map_rows, key=lambda x: (x["source_file"], x["sample_code"], x["field"])):
            writer.writerow([r["borehole_id"], r["sample_code"], r["field"],
                             r["source_file"], r["sheet"], r["cell"]])

    _excel_quit()
    return conn, files, skipped, include


# ----------------------------------------------------------------------------
# Report
# ----------------------------------------------------------------------------
# Aligned text tables.
#
# The reports used to pad with hand-picked widths ("%-10s"), which silently
# breaks: '%-10s' does not truncate, so '10.05-10.50' (11 chars) pushed every
# later column one character right and made the table impossible to scan.
# format_table() measures each column from the data instead, so alignment is
# guaranteed by construction and new columns stay aligned for free.

# short display forms for the long LL/PL/PI text tokens (the CSV keeps the full
# text; this is presentation only).
_ABBREV = {
    "insufficient sample": "Ins",
    "no recovery": "No Rec",
    "no penetration": "No Pen",
    "visual description only": "Vis Desc",
}


def _abbrev(v):
    """Compact display form of a cell ('insufficient sample' -> 'Ins')."""
    if isinstance(v, str):
        key = v.strip().lower()
        if key in _ABBREV:
            return _ABBREV[key]
    return v


def _join_note(*parts):
    """Join non-empty note fragments with '; '."""
    return "; ".join(str(p) for p in parts if p)


def format_table(headers, rows, aligns=None, caps=None):
    """Render an aligned fixed-width text table.

    `headers`/`rows` hold already-stringified cells.  `aligns` is one of '<'
    (left) or '>' (right) per column; `caps` is an optional maximum width per
    column, clipping with an ellipsis only if a cell exceeds it.
    """
    n = len(headers)
    aligns = list(aligns or ["<"] * n)
    caps = list(caps or [None] * n)
    body = [[("" if c is None else str(c)) for c in row] for row in rows]

    widths = []
    for i, h in enumerate(headers):
        w = len(str(h))
        for row in body:
            w = max(w, len(row[i]))
        if caps[i]:
            w = min(w, caps[i])
        widths.append(w)

    def clip(s, w):
        if len(s) <= w:
            return s
        return s[:max(1, w - 1)] + "\u2026"

    out = []
    if headers:
        out.append("  " + " ".join(
            clip(str(h), widths[i]).ljust(widths[i]) for i, h in enumerate(headers)
        ).rstrip())
        out.append("  " + "-" * (sum(widths) + n - 1))
    for row in body:
        cells = []
        for i, c in enumerate(row):
            c = clip(c, widths[i])
            cells.append(c.rjust(widths[i]) if aligns[i] == ">" else c.ljust(widths[i]))
        out.append("  " + " ".join(cells).rstrip())
    return out


def build_report_text(conn, files, skipped, include):
    def count(sql):
        return conn.execute(sql).fetchone()[0]

    L = []
    L.append("=== Discovered Excel files ===")
    for f in files:
        mark = "" if f["test"] in include else "   (excluded)"
        L.append("  %-6s %-5s #%-2d  %s%s" % (f["bh"], f["test"], f["num"],
                                              os.path.basename(f["path"]), mark))
    L.append("  included: %s" % (", ".join(sorted(include)) or "(none)"))

    n_llpl = count("SELECT COUNT(*) FROM index_properties WHERE ll IS NOT NULL")
    n_text = count("SELECT COUNT(*) FROM index_properties WHERE typeof(ll)='text'")
    n_warn = count("SELECT COUNT(*) FROM index_properties WHERE notes IS NOT NULL")

    L.append("")
    L.append("=== Summary ===")
    L.append("  boreholes         %d" % count("SELECT COUNT(*) FROM boreholes"))
    L.append("  samples           %d" % count("SELECT COUNT(*) FROM samples"))
    L.append("  NMC values        %d" % count("SELECT COUNT(*) FROM index_properties WHERE nmc_pct IS NOT NULL"))
    L.append("  LL/PL/PI values   %d  (%d numeric, %d text e.g. NP)"
             % (n_llpl, n_llpl - n_text, n_text))
    L.append("  GSA values        %d" % count("SELECT COUNT(*) FROM index_properties WHERE gravel_pct IS NOT NULL"))
    n_d = count("SELECT COUNT(*) FROM index_properties WHERE d10_mm IS NOT NULL OR d50_mm IS NOT NULL")
    n_cu = count("SELECT COUNT(*) FROM index_properties WHERE cu IS NOT NULL AND typeof(cu) IN ('real','integer')")
    n_cu_dash = count("SELECT COUNT(*) FROM index_properties WHERE cu = '-'")
    L.append("  D-values          %d  (D10 computed by interpolation, never extrapolated "
             "past the data)" % n_d)
    L.append("  Cu / Cc values    %d  (%d sample(s) show '-' - #200 passing too high to "
             "place D10)" % (n_cu, n_cu_dash))
    L.append("  classification    %d cohesive, %d cohesionless" % (
        count("SELECT COUNT(*) FROM index_properties WHERE main_classification='cohesive'"),
        count("SELECT COUNT(*) FROM index_properties WHERE main_classification='cohesionless'")))
    L.append("  warnings          %s" % ("%d sample(s) flagged (!)" % n_warn
                                         if n_warn else "none"))
    n_recalc = sum(1 for k, v in _RECALC_MEMO.items() if v != k)
    if n_recalc:
        L.append("  recalculated      %d workbook(s) read from an Excel-recalculated copy"
                 % n_recalc)
    for line in restored_notes([f["path"] for f in files]):
        L.append("  note: %s" % line)

    L.append("")
    L.append("=== Values ordered by depth ===")

    def fnum(v, dec=2):
        if v is None:
            return "-"
        if isinstance(v, (int, float)):
            return ("%." + str(dec) + "f") % v
        return str(_abbrev(v))

    def ftxt(v, default="-"):
        return _abbrev(v) if v else default

    headers = ["sample", "depth (m)", "NMC", "LL", "PL", "PI", "USCS",
               "Gravel", "Sand", "Fines", "D10", "D50", "Cu", "Cc", "class", "!"]
    aligns = ["<", "<"] + [">"] * 5 + ["<"] + [">"] * 7 + ["<", ">"]
    rows = []

    last_bh = None
    for row in conn.execute(
        "SELECT borehole_id, sample_code, depth_from_m, depth_to_m, nmc_pct, "
        "ll, pl, pi, gravel_pct, sand_pct, fines_pct, d10_mm, d50_mm, cu, cc, "
        "uscs, main_classification, notes FROM v_index_properties"
    ):
        bh, code, d0, d1, nmc, ll, pl, pi, g, s, fn, d10, d50, cu, cc, uscs, mc, n = row
        if bh != last_bh:
            rows.append(("group", bh))
            last_bh = bh
        if d0 is None:
            depth = "-"
        elif d1 is None:
            depth = "%.2f" % d0
        else:
            depth = "%.2f-%.2f" % (d0, d1)
        rows.append(("data", [
            code, depth,
            fnum(nmc), fnum(ll), fnum(pl), fnum(pi),
            ftxt(uscs),
            fnum(g), fnum(s), fnum(fn),
            fnum(d10, 3), fnum(d50, 3), fnum(cu, 3), fnum(cc, 3),
            ftxt(mc, ""), ("!" if n else ""),
        ]))

    flat = [r[1] for r in rows if r[0] == "data"]
    # one table for every borehole, so the column widths are shared and the
    # groups line up with each other
    table = format_table(headers, flat, aligns)
    hdr, rule, body = table[0], table[1], table[2:]

    L.append("")
    L.append(hdr)
    L.append(rule)
    i = 0
    for kind, payload in rows:
        if kind == "group":
            if i:
                L.append("")
            L.append("  [%s]" % payload)
        else:
            L.append(body[i])
            i += 1

    if n_warn:
        L.append("")
        L.append("  ! = conflict/warning flag; details are in the CSV 'notes' column.")
    L.append("")
    L.append("  LL/PL/PI text tokens are shortened for display: "
             "Ins = insufficient sample, No Rec = no recovery, No Pen = no penetration.")
    return "\n".join(L)


def run(base_dir=None, include=None, out_dir=None, write_db=False):
    """Run the full build; returns (report_text, path of the main output: the .db
    when `write_db`, else the CSV)."""
    base_dir = _norm(base_dir) or get_base_dir()
    out_dir = _norm(out_dir) or default_out_dir()
    conn, files, skipped, include = build(base_dir, include, out_dir, write_db)
    try:
        text = build_report_text(conn, files, skipped, include)
    finally:
        conn.close()
    names = [OUT_CSV, OUT_CELLMAP] + ([OUT_DB, OUT_SCHEMA] if write_db else [])
    text += "\n\nWrote %s in:\n%s" % (", ".join(names), out_dir)
    return text, os.path.join(out_dir, OUT_DB if write_db else OUT_CSV)


# ----------------------------------------------------------------------------
# Boring-log extraction (SPT N-values) - a SEPARATE product
# ----------------------------------------------------------------------------
# A 'BH-X - Boring Log.xlsx' keeps its machine-readable data in three hidden
# blocks that share ONE header row (located by looking for the 'SPT ID' label):
#
#   SPT    : DEPTH | SPT ID | RAW N VALUE | Ce | Round off | MC | LL | PL
#   CORING : Recovery | RQD | DEPTH | CORING ID
#   UDS    : DEPTH | UDS ID | MC | LL | PL
#
# Only the SPT block carries blow counts: 'RAW N VALUE' is the typed raw N and
# 'Round off' is that value multiplied by Ce and rounded - the corrected N.
# The UDS block ships with every 'uds-N' id pre-typed as a blank template, so a
# UDS row counts as a real sample only once it has a depth or some data.
#
# The drawn log to the left of those blocks supplies the sampled interval
# '(0.55-1.00 m)' for each id; leftover rows from blank template pages are
# ignored by keeping the first occurrence that actually carries a description.
#
# Nothing here is merged with the NMC / LLPL / GSA database: the result goes to
# its own CSV (with a blank buffer row between boreholes) and its own .db file.

_BL_INTERVAL_RE = re.compile(r"^\(\s*([\d.]+)\s*-\s*([\d.]+)\s*m?\.?\s*\)$", re.IGNORECASE)
_BL_TYPE_RANK = {"SS": 0, "CS": 1, "UDS": 2}

BL_COLUMNS = (
    "borehole_id", "sample_code", "sample_type", "sample_number",
    "test_depth_m", "depth_from_m", "depth_to_m",
    "n_raw", "n_corrected",
    "recovery_pct", "rqd_pct",
    "uds_mc_pct", "uds_ll", "uds_pl",
    "uscs", "consistency", "description",
    "source_file",
)

BL_SCHEMA_SQL = """
PRAGMA foreign_keys = ON;

CREATE TABLE boreholes (
    borehole_id  TEXT PRIMARY KEY,
    source_file  TEXT
);

CREATE TABLE boring_log_samples (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    borehole_id   TEXT NOT NULL REFERENCES boreholes(borehole_id),
    sample_code   TEXT NOT NULL,               -- 'ss-1' / 'cs-1' / 'uds-1'
    sample_type   TEXT NOT NULL CHECK (sample_type IN ('SS','CS','UDS')),
    sample_number INTEGER NOT NULL,
    test_depth_m  REAL,                        -- depth of the test itself
    depth_from_m  REAL,                        -- interval drawn on the log
    depth_to_m    REAL,
    n_raw         REAL,                        -- SPT: RAW N VALUE
    n_corrected   REAL,                        -- SPT: RAW N x Ce, rounded
    recovery_pct  REAL,                        -- coring only
    rqd_pct       REAL,                        -- coring only
    uds_mc_pct    REAL,                        -- UDS only
    uds_ll        REAL,
    uds_pl        REAL,
    uscs          TEXT,                        -- drawn log (dual symbols joined, e.g. 'GP-GM')
    consistency   TEXT,                        -- drawn log (e.g. 'Med / Dense')
    description   TEXT,                        -- drawn log, joined across the spill rows
    source_file   TEXT,
    UNIQUE (borehole_id, sample_code)
);

CREATE INDEX idx_bl_depth ON boring_log_samples (borehole_id, test_depth_m, depth_from_m);

CREATE VIEW v_boring_log AS
SELECT borehole_id, sample_code, sample_type, sample_number,
       test_depth_m, depth_from_m, depth_to_m,
       n_raw, n_corrected, recovery_pct, rqd_pct,
       uds_mc_pct, uds_ll, uds_pl,
       uscs, consistency, description, source_file
FROM boring_log_samples
-- boreholes in natural order (P-20 before P-145): prefix, then number
ORDER BY substr(borehole_id, 1, instr(borehole_id, '-')),
         CAST(substr(borehole_id, instr(borehole_id, '-') + 1) AS INTEGER),
         (test_depth_m IS NULL AND depth_from_m IS NULL),
         COALESCE(test_depth_m, depth_from_m),
         sample_type, sample_number;
"""


def discover_boring_logs(base_dir=None):
    """Every 'BH-X - Boring Log.xlsx' in base_dir and ONE level of subfolders."""
    base_dir = _norm(base_dir) or get_base_dir()
    patterns = (
        os.path.join(base_dir, "*.xlsx"),
        os.path.join(base_dir, "*", "*.xlsx"),
    )
    found = []
    for path in itertools.chain.from_iterable(glob.glob(p) for p in patterns):
        path = _norm(path)
        m = BORING_LOG_PATTERN.match(os.path.basename(path))
        if not m:
            continue
        found.append(dict(
            bh="%s-%02d" % (m.group("prefix").upper(), int(m.group("bnum"))),
            path=path,
        ))
    found.sort(key=lambda f: (bh_sort_key(f["bh"]), f["path"]))
    return found


def _bl_label(v):
    """Header text normalised for matching ('RAW \\nN VALUE' -> 'raw n value')."""
    return re.sub(r"\s+", " ", str(v)).strip().lower() if v is not None else ""


def _bl_nearest(labels, target, anchor, side="left"):
    """1-based column of `target` nearest to column `anchor` on the given side."""
    best = None
    for i, lab in enumerate(labels, start=1):
        if lab != target:
            continue
        if side == "left" and i >= anchor:
            continue
        if side == "right" and i <= anchor:
            continue
        if best is None or abs(i - anchor) < abs(best - anchor):
            best = i
    return best


def _bl_blocks(ws):
    """(header_row, blocks) for one boring-log sheet, or (None, None).

    Columns are located by header label rather than by letter, so a template
    that shifts a column keeps working.  Only 'depth' is ambiguous - each block
    has one - so it is resolved as the nearest 'depth' to that block's id.
    """
    hr = None
    for r in range(1, min(ws.max_row, 120) + 1):
        labels = [_bl_label(ws.cell(row=r, column=c).value)
                  for c in range(1, ws.max_column + 1)]
        if "spt id" in labels:
            hr = r
            break
    if hr is None:
        return None, None

    def col(name):
        return labels.index(name) + 1 if name in labels else None

    blocks = {}
    if col("spt id"):
        a = col("spt id")
        blocks["SS"] = dict(id=a,
                            depth=_bl_nearest(labels, "depth", a),
                            n_raw=col("raw n value"),
                            n_corrected=col("round off"))
    if col("coring id"):
        a = col("coring id")
        blocks["CS"] = dict(id=a,
                            depth=_bl_nearest(labels, "depth", a),
                            recovery=col("recovery"),
                            rqd=col("rqd"))
    if col("uds id"):
        a = col("uds id")
        blocks["UDS"] = dict(id=a,
                             depth=_bl_nearest(labels, "depth", a),
                             mc=_bl_nearest(labels, "mc", a, "right"),
                             ll=_bl_nearest(labels, "ll", a, "right"),
                             pl=_bl_nearest(labels, "pl", a, "right"))
    return hr, blocks


def _bl_sheet_samples(ws, bh):
    """(records, skipped) held in one sheet's hidden data blocks.

    `skipped` counts UDS template rows that carry only a pre-typed id.
    """
    hr, blocks = _bl_blocks(ws)
    if not blocks:
        return [], 0

    out, skipped = [], 0
    for kind, spec in blocks.items():
        for r in range(hr + 1, ws.max_row + 1):
            cell = ws.cell(row=r, column=spec["id"]).value
            if cell is None:
                continue
            code = str(cell).strip()
            if not SAMPLE_CODE_RE.match(code):
                continue

            def val(key):
                c = spec.get(key)
                return to_float(ws.cell(row=r, column=c).value) if c else None

            depth = val("depth")
            rec = dict(bh=bh, code=code.lower(), test_depth=depth, row=r,
                       n_raw=None, n_corrected=None, recovery=None, rqd=None,
                       uds_mc=None, uds_ll=None, uds_pl=None)

            if kind == "SS":
                rec["n_raw"] = val("n_raw")
                rec["n_corrected"] = val("n_corrected")
                if rec["n_raw"] is None and rec["n_corrected"] is None and depth is None:
                    continue
            elif kind == "CS":
                if depth is None:
                    continue                      # nothing cored here
                rec["recovery"] = val("recovery")
                rec["rqd"] = val("rqd")
            else:                                 # UDS
                rec["uds_mc"] = val("mc")
                rec["uds_ll"] = val("ll")
                rec["uds_pl"] = val("pl")
                if depth is None and rec["uds_mc"] is None \
                        and rec["uds_ll"] is None and rec["uds_pl"] is None:
                    skipped += 1                  # blank template row
                    continue
            out.append(rec)
    return out, skipped


_BL_REC_NOTE_RE = re.compile(r"^\(\s*rec\b", re.IGNORECASE)


def _bl_log_details(ws):
    """{sample_code: dict} from the drawn log: from/to, uscs, consistency, description.

    The columns are located by their data, not by letter: the interval column holds
    '(0.55-1.00 m)' cells and the id column holds 'ss-N' / 'cs-N' / 'uds-N'. USCS and
    consistency sit two and one column right of the id; the description is one column
    left. A description (and a second USCS / consistency) can spill onto the rows
    below until the next sample id, so those rows are joined:
      - description = the joined text of the description cells ('Gray, poorly graded
        GRAVEL with ' + 'silt and sand, non-plastic'), recovery notes '(Rec: ...)'
        excluded;
      - consistency = the distinct consistency words, e.g. 'Med / Dense';
      - uscs = the distinct symbols joined with '-', e.g. 'GP-GM'.
    """
    counts = {}
    for row in ws.iter_rows(values_only=True):
        for i, v in enumerate(row, start=1):
            if isinstance(v, str) and _BL_INTERVAL_RE.match(v.strip()):
                counts[i] = counts.get(i, 0) + 1
    if not counts:
        return {}
    interval_col = max(counts, key=counts.get)
    if counts[interval_col] < 2:
        return {}

    id_counts = {}
    for c in range(interval_col + 1, min(interval_col + 9, ws.max_column) + 1):
        n = 0
        for row in ws.iter_rows(min_col=c, max_col=c, values_only=True):
            v = row[0]
            if v is not None and SAMPLE_CODE_RE.match(str(v).strip()):
                n += 1
        id_counts[c] = n
    id_col = max(id_counts, key=id_counts.get) if id_counts else None
    if not id_col or id_counts[id_col] == 0:
        return {}

    desc_col = id_col - 1
    cons_col = id_col + 1
    uscs_col = id_col + 2

    marks = []
    for r in range(1, ws.max_row + 1):
        v = ws.cell(row=r, column=id_col).value
        if v is not None and SAMPLE_CODE_RE.match(str(v).strip()):
            marks.append((r, str(v).strip().lower()))

    out = {}
    for i, (r, code) in enumerate(marks):
        if code in out:
            continue                    # first block wins over blank template pages
        stop = marks[i + 1][0] if i + 1 < len(marks) else ws.max_row + 1

        desc_parts, cons_parts, uscs_parts = [], [], []
        for x in range(r, stop):
            e = ws.cell(row=x, column=desc_col).value
            if isinstance(e, str) and e.strip() and not _BL_REC_NOTE_RE.match(e.strip()) \
                    and not is_excel_error(e):
                desc_parts.append(e.strip())
            g = ws.cell(row=x, column=cons_col).value
            if isinstance(g, str) and g.strip() and g.strip() not in cons_parts \
                    and not is_excel_error(g):
                cons_parts.append(g.strip())
            h = ws.cell(row=x, column=uscs_col).value
            if isinstance(h, str) and h.strip() and h.strip() not in uscs_parts \
                    and not is_excel_error(h):
                uscs_parts.append(h.strip())

        if not desc_parts:
            continue                    # a stray id on an otherwise blank page

        v = ws.cell(row=r, column=interval_col).value
        m = _BL_INTERVAL_RE.match(v.strip()) if isinstance(v, str) else None
        out[code] = dict(
            depth_from=to_float(m.group(1)) if m else None,
            depth_to=to_float(m.group(2)) if m else None,
            description=" ".join(desc_parts),
            consistency=" / ".join(cons_parts) or None,
            uscs="-".join(uscs_parts) or None,
        )
    return out


def parse_boring_log(path):
    """(records, skipped_uds) for one boring-log workbook."""
    m = BORING_LOG_PATTERN.match(os.path.basename(path))
    bh = "%s-%02d" % (m.group("prefix").upper(), int(m.group("bnum"))) if m else "?"
    wb = _load_wb(path, data_only=True)

    rows, skipped, seen = [], 0, set()
    for sheet in wb.sheetnames:
        ws = wb[sheet]
        recs, skip = _bl_sheet_samples(ws, bh)
        skipped += skip
        if not recs:
            continue
        details = _bl_log_details(ws)
        for rec in recs:
            if rec["code"] in seen:
                continue
            seen.add(rec["code"])
            d = details.get(rec["code"], {})
            rec["depth_from"] = d.get("depth_from")
            rec["depth_to"] = d.get("depth_to")
            rec["uscs"] = d.get("uscs")
            rec["consistency"] = d.get("consistency")
            rec["description"] = d.get("description")
            rec["sheet"] = sheet
            rec["source"] = path
            rows.append(rec)
    return rows, skipped


def extract_boring_log(base_dir=None):
    """(rows, files, notes) - every sample in every boring-log workbook."""
    base_dir = _norm(base_dir) or get_base_dir()
    files = discover_boring_logs(base_dir)
    rows, notes = [], []
    for f in files:
        try:
            recs, skipped = parse_boring_log(f["path"])
        except Exception as e:
            notes.append("%s: could not be read (%s)" % (os.path.basename(f["path"]), e))
            continue
        if skipped:
            notes.append("%s: %d blank UDS template row(s) ignored"
                         % (os.path.basename(f["path"]), skipped))
        if not recs:
            notes.append("%s: no SPT / coring / UDS table found - unrecognised template"
                         % os.path.basename(f["path"]))
        notes.extend(restored_notes([f["path"]]))
        rows.extend(recs)
    return rows, files, notes


def _bl_sort_key(r):
    """Borehole -> depth -> sample type -> number."""
    stype, snum = norm_sample(r["code"])
    d = r["test_depth"] if r["test_depth"] is not None else r["depth_from"]
    return (bh_sort_key(r["bh"]), d is None, d if d is not None else 0.0,
            _BL_TYPE_RANK.get(stype, 9), snum)


def order_boring_log(rows):
    return sorted(rows, key=_bl_sort_key)


def _bl_csv_row(r):
    stype, snum = norm_sample(r["code"])
    return [
        r["bh"], r["code"], stype, snum,
        r["test_depth"], r["depth_from"], r["depth_to"],
        r["n_raw"], r["n_corrected"],
        r["recovery"], r["rqd"],
        r["uds_mc"], r["uds_ll"], r["uds_pl"],
        r.get("uscs"), r.get("consistency"), r.get("description"),
        r["source"],
    ]


def build_boring_log(base_dir=None, out_dir=None, write_db=False):
    """Extract the boring logs into their own CSV (+ SQLite file with `write_db`).

    Returns (report_text, csv_path).  Touches neither soil_investigation.db nor
    any other product of build().
    """
    base_dir = _norm(base_dir) or get_base_dir()
    out_dir = _norm(out_dir) or default_out_dir()
    os.makedirs(out_dir, exist_ok=True)

    rows, files, notes = extract_boring_log(base_dir)
    rows = order_boring_log(rows)

    csv_path = os.path.join(out_dir, OUT_BL_CSV)
    with _open_csv_for_write(csv_path) as f:
        writer = csv.writer(f)
        writer.writerow(BL_COLUMNS)
        prev = None
        for r in rows:
            if prev is not None and r["bh"] != prev:
                writer.writerow([])            # buffer row between boreholes
            writer.writerow(_bl_csv_row(r))
            prev = r["bh"]

    db_path = os.path.join(out_dir, OUT_BL_DB)
    conn = _connect(db_path, write_db)
    try:
        conn.executescript(BL_SCHEMA_SQL)
        for bh in sorted({r["bh"] for r in rows}):
            srcs = sorted({r["source"] for r in rows if r["bh"] == bh})
            conn.execute("INSERT INTO boreholes (borehole_id, source_file) VALUES (?,?)",
                         (bh, "; ".join(srcs)))
        for r in rows:
            stype, snum = norm_sample(r["code"])
            conn.execute(
                """INSERT INTO boring_log_samples
                   (borehole_id, sample_code, sample_type, sample_number,
                    test_depth_m, depth_from_m, depth_to_m,
                    n_raw, n_corrected, recovery_pct, rqd_pct,
                    uds_mc_pct, uds_ll, uds_pl,
                    uscs, consistency, description, source_file)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (r["bh"], r["code"], stype, snum,
                 r["test_depth"], r["depth_from"], r["depth_to"],
                 r["n_raw"], r["n_corrected"], r["recovery"], r["rqd"],
                 r["uds_mc"], r["uds_ll"], r["uds_pl"],
                 r.get("uscs"), r.get("consistency"), r.get("description"),
                 r["source"]),
            )
        conn.commit()
        text = boring_log_report_text(conn, files, notes)
    finally:
        conn.close()
    text += "\n\nWrote %s in:\n%s" % (
        " and ".join([OUT_BL_CSV] + ([OUT_BL_DB] if write_db else [])), out_dir)
    _excel_quit()
    return text, csv_path


def boring_log_report_text(conn, files, notes=None):
    """Aligned per-borehole listing, blank line between boreholes."""
    L = ["Boring-log extraction (SPT N-values)", "=" * len("Boring-log extraction (SPT N-values)")]
    total = conn.execute("SELECT COUNT(*) FROM boring_log_samples").fetchone()[0]
    kinds = dict(conn.execute(
        "SELECT sample_type, COUNT(*) FROM boring_log_samples GROUP BY sample_type").fetchall())
    L.append("Files read: %d    Samples: %d    (SS %d / CS %d / UDS %d)"
             % (len(files), total, kinds.get("SS", 0), kinds.get("CS", 0), kinds.get("UDS", 0)))
    with_n = conn.execute(
        "SELECT COUNT(*) FROM boring_log_samples WHERE n_raw IS NOT NULL "
        "OR n_corrected IS NOT NULL").fetchone()[0]
    L.append("Samples carrying an N-value: %d" % with_n)
    for n in (notes or []):
        L.append("note: %s" % n)
    if not total:
        L.append("")
        L.append("No boring-log workbooks found (expected 'BH-X - Boring Log.xlsx').")
        return "\n".join(L)

    headers = ["sample", "type", "test m", "interval", "N raw", "N corr", "rec %", "RQD %",
               "USCS", "consistency"]
    aligns = ["<", "<", ">", "<", ">", ">", ">", ">", "<", "<"]

    groups = []                       # [(bh, source, [row, ...]), ...]
    for r in conn.execute("SELECT * FROM v_boring_log"):
        (bh, code, stype, snum, tdepth, dfrom, dto,
         n_raw, n_corr, rec, rqd, mc, ll, pl, uscs, consistency, description, src) = r
        if not groups or groups[-1][0] != bh:
            groups.append((bh, src, []))
        interval = ("%.2f-%.2f" % (dfrom, dto)) if dfrom is not None and dto is not None \
            else ("%.2f" % dfrom if dfrom is not None else "")
        groups[-1][2].append([
            code, stype,
            ("%.2f" % tdepth) if tdepth is not None else "-",
            interval,
            ("%g" % n_raw) if n_raw is not None else "",
            ("%g" % n_corr) if n_corr is not None else "",
            ("%g" % rec) if rec is not None else "",
            ("%g" % rqd) if rqd is not None else "",
            uscs or "",
            consistency or "",
        ])

    flat = [row for _, _, rs in groups for row in rs]
    table = format_table(headers, flat, aligns)      # shared widths across groups
    hdr, rule, body = table[0], table[1], table[2:]

    i = 0
    for bh, src, rs in groups:
        if i:
            L.append("")                             # buffer line between boreholes
        L.append("")
        L.append("%s   (%s)" % (bh, os.path.basename((src or "").split(";")[0].strip())))
        L.append(hdr)
        L.append(rule)
        L.extend(body[i:i + len(rs)])
        i += len(rs)
    return "\n".join(L)


# ----------------------------------------------------------------------------
# Merged build: GSA + boring log (a SEPARATE product)
# ----------------------------------------------------------------------------
# GSA is the sole source of lab/index values (INDEX PROPERTY TESTS table + SHT A /
# SHT B sieve sheets, via parse_gsa). The boring log adds what GSA has no concept
# of: SPT N-values, coring recovery/RQD, UDS MC/LL/PL and the SPT test depth. GSA
# wins wherever the two overlap (depth). CS/UDS samples therefore always come from
# the boring log, and the sample list is the UNION of both sources.
#
# Written to its own files, so the plain build, its CSV and the CSV->GSA round-trip
# are untouched.

MERGED_COLUMNS = (
    "borehole_id", "sample_code", "sample_type", "sample_number",
    "depth_from_m", "depth_to_m", "test_depth_m",
    "n_raw", "n_corrected", "consistency",
    "nmc_pct", "ll", "pl", "pi", "uscs", "description",
    "gravel_pct", "sand_pct", "fines_pct",
    "d10_mm", "d30_mm", "d50_mm", "d60_mm", "cu", "cc",
    "main_classification",
    "recovery_pct", "rqd_pct",
    "notes",
)

MERGED_SCHEMA_SQL = """
PRAGMA foreign_keys = ON;

CREATE TABLE boreholes (
    borehole_id  TEXT PRIMARY KEY,
    source_file  TEXT
);

CREATE TABLE samples (
    sample_id     INTEGER PRIMARY KEY AUTOINCREMENT,
    borehole_id   TEXT NOT NULL REFERENCES boreholes(borehole_id),
    sample_code   TEXT NOT NULL,
    sample_type   TEXT NOT NULL CHECK (sample_type IN ('SS','CS','UDS')),
    sample_number INTEGER NOT NULL,
    depth_from_m  REAL,
    depth_to_m    REAL,
    test_depth_m  REAL,                        -- SPT/coring test depth (boring log only)
    UNIQUE (borehole_id, sample_code)
);

CREATE TABLE index_properties (
    index_property_id INTEGER PRIMARY KEY AUTOINCREMENT,
    sample_id         INTEGER NOT NULL REFERENCES samples(sample_id),
    nmc_pct           REAL,                    -- GSA index table (water content)
    ll                NUMERIC,                 -- GSA index table; number or 'NP'/text
    pl                NUMERIC,
    pi                NUMERIC,
    uscs              TEXT,
    description       TEXT,
    gravel_pct        REAL,                    -- GSA sieve sheets
    sand_pct          REAL,
    fines_pct         REAL,
    d10_mm            NUMERIC,                 -- computed from the sieve series ('-' if refused)
    d30_mm            NUMERIC,
    d50_mm            NUMERIC,
    d60_mm            NUMERIC,
    cu                NUMERIC,
    cc                NUMERIC,
    main_classification TEXT,
    n_raw             REAL,                    -- boring log (SPT)
    n_corrected       REAL,
    consistency       TEXT,                    -- derived from classification + n_corrected
    recovery_pct      REAL,                    -- boring log (coring)
    rqd_pct           REAL,
    notes             TEXT,
    nmc_source        TEXT,
    atterberg_source  TEXT,
    gsa_source        TEXT,
    UNIQUE (sample_id)
);

CREATE INDEX idx_m_samples_borehole ON samples(borehole_id);
CREATE INDEX idx_m_samples_depth    ON samples(depth_from_m, depth_to_m);

CREATE VIEW v_merged AS
SELECT
    b.borehole_id,
    s.sample_code,
    s.sample_type,
    s.sample_number,
    s.depth_from_m,
    s.depth_to_m,
    s.test_depth_m,
    ip.n_raw,
    ip.n_corrected,
    ip.consistency,
    ip.nmc_pct,
    ip.ll,
    ip.pl,
    ip.pi,
    ip.uscs,
    ip.description,
    ip.gravel_pct,
    ip.sand_pct,
    ip.fines_pct,
    ip.d10_mm,
    ip.d30_mm,
    ip.d50_mm,
    ip.d60_mm,
    ip.cu,
    ip.cc,
    ip.main_classification,
    ip.recovery_pct,
    ip.rqd_pct,
    ip.notes
FROM samples s
JOIN boreholes b           ON b.borehole_id = s.borehole_id
LEFT JOIN index_properties ip ON ip.sample_id = s.sample_id
-- boreholes in natural order (P-20 before P-145): prefix, then number
ORDER BY substr(b.borehole_id, 1, instr(b.borehole_id, '-')),
         CAST(substr(b.borehole_id, instr(b.borehole_id, '-') + 1) AS INTEGER),
         (s.depth_from_m IS NULL), s.depth_from_m, s.depth_to_m, s.sample_number;
"""


def _first(recs, key):
    """First non-None value of `key` across records."""
    for r in recs:
        v = r.get(key)
        if v is not None:
            return v
    return None


def _merged_csv_row(m):
    stype, snum = norm_sample(m["code"])
    return [
        m["bh"], m["code"], stype, snum,
        m["depth_from"], m["depth_to"], m["test_depth"],
        m["n_raw"], m["n_corrected"], m["consistency"],
        m["nmc"], m["ll"], m["pl"], m["pi"], m["uscs"], m["description"],
        m["gravel"], m["sand"], m["fines"],
        m["d10"], m["d30"], m["d50"], m["d60"], m["cu"], m["cc"],
        m["main_classification"],
        m["recovery"], m["rqd"],
        m["notes"],
    ]


# ----------------------------------------------------------------------------
# Merged workbook (.xlsx): the summary table, the test count per borehole, and
# the weighing factors that turn the counts into actual vs target test cost
# ----------------------------------------------------------------------------
MERGED_HEADERS = {
    "borehole_id": "Borehole", "sample_code": "Sample", "sample_type": "Type",
    "sample_number": "No.", "depth_from_m": "From (m)", "depth_to_m": "To (m)",
    "test_depth_m": "Test depth (m)", "n_raw": "N raw", "n_corrected": "N corrected",
    "consistency": "Consistency", "nmc_pct": "NMC (%)", "ll": "LL", "pl": "PL",
    "pi": "PI", "uscs": "USCS", "description": "Description",
    "gravel_pct": "Gravel (%)", "sand_pct": "Sand (%)", "fines_pct": "Fines (%)",
    "d10_mm": "D10 (mm)", "d30_mm": "D30 (mm)", "d50_mm": "D50 (mm)",
    "d60_mm": "D60 (mm)", "cu": "Cu", "cc": "Cc",
    "main_classification": "Classification", "recovery_pct": "Recovery (%)",
    "rqd_pct": "RQD (%)", "notes": "Notes",
}
COST_TESTS = ("NMC", "LLPL", "GSA")       # the tests counted and costed, in order
COST_SHEET = "Test Count & Cost"
_RATE_LABEL = "Cost per weighted unit"


VISUAL_ONLY = "visual description only"


def is_visual_only(m):
    """True when the sample's LL column (or PL / PI, where a split phrase can land)
    says 'visual description only': the soil was described by eye, not tested."""
    return any(isinstance(m.get(k), str) and " ".join(m[k].split()).lower() == VISUAL_ONLY
               for k in ("ll", "pl", "pi"))


def _llpl_phrase(v):
    """The _LLPL_PHRASES phrase `v` is ('No Recovery' -> 'no recovery'), else None."""
    if isinstance(v, str):
        key = " ".join(v.split()).lower()
        if key in _LLPL_PHRASES:
            return key
    return None


def _is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _tidy_atterberg(m):
    """Write a merged sample's LL / PL / PI the same way every time, so the Summary
    sheet holds no stray 0 that would pull an average down. In place; returns
    notes for the Notes column.

    - LL and PL both '-' (not tested): PI '-' as well.
    - LL and PL both 'NP' (non-plastic): PI 'NP' as well.
    - 'insufficient sample', 'no recovery', 'no penetration' or 'visual description
      only' in any of the three (and no LL number): the phrase goes in LL and PL /
      PI are left blank - a 0, '-' or other value there is no result.
    """
    notes = []
    ll, pl, pi = m.get("ll"), m.get("pl"), m.get("pi")
    for mark in ("-", "NP"):
        if ll == mark and pl == mark and pi != mark:
            if pi is not None:
                notes.append("PI %s written as %r: LL and PL are %r"
                             % (_cell_text(pi), mark, mark))
            m["pi"] = mark
            return notes
    if _is_num(ll):
        return notes
    where = next((f for f in ("ll", "pl", "pi") if _llpl_phrase(m.get(f))), None)
    if where is None:
        return notes
    phrase = m[where]
    gone = [(f, m[f]) for f in ("ll", "pl", "pi")
            if f != where and m.get(f) is not None]
    m["ll"], m["pl"], m["pi"] = phrase, None, None
    if where != "ll":
        notes.append("%r moved from %s to LL" % (phrase, where.upper()))
    zeros = [f.upper() for f, v in gone if _is_num(v) and v == 0]
    if zeros:
        notes.append("%s 0 left blank: %s" % (" and ".join(zeros), _llpl_phrase(phrase)))
    others = ["%s %s" % (f.upper(), _cell_text(v)) for f, v in gone
              if not (_is_num(v) and v == 0)]
    if others:
        notes.append("%s left blank: %s" % (", ".join(others), _llpl_phrase(phrase)))
    return notes


def _tidied_cell(row, field, old):
    """True when the merged row's `field` was set by _tidy_atterberg rather than
    read from the GSA sheet, so an import leaves the sheet's `old` value alone. A
    split phrase's part ('Description' in PL) is not: that is cleared as before."""
    if field not in ("pl", "pi"):
        return False
    if isinstance(old, str) and old.strip() and \
            all(w in _LLPL_WORDS for w in old.lower().split()):
        return False
    ll, pl = row.get("ll"), row.get("pl")
    if field == "pi" and ll == pl and ll in ("-", "NP"):
        return old != ll
    return _llpl_phrase(ll) is not None and old is not None


def merged_test_flags(m):
    """{test: True/False} - which of COST_TESTS a merged sample had.

    NMC: a water content. LLPL: a liquid or plastic limit, or 'NP' (tested, found
    non-plastic); 'insufficient sample', 'no recovery' and '-' are not tests. GSA:
    a gravel, sand or fines percentage. A sample marked 'visual description only'
    in its LL column counts for none of them, whatever else its row holds."""
    if is_visual_only(m):
        return {t: False for t in COST_TESTS}

    def num(v):
        return isinstance(v, (int, float)) and not isinstance(v, bool)

    def np_(v):
        return isinstance(v, str) and v.strip().upper() == "NP"
    return {
        "NMC": num(m.get("nmc")),
        "LLPL": any(num(m.get(k)) or np_(m.get(k)) for k in ("ll", "pl", "pi")),
        "GSA": any(num(m.get(k)) for k in ("gravel", "sand", "fines")),
    }


def _cost_sheet_boreholes(path):
    """The boreholes listed in the 'Test Count & Cost' sheet of an existing merged
    workbook (column A), or None when it has no such sheet."""
    try:
        wb = openpyxl.load_workbook(_long_path(path), read_only=True)
        if COST_SHEET not in wb.sheetnames:
            return None
        return {str(r[0]).strip() for r in wb[COST_SHEET].iter_rows(min_col=1, max_col=1,
                                                                    values_only=True)
                if r[0] is not None}
    except Exception:
        return None


def _summary_rows(merged):
    """The Summary sheet's rows: the header, then one row per sample with its
    NMC / LLPL / GSA test flags (1 / 0)."""
    rows = [[MERGED_HEADERS.get(c, c) for c in MERGED_COLUMNS] +
            ["%s test" % t for t in COST_TESTS]]
    for m in merged:
        flags = merged_test_flags(m)
        rows.append(_merged_csv_row(m) + [1 if flags[t] else 0 for t in COST_TESTS])
    return rows


def _update_summary_excel(path, rows):
    """Replace the Summary sheet's contents through Excel, so every other sheet -
    and anything added to the workbook, charts included - stays exactly as it
    is. Raises when Excel cannot be used."""
    excel = _excel_app()
    wb = excel.Workbooks.Open(os.path.abspath(path), UpdateLinks=0, ReadOnly=False)
    try:
        if wb.ReadOnly:
            raise PermissionError(13, "open in another program", path)
        try:
            ws = wb.Worksheets("Summary")
        except Exception:
            ws = wb.Worksheets.Add(Before=wb.Worksheets(1))
            ws.Name = "Summary"
        try:
            ws.AutoFilterMode = False
        except Exception:
            pass
        ws.UsedRange.ClearContents()               # values only: formats stay
        n, w = len(rows), len(rows[0])
        rng = ws.Range(ws.Cells(1, 1), ws.Cells(n, w))
        rng.Value = tuple(tuple("" if v is None else v for v in r) for r in rows)
        try:
            rng.AutoFilter()
        except Exception:
            pass
        wb.Save()
    finally:
        try:
            wb.Close(False)
        except Exception:
            pass


def _update_summary_openpyxl(path, rows):
    """Replace the Summary sheet's contents without Excel. openpyxl keeps the
    other sheets' cells, formulas and formatting, but not charts or pictures."""
    from openpyxl.utils import get_column_letter as col
    wb = openpyxl.load_workbook(_long_path(path))
    if "Summary" in wb.sheetnames:
        ws = wb["Summary"]
        for row in ws.iter_rows():
            for c in row:
                c.value = None
    else:
        ws = wb.create_sheet("Summary", 0)
    for r, vals in enumerate(rows, start=1):
        for c, v in enumerate(vals, start=1):
            ws.cell(row=r, column=c, value=v)
    ws.auto_filter.ref = "A1:%s%d" % (col(len(rows[0])), len(rows))
    wb.save(_long_path(path))


def write_merged_xlsx(path, merged):
    """Write the merged workbook; returns ({test: count}, [report notes]).

    The first time, the whole workbook is made. Sheet 'Summary': one row per
    sample (the merged columns) plus an NMC / LLPL / GSA test column holding 1 or
    0. Sheet 'Test Count & Cost': the tests per borehole (formulas on those
    columns), then the weighing factors: actual tests vs target tests, each times
    its weighing factor and the cost per weighted unit.

    Once the workbook exists, only the Summary sheet's contents are replaced: the
    cost sheet, and anything else in the workbook, is left as it is (its formulas
    read the Summary sheet's whole columns, so they follow the new rows)."""
    rows = _summary_rows(merged)
    totals = {t: sum(r[len(MERGED_COLUMNS) + i] for r in rows[1:])
              for i, t in enumerate(COST_TESTS)}
    notes = []
    if os.path.exists(_long_path(path)):
        listed = _cost_sheet_boreholes(path)
        try:
            try:
                _update_summary_excel(path, rows)
                how = ""
            except PermissionError:
                raise
            except Exception:
                _excel_quit()
                _update_summary_openpyxl(path, rows)
                how = (" (without Excel: charts or pictures added to the workbook "
                       "are not kept)")
        except PermissionError:
            raise RuntimeError("%s is open in another program (Excel?) - close it and "
                               "run again" % path) from None
        notes.append("updated the Summary sheet only; '%s' and any other sheet are "
                     "left as they are%s" % (COST_SHEET, how))
        if listed is not None:
            new_bh = []
            for m in merged:
                if m["bh"] not in listed and m["bh"] not in new_bh:
                    new_bh.append(m["bh"])
            if new_bh:
                notes.append("not in the '%s' sheet: %s - add a row for each (its tests "
                             "are counted on the Summary sheet), or delete the workbook "
                             "to make it afresh" % (COST_SHEET, ", ".join(new_bh)))
        return totals, notes
    _create_merged_xlsx(path, rows, merged)
    return totals, notes


def _create_merged_xlsx(path, rows, merged):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as col

    bold = Font(bold=True)
    head_fill = PatternFill("solid", fgColor="DDE7F3")
    input_fill = PatternFill("solid", fgColor="FFF2CC")
    total_fill = PatternFill("solid", fgColor="F2F2F2")
    thin = Side(style="thin", color="B7B7B7")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    wrap = Alignment(wrap_text=True, vertical="center")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"
    cols = rows[0]
    for r in rows:
        ws.append(r)
    for c in ws[1]:
        c.font, c.fill, c.alignment, c.border = bold, head_fill, wrap, box
    flag_col = {t: len(MERGED_COLUMNS) + 1 + i for i, t in enumerate(COST_TESTS)}
    bh_set = []
    for m in merged:
        if m["bh"] not in bh_set:
            bh_set.append(m["bh"])
    last = ws.max_row
    widths = {"Description": 44, "Notes": 50, "Consistency": 13, "Classification": 14}
    for i, name in enumerate(cols, start=1):
        ws.column_dimensions[col(i)].width = widths.get(name, max(8, min(14, len(name) + 2)))
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = "A1:%s%d" % (col(len(cols)), last)

    cs = wb.create_sheet(COST_SHEET)
    cs.column_dimensions["A"].width = 23
    for c in "BCDEFGH":
        cs.column_dimensions[c].width = 15
    cs["A1"] = "Test count and cost"
    cs["A1"].font = Font(bold=True, size=14)
    cs["A2"] = ("Counted from the 'Summary' sheet (its NMC / LLPL / GSA test columns: "
                "1 = tested; 'visual description only' in LL counts as none). Yellow cells "
                "are yours to fill in. Merging again only "
                "replaces the Summary sheet: this sheet is left as it is.")
    cs["A2"].font = Font(italic=True, color="555555")

    # --- tests per borehole ---
    r = 4
    cs.cell(row=r, column=1, value="Tests per borehole").font = Font(bold=True, size=12)
    r += 1
    head = ["Borehole", "Samples"] + list(COST_TESTS)
    for i, h in enumerate(head, start=1):
        c = cs.cell(row=r, column=i, value=h)
        c.font, c.fill, c.border, c.alignment = bold, head_fill, box, wrap
    rng = lambda i: "Summary!$%s:$%s" % (col(i), col(i))       # whole column
    first_bh = r + 1
    for bh in bh_set:
        r += 1
        cs.cell(row=r, column=1, value=bh)
        cs.cell(row=r, column=2, value="=COUNTIF(%s,$A%d)" % (rng(1), r))
        for i, t in enumerate(COST_TESTS, start=3):
            cs.cell(row=r, column=i, value="=SUMIF(%s,$A%d,%s)" % (rng(1), r, rng(flag_col[t])))
        for i in range(1, len(head) + 1):
            cs.cell(row=r, column=i).border = box
    r += 1
    total_row = r
    cs.cell(row=r, column=1, value="Total")
    for i in range(2, len(head) + 1):
        cs.cell(row=r, column=i, value="=SUM(%s%d:%s%d)" % (col(i), first_bh, col(i),
                                                            max(r - 1, first_bh)))
    for i in range(1, len(head) + 1):
        c = cs.cell(row=r, column=i)
        c.font, c.fill, c.border = bold, total_fill, box
    total_of = {t: "%s%d" % (col(3 + i), total_row) for i, t in enumerate(COST_TESTS)}

    # --- weighing factors: actual vs target cost ---
    r += 2
    cs.cell(row=r, column=1, value="Weighing factors").font = Font(bold=True, size=12)
    r += 1
    cs.cell(row=r, column=1, value=_RATE_LABEL)
    rate = cs.cell(row=r, column=2, value=1)
    rate.fill, rate.border, rate.number_format = input_fill, box, "#,##0.00"
    cs.cell(row=r, column=3, value="Leave 1 when the weighing factors are the cost of "
                                   "one test.").font = Font(italic=True, color="555555")
    rate_ref = "$B$%d" % r
    r += 2
    head = ["Test", "Actual tests", "Target tests", "Weighing factor", "Actual cost",
            "Target cost", "Difference (actual - target)", "Actual / target"]
    for i, h in enumerate(head, start=1):
        c = cs.cell(row=r, column=i, value=h)
        c.font, c.fill, c.border, c.alignment = bold, head_fill, box, wrap
    cs.row_dimensions[r].height = 30
    first_t = r + 1
    for t in COST_TESTS:
        r += 1
        cs.cell(row=r, column=1, value=t)
        cs.cell(row=r, column=2, value="=%s" % total_of[t])
        cs.cell(row=r, column=3, value=None).fill = input_fill        # target tests
        cs.cell(row=r, column=4, value=1).fill = input_fill           # weighing factor
        cs.cell(row=r, column=5, value="=B%d*D%d*%s" % (r, r, rate_ref))
        cs.cell(row=r, column=6, value="=C%d*D%d*%s" % (r, r, rate_ref))
        cs.cell(row=r, column=7, value="=E%d-F%d" % (r, r))
        cs.cell(row=r, column=8, value='=IF(F%d=0,"",E%d/F%d)' % (r, r, r))
        for i in range(1, len(head) + 1):
            cs.cell(row=r, column=i).border = box
    r += 1
    cs.cell(row=r, column=1, value="Total")
    for i in (2, 3, 5, 6, 7):
        cs.cell(row=r, column=i, value="=SUM(%s%d:%s%d)" % (col(i), first_t, col(i), r - 1))
    cs.cell(row=r, column=8, value='=IF(F%d=0,"",E%d/F%d)' % (r, r, r))
    for i in range(1, len(head) + 1):
        c = cs.cell(row=r, column=i)
        c.font, c.fill, c.border = bold, total_fill, box
    for row in cs.iter_rows(min_row=first_t, max_row=r, min_col=4, max_col=7):
        for c in row:
            c.number_format = "#,##0.00"
    for row in cs.iter_rows(min_row=first_t, max_row=r, min_col=8, max_col=8):
        for c in row:
            c.number_format = "0.0%"
    cs.freeze_panes = "A4"

    wb.calculation.fullCalcOnLoad = True       # Excel works the formulas out on opening
    try:
        wb.save(_long_path(path))
    except PermissionError:
        raise RuntimeError("%s is open in another program (Excel?) - close it and "
                           "run again" % path) from None


def build_merged(base_dir=None, out_dir=None, write_db=False, merged_dir=None):
    """Build the GSA + boring-log merge: the summary CSV into `merged_dir` (default
    the exe's folder) and, with `write_db`, its own database into `out_dir`.

    Returns (report_text, path of the summary CSV).
    """
    base_dir = _norm(base_dir) or get_base_dir()
    out_dir = _norm(out_dir) or default_out_dir()
    merged_dir = _norm(merged_dir) or default_merged_dir()
    if write_db:
        os.makedirs(out_dir, exist_ok=True)
    os.makedirs(merged_dir, exist_ok=True)

    gsa_files = [f for f in discover(base_dir) if f["test"] == "GSA"]
    bl_files = discover_boring_logs(base_dir)

    contribs = []
    for f in gsa_files:
        try:
            rows = parse_gsa(f["path"])
        except Exception:
            rows = []
        for r in rows:
            r["test"] = "GSA"
            r["source"] = f["path"]
            r["bh"] = f["bh"]
            contribs.append(r)

    bl_notes = []
    for f in bl_files:
        try:
            recs, skipped = parse_boring_log(f["path"])
        except Exception as e:
            bl_notes.append("%s: could not be read (%s)" % (os.path.basename(f["path"]), e))
            continue
        if skipped:
            bl_notes.append("%s: %d blank UDS template row(s) ignored"
                            % (os.path.basename(f["path"]), skipped))
        for r in recs:
            r["test"] = "BORINGLOG"
            r["source"] = f["path"]
            # The drawn log's USCS / description / consistency belong to the
            # Boring-Log-only product. In the merge GSA is the SOLE source of
            # those fields, so drop them rather than let them fill GSA's gaps.
            r.pop("uscs", None)
            r.pop("description", None)
            r.pop("consistency", None)
            contribs.append(r)

    by_sample = {}
    for c in contribs:
        by_sample.setdefault((c["bh"], c["code"]), []).append(c)

    merged = []
    for (bh, code), cs in sorted(by_sample.items()):
        m = merge_sample(bh, code, cs)
        bl = [c for c in cs if c.get("test") == "BORINGLOG"]
        m["test_depth"] = _first(bl, "test_depth")
        m["n_raw"] = _first(bl, "n_raw")
        m["n_corrected"] = _first(bl, "n_corrected")
        m["recovery"] = _first(bl, "recovery")
        m["rqd"] = _first(bl, "rqd")
        stype = norm_sample(code)[0]
        # A UDS sample's own MC / LL / PL are the SAME measurements as the GSA index
        # table's water content / LL / PL, so they share those columns - there are no
        # separate uds_* columns. GSA still wins where it has a value (it never does
        # for UDS samples, which have no GSA row).
        if stype == "UDS":
            if m["nmc"] is None:
                m["nmc"] = _first(bl, "uds_mc")
            if m["ll"] is None:
                m["ll"] = _first(bl, "uds_ll")
            if m["pl"] is None:
                m["pl"] = _first(bl, "uds_pl")
            if m["pi"] is None and isinstance(m["ll"], (int, float)) \
                    and isinstance(m["pl"], (int, float)):
                m["pi"] = round(m["ll"] - m["pl"], 2)
        # LL / PL / PI written the same way every time (see _tidy_atterberg)
        for note in _tidy_atterberg(m):
            m["notes"] = "; ".join(x for x in (m.get("notes"), note) if x)
        # Consistency is DERIVED here, not read from the drawn log: in the merge GSA
        # is the sole source of the description/classification, so the log's own
        # consistency is not available. SS (and UDS, if it ever carries an N-value)
        # only - coring samples get nothing.
        m["consistency"] = (_consistency_from_n(m["main_classification"], m["n_corrected"])
                            if stype in ("SS", "UDS") else None)
        # LL / PL / PI come straight from the GSA template - never recomputed, and a
        # text PI stays text. Only when all three are numbers do we check the
        # arithmetic, so a disagreement is FLAGGED rather than silently "corrected".
        # (Merge-with-GSA only: the plain build keeps its own merge rules, where the
        # LLPL workbook may legitimately supply a numeric PI.)
        if all(isinstance(m[f], (int, float)) for f in ("ll", "pl", "pi")):
            calc = round(m["ll"] - m["pl"], 2)
            if abs(m["pi"] - calc) > 0.005:
                note = ("PI %g does not match LL-PL (%g - %g = %g); kept the reported value"
                        % (m["pi"], m["ll"], m["pl"], calc))
                m["notes"] = "; ".join(x for x in (m.get("notes"), note) if x)
        merged.append(m)

    merged.sort(key=lambda m: (bh_sort_key(m["bh"]),
                               m["depth_from"] is None,
                               m["depth_from"] if m["depth_from"] is not None else 0.0,
                               norm_sample(m["code"])[0], norm_sample(m["code"])[1]))

    db_path = os.path.join(out_dir, OUT_MERGED_DB)
    conn = _connect(db_path, write_db)
    try:
        conn.executescript(MERGED_SCHEMA_SQL)
        for bh in sorted({m["bh"] for m in merged}):
            srcs = sorted({c["source"] for c in contribs if c["bh"] == bh})
            conn.execute("INSERT INTO boreholes (borehole_id, source_file) VALUES (?,?)",
                         (bh, "; ".join(srcs)))
        for m in merged:
            stype, snum = norm_sample(m["code"])
            cur = conn.execute(
                """INSERT INTO samples
                   (borehole_id, sample_code, sample_type, sample_number,
                    depth_from_m, depth_to_m, test_depth_m)
                   VALUES (?,?,?,?,?,?,?)""",
                (m["bh"], m["code"], stype, snum,
                 m["depth_from"], m["depth_to"], m["test_depth"]))
            sid = cur.lastrowid
            conn.execute(
                """INSERT INTO index_properties
                   (sample_id, nmc_pct, ll, pl, pi, uscs, description,
                    gravel_pct, sand_pct, fines_pct,
                    d10_mm, d30_mm, d50_mm, d60_mm, cu, cc, main_classification,
                    n_raw, n_corrected, consistency,
                    recovery_pct, rqd_pct,
                    notes, nmc_source, atterberg_source, gsa_source)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (sid, m["nmc"], m["ll"], m["pl"], m["pi"], m["uscs"], m["description"],
                 m["gravel"], m["sand"], m["fines"],
                 m["d10"], m["d30"], m["d50"], m["d60"], m["cu"], m["cc"],
                 m["main_classification"],
                 m["n_raw"], m["n_corrected"], m["consistency"],
                 m["recovery"], m["rqd"],
                 m["notes"], m["nmc_source"], m["atterberg_source"], m["gsa_source"]))
        conn.commit()
        text = merged_report_text(conn, gsa_files, bl_files, bl_notes + restored_notes(
            [f["path"] for f in gsa_files] + [f["path"] for f in bl_files]))
    finally:
        conn.close()

    xlsx_path = os.path.join(merged_dir, OUT_MERGED_XLSX)
    existed = os.path.exists(_long_path(xlsx_path))
    totals, xnotes = write_merged_xlsx(xlsx_path, merged)
    text += "\n\n=== Test count ===\n" + "\n".join(
        "  %-5s %d" % (t, totals[t]) for t in COST_TESTS)
    visual = sum(1 for m in merged if is_visual_only(m))
    if visual:
        text += ("\n  (%d sample(s) marked 'visual description only' in LL: not counted "
                 "for NMC, LLPL or GSA)" % visual)
    text += ("\n  (weighing factors and target tests: sheet '%s' of %s)"
             % (COST_SHEET, OUT_MERGED_XLSX))
    for n in xnotes:
        text += "\n  note: %s" % n

    text += "\n\n%s %s in:\n%s" % ("Updated" if existed else "Wrote", OUT_MERGED_XLSX,
                                    merged_dir)
    if write_db:
        text += "\nWrote %s in:\n%s" % (OUT_MERGED_DB, out_dir)
    _excel_quit()
    return text, xlsx_path


def merged_report_text(conn, gsa_files, bl_files, notes=None):
    def count(sql):
        return conn.execute(sql).fetchone()[0]

    L = ["=== Merged build: GSA + boring log ==="]
    L.append("  GSA workbooks      %d" % len(gsa_files))
    L.append("  Boring-log files   %d" % len(bl_files))
    for n in (notes or []):
        L.append("  note: %s" % n)
    L.append("")
    L.append("=== Summary ===")
    L.append("  boreholes          %d" % count("SELECT COUNT(*) FROM boreholes"))
    L.append("  samples            %d" % count("SELECT COUNT(*) FROM samples"))
    L.append("  N-values           %d" % count("SELECT COUNT(*) FROM index_properties WHERE n_raw IS NOT NULL OR n_corrected IS NOT NULL"))
    L.append("  coring (recovery)  %d" % count("SELECT COUNT(*) FROM index_properties WHERE recovery_pct IS NOT NULL"))
    L.append("  Cu / Cc values     %d" % count("SELECT COUNT(*) FROM index_properties WHERE typeof(cu) IN ('real','integer')"))
    L.append("")
    L.append("=== Values ordered by depth (GSA + N-values) ===")

    def fnum(v, dec=2):
        if v is None:
            return "-"
        if isinstance(v, (int, float)):
            return ("%." + str(dec) + "f") % v
        return str(_abbrev(v))

    def ftxt(v, default="-"):
        return _abbrev(v) if v else default

    headers = ["sample", "type", "depth (m)", "test m", "NMC", "LL", "PL", "PI",
               "USCS", "Gravel", "Sand", "Fines", "D10", "D50", "Cu", "Cc", "class",
               "N raw", "N corr", "consistency", "rec %", "RQD %"]
    aligns = ["<", "<", "<", ">"] + [">"] * 12 + ["<", "<"] + [">"] * 2 + ["<"] + [">"] * 2
    groups = []
    for r in conn.execute(
        "SELECT borehole_id, sample_code, sample_type, depth_from_m, depth_to_m, "
        "test_depth_m, nmc_pct, ll, pl, pi, uscs, gravel_pct, sand_pct, fines_pct, "
        "d10_mm, d50_mm, cu, cc, main_classification, n_raw, n_corrected, consistency, "
        "recovery_pct, rqd_pct FROM v_merged"
    ):
        (bh, code, stype, d0, d1, td, nmc, ll, pl, pi, uscs, g, s, fn,
         d10, d50, cu, cc, mc, n_raw, n_corr, cons, rec, rqd) = r
        if not groups or groups[-1][0] != bh:
            groups.append((bh, []))
        depth = "-" if d0 is None else ("%.2f" % d0 if d1 is None else "%.2f-%.2f" % (d0, d1))
        groups[-1][1].append([
            code, stype, depth, ("%.2f" % td) if td is not None else "-",
            fnum(nmc), fnum(ll), fnum(pl), fnum(pi),
            ftxt(uscs),
            fnum(g), fnum(s), fnum(fn),
            fnum(d10, 3), fnum(d50, 3), fnum(cu, 3), fnum(cc, 3),
            ftxt(mc, ""),
            ("%g" % n_raw) if n_raw is not None else "",
            ("%g" % n_corr) if n_corr is not None else "",
            cons or "",
            ("%g" % rec) if rec is not None else "",
            ("%g" % rqd) if rqd is not None else "",
        ])

    flat = [row for _, rs in groups for row in rs]
    table = format_table(headers, flat, aligns)
    hdr, rule, body = table[0], table[1], table[2:]

    L.append("")
    L.append(hdr)
    L.append(rule)
    i = 0
    for bh, rs in groups:
        if i:
            L.append("")
        L.append("  [%s]" % bh)
        L.extend(body[i:i + len(rs)])
        i += len(rs)

    L.append("")
    L.append("  USCS/description/NMC/LL/PL/PI/D-values come from GSA; N raw, N corr, rec %, RQD %, test m from the boring log.")
    return "\n".join(L)


def run_merged(base_dir=None, out_dir=None, write_db=False, merged_dir=None):
    """Run the merged build; returns (report_text, summary CSV path)."""
    return build_merged(base_dir, out_dir, write_db=write_db, merged_dir=merged_dir)


# ----------------------------------------------------------------------------
# CSV -> GSA import (apply edited CSV values back into the GSA GRAPH sheet)
# ----------------------------------------------------------------------------
_GSA_CSV_FIELD_COL = {
    "nmc": "nmc_pct",
    "ll": "ll",
    "pl": "pl",
    "pi": "pi",
    "uscs": "uscs",
    "description": "description",
}


def _gsa_index_cells(wb):
    """Locate the GRAPH 'INDEX PROPERTY TESTS' table writable cells per sample.

    Returns a list of {code, sheet, cells: {field: 'A1'}} for the writable fields.
    """
    rows = []
    for name in wb.sheetnames:
        ws = wb[name]
        title_row = None
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
            for c in row:
                if isinstance(c.value, str) and "INDEX PROPERTY" in c.value.upper():
                    title_row = c.row
                    break
            if title_row:
                break
        if title_row is None:
            continue
        col_map = _gsa_header_col_map(ws, title_row + 1)
        if not col_map:
            continue
        for row in ws.iter_rows(min_row=title_row + 2, max_row=ws.max_row):
            r = row[0].row
            code = _cell(ws, col_map, "code", r)
            if code is None or str(code).strip() == "":
                break
            if not (isinstance(code, str) and SAMPLE_CODE_RE.match(code.strip())):
                continue
            code = code.strip()
            cells = {}
            for fld in _GSA_WRITABLE_FIELDS:
                col = col_map.get(fld)
                if col:
                    cells[fld] = "%s%d" % (col, r)
            rows.append(dict(code=code, sheet=name, cells=cells))
    return rows


def _read_csv_raw(csv_path):
    """Read the compiled CSV - or the merged workbook's 'Summary' sheet - as raw
    strings, keyed by (borehole_id, sample_code)."""
    rows = {}
    for r in (_read_merged_xlsx_rows(csv_path) if csv_path.lower().endswith(".xlsx")
              else _csv_dict_rows(csv_path)):
        bh = (r.get("borehole_id") or "").strip()
        code = (r.get("sample_code") or "").strip()
        if bh and code:
            rows[(bh, code)] = r
    return rows


def _csv_dict_rows(csv_path):
    with open(_long_path(csv_path), newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def _cell_text(v):
    """A workbook cell as the text a CSV would hold: 24.3 -> '24.3', 28.0 -> '28'."""
    if v is None:
        return ""
    if isinstance(v, float):
        return ("%.10f" % v).rstrip("0").rstrip(".")
    return str(v)


def _read_merged_xlsx_rows(path):
    """The 'Summary' sheet of the merged workbook as CSV-like rows: its headers
    ('Borehole', 'NMC (%)', ...) mapped back to the column names ('borehole_id',
    'nmc_pct', ...)."""
    back = {v.lower(): k for k, v in MERGED_HEADERS.items()}
    ws = openpyxl.load_workbook(_long_path(path), data_only=True)["Summary"]
    it = ws.iter_rows(values_only=True)
    keys = [back.get(str(h or "").strip().lower(), str(h or "").strip())
            for h in next(it, ())]
    return [{k: _cell_text(v) for k, v in zip(keys, row)} for row in it]


def _number_format_from_text(s):
    """Excel number format that reproduces the decimals in a numeric CSV string."""
    s = s.strip()
    if "." in s:
        d = len(s.rsplit(".", 1)[1])
        return "0." + "0" * d
    return "0"


def _field_new_value(row, field):
    """Return (action, value, number_format) for one writable field from a CSV row.

    action: 'write' (value holds a number or text), 'clear' (blank the cell),
    'skip' (invalid -> leave alone). number_format applies to numeric writes only.
    """
    if field == "depth":
        d0 = (row.get("depth_from_m") or "").strip()
        d1 = (row.get("depth_to_m") or "").strip()
        if d0 == "" and d1 == "":
            return ("clear", None, None)
        try:
            if d1 == "":
                return ("write", "%.2f" % float(d0), None)   # single-value depth
            return ("write", "%.2f-%.2f" % (float(d0), float(d1)), None)
        except ValueError:
            return ("skip", None, None)

    raw = (row.get(_GSA_CSV_FIELD_COL[field]) or "").strip()
    if raw == "":
        return ("clear", None, None)
    try:
        return ("write", float(raw), _number_format_from_text(raw))
    except ValueError:
        return ("write", raw, None)      # text token: NP, -, insufficient sample, ...


def _disp(v):
    return "(blank)" if v is None else str(v)


def _fmt_decimals(fmt):
    if isinstance(fmt, str) and "." in fmt:
        return len(fmt.split(".", 1)[1])
    return 0


def _changed(old, new, fmt, old_fmt=None):
    """True when the CSV value really differs from the current cell value.

    Numbers are compared at the precision written in the CSV: the workbook usually
    holds more decimals than the CSV (which is rounded), and that must NOT count as
    a change. The cell's display format is deliberately ignored - it is applied when
    a value is written, it does not by itself make a cell 'changed'.
    """
    if old is None:
        return True
    if isinstance(new, float):
        try:
            o = float(old)
        except (TypeError, ValueError):
            return True
        dec = _fmt_decimals(fmt)
        return round(o, dec) != round(new, dec)
    return str(old).strip() != str(new).strip()


def _apply_workbook(src, dst_dir, writes):
    """Open a GSA workbook in Excel, apply the writes, SaveAs into dst_dir (same name)."""
    os.makedirs(dst_dir, exist_ok=True)
    dst = os.path.join(dst_dir, os.path.basename(src))

    excel = _excel_app()
    wb = None
    try:
        wb = excel.Workbooks.Open(src, ReadOnly=False)
        for w in writes:
            ws = None
            for s in wb.Worksheets:
                if s.Name.strip().lower() == w["sheet"].lower():
                    ws = s
                    break
            if ws is None:
                raise ValueError("sheet %r not found" % w["sheet"])
            rng = ws.Range(w["cell"])
            if rng.MergeCells:
                rng = rng.MergeArea          # operate on the whole merged range
            if w["action"] == "clear":
                rng.ClearContents()
            else:
                top = rng.Cells(1, 1)
                top.Value = w["value"]
                if w["fmt"]:
                    top.NumberFormat = w["fmt"]
        wb.SaveAs(dst, FileFormat=51)       # 51 = xlOpenXMLWorkbook (.xlsx)
    finally:
        if wb is not None:
            try:
                wb.Close(False)
            except Exception:
                pass


_APPLY_KINDS = ("changed", "cleared", "skipped", "unchanged")


def _show_kinds(show):
    """Normalise `show` to a set of kinds to display.

    Accepts 'changes' (changed + cleared + skipped), 'all', a comma-separated list
    such as 'changed,cleared', or a set/list/tuple of kinds.
    """
    if isinstance(show, (set, list, tuple)):
        kinds = {str(x).lower() for x in show}
    else:
        s = str(show or "").strip().lower()
        if s == "all":
            return set(_APPLY_KINDS)
        if s in ("", "changes"):
            return {"changed", "cleared", "skipped"}
        kinds = {x.strip() for x in s.split(",") if x.strip()}
    kinds &= set(_APPLY_KINDS)
    return kinds or {"changed", "cleared", "skipped"}


def apply_csv_to_gsa_data(base_dir=None, out_dir=None, csv_path=None, dry_run=False):
    """Run the CSV -> GSA import and return a *structured* result (no formatting).

    Returning data rather than text lets a GUI re-filter what it shows without
    running the import again. Shape:

        {'csv', 'out', 'base_dir', 'dry_run', 'updated_dir', 'error',
         'files': [{'name', 'error', 'per': {...}, 'lines': [(kind, text), ...]}],
         'total', 'files_processed', 'files_with_changes', 'files_written'}
    """
    base_dir = _norm(base_dir) or get_base_dir()
    out_dir = _norm(out_dir) or default_out_dir()
    csv_path = _norm(csv_path) if csv_path else os.path.join(out_dir, OUT_CSV)
    updated_dir = os.path.join(out_dir, "Updated")

    data = dict(csv=csv_path, out=updated_dir, base_dir=base_dir, dry_run=dry_run,
                updated_dir=updated_dir, error=None, files=[],
                total=dict(changed=0, unchanged=0, cleared=0, skipped=0, errors=0),
                files_processed=0, files_with_changes=0, files_written=[])

    if not os.path.exists(csv_path):
        data["error"] = ("%s not found:\n%s\nRun %s first to produce it."
                         % ("Workbook" if csv_path.lower().endswith(".xlsx") else "CSV",
                            csv_path,
                            "Merge Boring Log with GSA" if csv_path.lower().endswith(".xlsx")
                            else "Build Database"))
        return data

    csv_rows = _read_csv_raw(csv_path)
    gsa_files = [f for f in discover(base_dir) if f["test"] == "GSA"]
    data["files_processed"] = len(gsa_files)

    for f in gsa_files:
        name = os.path.basename(f["path"])
        entry = dict(name=name, error=None,
                     per=dict(changed=0, unchanged=0, cleared=0, skipped=0),
                     lines=[])
        data["files"].append(entry)
        try:
            wb = _load_wb(f["path"])
            wbf = openpyxl.load_workbook(_recalculated_path(f["path"]), data_only=False)
        except Exception as e:
            entry["error"] = "ERROR opening workbook: %s" % e
            data["total"]["errors"] += 1
            continue

        def _is_formula(sheet, cell):
            try:
                v = wbf[sheet][cell].value
            except Exception:
                return False
            return isinstance(v, str) and v.startswith("=")

        writes = []
        per = entry["per"]

        for rr in _gsa_index_cells(wb):
            code = rr["code"]
            crow = csv_rows.get((f["bh"], code))
            if crow is None:
                continue                       # sample absent from CSV -> leave alone
            for field in _GSA_WRITABLE_FIELDS:
                cell = rr["cells"].get(field)
                if not cell:
                    continue
                action, value, fmt = _field_new_value(crow, field)
                cell_obj = wb[rr["sheet"]][cell]
                old = cell_obj.value
                old_fmt = cell_obj.number_format
                note = "formula" if _is_formula(rr["sheet"], cell) else ""

                if action == "skip":
                    per["skipped"] += 1
                    entry["lines"].append(("skipped", dict(
                        code=code, field=field, cell=cell, old="", new="",
                        note=_join_note("invalid CSV value", note))))
                elif action == "clear" and is_excel_error(old):
                    # the build leaves an error value out (blank), so a blank
                    # here is no edit: the cell and its formula stay as they are
                    per["unchanged"] += 1
                    entry["lines"].append(("unchanged", dict(
                        code=code, field=field, cell=cell, old=_disp(old),
                        new=_disp(old), note=_join_note("Excel error, left as it is", note))))
                elif _tidied_cell(crow, field, old):
                    # the merge writes LL / PL / PI the same way every time (a PI of
                    # '-' / 'NP', PL / PI blank after a phrase); the GSA sheet keeps
                    # its own value or formula there
                    per["unchanged"] += 1
                    entry["lines"].append(("unchanged", dict(
                        code=code, field=field, cell=cell, old=_disp(old),
                        new=_disp(old),
                        note=_join_note("LL is %s, left as it is" % crow.get("ll"), note))))
                elif action == "clear":
                    if old is not None:
                        writes.append(dict(sheet=rr["sheet"], cell=cell, action="clear"))
                        per["cleared"] += 1
                        entry["lines"].append(("cleared", dict(
                            code=code, field=field, cell=cell,
                            old=_disp(old), new="(blank)", note=note)))
                else:
                    changed = _changed(old, value, fmt, old_fmt)
                    if changed:
                        writes.append(dict(sheet=rr["sheet"], cell=cell, action="write",
                                           value=value, fmt=fmt))
                        per["changed"] += 1
                        entry["lines"].append(("changed", dict(
                            code=code, field=field, cell=cell,
                            old=_disp(old), new=_disp(value), note=note)))
                    else:
                        per["unchanged"] += 1
                        entry["lines"].append(("unchanged", dict(
                            code=code, field=field, cell=cell,
                            old=_disp(old), new=_disp(value),
                            note=_join_note("unchanged", note))))

        for k in ("changed", "unchanged", "cleared", "skipped"):
            data["total"][k] += per[k]
        if per["changed"] or per["cleared"] or per["skipped"]:
            data["files_with_changes"] += 1

        if not dry_run and writes:
            try:
                _apply_workbook(f["path"], updated_dir, writes)
                data["files_written"].append(name)
            except Exception as e:
                data["total"]["errors"] += 1
                entry["error"] = "ERROR writing workbook: %s" % e

    _excel_quit()
    return data


def render_apply(data, kinds=None):
    """Render a result from apply_csv_to_gsa_data() as text, filtered by `kinds`."""
    kinds = _show_kinds(kinds) if kinds is not None else {"changed", "cleared", "skipped"}

    L = ["=== Update GSA from CSV (import) ==="]
    if data.get("error"):
        L.append(data["error"])
        return "\n".join(L)

    L.append("  csv:    %s" % data["csv"])
    L.append("  output: %s" % data["out"])
    L.append("  mode:   %s" % ("DRY RUN - nothing written" if data["dry_run"] else "apply"))
    L.append("  show:   %s" % ("all" if kinds == set(_APPLY_KINDS)
                               else ", ".join(k for k in _APPLY_KINDS if k in kinds)))

    if not data["files"]:
        L.append("")
        L.append("No GSA workbooks found in: %s" % data.get("base_dir", ""))
        return "\n".join(L)

    headers = ["sample", "field", "cell", "was", "now", "note"]
    aligns = ["<", "<", "<", "<", "<", "<"]
    caps = [None, None, None, 30, 30, None]

    for entry in data["files"]:
        recs = [rec for k, rec in entry["lines"] if k in kinds]
        err = ("  " + entry["error"]) if entry.get("error") else None
        if not recs and not err:
            continue                           # nothing to show for this file
        L.append("")
        L.append(entry["name"])
        if recs:
            L.extend(format_table(
                headers,
                [[r["code"], r["field"], r["cell"], r["old"], r["new"], r["note"]]
                 for r in recs],
                aligns, caps))
        if err:
            L.append(err)
        per = entry["per"]
        L.append("  -> %d changed, %d cleared, %d skipped, %d unchanged"
                 % (per["changed"], per["cleared"], per["skipped"], per["unchanged"]))

    t = data["total"]
    L.append("")
    L.append("=== Summary ===")
    L.append("  files      %d processed, %d with changes"
             % (data["files_processed"], data["files_with_changes"]))
    L.append("  changed    %d" % t["changed"])
    L.append("  cleared    %d" % t["cleared"])
    L.append("  skipped    %d" % t["skipped"])
    L.append("  unchanged  %d" % t["unchanged"])
    if t["errors"]:
        L.append("  errors     %d" % t["errors"])
    if data["dry_run"]:
        L.append("Dry run - nothing was written.")
    elif data["files_written"]:
        L.append("Wrote %d updated workbook(s) to:\n%s"
                 % (len(data["files_written"]), data["updated_dir"]))
    return "\n".join(L)


def apply_csv_to_gsa(base_dir=None, out_dir=None, csv_path=None, dry_run=False,
                     show="changes"):
    """Push edited CSV values back into the GSA workbooks' GRAPH index table.

    Only GSA workbooks are touched; updated copies are written (same names) into
    '<out_dir>/Updated'. `show` filters the detail lines: 'changes' (default),
    'all', or a comma-separated list of changed/cleared/skipped/unchanged.

    Returns a text report. (Use apply_csv_to_gsa_data + render_apply to keep the
    result and re-filter it without running the import again.)
    """
    return render_apply(
        apply_csv_to_gsa_data(base_dir, out_dir, csv_path, dry_run), show)


if __name__ == "__main__":
    print(run()[0])
