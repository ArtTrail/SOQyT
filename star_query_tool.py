"""
Stellar Object Query Tool
Queries 5 astronomical databases: SIMBAD, AAVSO VSX, VizieR/2MASS, Gaia DR3, NASA Exoplanet Archive (NEA).
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import math
import statistics
import requests
import json
import os
import sys as _sys
import time as _time
import logging as _logging
import urllib.parse
import re
import tkinter.font as tkfont
import webbrowser
import datetime
from collections import defaultdict

# ──────────────────────────────────────────────────────────────
# Config persistence
# ──────────────────────────────────────────────────────────────

def _app_data_dir():
    # Where settings and logs live.  Next to the program on Windows/Linux (as
    # before).  A macOS .app must not write inside its own bundle (it may be
    # read-only, e.g. run from the disk image, and writing breaks the code
    # signature), so the Mac build uses ~/Library/Application Support/SOQyT.
    here = os.path.dirname(os.path.abspath(__file__))
    if getattr(_sys, 'frozen', False) and _sys.platform == 'darwin':
        d = os.path.join(os.path.expanduser('~'), 'Library', 'Application Support', 'SOQyT')
        try:
            os.makedirs(d, exist_ok=True)
            return d
        except OSError:
            pass
    return here

_APP_DATA_DIR = _app_data_dir()
_CONFIG_PATH = os.path.join(_APP_DATA_DIR, 'config.json')

def _load_config():
    try:
        with open(_CONFIG_PATH, 'r') as f:
            return json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return {}

def _save_config(data: dict):
    try:
        existing = _load_config()
        existing.update(data)
        with open(_CONFIG_PATH, 'w') as f:
            json.dump(existing, f, indent=2)
    except Exception:
        pass

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False


def _resource_path(filename):
    """Return absolute path to a bundled resource.
    Works both when running as a script and as a PyInstaller onedir exe."""
    if getattr(_sys, 'frozen', False):
        base = _sys._MEIPASS
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, filename)


# ──────────────────────────────────────────────────────────────
# Logging
# ──────────────────────────────────────────────────────────────

_LOG_DIR  = _APP_DATA_DIR
_LOG_PATH = os.path.join(_LOG_DIR, 'soqyt_log.log')
_LOG_KEEP = 5   # total logs to keep (current + 4 archived)

# Rotate: rename current log to soqyt_log_YYYY-MM-DD_HHMMSS.log, then prune oldest
try:
    if os.path.exists(_LOG_PATH):
        import glob as _glob
        ts  = _time.strftime('%Y-%m-%d_%H%M%S')
        os.rename(_LOG_PATH, os.path.join(_LOG_DIR, f'soqyt_log_{ts}.log'))
        # Keep only the (_LOG_KEEP - 1) most recent archived logs
        archived = sorted(_glob.glob(os.path.join(_LOG_DIR, 'soqyt_log_*.log')))
        for old in archived[:max(0, len(archived) - (_LOG_KEEP - 1))]:
            os.remove(old)
except OSError:
    pass

_log = _logging.getLogger('SOQyT')
_log.setLevel(_logging.DEBUG)
try:
    _log_fh = _logging.FileHandler(_LOG_PATH, mode='w', encoding='utf-8')
except OSError:
    # Program folder not writable: log to the temp folder instead.
    import tempfile as _tempfile
    _LOG_DIR = _tempfile.gettempdir()
    _LOG_PATH = os.path.join(_LOG_DIR, 'soqyt_log.log')
    _log_fh = _logging.FileHandler(_LOG_PATH, mode='w', encoding='utf-8')
_log_fh.setFormatter(_logging.Formatter(
    '%(asctime)s.%(msecs)03d [%(levelname)-7s] %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'))
_log.addHandler(_log_fh)


def _http_post(url, **kwargs):
    """Logged wrapper for requests.post. Logs ADQL, status, size, and elapsed time."""
    data = kwargs.get('data', {})
    q_preview = ''
    if isinstance(data, dict) and 'QUERY' in data:
        q = data['QUERY'].strip()
        q_preview = f'\n    ADQL: {q[:200]}{"…" if len(q) > 200 else ""}'
    _log.debug(f'POST {url}{q_preview}')
    t0 = _time.monotonic()
    try:
        r = requests.post(url, **kwargs)
        elapsed = _time.monotonic() - t0
        body_note = '  ⚠ empty body' if not r.text.strip() else ''
        _log.debug(f'  → HTTP {r.status_code} | {len(r.content):,} bytes | {elapsed:.3f}s{body_note}')
        if r.status_code >= 400:
            _log.warning(f'  ⚠ Error body: {r.text[:500]}')
        return r
    except Exception as exc:
        elapsed = _time.monotonic() - t0
        _log.error(f'  → FAILED after {elapsed:.3f}s — {type(exc).__name__}: {exc}', exc_info=True)
        raise


def _http_get(url, **kwargs):
    """Logged wrapper for requests.get. Logs URL, status, size, and elapsed time."""
    _log.debug(f'GET {url}')
    t0 = _time.monotonic()
    try:
        r = requests.get(url, **kwargs)
        elapsed = _time.monotonic() - t0
        body_note = '  ⚠ empty body' if not r.text.strip() else ''
        _log.debug(f'  → HTTP {r.status_code} | {len(r.content):,} bytes | {elapsed:.3f}s{body_note}')
        if r.status_code >= 400:
            _log.warning(f'  ⚠ Error body: {r.text[:500]}')
        return r
    except Exception as exc:
        elapsed = _time.monotonic() - t0
        _log.error(f'  → FAILED after {elapsed:.3f}s — {type(exc).__name__}: {exc}', exc_info=True)
        raise


# ──────────────────────────────────────────────────────────────
# Column definitions
# ──────────────────────────────────────────────────────────────

# Results-table text size and row height (the row height must fit the font).
TREE_FONT_SIZE = 13
TREE_ROW_H     = 32

SIMBAD_COLS = [
    ('Name',    'Star Name',  500),
    ('RA_hms',  'RA (hms)',   200),
    ('Dec_dms', 'Dec (dms)',  200),
]

VSX_COLS = [
    ('Name',    'Star Name',  300),
    ('AUID',    'AUID',       120),
    ('Summary', 'Type  /  Period  /  Mag Range', 560),
]

TMASS_COLS = [
    ('Name',    '2MASS ID',   400),
    ('RA_hms',  'RA (hms)',   200),
    ('Dec_dms', 'Dec (dms)',  200),
]

WISE_COLS   = [('Name','AllWISE ID',400),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200)]
APASS_COLS  = [('Name','APASS ID',  400),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200)]
TYCHO2_COLS = [('Name','Tycho-2 ID',400),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200)]
WDS_COLS    = [('Name','WDS ID',    400),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200)]
ORB6_COLS   = [('Name','Orb6 ID',  400),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200)]

# ── New catalog columns (v1.4.0) ─────────────────────────────────────────────
ASASSN_COLS    = [('Name','ASAS-SN ID', 280),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200),
                  ('VarType','Type',120),('Period','Period (d)',110)]
PANSTARRS_COLS = [('Name','objID',      280),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200),
                  ('gmag','g mag', 80),('rmag','r mag', 80)]
SKYMAPPER_COLS = [('Name','object_id',  280),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200),
                  ('gmag','g mag', 80),('rmag','r mag', 80)]
SDSS_COLS      = [('Name','objID',      280),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200),
                  ('gmag','g mag', 80),('rmag','r mag', 80)]
GALEX_COLS     = [('Name','objid',      280),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200),
                  ('NUVmag','NUV mag', 90),('FUVmag','FUV mag', 90)]
ROSAT_COLS     = [('Name','Name',       280),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200),
                  ('Count','Count Rate',100),('HR1','HR1', 70)]
ZTF_COLS       = [('Name','oid',        280),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200),
                  ('gmag','g mean', 80),('rmag','r mean', 80)]
TESSTOI_COLS   = [('Name','TOI',        200),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200),
                  ('Period','Period (d)',110),('Disp','Disposition',120)]
KEPLERKOI_COLS = [('Name','KOI / EPIC', 200),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200),
                  ('Period','Period (d)',110),('Disp','Disposition',120)]
TESSTLC_COLS   = [('Name','TIC ID',     220),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200),
                  ('Tmag','T mag', 80),('Teff','Teff (K)', 90)]
EXOFOP_COLS    = [('Name','TOI',        200),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200),
                  ('Disp','TFOPWG Disp', 120),('PlanetRad','R_p (R⊕)', 90)]
LAMOST_COLS    = [('Name','Obs ID',     220),('RA_hms','RA (hms)',200),('Dec_dms','Dec (dms)',200),
                  ('SubClass','Sp Type',  80),('RV','RV (km/s)',   100)]

GAIA_COLS = [
    ('source_id', 'Source ID',  220),
    ('Summary',   'G  /  BP-RP  /  Parallax  /  PM  /  RV  /  RUWE', 700),
]

NEA_OVERVIEW_COLS = [
    ('pl_name',        'Planet',      220),
    ('hostname',       'Host Star',   200),
    ('discoverymethod','Method',      140),
    ('disc_year',      'Year',         70),
    ('disc_facility',  'Facility',    180),
]

NUMERIC_COLS = {
    'Period', 'MaxMag', 'MinMag', 'Dist_arcsec', 'Score', 'GMag', 'N_refs',
    'pl_orbper', 'pl_orbsmax', 'pl_orbeccen', 'pl_orbincl', 'pl_rade', 'pl_bmasse',
    'pl_eqt', 'pl_trandep', 'pl_trandur', 'st_teff', 'st_logg', 'st_met',
    'st_rad', 'st_mass', 'sy_dist', 'sy_vmag', 'sy_kmag', 'sy_gaiamag',
    'disc_year', 'sy_pnum',
}

SPINNER_FRAMES = ['⠋', '⠙', '⠹', '⠸', '⠼', '⠴', '⠦', '⠧', '⠇', '⠏']


# ──────────────────────────────────────────────────────────────
# Coordinate helpers
# ──────────────────────────────────────────────────────────────

def ra_hms_to_deg(s):
    """Convert RA string 'HH MM SS.ss' or 'HH:MM:SS.ss' to decimal degrees."""
    if s is None:
        return None
    s = str(s).strip().replace(':', ' ')
    parts = s.split()
    if len(parts) < 2:
        return None
    try:
        h = float(parts[0])
        m = float(parts[1]) if len(parts) > 1 else 0.0
        sec = float(parts[2]) if len(parts) > 2 else 0.0
        return (h + m / 60.0 + sec / 3600.0) * 15.0
    except (ValueError, IndexError):
        return None

def dec_dms_to_deg(s):
    """Convert Dec string '±DD MM SS.s' or '±DD:MM:SS.s' to decimal degrees."""
    if s is None:
        return None
    s = str(s).strip().replace(':', ' ')
    neg = s.startswith('-')
    s = s.lstrip('+-')
    parts = s.split()
    if not parts:
        return None
    try:
        d = float(parts[0])
        m = float(parts[1]) if len(parts) > 1 else 0.0
        sec = float(parts[2]) if len(parts) > 2 else 0.0
        val = d + m / 60.0 + sec / 3600.0
        return -val if neg else val
    except (ValueError, IndexError):
        return None

def parse_ra(s):
    """Parse RA in hms or decimal degrees."""
    if s is None:
        return None
    s = str(s).strip()
    # If it contains letters or colons or spaces with 3 parts → hms
    if ':' in s or (len(s.split()) == 3 and not s.replace('.', '').replace('-', '').replace(' ', '').isdigit()):
        return ra_hms_to_deg(s)
    try:
        return float(s)
    except ValueError:
        return ra_hms_to_deg(s)

def parse_dec(s):
    """Parse Dec in dms or decimal degrees."""
    if s is None:
        return None
    s = str(s).strip()
    if ':' in s or (len(s.split()) >= 2 and not s.replace('.', '').replace('-', '').replace('+', '').replace(' ', '').isdigit()):
        return dec_dms_to_deg(s)
    try:
        return float(s)
    except ValueError:
        return dec_dms_to_deg(s)

def _raw(v):
    """A catalog value exactly as the server sent it — never rounded.
    Strings pass through (trimmed); a number already parsed to float is shown
    with Python's shortest exact repr; empty / null / NaN → ''."""
    if v is None:
        return ''
    txt = getattr(v, 'txt', None)
    if txt is not None:
        return txt
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, float):
        return '' if v != v else repr(v)
    s = str(v).strip()
    return '' if s.lower() in ('nan', 'null', 'none', '--') else s


_EXACT_DEC_RE = re.compile(r'^[+-]?\d+\.(\d+)$')


def _excel_exact_format(v):
    """Excel number format that shows a catalog decimal with exactly the
    digits the catalog gave ('14.590' → '0.000'); None when not needed."""
    if not isinstance(v, str):
        return None
    m = _EXACT_DEC_RE.match(v.strip())
    if not m:
        return None
    s = v.strip()
    if len(re.sub(r'[^0-9]', '', s).lstrip('0')) > 15:
        return None          # exported as text (see _coerce_val)
    return '0.' + '0' * len(m.group(1))


class _RawFloat(float):
    """A number that remembers the catalog's own text, so it can be used in
    calculations and exports yet displayed exactly as the catalog gave it."""
    txt = None


def _rf(v):
    """float(v), keeping the catalog text for display.  Raises like float()."""
    if v is None:
        raise TypeError('no value')
    f = _RawFloat(float(v))
    f.txt = _raw(v)
    return f


class _Sexa(str):
    """A sexagesimal display string that remembers the catalog's own decimal
    degrees, so the detail panel can show those exactly instead of
    re-deriving them from the (display-rounded) h m s."""
    deg = None


def _sexa(text, deg):
    s = _Sexa(text)
    s.deg = deg
    return s


def deg_to_hms(deg):
    """Convert decimal degrees RA to HH MM SS.ss string (display only; the
    catalog's exact degrees ride along on the returned string)."""
    if deg is None:
        return ''
    raw_deg = deg
    deg = float(deg) % 360.0
    h_total = deg / 15.0
    h = int(h_total)
    m_total = (h_total - h) * 60.0
    m = int(m_total)
    sec = (m_total - m) * 60.0
    return _sexa(f"{h:02d} {m:02d} {sec:05.2f}", raw_deg)

def deg_to_dms(deg):
    """Convert decimal degrees Dec to ±DD MM SS.s string."""
    if deg is None:
        return ''
    raw_deg = deg
    neg = float(deg) < 0
    deg = abs(float(deg))
    d = int(deg)
    m_total = (deg - d) * 60.0
    m = int(m_total)
    sec = (m_total - m) * 60.0
    sign = '-' if neg else '+'
    return _sexa(f"{sign}{d:02d} {m:02d} {sec:04.1f}", raw_deg)

def _ra_with_deg(hms):
    """Return 'HH MM SS.ss  (degrees°)'.  The degrees are the catalog's own
    value, unrounded, when the row carries it; otherwise they are converted
    from the catalog's sexagesimal string and shown at full precision."""
    if not hms:
        return hms
    deg = getattr(hms, 'deg', None)
    if deg is None:
        deg = ra_hms_to_deg(hms)
    if deg is None:
        return hms
    return f"{hms}  ({_raw(deg)}°)"

def _dec_with_deg(dms):
    """Return '±DD MM SS.s  (±degrees°)' — degrees unrounded, as in _ra_with_deg."""
    if not dms:
        return dms
    deg = getattr(dms, 'deg', None)
    if deg is None:
        deg = dec_dms_to_deg(dms)
    if deg is None:
        return dms
    txt = _raw(deg)
    if txt and txt[0] not in '+-':
        txt = '+' + txt
    return f"{dms}  ({txt}°)"

def arcsec_dist(ra1, dec1, ra2, dec2):
    """Great-circle distance in arcseconds between two (RA, Dec) points in degrees."""
    if None in (ra1, dec1, ra2, dec2):
        return None
    r1 = math.radians(ra1)
    r2 = math.radians(ra2)
    d1 = math.radians(dec1)
    d2 = math.radians(dec2)
    cos_angle = (math.sin(d1) * math.sin(d2) +
                 math.cos(d1) * math.cos(d2) * math.cos(r1 - r2))
    cos_angle = max(-1.0, min(1.0, cos_angle))
    return math.degrees(math.acos(cos_angle)) * 3600.0

def _parse_vsx_ra(s):
    """Parse VSX RA — decimal degrees (single number) or 'HH MM SS.ss' format."""
    if not s:
        return None
    s = str(s).strip()
    parts = s.replace(':', ' ').split()
    if len(parts) == 1:
        try:
            return float(s)
        except ValueError:
            return None
    return ra_hms_to_deg(s)

def _parse_vsx_dec(s):
    """Parse VSX Dec — decimal degrees or '±DD MM SS.s' format."""
    return dec_dms_to_deg(s)


# ──────────────────────────────────────────────────────────────
# Filter helpers
# ──────────────────────────────────────────────────────────────

def _try_float(val):
    """Return float or None."""
    if val is None or val == '':
        return None
    try:
        return float(val)
    except (ValueError, TypeError):
        return None

def _strip_flags(val):
    """Strip flag characters from a magnitude/period string, return numeric string or ''."""
    if val is None:
        return ''
    s = str(val).strip().lstrip('<>(: ').rstrip('):> ')
    # Remove single trailing/leading colon or parenthesis
    s = s.strip('():< ')
    try:
        float(s)
        return s
    except ValueError:
        # Try removing individual flag chars
        cleaned = ''
        for c in s:
            if c.isdigit() or c in '.+-':
                cleaned += c
        try:
            float(cleaned)
            return cleaned
        except ValueError:
            return ''

def _passes_filters(period_val, mag_val, period_min, period_max, mag_min, mag_max):
    """
    Apply period and magnitude filters. If the star has no data for that field,
    do NOT exclude it — show it without filtering on that field.
    """
    p = _try_float(period_val)
    m = _try_float(mag_val)

    if p is not None:
        if period_min is not None and p < period_min:
            return False
        if period_max is not None and p > period_max:
            return False

    if m is not None:
        if mag_min is not None and m < mag_min:
            return False
        if mag_max is not None and m > mag_max:
            return False

    return True


def _compute_amplitude(minmag_str, maxmag_str):
    """Return amplitude (MinMag − MaxMag) from string values.
    Returns None if either value is missing or non-numeric."""
    lo = _try_float(minmag_str)
    hi = _try_float(maxmag_str)
    if lo is None or hi is None:
        return None
    return lo - hi


# ──────────────────────────────────────────────────────────────
# SIMBAD queries
# ──────────────────────────────────────────────────────────────

SIMBAD_TAP = "https://simbad.u-strasbg.fr/simbad/sim-tap/sync"

# SIMBAD servers tried in order: CDS Strasbourg (primary), then the official
# mirrors at CfA Harvard and IDIA (South Africa).  Each entry is the server
# base; '/simbad/sim-tap/sync' and '/simbad/sim-id' are appended.
SIMBAD_SERVERS = [
    "https://simbad.u-strasbg.fr",
    "https://simbad.cfa.harvard.edu",
    "https://simbad.idia.ac.za",
]
_simbad_active = 0   # index of the server that last answered; tried first


def _simbad_bad_response(r):
    """True if a SIMBAD response means 'this server is unavailable' (try a
    mirror) rather than a real answer.  HTTP 400 is an ADQL error — the query
    itself is wrong — so it is returned to the caller, not failed over."""
    if r.status_code == 400:
        return False
    if r.status_code >= 404:
        return True
    ctype = r.headers.get('Content-Type', '').lower()
    return 'text/html' in ctype


def _simbad_request(method, path, **kwargs):
    """Send a request to SIMBAD, failing over to the mirrors.

    Tries the server that last answered first, then the others in
    SIMBAD_SERVERS order.  Returns the first good response; if every server
    fails, returns the last response (or re-raises the last exception)."""
    global _simbad_active
    order = [_simbad_active] + [i for i in range(len(SIMBAD_SERVERS))
                                if i != _simbad_active]
    last_resp, last_exc = None, None
    for i in order:
        url = SIMBAD_SERVERS[i] + path
        try:
            r = (_http_post if method == 'POST' else _http_get)(url, **kwargs)
        except Exception as exc:
            last_exc, last_resp = exc, None
            _log.warning(f'  ↳ SIMBAD server unavailable ({SIMBAD_SERVERS[i]}): '
                         f'{type(exc).__name__}')
            continue
        if _simbad_bad_response(r):
            last_resp, last_exc = r, None
            _log.warning(f'  ↳ SIMBAD server unavailable ({SIMBAD_SERVERS[i]}): '
                         f'HTTP {r.status_code}')
            continue
        if i != _simbad_active:
            _log.warning(f'  ↳ SIMBAD now using {SIMBAD_SERVERS[i]}')
            _simbad_active = i
        return r
    if last_resp is not None:
        return last_resp
    raise last_exc


def _simbad_post(**kwargs):
    """POST an ADQL query to SIMBAD TAP (with mirror failover)."""
    return _simbad_request('POST', '/simbad/sim-tap/sync', **kwargs)

OTYPE_LABELS = {
    'RR*': 'RR Lyrae',
    'Ce*': 'Cepheid',
    'dS*': 'Delta Sct',
    'RV*': 'RV Tau',
    'LP*': 'Long-period',
    'SR*': 'Semi-regular',
    'Mi*': 'Mira',
    'Ell*': 'Ellipsoidal',
    'Ro*': 'Rotating',
    'EB*': 'Eclipsing bin.',
    'WV*': 'W Vir',
}

def _build_simbad_results(rows, period_min, period_max, mag_min, mag_max,
                           ra_center=None, dec_center=None, name_mode=False):
    """
    Process raw SIMBAD TAP rows into result dicts.
    SELECT columns: main_id(0), ra(1), dec(2), otype(3), vartyp(4),
                    period(5), vmax(6), vmin(7), magtyp(8), bibcode(9)
    Groups by main_id, computes median period/mag, counts bibcodes for N_refs.
    """
    grouped = defaultdict(list)
    for row in rows:
        grouped[row[0]].append(row)

    results = []
    for main_id, star_rows in grouped.items():
        r0      = star_rows[0]
        ra_val  = r0[1]
        dec_val = r0[2]
        otype   = (r0[3] or '').strip()
        vartype = (r0[4] or '').strip()

        periods_clean = []
        vmaxes_clean  = []
        vmins_clean   = []
        magtyp_val    = ''
        bibcodes      = set()

        # Keep each value with the catalog's own text, so a single (or
        # repeated) value is shown exactly as SIMBAD gives it.
        for r in star_rows:
            if r[5] is not None:
                try: periods_clean.append((float(r[5]), _raw(r[5])))
                except (ValueError, TypeError): pass
            if r[6] is not None:
                try: vmaxes_clean.append((float(r[6]), _raw(r[6])))
                except (ValueError, TypeError): pass
            if r[7] is not None:
                try: vmins_clean.append((float(r[7]), _raw(r[7])))
                except (ValueError, TypeError): pass
            if r[8]:
                magtyp_val = str(r[8])
            if r[9]:
                bibcodes.add(str(r[9]))

        def _median_raw(vals):
            # Median of the catalog values; when it equals one of them (always,
            # for an odd count or identical values) show that value's own text.
            if not vals:
                return ''
            med = statistics.median(v for v, _ in vals)
            for v, txt in vals:
                if v == med:
                    return txt
            return _raw(med)

        period_str = _median_raw(periods_clean)
        maxmag_str = _median_raw(vmaxes_clean)
        minmag_str = _median_raw(vmins_clean)

        if not _passes_filters(period_str, maxmag_str, period_min, period_max, mag_min, mag_max):
            continue

        try:
            ra_f = float(ra_val) if ra_val is not None else None
        except (ValueError, TypeError):
            ra_f = None
        try:
            dec_f = float(dec_val) if dec_val is not None else None
        except (ValueError, TypeError):
            dec_f = None

        dist = arcsec_dist(ra_center, dec_center, ra_f, dec_f) if ra_center is not None else None
        dist_str = f"{dist:.1f}" if dist is not None else ''

        otype_label = OTYPE_LABELS.get(otype, otype)

        results.append({
            'Name':        main_id or '',
            'RA_hms':      deg_to_hms(ra_f),
            'Dec_dms':     deg_to_dms(dec_f),
            'OType':       otype,
            'OType_label': otype_label,
            'VarType':     vartype,
            'Period':      period_str,
            'MaxMag':      maxmag_str,
            'MinMag':      minmag_str,
            'MagBand':     magtyp_val,
            'Dist_arcsec': dist_str,
            'N_refs':      str(len(bibcodes)),
        })

    return results


def query_simbad(ra_deg, dec_deg, radius_arcmin, otype_filter,
                 period_min, period_max, mag_min, mag_max, status_callback):
    """Coordinate-based SIMBAD cone search (any stellar object, LEFT JOIN mesVar)."""
    radius_deg = radius_arcmin / 60.0

    otype_clause = ""
    if otype_filter and otype_filter != 'All':
        otype_clause = f"AND b.otype = '{otype_filter}'"

    adql = f"""
SELECT b.main_id, b.ra, b.dec, b.otype, v.vartyp, v.period, v.vmax, v.vmin, v.magtyp, v.bibcode
FROM basic b
LEFT JOIN mesVar v ON b.oid = v.oidref
WHERE CONTAINS(POINT('ICRS', b.ra, b.dec),
               CIRCLE('ICRS', {ra_deg}, {dec_deg}, {radius_deg})) = 1
  {otype_clause}
""".strip()

    if status_callback:
        status_callback("Querying SIMBAD...")
    params = {
        'REQUEST': 'doQuery',
        'LANG': 'ADQL',
        'FORMAT': 'json',
        'QUERY': adql,
    }
    r = _simbad_post(data=params, timeout=60)
    r.raise_for_status()
    data = r.json().get('data', [])

    return _build_simbad_results(data, period_min, period_max, mag_min, mag_max,
                                  ra_center=ra_deg, dec_center=dec_deg)


def query_simbad_no_coords(otype_filter, period_min, period_max, mag_min, mag_max,
                            status_callback):
    """Non-spatial SIMBAD query — uses only period/mag/otype as WHERE clauses.
    Uses INNER JOIN on mesVar when a period filter is set so only objects with
    period data are returned; LEFT JOIN otherwise."""
    has_period_filter = (period_min is not None or period_max is not None)
    join_type = "INNER JOIN" if has_period_filter else "LEFT JOIN"

    clauses = []
    if otype_filter and otype_filter != 'All':
        safe_ot = otype_filter.replace("'", "''")
        clauses.append(f"b.otype = '{safe_ot}'")
    if period_min is not None:
        clauses.append(f"v.period >= {period_min}")
    if period_max is not None:
        clauses.append(f"v.period <= {period_max}")

    where = ("WHERE " + " AND ".join(clauses)) if clauses else ""

    adql = (
        "SELECT TOP 500 b.main_id, b.ra, b.dec, b.otype, "
        "v.vartyp, v.period, v.vmax, v.vmin, v.magtyp, v.bibcode "
        f"FROM basic b {join_type} mesVar v ON b.oid = v.oidref {where}"
    ).strip()

    if status_callback:
        status_callback("Querying SIMBAD (filter-only scan)...")
    params = {
        'REQUEST': 'doQuery',
        'LANG': 'ADQL',
        'FORMAT': 'json',
        'QUERY': adql,
    }
    r = _simbad_post(data=params, timeout=60)
    r.raise_for_status()
    data = r.json().get('data', [])

    return _build_simbad_results(data, period_min, period_max, mag_min, mag_max,
                                  ra_center=None, dec_center=None)


def query_simbad_by_name(name, period_min, period_max, mag_min, mag_max,
                          status_callback, otype_filter=None):
    """Name-based SIMBAD query (LEFT JOIN mesVar so any star can be found)."""

    def _run_adql(adql):
        params = {
            'REQUEST': 'doQuery',
            'LANG': 'ADQL',
            'FORMAT': 'json',
            'QUERY': adql,
        }
        r = _simbad_post(data=params, timeout=60)
        r.raise_for_status()
        return r.json().get('data', [])

    name = _normalize_name(name)

    if status_callback:
        status_callback("Querying SIMBAD...")

    if '*' in name:
        pattern = name.replace('*', '%').replace("'", "''")
        adql_wild = f"""
SELECT TOP 100 b.main_id, b.ra, b.dec, b.otype, v.vartyp, v.period, v.vmax, v.vmin, v.magtyp, v.bibcode
FROM basic b
LEFT JOIN mesVar v ON b.oid = v.oidref
JOIN ident i ON b.oid = i.oidref
WHERE i.id LIKE '{pattern}'
""".strip()
        data = _run_adql(adql_wild)
        if otype_filter and otype_filter != 'All' and data:
            data = [row for row in data if row[3] and row[3].strip() == otype_filter]
        return _build_simbad_results(data, period_min, period_max, mag_min, mag_max,
                                      ra_center=None, dec_center=None, name_mode=True)

    # Exact match first
    adql_exact = f"""
SELECT b.main_id, b.ra, b.dec, b.otype, v.vartyp, v.period, v.vmax, v.vmin, v.magtyp, v.bibcode
FROM basic b
LEFT JOIN mesVar v ON b.oid = v.oidref
JOIN ident i ON b.oid = i.oidref
WHERE i.id = '{name.replace("'", "''")}'
""".strip()

    data = _run_adql(adql_exact)

    if not data:
        # Fallback: LIKE search
        adql_like = f"""
SELECT b.main_id, b.ra, b.dec, b.otype, v.vartyp, v.period, v.vmax, v.vmin, v.magtyp, v.bibcode
FROM basic b
LEFT JOIN mesVar v ON b.oid = v.oidref
JOIN ident i ON b.oid = i.oidref
WHERE i.id LIKE '%{name.replace("'", "''")}%'
""".strip()
        data = _run_adql(adql_like)

    # Apply otype filter if specified
    if otype_filter and otype_filter != 'All' and data:
        data = [row for row in data if row[3] and row[3].strip() == otype_filter]

    return _build_simbad_results(data, period_min, period_max, mag_min, mag_max,
                                  ra_center=None, dec_center=None, name_mode=True)


# ──────────────────────────────────────────────────────────────
# AAVSO VSX queries
# ──────────────────────────────────────────────────────────────

VSX_BASE = "https://www.aavso.org/vsx/index.php"

def _parse_vsx_section(html_text, section_name):
    """Generic parser for a VSX detail-page section (Remarks or References).
    Finds the <td class="datasheethead"> with section_name, then extracts the
    first width="100%" inner table, returning rows as lists of stripped cell texts.
    Also returns the href from the first <a> tag in each cell (or None).
    Each item: list of (text, href|None) tuples, one per detaildata cell.
    """
    import re

    def _strip_tags(s):
        s = re.sub(r'<br\s*/?>', ' ', s, flags=re.IGNORECASE)
        s = re.sub(r'<[^>]+>', '', s)
        s = s.replace('&amp;', '&').replace('&lt;', '<').replace('&gt;', '>') \
             .replace('&#039;', "'").replace('&quot;', '"').replace('&nbsp;', ' ')
        return ' '.join(s.split())

    def _href(cell_html):
        m = re.search(r'href="([^"]+)"', cell_html, re.IGNORECASE)
        return m.group(1) if m else None

    header_m = re.search(
        rf'class="datasheethead"[^>]*>\s*{re.escape(section_name)}\s*</td>',
        html_text, re.IGNORECASE
    )
    if not header_m:
        return []

    table_m = re.search(
        r'<table[^>]*width="100%"[^>]*>(.*?)</table>',
        html_text[header_m.end():],
        re.DOTALL | re.IGNORECASE
    )
    if not table_m:
        return []

    rows = []
    for row_html in re.findall(r'<tr[^>]*>(.*?)</tr>', table_m.group(1),
                                re.DOTALL | re.IGNORECASE):
        cells = re.findall(r'<td[^>]*class="detaildata"[^>]*>(.*?)</td>',
                           row_html, re.DOTALL | re.IGNORECASE)
        if not cells:
            continue
        rows.append([(_strip_tags(c), _href(c)) for c in cells])
    return rows


def _parse_vsx_page_refs(html_text):
    """Scrape the References section. Returns list of dicts: {citation, bibcode, url}."""
    rows = _parse_vsx_section(html_text, 'References')
    refs = []
    for cells in rows:
        if not cells:
            continue
        citation, cite_url = cells[0]
        bibcode, bib_url   = cells[1] if len(cells) > 1 else ('', None)
        if not citation:
            continue
        if bibcode in ('--', ''):
            bibcode = ''
        url = bib_url if bibcode else cite_url
        refs.append({'citation': citation, 'bibcode': bibcode, 'url': url})
    return refs


def _parse_vsx_page_remarks(html_text):
    """Scrape the Remarks section. Returns list of dicts: {submitter, text}."""
    rows = _parse_vsx_section(html_text, 'Remarks')
    remarks = []
    for cells in rows:
        if len(cells) < 2:
            continue
        submitter, _ = cells[0]
        text, _      = cells[1]
        if text:
            remarks.append({'submitter': submitter, 'text': text})
    return remarks


def _parse_vsx_object(obj, ra_center=None, dec_center=None):
    """Parse a single VSX object dict into a result dict."""
    name = obj.get('Name', '') or ''
    auid = obj.get('AUID', '') or ''

    ra_raw  = obj.get('RA2000', '') or ''
    dec_raw = obj.get('Declination2000', '') or ''

    ra_deg  = _parse_vsx_ra(str(ra_raw).strip())
    dec_deg = _parse_vsx_dec(str(dec_raw).strip())

    vartype       = obj.get('VariabilityType', '') or ''
    period_raw    = obj.get('Period', '') or ''
    maxmag_raw    = obj.get('MaxMag', '') or ''
    minmag_raw    = obj.get('MinMag', '') or ''
    magband       = (obj.get('Bands') or obj.get('Band') or obj.get('FilterBand') or '')
    constellation = obj.get('Constellation', '') or ''
    spectral_type = obj.get('SpectralType', '') or ''
    discoverer    = obj.get('Discoverer', '') or ''
    epoch_raw     = obj.get('Epoch', '') or ''
    rise_dur      = obj.get('RiseDuration', '') or ''
    # Other names — may be comma or newline separated string
    other_raw = obj.get('OtherDesignations', '') or obj.get('OtherNames', '') or ''
    other_names = [n.strip() for n in re.split(r'[,\n]', str(other_raw)) if n.strip()] if other_raw else []

    period_str = _strip_flags(period_raw)
    maxmag_str = _strip_flags(maxmag_raw)
    minmag_str = _strip_flags(minmag_raw)
    epoch_str  = _strip_flags(epoch_raw)

    dist = arcsec_dist(ra_center, dec_center, ra_deg, dec_deg) if ra_center is not None else None
    dist_str = f"{dist:.1f}" if dist is not None else ''

    # Build summary for the treeview column
    vsx_parts = []
    if vartype:
        vsx_parts.append(str(vartype))
    if period_str:
        vsx_parts.append(f"P={period_str} d")
    if maxmag_str and minmag_str:
        mag_str = f"{maxmag_str}–{minmag_str}"
        if magband:
            mag_str += f" {magband}"
        vsx_parts.append(mag_str)
    elif maxmag_str:
        mag_str = f"max {maxmag_str}"
        if magband:
            mag_str += f" {magband}"
        vsx_parts.append(mag_str)

    oid = str(obj.get('OID', '') or '').strip()

    return {
        'Name':          name,
        'AUID':          auid,
        'RA_hms':        deg_to_hms(ra_deg),
        'Dec_dms':       deg_to_dms(dec_deg),
        'Summary':       '   '.join(vsx_parts),
        'VarType':       str(vartype),
        'Period':        period_str,
        'MaxMag':        maxmag_str,
        'MinMag':        minmag_str,
        'MagBand':       str(magband).strip(),
        'Constellation': str(constellation).strip(),
        'SpectralType':  str(spectral_type).strip(),
        'Discoverer':    str(discoverer).strip(),
        'Epoch':         epoch_str,
        'RiseDuration':  str(rise_dur).strip(),
        'OtherNames':    other_names,
        'Dist_arcsec':   dist_str,
        '_vsx_oid':      oid,
        '_ra_deg':       ra_deg,
        '_dec_deg':      dec_deg,
    }


def query_vsx_by_name(name, period_min, period_max, mag_min, mag_max,
                      amp_min, vartype, status_callback):
    """Name-based VSX query."""
    if status_callback:
        status_callback("Querying AAVSO VSX...")

    url = VSX_BASE
    params = {
        'view': 'api.object',
        'format': 'json',
        'ident': name,
    }
    r = _http_get(url, params=params, timeout=30)
    r.raise_for_status()
    j = r.json()
    obj = j.get('VSXObject')
    if not obj:
        return []

    result = _parse_vsx_object(obj)
    if not _passes_filters(result['Period'], result['MaxMag'],
                           period_min, period_max, mag_min, mag_max):
        return []
    # VarType filter (client-side for name lookup — single object returned)
    if vartype and vartype != 'All':
        if vartype.lower() not in (result.get('VarType') or '').lower():
            return []
    # Amplitude filter
    if amp_min is not None:
        amp = _compute_amplitude(result['MinMag'], result['MaxMag'])
        if amp is None or amp < amp_min:
            return []
    # Remove internal keys
    result.pop('_ra_deg', None)
    result.pop('_dec_deg', None)
    return [result]


def query_vsx(ra_deg, dec_deg, radius_arcmin, period_min, period_max,
              mag_min, mag_max, amp_min, vartype, status_callback):
    """Coordinate-based VSX cone search with optional filters.
    Requires ra_deg/dec_deg/radius_arcmin — the VSX api.list endpoint does not
    support coordinate-free queries and returns an empty response without them."""
    if status_callback:
        status_callback("Querying AAVSO VSX...")

    params = {
        'view':   'api.list',
        'format': 'json',
        'ra':     ra_deg,
        'dec':    dec_deg,
        'radius': radius_arcmin / 60.0,
        'coords': 'decimal',
    }
    # vartype is a native server-side filter on the api.list endpoint
    if vartype and vartype != 'All':
        params['vartype'] = vartype
    r = _http_get(VSX_BASE, params=params, timeout=30)
    r.raise_for_status()
    j = r.json()

    # The API normally returns {"VSXObjects": {"VSXObject": [...]}} but can return
    # {"VSXObjects": []} (list instead of dict) when there are no results.
    vsx_objects = j.get('VSXObjects', {}) if isinstance(j, dict) else {}
    if isinstance(vsx_objects, dict):
        raw = vsx_objects.get('VSXObject', [])
    else:
        raw = []
    if isinstance(raw, dict):
        raw = [raw]

    results = []
    for obj in raw:
        result = _parse_vsx_object(obj, ra_center=ra_deg, dec_center=dec_deg)
        if not _passes_filters(result['Period'], result['MaxMag'],
                               period_min, period_max, mag_min, mag_max):
            continue
        if amp_min is not None:
            amp = _compute_amplitude(result['MinMag'], result['MaxMag'])
            if amp is None or amp < amp_min:
                continue
        result.pop('_ra_deg', None)
        result.pop('_dec_deg', None)
        results.append(result)

    return results


# ──────────────────────────────────────────────────────────────
# VizieR / GCVS queries
# ──────────────────────────────────────────────────────────────

VIZIER_TAP = "https://tapvizier.cds.unistra.fr/TAPVizieR/tap/sync"

def _tmass_name_from_coords(ra_f, dec_f):
    """Build a 2MASS-style designation from decimal degrees RA/Dec."""
    if ra_f is None or dec_f is None:
        return ''
    # RA → HHMMSS.ss
    h_tot = ra_f / 15.0
    h = int(h_tot); m_tot = (h_tot - h) * 60; m = int(m_tot); s = (m_tot - m) * 60
    ra_s = f"{h:02d}{m:02d}{s:05.2f}"
    # Dec → ±DDMMSS.s
    neg = dec_f < 0; dabs = abs(dec_f)
    d = int(dabs); m2_tot = (dabs - d) * 60; m2 = int(m2_tot); s2 = (m2_tot - m2) * 60
    dec_s = f"{'-' if neg else '+'}{d:02d}{m2:02d}{s2:04.1f}"
    return f"2MASS J{ra_s}{dec_s}"


def _tmass_row_to_result(row, ra_center=None, dec_center=None):
    """Convert a 2MASS TAP row to result dict.
    Row: (RAJ2000, DEJ2000, 2MASS, Jmag, Hmag, Kmag,
          e_Jmag, e_Hmag, e_Kmag, Qflg, Rflg, Cflg)
    """
    def _f(v):
        try: return float(v) if v is not None else None
        except: return None
    def _mag(v):
        try: return _raw(v)
        except: return ''
    def _s(v):
        return str(v).strip() if v is not None else ''

    ra_f  = _f(row[0])
    dec_f = _f(row[1])
    desig = _s(row[2]) if len(row) > 2 else ''
    name  = f"2MASS J{desig}" if desig else _tmass_name_from_coords(ra_f, dec_f)
    dist  = arcsec_dist(ra_center, dec_center, ra_f, dec_f) if ra_center is not None else None

    return {
        'Name':        name,
        'RA_hms':      deg_to_hms(ra_f),
        'Dec_dms':     deg_to_dms(dec_f),
        'Designation': desig,
        'Jmag':        _mag(row[3] if len(row) > 3 else None),
        'Hmag':        _mag(row[4] if len(row) > 4 else None),
        'Kmag':        _mag(row[5] if len(row) > 5 else None),
        'e_Jmag':      _mag(row[6] if len(row) > 6 else None),
        'e_Hmag':      _mag(row[7] if len(row) > 7 else None),
        'e_Kmag':      _mag(row[8] if len(row) > 8 else None),
        'Qflg':        _s(row[9])  if len(row) > 9  else '',
        'Rflg':        _s(row[10]) if len(row) > 10 else '',
        'Cflg':        _s(row[11]) if len(row) > 11 else '',
        'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
        '_ra_deg':     ra_f,
        '_dec_deg':    dec_f,
    }


def _parse_votable(text, service='TAP'):
    """
    Parse a VOTable XML response from a TAP service.
    Raises RuntimeError with the server's error message if QUERY_STATUS=ERROR.
    Returns a list of row-lists (TD text values, None for empty cells) on success.
    """
    import xml.etree.ElementTree as ET
    try:
        root = ET.fromstring(text)
    except ET.ParseError as e:
        raise RuntimeError(f"{service}: could not parse response XML: {e}")

    # Check for QUERY_STATUS ERROR (namespace-agnostic tag match)
    for elem in root.iter():
        local = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
        if local == 'INFO' and elem.get('name') == 'QUERY_STATUS':
            if elem.get('value', '').upper() == 'ERROR':
                msg = (elem.text or '').strip() or 'Unknown query error'
                raise RuntimeError(f"{service}: {msg}")

    # Extract TABLEDATA rows
    rows = []
    for elem in root.iter():
        local = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
        if local == 'TR':
            row = []
            for child in elem:
                cloc = child.tag.split('}')[-1] if '}' in child.tag else child.tag
                if cloc == 'TD':
                    row.append(child.text)   # None if cell is empty
            rows.append(row)
    return rows


def _parse_gaia_csv(text):
    """
    Parse a CSV response from the Gaia ESAC TAP server.
    Returns a list of dicts keyed by column name (from the CSV header row).
    Empty cells become None. Raises RuntimeError on server errors.
    """
    import csv, io
    lines = text.strip().splitlines()
    if not lines:
        return []
    first = lines[0].strip()
    if first.startswith('<'):
        raise RuntimeError(f"Gaia: {first[:200]}")
    reader = csv.DictReader(io.StringIO(text))
    return [{k: (v if v != '' else None) for k, v in row.items()} for row in reader]


# ── VizieR mirror fallback ─────────────────────────────────────
# The CDS Strasbourg TAP service (tapvizier.cds.unistra.fr) has been down
# since the CDS cybersecurity incident (late 2026).  The VizieR mirrors only
# offer the ASU interface, not TAP, so when TAP is unreachable each ADQL query
# is translated to an equivalent ASU request.  The app's VizieR queries all
# use one pattern: column list + optional cone + optional AND'ed comparisons.
VIZIER_MIRRORS = ['https://vizier.cfa.harvard.edu',
                  'https://vizier.idia.ac.za',
                  'http://vizier.china-vo.org']
_vizier_mirror_active = 0
_vizier_tap_down_until = 0.0          # monotonic time; skip TAP until then
_VIZIER_TAP_RETRY_SECS = 600

# Catalogs the mirrors answer for but return no rows (checked 2026-12-08 on
# CfA, IDIA and China-VO at dense fields) — report as unavailable rather than
# as an empty result.
_VIZIER_NOT_ON_MIRRORS = {'II/349/ps1': 'Pan-STARRS DR1',
                          'II/358/smss': 'SkyMapper'}

_ADQL_NUM = r'[-+]?\d+(?:\.\d*)?(?:[eE][-+]?\d+)?'


def _adql_to_asu(adql):
    """Translate the app's ADQL pattern to (table, ASU params, column names).
    Raises ValueError for anything outside the supported pattern."""
    m = re.match(r'\s*SELECT\s+(.*?)\s+FROM\s+"([^"]+)"(?:\s+AS\s+\w+)?(?:\s+WHERE\s+(.*))?\s*$',
                 adql, flags=re.S | re.I)
    if not m:
        raise ValueError('unsupported ADQL shape')
    cols_s, table, where = m.group(1), m.group(2), m.group(3) or ''
    cols = []
    for c in cols_s.split(','):
        c = re.sub(r'^\s*\w+\.', '', c.strip()).strip().strip('"')
        if not c or ' ' in c or '(' in c:
            raise ValueError(f'unsupported column expression {c!r}')
        cols.append(c)
    params = {'-source': table, '-out': ','.join(cols), '-out.max': 'unlimited',
              '-oc.form': 'dec'}
    bounds = {}
    for cond in [x.strip() for x in re.split(r'\s+AND\s+', where.strip(), flags=re.I) if x.strip()]:
        cm = re.match(r"(?:1\s*=\s*)?CONTAINS\s*\(\s*POINT\s*\([^)]*\)\s*,\s*CIRCLE\s*\(\s*'ICRS'\s*,\s*"
                      rf"({_ADQL_NUM})\s*,\s*({_ADQL_NUM})\s*,\s*({_ADQL_NUM})\s*\)\s*\)(?:\s*=\s*1)?$",
                      cond, flags=re.I | re.S)
        if cm:
            ra, dec, rad = (float(v) for v in cm.groups())
            params['-c'] = f'{ra:.7f} {dec:+.7f}'
            params['-c.rd'] = f'{rad:.8f}'
            continue
        km = re.match(rf'''^(?:\w+\.)?"?([^"\s<>=]+)"?\s*(>=|<=|=)\s*('(?:[^']|'')*'|{_ADQL_NUM})$''', cond)
        if not km:
            raise ValueError(f'unsupported condition {cond!r}')
        col, op, val = km.groups()
        if val.startswith("'"):
            val = val[1:-1].replace("''", "'")
        b = bounds.setdefault(col, {})
        b[{'>=': 'lo', '<=': 'hi', '=': 'eq'}[op]] = val
    for col, b in bounds.items():
        if 'eq' in b:
            params[col] = b['eq']
        elif 'lo' in b and 'hi' in b:
            params[col] = f"{b['lo']}..{b['hi']}"
        elif 'lo' in b:
            params[col] = f">={b['lo']}"
        else:
            params[col] = f"<={b['hi']}"
    return table, params, cols


def _parse_asu_tsv(text, cols):
    """Parse an ASU TSV response into row lists ordered as `cols` (None for
    empty cells; sexagesimal positions converted to degrees)."""
    errs = [l for l in text.splitlines() if l.startswith('#') and '***' in l]
    if errs:
        raise RuntimeError('VizieR mirror: ' + errs[0].lstrip('#* ').strip())
    lines = [l for l in text.splitlines() if l.strip() and not l.startswith('#')]
    if len(lines) < 3:
        return []
    header = [h.strip() for h in lines[0].split('\t')]
    units = [u.strip() for u in lines[1].split('\t')] + [''] * len(header)
    idx = []
    for c in cols:
        if c in header:
            idx.append(header.index(c))
        else:
            # Leave the field blank rather than failing the whole query.
            _log.warning(f'  ↳ VizieR mirror: column {c} not in response; left blank')
            idx.append(None)
    rows = []
    for line in lines[3:]:
        cells = line.split('\t')
        row = []
        for i in idx:
            v = cells[i].strip() if i is not None and i < len(cells) else ''
            if v == '':
                row.append(None)
                continue
            u = units[i]
            if u == '"h:m:s"':
                d = ra_hms_to_deg(v)
                v = repr(d) if d is not None else None
            elif u == '"d:m:s"':
                d = dec_dms_to_deg(v)
                v = repr(d) if d is not None else None
            row.append(v)
        rows.append(row)
    return rows


def _vizier_asu(adql):
    """Run an ADQL query on the VizieR mirrors via ASU (see _adql_to_asu)."""
    global _vizier_mirror_active
    table, params, cols = _adql_to_asu(adql)
    if table in _VIZIER_NOT_ON_MIRRORS:
        raise CatalogUnavailableError(
            f'{_VIZIER_NOT_ON_MIRRORS[table]} ({table}) is not served by the VizieR '
            f'mirrors while CDS Strasbourg is down')
    n = len(VIZIER_MIRRORS)
    last_exc = None
    for k in range(n):
        i = (_vizier_mirror_active + k) % n
        base = VIZIER_MIRRORS[i]
        try:
            r = _http_get(base + '/viz-bin/asu-tsv', params=params, timeout=(8, 90))
            ctype = r.headers.get('Content-Type', '').lower()
            if r.status_code >= 400 or 'html' in ctype:
                last_exc = RuntimeError(f'{base}: HTTP {r.status_code}')
                continue
            rows = _parse_asu_tsv(r.text, cols)
            if i != _vizier_mirror_active:
                _log.info(f'  ↳ VizieR mirror now {base}')
            _vizier_mirror_active = i
            return rows
        except RuntimeError as exc:
            if str(exc).startswith('VizieR mirror:'):
                raise          # the server rejected the query itself
            last_exc = exc
        except Exception as exc:
            last_exc = exc
            _log.warning(f'  ↳ VizieR mirror {base} failed: {type(exc).__name__}: {exc}')
    raise RuntimeError(f'VizieR (Strasbourg and all mirrors) unavailable: {last_exc}')


def _vizier_post(adql):
    """POST an ADQL query to VizieR TAP, parse VOTable, return data rows.
    Falls back to the VizieR mirrors (ASU) when CDS Strasbourg TAP is
    unreachable; after a failure TAP is skipped for _VIZIER_TAP_RETRY_SECS."""
    global _vizier_tap_down_until
    if _time.monotonic() < _vizier_tap_down_until:
        return _vizier_asu(adql)
    params = {'REQUEST': 'doQuery', 'LANG': 'ADQL', 'FORMAT': 'votable', 'QUERY': adql}
    try:
        r = _http_post(VIZIER_TAP, data=params, timeout=(6, 60))
    except (requests.exceptions.ConnectionError, requests.exceptions.Timeout) as exc:
        _log.warning(f'  ↳ VizieR TAP (Strasbourg) unreachable ({type(exc).__name__}); '
                     f'using mirrors for {_VIZIER_TAP_RETRY_SECS // 60} min')
        _vizier_tap_down_until = _time.monotonic() + _VIZIER_TAP_RETRY_SECS
        return _vizier_asu(adql)
    ctype = r.headers.get('Content-Type', '').lower()
    if r.status_code >= 404 or 'html' in ctype:
        _log.warning(f'  ↳ VizieR TAP (Strasbourg) returned HTTP {r.status_code} '
                     f'({ctype or "no type"}); using mirrors')
        _vizier_tap_down_until = _time.monotonic() + _VIZIER_TAP_RETRY_SECS
        return _vizier_asu(adql)
    # Don't raise_for_status first — VizieR returns 400 with a VOTable body
    # that contains the actual error message; let _parse_votable extract it.
    try:
        return _parse_votable(r.text, service='VizieR')
    except RuntimeError:
        raise
    except Exception:
        r.raise_for_status()   # fallback for truly non-XML responses
        return []


def _sort_by_dist(results):
    """Sort result rows by Dist_arcsec ascending; rows with no distance go last."""
    return sorted(results, key=lambda r: float(r['Dist_arcsec']) if r.get('Dist_arcsec') else 999)


def _tmass_adql_cone(ra_deg, dec_deg, radius_deg):
    return f"""
SELECT t.RAJ2000, t.DEJ2000, t."2MASS", t.Jmag, t.Hmag, t.Kmag,
       t.e_Jmag, t.e_Hmag, t.e_Kmag, t.Qflg, t.Rflg, t.Cflg
FROM "II/246/out" AS t
WHERE CONTAINS(POINT('ICRS', t.RAJ2000, t.DEJ2000),
               CIRCLE('ICRS', {ra_deg}, {dec_deg}, {radius_deg})) = 1
""".strip()


def query_tmass_by_name(name, radius_arcmin, status_callback):
    """Name-based 2MASS query: resolve via SIMBAD then cone search."""
    if status_callback:
        status_callback("Resolving name for VizieR/2MASS...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []
    if status_callback:
        status_callback("Querying VizieR / 2MASS...")
    data = _vizier_post(_tmass_adql_cone(ra_deg, dec_deg, radius_arcmin / 60.0))
    results = []
    for row in data:
        r = _tmass_row_to_result(row, ra_center=ra_deg, dec_center=dec_deg)
        r.pop('_ra_deg', None); r.pop('_dec_deg', None)
        results.append(r)
    return _sort_by_dist(results)


def query_tmass(ra_deg, dec_deg, radius_arcmin, status_callback):
    """Coordinate-based 2MASS query via VizieR TAP."""
    if status_callback:
        status_callback("Querying VizieR / 2MASS...")
    radius_deg = radius_arcmin / 60.0
    data = _vizier_post(_tmass_adql_cone(ra_deg, dec_deg, radius_deg))
    results = []
    for row in data:
        r = _tmass_row_to_result(row, ra_center=ra_deg, dec_center=dec_deg)
        r.pop('_ra_deg', None); r.pop('_dec_deg', None)
        results.append(r)
    return _sort_by_dist(results)


# ── AllWISE ───────────────────────────────────────────────────

def _wise_name_from_coords(ra_f, dec_f):
    if ra_f is None or dec_f is None:
        return ''
    ra_h  = int(ra_f / 15)
    ra_m  = int((ra_f / 15 - ra_h) * 60)
    ra_s  = ((ra_f / 15 - ra_h) * 60 - ra_m) * 60
    sign  = '+' if dec_f >= 0 else '-'
    ad    = abs(dec_f)
    dd    = int(ad)
    dm    = int((ad - dd) * 60)
    ds    = ((ad - dd) * 60 - dm) * 60
    return f"WISE J{ra_h:02d}{ra_m:02d}{ra_s:05.2f}{sign}{dd:02d}{dm:02d}{ds:04.1f}"


def _wise_adql_cone(ra_deg, dec_deg, radius_deg):
    return f"""
SELECT t.RAJ2000, t.DEJ2000, t.AllWISE,
       t.W1mag, t.W2mag, t.W3mag, t.W4mag,
       t.e_W1mag, t.e_W2mag, t.e_W3mag, t.e_W4mag,
       t.Jmag, t.Hmag, t.Kmag,
       t.qph, t.ccf, t.ex, t.var, t.pmRA, t.pmDE
FROM "II/328/allwise" AS t
WHERE CONTAINS(POINT('ICRS', t.RAJ2000, t.DEJ2000),
               CIRCLE('ICRS', {ra_deg}, {dec_deg}, {radius_deg})) = 1
""".strip()


def _wise_row_to_result(row, ra_center=None, dec_center=None):
    def _mag(v):
        try: return _raw(v)
        except: return ''
    def _pm(v):
        try: return _raw(v)
        except: return ''
    def _s(v):
        return str(v).strip() if v is not None else ''
    try: ra_f  = float(row[0])
    except: ra_f = None
    try: dec_f = float(row[1])
    except: dec_f = None
    desig = _s(row[2]) if len(row) > 2 else ''
    name  = f"WISE J{desig}" if desig else _wise_name_from_coords(ra_f, dec_f)
    dist  = arcsec_dist(ra_center, dec_center, ra_f, dec_f) if ra_center is not None else None
    return {
        'Name':        name,
        'RA_hms':      deg_to_hms(ra_f),
        'Dec_dms':     deg_to_dms(dec_f),
        'Designation': desig,
        'W1mag':       _mag(row[3]  if len(row) > 3  else None),
        'W2mag':       _mag(row[4]  if len(row) > 4  else None),
        'W3mag':       _mag(row[5]  if len(row) > 5  else None),
        'W4mag':       _mag(row[6]  if len(row) > 6  else None),
        'e_W1mag':     _mag(row[7]  if len(row) > 7  else None),
        'e_W2mag':     _mag(row[8]  if len(row) > 8  else None),
        'e_W3mag':     _mag(row[9]  if len(row) > 9  else None),
        'e_W4mag':     _mag(row[10] if len(row) > 10 else None),
        'J2m':         _mag(row[11] if len(row) > 11 else None),
        'H2m':         _mag(row[12] if len(row) > 12 else None),
        'K2m':         _mag(row[13] if len(row) > 13 else None),
        'qph':         _s(row[14]  if len(row) > 14 else None),
        'ccf':         _s(row[15]  if len(row) > 15 else None),
        'ex':          _s(row[16]  if len(row) > 16 else None),
        'var':         _s(row[17]  if len(row) > 17 else None),
        'pmRA':        _pm(row[18] if len(row) > 18 else None),
        'pmDE':        _pm(row[19] if len(row) > 19 else None),
        'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
    }


def query_wise_by_name(name, radius_arcmin, status_callback):
    if status_callback:
        status_callback("Resolving name for AllWISE...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []
    if status_callback:
        status_callback("Querying AllWISE...")
    data = _vizier_post(_wise_adql_cone(ra_deg, dec_deg, radius_arcmin / 60.0))
    return _sort_by_dist([_wise_row_to_result(row, ra_center=ra_deg, dec_center=dec_deg) for row in data])


def query_wise(ra_deg, dec_deg, radius_arcmin, status_callback):
    if status_callback:
        status_callback("Querying AllWISE...")
    data = _vizier_post(_wise_adql_cone(ra_deg, dec_deg, radius_arcmin / 60.0))
    return _sort_by_dist([_wise_row_to_result(row, ra_center=ra_deg, dec_center=dec_deg) for row in data])


# ── APASS DR9 ─────────────────────────────────────────────────

def _apass_name_from_coords(ra_f, dec_f):
    if ra_f is None or dec_f is None:
        return ''
    sign = '+' if dec_f >= 0 else '-'
    return f"APASS J{ra_f:09.5f}{sign}{abs(dec_f):08.5f}"


def _apass_adql_cone(ra_deg, dec_deg, radius_deg):
    # NOTE: Sloan columns (g'mag, r'mag, i'mag) cause VizieR 400 errors — never add them.
    return f"""
SELECT t.RAJ2000, t.DEJ2000, t.Vmag, t.Bmag,
       t.e_Vmag, t.e_Bmag, t."B-V", t."e_B-V", t.nobs, t.mobs
FROM "II/336/apass9" AS t
WHERE CONTAINS(POINT('ICRS', t.RAJ2000, t.DEJ2000),
               CIRCLE('ICRS', {ra_deg}, {dec_deg}, {radius_deg})) = 1
""".strip()


def _apass_row_to_result(row, ra_center=None, dec_center=None):
    def _mag(v):
        try: return _raw(v)
        except: return ''
    def _int(v):
        try: return _raw(v)
        except: return ''
    try: ra_f  = float(row[0])
    except: ra_f = None
    try: dec_f = float(row[1])
    except: dec_f = None
    dist = arcsec_dist(ra_center, dec_center, ra_f, dec_f) if ra_center is not None else None
    return {
        'Name':        _apass_name_from_coords(ra_f, dec_f),
        'RA_hms':      deg_to_hms(ra_f),
        'Dec_dms':     deg_to_dms(dec_f),
        'Vmag':        _mag(row[2] if len(row) > 2 else None),
        'Bmag':        _mag(row[3] if len(row) > 3 else None),
        'e_Vmag':      _mag(row[4] if len(row) > 4 else None),
        'e_Bmag':      _mag(row[5] if len(row) > 5 else None),
        'BV':          _mag(row[6] if len(row) > 6 else None),
        'e_BV':        _mag(row[7] if len(row) > 7 else None),
        'nobs':        _int(row[8] if len(row) > 8 else None),
        'mobs':        _int(row[9] if len(row) > 9 else None),
        'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
    }


def query_apass_by_name(name, radius_arcmin, status_callback):
    if status_callback:
        status_callback("Resolving name for APASS...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []
    if status_callback:
        status_callback("Querying APASS DR9...")
    data = _vizier_post(_apass_adql_cone(ra_deg, dec_deg, radius_arcmin / 60.0))
    return _sort_by_dist([_apass_row_to_result(row, ra_center=ra_deg, dec_center=dec_deg) for row in data])


def query_apass(ra_deg, dec_deg, radius_arcmin, status_callback):
    if status_callback:
        status_callback("Querying APASS DR9...")
    data = _vizier_post(_apass_adql_cone(ra_deg, dec_deg, radius_arcmin / 60.0))
    return _sort_by_dist([_apass_row_to_result(row, ra_center=ra_deg, dec_center=dec_deg) for row in data])


# ── Tycho-2 ───────────────────────────────────────────────────

def _tycho2_adql_cone(ra_deg, dec_deg, radius_deg):
    return f"""
SELECT t.RAmdeg, t.DEmdeg, t.BTmag, t.VTmag, t.pmRA, t.pmDE,
       t.TYC1, t.TYC2, t.TYC3,
       t.e_BTmag, t.e_VTmag, t.e_pmRA, t.e_pmDE, t.HIP, t.prox
FROM "I/259/tyc2" AS t
WHERE CONTAINS(POINT('ICRS', t.RAmdeg, t.DEmdeg),
               CIRCLE('ICRS', {ra_deg}, {dec_deg}, {radius_deg})) = 1
""".strip()


def _tycho2_row_to_result(row, ra_center=None, dec_center=None):
    def _mag(v):
        try: return _raw(v)
        except: return ''
    def _pm(v):
        try: return _raw(v)
        except: return ''
    def _s(v):
        return str(v).strip() if v is not None else ''
    try: ra_f  = float(row[0])
    except: ra_f = None
    try: dec_f = float(row[1])
    except: dec_f = None
    try:
        tyc1 = str(int(float(row[6]))) if row[6] is not None else ''
        tyc2 = str(int(float(row[7]))) if row[7] is not None else ''
        tyc3 = str(int(float(row[8]))) if row[8] is not None else ''
        tyc_name = f"TYC {tyc1}-{tyc2}-{tyc3}" if tyc1 else ''
    except Exception:
        tyc_name = ''
    dist = arcsec_dist(ra_center, dec_center, ra_f, dec_f) if ra_center is not None else None
    return {
        'Name':        tyc_name,
        'RA_hms':      deg_to_hms(ra_f),
        'Dec_dms':     deg_to_dms(dec_f),
        'BTmag':       _mag(row[2]  if len(row) > 2  else None),
        'VTmag':       _mag(row[3]  if len(row) > 3  else None),
        'pmRA':        _pm(row[4]   if len(row) > 4  else None),
        'pmDE':        _pm(row[5]   if len(row) > 5  else None),
        'e_BTmag':     _mag(row[9]  if len(row) > 9  else None),
        'e_VTmag':     _mag(row[10] if len(row) > 10 else None),
        'e_pmRA':      _pm(row[11]  if len(row) > 11 else None),
        'e_pmDE':      _pm(row[12]  if len(row) > 12 else None),
        'HIP':         _s(row[13]   if len(row) > 13 else None),
        'prox':        _s(row[14]   if len(row) > 14 else None),
        'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
    }


def query_tycho2_by_name(name, radius_arcmin, status_callback):
    if status_callback:
        status_callback("Resolving name for Tycho-2...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []
    if status_callback:
        status_callback("Querying Tycho-2...")
    data = _vizier_post(_tycho2_adql_cone(ra_deg, dec_deg, radius_arcmin / 60.0))
    return _sort_by_dist([_tycho2_row_to_result(row, ra_center=ra_deg, dec_center=dec_deg) for row in data])


def query_tycho2(ra_deg, dec_deg, radius_arcmin, status_callback):
    if status_callback:
        status_callback("Querying Tycho-2...")
    data = _vizier_post(_tycho2_adql_cone(ra_deg, dec_deg, radius_arcmin / 60.0))
    return _sort_by_dist([_tycho2_row_to_result(row, ra_center=ra_deg, dec_center=dec_deg) for row in data])


# ── Washington Double Star Catalog (WDS) ──────────────────────

def _parse_wds_coords(name):
    """Parse RA/Dec from a WDS designation (HHMMM±DDMM).
    Accepts bare designations, 'WDS HHMMM±DDMM', or 'WDS J...' forms.
    Returns (ra_deg, dec_deg) or (None, None) if not a WDS designation."""
    s = re.sub(r'^WDS\s*J?', '', name.strip(), flags=re.IGNORECASE).strip()
    m = re.match(r'^(\d{2})(\d{2})(\d)([+-])(\d{2})(\d{2})', s)
    if not m:
        return None, None
    hh, mm, dm, sign, dd, dmm = m.groups()
    ra_deg  = (int(hh) + (int(mm) + int(dm) / 10.0) / 60.0) * 15.0
    dec_deg = (int(dd) + int(dmm) / 60.0) * (-1 if sign == '-' else 1)
    return ra_deg, dec_deg


def _parse_wds_designation(name):
    """Extract the bare HHMMM±DDMM WDS designation from any input form.
    Returns the 10-char string (e.g. '03069+3952'), or None if not a WDS name."""
    s = re.sub(r'^WDS\s*J?', '', name.strip(), flags=re.IGNORECASE).strip()
    m = re.match(r'^(\d{5}[+-]\d{4})', s)
    return m.group(1) if m else None


_WDS_COLS = ('t.RAJ2000, t.DEJ2000, t.WDS, t.Disc, t.Comp,'
             ' t.Obs1, t.Obs2, t.Nobs, t.pa1, t.pa2, t.sep1, t.sep2,'
             ' t.mag1, t.mag2, t.SpType')


def _wds_adql_by_designation(desig):
    safe = desig.replace("'", "''")
    return (f'SELECT {_WDS_COLS} FROM "B/wds/wds" AS t'
            f" WHERE t.WDS = '{safe}'")


def _wds_adql_cone(ra_deg, dec_deg, radius_deg):
    # RAJ2000/DEJ2000 are in degrees despite catalog description saying "hours"
    return (f'SELECT {_WDS_COLS} FROM "B/wds/wds" AS t'
            f' WHERE CONTAINS(POINT(\'ICRS\', t.RAJ2000, t.DEJ2000),'
            f' CIRCLE(\'ICRS\', {ra_deg}, {dec_deg}, {radius_deg})) = 1')


def _wds_adql_with_filters(flt, cone_ra=None, cone_dec=None,
                            cone_radius_deg=None, designation=None):
    """Build a WDS ADQL query with optional filter conditions.

    Spatial constraint priority:
      1. ``designation`` — exact WDS column match (name-mode lookup)
      2. RA/Dec range in ``flt``  — box query (sky-area scan)
      3. cone params — CIRCLE query (coords-mode cone search)
    All non-spatial filters in ``flt`` are appended as AND conditions.
    """
    conditions = []

    # ── Spatial ──────────────────────────────────────────────────
    if designation:
        safe = designation.replace("'", "''")
        conditions.append(f"t.WDS = '{safe}'")
    else:
        has_ra  = flt.get('ra_from')  is not None or flt.get('ra_to')  is not None
        has_dec = flt.get('dec_from') is not None or flt.get('dec_to') is not None
        if has_ra or has_dec:
            if flt.get('ra_from') is not None:
                conditions.append(f"t.RAJ2000 >= {flt['ra_from']:.6f}")
            if flt.get('ra_to') is not None:
                conditions.append(f"t.RAJ2000 <= {flt['ra_to']:.6f}")
            if flt.get('dec_from') is not None:
                conditions.append(f"t.DEJ2000 >= {flt['dec_from']:.6f}")
            if flt.get('dec_to') is not None:
                conditions.append(f"t.DEJ2000 <= {flt['dec_to']:.6f}")
        elif cone_ra is not None and cone_dec is not None and cone_radius_deg is not None:
            conditions.append(
                f"CONTAINS(POINT('ICRS', t.RAJ2000, t.DEJ2000),"
                f" CIRCLE('ICRS', {cone_ra}, {cone_dec}, {cone_radius_deg})) = 1"
            )

    # ── Column filters ────────────────────────────────────────────
    if flt.get('sep_min') is not None:
        conditions.append(f"t.sep2 >= {flt['sep_min']}")
    if flt.get('sep_max') is not None:
        conditions.append(f"t.sep2 <= {flt['sep_max']}")
    if flt.get('mag1_min') is not None:
        conditions.append(f"t.mag1 >= {flt['mag1_min']}")
    if flt.get('mag1_max') is not None:
        conditions.append(f"t.mag1 <= {flt['mag1_max']}")
    if flt.get('mag2_min') is not None:
        conditions.append(f"t.mag2 >= {flt['mag2_min']}")
    if flt.get('mag2_max') is not None:
        conditions.append(f"t.mag2 <= {flt['mag2_max']}")
    if flt.get('pa_min') is not None:
        conditions.append(f"t.pa2 >= {flt['pa_min']}")
    if flt.get('pa_max') is not None:
        conditions.append(f"t.pa2 <= {flt['pa_max']}")
    if flt.get('nobs_min') is not None:
        conditions.append(f"t.Nobs >= {flt['nobs_min']}")
    if flt.get('year_from') is not None:
        conditions.append(f"t.Obs2 >= {flt['year_from']}")
    if flt.get('year_to') is not None:
        conditions.append(f"t.Obs2 <= {flt['year_to']}")

    where = (' WHERE ' + ' AND '.join(conditions)) if conditions else ''
    return f'SELECT {_WDS_COLS} FROM "B/wds/wds" AS t{where}'


def _wds_row_to_result(row, ra_center=None, dec_center=None):
    def _f(v):
        try: return float(v) if v is not None else None
        except: return None
    def _s(v):
        return str(v).strip() if v is not None else ''
    def _mag(v):
        return str(v).strip() if v is not None else ''
    def _yr(v):
        try: return _raw(v)
        except: return ''
    def _sep(v):
        return str(v).strip() if v is not None else ''
    def _pa(v):
        return (str(v).strip() + '°') if v is not None else ''

    ra_f   = _f(row[0])
    dec_f  = _f(row[1])
    wds    = _s(row[2])
    disc   = _s(row[3])
    comp   = _s(row[4])
    obs1   = _yr(row[5])
    obs2   = _yr(row[6])
    nobs   = _s(row[7])
    pa1    = _pa(row[8])
    pa2    = _pa(row[9])
    sep1   = _sep(row[10])
    sep2   = _sep(row[11])
    mag1   = _mag(row[12])
    mag2   = _mag(row[13])
    sptype = _s(row[14])

    name = ('WDS J' + wds if wds else '') + (' ' + comp if comp else '')
    dist = arcsec_dist(ra_center, dec_center, ra_f, dec_f) if ra_center is not None else None

    return {
        'Name':        name.strip(),
        'RA_hms':      deg_to_hms(ra_f),
        'Dec_dms':     deg_to_dms(dec_f),
        'WDS':         wds,
        'Disc':        disc,
        'Comp':        comp,
        'Obs1':        obs1,
        'Obs2':        obs2,
        'Nobs':        nobs,
        'PA1':         pa1,
        'PA2':         pa2,
        'Sep1':        sep1,
        'Sep2':        sep2,
        'Mag1':        mag1,
        'Mag2':        mag2,
        'SpType':      sptype,
        'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
        '_ra_deg':     ra_f,
        '_dec_deg':    dec_f,
    }


def query_wds_by_name(name, radius_arcmin, status_callback, wds_flt=None):
    if status_callback:
        status_callback("Querying WDS...")
    flt = wds_flt or {}
    # Primary path: if name looks like a WDS designation, look up directly by WDS column.
    # This is exact and avoids any coordinate/radius ambiguity.
    # Non-positional filters are applied alongside the designation match.
    desig = _parse_wds_designation(name)
    if desig is not None:
        data = _vizier_post(_wds_adql_with_filters(flt, designation=desig))
        if data:
            return [_wds_row_to_result(row) for row in data]
    # Fallback: resolve general star names via SIMBAD then cone search.
    if status_callback:
        status_callback("Resolving name for WDS...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []
    if status_callback:
        status_callback("Querying WDS...")
    data = _vizier_post(_wds_adql_with_filters(
        flt, cone_ra=ra_deg, cone_dec=dec_deg,
        cone_radius_deg=radius_arcmin / 60.0))
    return _sort_by_dist([_wds_row_to_result(row, ra_center=ra_deg, dec_center=dec_deg) for row in data])


def query_wds(ra_deg, dec_deg, radius_arcmin, status_callback, wds_flt=None):
    if status_callback:
        status_callback("Querying WDS...")
    flt = wds_flt or {}
    data = _vizier_post(_wds_adql_with_filters(
        flt, cone_ra=ra_deg, cone_dec=dec_deg,
        cone_radius_deg=radius_arcmin / 60.0 if radius_arcmin else None))
    return _sort_by_dist([_wds_row_to_result(row, ra_center=ra_deg, dec_center=dec_deg) for row in data])


# ── Sixth Orbit Catalog (orb6) ────────────────────────────────

_ORB6_CACHE    = None
_ORB6_URL      = 'https://www.astro.gsu.edu/wds/orb6/orb6orbits.sql'
_ORB6_PLOT_BASE = 'https://www.astro.gsu.edu/wds/orb6/PNG/'

_ORB6_GRADES = {'1':'Definitive','2':'Good','3':'Reliable','4':'Preliminary','5':'Indeterminate',
                '8':'Interferometric (visibilities)','9':'Astrometric binary'}

# Column indices in the pipe-delimited orb6 file
_O_RA,_O_DEC,_O_WDS,_O_DISC,_O_ADS,_O_HD,_O_HIP = 0,1,2,3,4,5,6
_O_MAG1,_O_MAG2 = 7,9
_O_P,_O_PUNIT,_O_EP = 11,12,13
_O_A,_O_EA = 14,16
_O_I,_O_EI = 17,18
_O_OM,_O_EOM = 19,21
_O_T0,_O_ET0 = 22,24
_O_E,_O_EE = 25,26
_O_OM2,_O_EOM2 = 27,28
_O_EQX,_O_LAST,_O_GRADE,_O_REF,_O_PNG = 29,30,31,33,34


def _parse_orb6_ra(s):
    s = s.strip()
    try:
        hh, mm, ss = int(s[0:2]), int(s[2:4]), float(s[4:])
        return (hh + mm/60.0 + ss/3600.0) * 15.0
    except Exception:
        return None


def _parse_orb6_dec(s):
    s = s.strip()
    try:
        sign = -1 if s[0] == '-' else 1
        dd, mm, ss = int(s[1:3]), int(s[3:5]), float(s[5:])
        return sign * (dd + mm/60.0 + ss/3600.0)
    except Exception:
        return None


def _load_orb6():
    global _ORB6_CACHE
    if _ORB6_CACHE is not None:
        return _ORB6_CACHE
    r = _http_get(_ORB6_URL, timeout=30)
    r.raise_for_status()
    cache = {}
    for line in r.text.splitlines()[2:]:
        parts = line.split('|')
        if len(parts) < 3:
            continue
        wds = parts[_O_WDS].strip()
        if wds:
            # A WDS system can have several orbits (e.g. AB and AC pairs) —
            # keep them all, not just the last one read.
            cache.setdefault(wds, []).append(parts)
    _ORB6_CACHE = cache
    return cache


def _orb6_row_to_result(parts, ra_center=None, dec_center=None):
    def _s(i): return parts[i].strip() if i < len(parts) else ''
    ra_f  = _parse_orb6_ra(_s(_O_RA))
    dec_f = _parse_orb6_dec(_s(_O_DEC))
    wds   = _s(_O_WDS)
    disc  = _s(_O_DISC)
    name  = (('WDS J' + wds) if wds else '') + ((' ' + disc) if disc else '')
    dist  = arcsec_dist(ra_center, dec_center, ra_f, dec_f) if ra_center is not None else None
    return {
        'Name':        name.strip(),
        'RA_hms':      deg_to_hms(ra_f),
        'Dec_dms':     deg_to_dms(dec_f),
        'WDS':         wds,
        'Disc':        disc,
        'ADS':         _s(_O_ADS),
        'HD':          _s(_O_HD),
        'HIP':         _s(_O_HIP),
        'Mag1':        _s(_O_MAG1),
        'Mag2':        _s(_O_MAG2),
        'P':           _s(_O_P),
        'P_unit':      _s(_O_PUNIT),
        'e_P':         _s(_O_EP),
        'a':           _s(_O_A),
        'e_a':         _s(_O_EA),
        'i':           _s(_O_I),
        'e_i':         _s(_O_EI),
        'Omega':       _s(_O_OM),
        'e_Omega':     _s(_O_EOM),
        'T0':          _s(_O_T0),
        'e_T0':        _s(_O_ET0),
        'e_ecc':       _s(_O_E),
        'e_e_ecc':     _s(_O_EE),
        'omega':       _s(_O_OM2),
        'e_omega':     _s(_O_EOM2),
        'Equinox':     _s(_O_EQX),
        'LastObs':     _s(_O_LAST),
        'Grade':       _s(_O_GRADE),
        'Ref':         _s(_O_REF),
        '_pngfile':    _s(_O_PNG),
        'PlotURL':     (_ORB6_PLOT_BASE + _s(_O_PNG)) if _s(_O_PNG).strip() else '',
        '_a_unit':     _s(_O_A + 1),
        '_T_unit':     _s(_O_T0 + 1),
        'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
        '_ra_deg':     ra_f,
        '_dec_deg':    dec_f,
    }


def _orb6_cone_search(cache, ra_deg, dec_deg, radius_arcmin):
    results = []
    radius_arcsec = radius_arcmin * 60.0
    for parts in (p for orbits in cache.values() for p in orbits):
        ra_f  = _parse_orb6_ra(parts[_O_RA].strip() if len(parts) > _O_RA else '')
        dec_f = _parse_orb6_dec(parts[_O_DEC].strip() if len(parts) > _O_DEC else '')
        if ra_f is None or dec_f is None:
            continue
        dist = arcsec_dist(ra_deg, dec_deg, ra_f, dec_f)
        if dist is not None and dist <= radius_arcsec:
            results.append(_orb6_row_to_result(parts, ra_center=ra_deg, dec_center=dec_deg))
    return sorted(results, key=lambda r: float(r['Dist_arcsec']) if r['Dist_arcsec'] else 999)


def query_orb6_by_name(name, radius_arcmin, status_callback):
    import re
    if status_callback:
        status_callback("Loading Sixth Orbit Catalog...")
    cache = _load_orb6()
    designation = re.sub(r'^WDS\s*J?', '', name.strip(), flags=re.IGNORECASE).strip()
    if designation in cache:
        return [_orb6_row_to_result(p) for p in cache[designation]]
    if status_callback:
        status_callback("Resolving name for Orb6...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []
    return _orb6_cone_search(cache, ra_deg, dec_deg, radius_arcmin)


def query_orb6(ra_deg, dec_deg, radius_arcmin, status_callback):
    if status_callback:
        status_callback("Loading Sixth Orbit Catalog...")
    cache = _load_orb6()
    return _orb6_cone_search(cache, ra_deg, dec_deg, radius_arcmin)


# ──────────────────────────────────────────────────────────────
# Gaia DR3 queries
# ──────────────────────────────────────────────────────────────

GAIA_TAP = "https://gea.esac.esa.int/tap-server/tap/sync"

# SIMBAD measurement sections shown in the detail panel — each entry: (key, label)
SIMBAD_MEAS_OPTS = [
    ('spt',  'Spectral Type'),
    ('plx',  'Parallax'),
    ('dist', 'Distance'),
    ('pm',   'Proper Motion'),
    ('rv',   'Radial Velocity'),
    ('rot',  'Rotation (v sin i)'),
    ('flux', 'Photometry'),
    ('fe_h', 'Stellar Parameters'),
]

# Optional parameter groups — each entry: (key, label, [gaia_source columns])
GAIA_PARAM_OPTS = [
    ('bp_mag',   'BP Magnitude',     ['phot_bp_mean_mag']),
    ('rp_mag',   'RP Magnitude',     ['phot_rp_mean_mag']),
    ('bp_rp',    'BP-RP Color',      ['bp_rp']),
    ('parallax', 'Parallax',         ['parallax', 'parallax_error']),
    ('pm',       'Proper Motion',    ['pmra', 'pmra_error', 'pmdec', 'pmdec_error']),
    ('rv',       'Radial Velocity',  ['radial_velocity', 'radial_velocity_error']),
    ('ruwe',     'RUWE',             ['ruwe']),
]

def _normalize_name(name):
    """Apply catalog-specific name normalizations before SIMBAD queries."""
    import re
    # WDS identifiers: SIMBAD requires "WDS J..." — auto-insert J if missing
    name = re.sub(r'^(WDS\s+)(\d)', lambda m: m.group(1) + 'J' + m.group(2), name, flags=re.IGNORECASE)
    return name


def _resolve_name_simbad(name):
    """Resolve object name to (ra_deg, dec_deg).
    Primary: SIMBAD ident lookup. Fallback for 'Gaia DR3 XXXXXX' names: direct Gaia position lookup.
    """
    name = _normalize_name(name)
    safe = name.replace("'", "''")

    def _run(adql):
        params = {'REQUEST': 'doQuery', 'LANG': 'ADQL', 'FORMAT': 'json', 'QUERY': adql}
        r = _simbad_post(data=params, timeout=30)
        r.raise_for_status()
        data = r.json().get('data', [])
        if data and data[0][0] is not None:
            return float(data[0][0]), float(data[0][1])
        return None, None

    try:
        ra, dec = _run(
            f"SELECT b.ra, b.dec FROM basic b JOIN ident i ON b.oid = i.oidref WHERE i.id = '{safe}'"
        )
        if ra is not None:
            return ra, dec
        # LIKE prefix fallback (catches e.g. WDS J20176+2622 stored as WDS J20176+2622AB)
        ra, dec = _run(
            f"SELECT b.ra, b.dec FROM basic b JOIN ident i ON b.oid = i.oidref WHERE i.id LIKE '{safe}%'"
        )
        if ra is not None:
            return ra, dec
        # Substring LIKE fallback — catches partial catalog IDs such as
        # "Gaia 2859908706820354176" matching stored "Gaia DR3 2859908706820354176"
        ra, dec = _run(
            f"SELECT b.ra, b.dec FROM basic b JOIN ident i ON b.oid = i.oidref WHERE i.id LIKE '%{safe}%'"
        )
        if ra is not None:
            return ra, dec
    except Exception:
        pass

    # Gaia DR4 position fallback — SIMBAD does not yet carry DR4 identifiers
    clean = name.strip()
    if clean.lower().startswith('gaia dr4 ') and clean[9:].strip().isdigit():
        try:
            params = {
                'REQUEST': 'doQuery', 'LANG': 'ADQL', 'FORMAT': 'csv', 'MAXREC': '1',
                'QUERY': ("SELECT ra, dec FROM gaiadr4.gaia_source "
                          f"WHERE source_id = {int(clean[9:].strip())}"),
            }
            r = _http_post(GAIA_TAP, data=params, timeout=30)
            r.raise_for_status()
            rows = _parse_gaia_csv(r.text)
            if rows and rows[0].get('ra') is not None:
                return float(rows[0]['ra']), float(rows[0]['dec'])
        except Exception:
            pass
        return None, None

    # Gaia DR3 position fallback — avoids SIMBAD dependency for Gaia source-id names
    source_id_int = None
    if clean.lower().startswith('gaia dr3 '):
        candidate = clean[9:].strip()
        if candidate.isdigit():
            source_id_int = int(candidate)
    elif (clean.lower().startswith('gaia ') and
          not clean.lower().startswith('gaia dr') and
          clean[5:].strip().isdigit()):
        # e.g. "Gaia 2859908706820354176" — omits "DR3" but is still a valid source_id name
        source_id_int = int(clean[5:].strip())
    elif clean.isdigit() and len(clean) >= 10:
        source_id_int = int(clean)
    if source_id_int is not None:
        try:
            params = {
                'REQUEST': 'doQuery', 'LANG': 'ADQL', 'FORMAT': 'csv',
                'MAXREC': '1',
                'QUERY': f"SELECT ra, dec FROM gaiadr3.gaia_source WHERE source_id = {source_id_int}",
            }
            r = _http_post(GAIA_TAP, data=params, timeout=30)
            r.raise_for_status()
            rows = _parse_gaia_csv(r.text)
            if rows and rows[0].get('ra') is not None:
                return float(rows[0]['ra']), float(rows[0]['dec'])
        except Exception:
            pass

    # WDS designation fallback — query VizieR for precise RAJ2000/DEJ2000 when SIMBAD
    # doesn't recognise the name (common for WDS-only objects).  Parsing RA/Dec from
    # the designation string itself is only accurate to ~1 arcmin, which is not reliable
    # for cone searches; the VizieR lookup returns the exact catalog position.
    desig = _parse_wds_designation(name)
    if desig is not None:
        try:
            safe_desig = desig.replace("'", "''")
            data = _vizier_post(
                f'SELECT t.RAJ2000, t.DEJ2000 FROM "B/wds/wds" AS t'
                f" WHERE t.WDS = '{safe_desig}'"
            )
            if data and data[0][0] is not None and data[0][1] is not None:
                wds_ra  = float(data[0][0])
                wds_dec = float(data[0][1])
                _log.debug(f'  ↳ coords from VizieR WDS lookup: ({wds_ra:.4f}, {wds_dec:.4f})')
                return wds_ra, wds_dec
        except Exception:
            pass

    return None, None


def query_gaia(ra_deg, dec_deg, radius_arcmin, status_callback, extra_cols=None):
    """Coordinate-based Gaia DR3 query — any stellar object in gaia_source."""
    if status_callback:
        status_callback("Querying Gaia DR3...")

    radius_deg = radius_arcmin / 60.0
    base_cols = ['source_id', 'ra', 'dec', 'phot_g_mean_mag']
    select = ', '.join(base_cols + (extra_cols or []))
    adql = f"""
SELECT {select}
FROM gaiadr3.gaia_source
WHERE ra  BETWEEN {ra_deg  - radius_deg} AND {ra_deg  + radius_deg}
  AND dec BETWEEN {dec_deg - radius_deg} AND {dec_deg + radius_deg}
""".strip()

    params = {
        'REQUEST': 'doQuery',
        'LANG': 'ADQL',
        'FORMAT': 'csv',
        'MAXREC': '2000',
        'QUERY': adql,
    }
    r = _http_post(GAIA_TAP, data=params, timeout=120)
    r.raise_for_status()
    data = _parse_gaia_csv(r.text)
    return _gaia_rows_to_results(data, ra_center=ra_deg, dec_center=dec_deg)


def _gaia_rows_to_results(rows, ra_center=None, dec_center=None):
    """Convert list of Gaia CSV dicts (keyed by column name) to result dicts for display."""
    def _f(v, fmt=None):
        # Exact catalog text (fmt kept only so call sites read as before).
        return _raw(v)

    results = []
    for row in rows:
        ra_f  = float(row['ra'])  if row.get('ra')  is not None else None
        dec_f = float(row['dec']) if row.get('dec') is not None else None
        dist  = arcsec_dist(ra_center, dec_center, ra_f, dec_f) if ra_center is not None else None
        gmag    = _f(row.get('phot_g_mean_mag'))
        bprp    = _f(row.get('bp_rp'))
        plx     = _f(row.get('parallax'))
        plx_err = _f(row.get('parallax_error'))
        pmra    = _f(row.get('pmra'))
        pmdec   = _f(row.get('pmdec'))
        rv      = _f(row.get('radial_velocity'))
        ruwe    = _f(row.get('ruwe'))

        gaia_parts = []
        if gmag:
            gaia_parts.append(f"G={gmag}")
        if bprp:
            gaia_parts.append(f"BP-RP={bprp}")
        if plx:
            gaia_parts.append(f"plx={plx}" + (f"±{plx_err}" if plx_err else '') + " mas")
        if pmra and pmdec:
            gaia_parts.append(f"PM=({pmra}, {pmdec}) mas/yr")
        if rv:
            gaia_parts.append(f"RV={rv} km/s")
        if ruwe:
            gaia_parts.append(f"RUWE={ruwe}")

        results.append({
            'source_id':   str(row.get('source_id') or ''),
            'RA_hms':      deg_to_hms(row.get('ra')) if ra_f is not None else '',
            'Dec_dms':     deg_to_dms(row.get('dec')) if dec_f is not None else '',
            'Summary':     '   '.join(gaia_parts),
            'GMag':        gmag,
            'BPMag':       _f(row.get('phot_bp_mean_mag')),
            'RPMag':       _f(row.get('phot_rp_mean_mag')),
            'BPRP':        bprp,
            'Parallax':    plx,
            'PlxErr':      plx_err,
            'PMRA':        pmra,
            'PMRAErr':     _f(row.get('pmra_error')),
            'PMDec':       pmdec,
            'PMDecErr':    _f(row.get('pmdec_error')),
            'RV':          rv,
            'RVErr':       _f(row.get('radial_velocity_error')),
            'RUWE':        ruwe,
            'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
            # ── Gaia DR4-only fields (absent / blank for DR3 rows) ──
            'Epoch':       _f(row.get('ref_epoch')),
            'Teff':        _f(row.get('teff')),
            'logg':        _f(row.get('logg')),
            'MH':          _f(row.get('mh')),
            'APOrigin':    row.get('ap_origin') or '',
            'DistGSP':     _f(row.get('distance_gspphot')),
            'AG':          _f(row.get('ag')),
            'EBPRP':       _f(row.get('ebpminrp')),
            'GRVS':        _f(row.get('grvs_mag')),
            'VBroad':      _f(row.get('vbroad')),
            'VBroadErr':   _f(row.get('vbroad_error')),
            'VarFlag':     row.get('phot_variable_flag') or '',
            'VarClass':    row.get('phot_variable_best_class') or '',
            'VarScore':    _f(row.get('phot_variable_score')),
            'UnrelAstro':  row.get('unreliable_astrometry') or '',
            'UnrelGPhot':  row.get('unreliable_g_photometry') or '',
        })
    return results


# ──────────────────────────────────────────────────────────────
# Gaia DR4 queries
# ──────────────────────────────────────────────────────────────

# Always fetched for DR4 (on top of the user's ⚙ Gaia parameter choices).
# All live directly on gaiadr4.gaia_source — no JOIN needed.
_GAIA4_ALWAYS = [
    'ref_epoch', 'teff', 'logg', 'mh', 'ap_origin', 'distance_gspphot',
    'ag', 'ebpminrp', 'grvs_mag', 'vbroad', 'vbroad_error',
    'phot_variable_flag', 'phot_variable_best_class', 'phot_variable_score',
    'unreliable_astrometry', 'unreliable_g_photometry',
]
_GAIA4_ENRICH_MAX = 200   # supplementary lookups cover the nearest N sources

# Gaia DR4 page used as the catalog reference in the detail panel
GAIA4_DR_URL = 'https://www.cosmos.esa.int/web/gaia/dr4'


def _gaia4_select(extra_cols):
    cols = ['source_id', 'ra', 'dec', 'phot_g_mean_mag'] + _GAIA4_ALWAYS
    for c in (extra_cols or []):
        if c not in cols:
            cols.append(c)
    return ', '.join(cols)


def _gaia4_post(adql, maxrec, timeout=120):
    params = {'REQUEST': 'doQuery', 'LANG': 'ADQL', 'FORMAT': 'csv',
              'MAXREC': str(maxrec), 'QUERY': adql}
    r = _http_post(GAIA_TAP, data=params, timeout=timeout)
    r.raise_for_status()
    return _parse_gaia_csv(r.text)


def _gaia4_cone_rows(ra_deg, dec_deg, radius_arcmin, extra_cols, maxrec):
    # DR4 note: the CONTAINS/CIRCLE cone uses the spatial index (~1 s); the
    # RA/Dec BETWEEN box used for DR3 is ~15x slower on gaiadr4.gaia_source.
    adql = (f"SELECT {_gaia4_select(extra_cols)} FROM gaiadr4.gaia_source "
            f"WHERE 1 = CONTAINS(POINT('ICRS', ra, dec), "
            f"CIRCLE('ICRS', {ra_deg}, {dec_deg}, {radius_arcmin / 60.0}))")
    return _gaia4_post(adql, maxrec)


def _gaia4_enrich(results, status_callback=None):
    """Add DR3 cross-ID, Gaia exoplanet-candidate, planetary-transit and
    two-body-orbit data to DR4 result rows (in place).  Each lookup is a
    single indexed source_id IN (...) query; a failure in one lookup is
    logged and leaves those fields blank rather than failing the tab."""
    ids = [r['source_id'] for r in results[:_GAIA4_ENRICH_MAX]
           if r.get('source_id', '').isdigit()]
    if not ids:
        return results
    if status_callback:
        status_callback("Gaia DR4: cross-matching DR3, exoplanet, transit, binary and double-star tables...")
    by_id = {r['source_id']: r for r in results}
    id_list = ', '.join(ids)

    def _lookup(table, cols, idcol='source_id'):
        try:
            return _gaia4_post(f"SELECT {cols} FROM gaiadr4.{table} "
                               f"WHERE {idcol} IN ({id_list})", maxrec=5000, timeout=60)
        except Exception as exc:
            _log.warning(f'  ↳ Gaia DR4 {table} lookup failed: {exc}')
            return []

    def _num(v):
        try: return float(v)
        except (TypeError, ValueError): return None

    def _fmt(v, f=None):
        # Exact catalog text, never rounded.
        return _raw(v)

    # Run the lookups in parallel (~2 s total instead of ~20 s).  The resolved-
    # pair tables are searched by both primary and secondary ID, since the
    # queried star may be either component.
    from concurrent.futures import ThreadPoolExecutor
    _rp_cols  = ('source_id, source_id_secondary, ra_diff, dec_diff, dec_primary, '
                 'separation, separation_au, solution_type, pmra_diff, pmdec_diff')
    _opt_cols = 'source_id, source_id_secondary, separation'
    _rpo_cols = ('source_id, source_id_secondary, period, semi_major_axis, eccentricity, '
                 'inclination, pos_ascending_node, arg_periastron, t_periastron, '
                 'mass_primary, mass_secondary')
    _specs = {
        'rp1':  ('nss_resolved_pair',   _rp_cols,  'source_id'),
        'rp2':  ('nss_resolved_pair',   _rp_cols,  'source_id_secondary'),
        'opt1': ('optical_pair',        _opt_cols, 'source_id'),
        'opt2': ('optical_pair',        _opt_cols, 'source_id_secondary'),
        'rpo1': ('resolved_pair_orbit', _rpo_cols, 'source_id'),
        'rpo2': ('resolved_pair_orbit', _rpo_cols, 'source_id_secondary'),
        'nbr':  ('dr3_neighbourhood',
                 'source_id, dr3_source_id, angular_distance, '
                 'magnitude_difference, probable_match'),
        'exo':  ('gaia_exoplanet_candidates',
                 'source_id, gaia_candidate_id, gaia_confirmed_id, '
                 'known_system, origin, solution_type, comments'),
        'tr':   ('vari_planetary_transit',
                 'source_id, transit_period, transit_depth, transit_duration, '
                 'transit_reference_time, num_in_transit'),
        'nss':  ('nss_two_body_orbit',
                 'source_id, solution_type, period, period_error, eccentricity, '
                 'eccentricity_error, semi_amplitude_primary, mass_ratio, significance'),
    }
    with ThreadPoolExecutor(max_workers=len(_specs)) as pool:
        futs = {k: pool.submit(_lookup, *spec) for k, spec in _specs.items()}
        got = {k: f.result() for k, f in futs.items()}

    # DR3 cross-ID — a DR4 source can have several DR3 neighbours; prefer the
    # probable match, then the smallest angular distance.
    best = {}
    for m in got['nbr']:
        sid = m.get('source_id')
        prob = str(m.get('probable_match', '')).lower() == 'true'
        key = (0 if prob else 1, _num(m.get('angular_distance')) or 1e9)
        if sid not in best or key < best[sid][0]:
            best[sid] = (key, m)
    for sid, (_, m) in best.items():
        r = by_id.get(sid)
        if r is not None:
            r['DR3ID']       = str(m.get('dr3_source_id') or '')
            r['DR3Sep_mas']  = _fmt(m.get('angular_distance'))
            r['DR3dG']       = _fmt(m.get('magnitude_difference'))
            r['DR3Probable'] = 'yes' if str(m.get('probable_match', '')).lower() == 'true' else 'no'

    for m in got['exo']:
        r = by_id.get(m.get('source_id'))
        if r is not None:
            r['ExoCandID']    = m.get('gaia_candidate_id') or ''
            r['ExoConfID']    = m.get('gaia_confirmed_id') or ''
            r['ExoKnown']     = m.get('known_system') or ''
            r['ExoOrigin']    = m.get('origin') or ''
            r['ExoSolution']  = m.get('solution_type') or ''
            r['ExoComments']  = m.get('comments') or ''

    for m in got['tr']:
        r = by_id.get(m.get('source_id'))
        if r is not None:
            r['TrPeriod']   = _fmt(m.get('transit_period'))
            r['TrDepth']    = _fmt(m.get('transit_depth'))
            r['TrDur']      = _fmt(m.get('transit_duration'))
            r['TrRefTime']  = _fmt(m.get('transit_reference_time'))
            r['TrNIn']      = str(m.get('num_in_transit') or '')

    for m in got['nss']:
        r = by_id.get(m.get('source_id'))
        if r is not None and not r.get('NSSType'):   # first solution per source
            r['NSSType']    = m.get('solution_type') or ''
            r['NSSPeriod']  = _fmt(m.get('period'))
            r['NSSPerErr']  = _fmt(m.get('period_error'))
            r['NSSEcc']     = _fmt(m.get('eccentricity'))
            r['NSSEccErr']  = _fmt(m.get('eccentricity_error'))
            r['NSSK1']      = _fmt(m.get('semi_amplitude_primary'))
            r['NSSq']       = _fmt(m.get('mass_ratio'))
            r['NSSSig']     = _fmt(m.get('significance'))

    _gaia4_apply_pairs(by_id, got, _num, _fmt)
    return results


def _decimal_year_now():
    from datetime import datetime, timezone
    now = datetime.now(timezone.utc)
    start = datetime(now.year, 1, 1, tzinfo=timezone.utc)
    end = datetime(now.year + 1, 1, 1, tzinfo=timezone.utc)
    return now.year + (now - start).total_seconds() / (end - start).total_seconds()


def _orbit_rho_theta(P_yr, a, incl, node, T_yr, e, argp, t_yr):
    """Predicted separation (same units as a) and position angle (deg, N
    through E) of a visual-binary orbit from its Campbell elements."""
    import math
    M = 2.0 * math.pi * (t_yr - T_yr) / P_yr
    E = M
    for _ in range(60):
        E -= (E - e * math.sin(E) - M) / (1.0 - e * math.cos(E))
    nu = 2.0 * math.atan2(math.sqrt(1.0 + e) * math.sin(E / 2.0),
                          math.sqrt(1.0 - e) * math.cos(E / 2.0))
    r = a * (1.0 - e * math.cos(E))
    u = nu + math.radians(argp)
    x = math.cos(u)
    y = math.sin(u) * math.cos(math.radians(incl))
    return r * math.hypot(x, y), (math.degrees(math.atan2(y, x)) + node) % 360.0


# DR4 reference epoch: resolved-pair offsets are measured at this epoch and
# resolved_pair_orbit periastron times are days relative to it.
_GAIA4_REF_EPOCH = 2017.5


# ── Visual-binary orbit maths (used by the orbit animation window) ──
# Verified against Orb6's published ephemerides (orb6ephem.txt): 3,944 of
# 3,959 orbits agree to the printed precision once θ is precessed to the
# equinox of date (see _theta_equinox_of_date).
_JD_B1900   = 2415020.31352
_TROPICAL_Y = 365.242198781


def _besselian_to_jd(b):
    return _JD_B1900 + (b - 1900.0) * _TROPICAL_Y


def _julian_year_to_jd(y):
    return 2451545.0 + (y - 2000.0) * 365.25


def _jd_to_julian_year(jd):
    return 2000.0 + (jd - 2451545.0) / 365.25


def _jd_now():
    from datetime import datetime, timezone
    return datetime.now(timezone.utc).timestamp() / 86400.0 + 2440587.5


def _jd_to_date_str(jd):
    from datetime import datetime, timedelta, timezone
    try:
        d = datetime(1970, 1, 1, tzinfo=timezone.utc) + timedelta(days=jd - 2440587.5)
        return d.strftime('%Y-%m-%d')
    except (OverflowError, ValueError):
        return ''


def _kepler_E(M, e):
    M = math.fmod(M, 2.0 * math.pi)
    if M < 0:
        M += 2.0 * math.pi
    E = M if e < 0.8 else math.pi
    for _ in range(100):
        d = (E - e * math.sin(E) - M) / (1.0 - e * math.cos(E))
        E -= d
        if abs(d) < 1e-12:
            break
    return E


def _orbit_state(o, jd):
    """Position of the secondary at Julian date jd for orbit o (keys P_d, a,
    e, i, node, argp, T_jd; a in arcsec).  Returns the sky offset (x_e east,
    y_n north, arcsec), ρ/θ (θ in the frame of the elements, N through E),
    the true in-plane position (px, py with periastron on +x), r and phase."""
    e = o['e']
    M = 2.0 * math.pi * (jd - o['T_jd']) / o['P_d']
    E = _kepler_E(M, e)
    nu = 2.0 * math.atan2(math.sqrt(1.0 + e) * math.sin(E / 2.0),
                          math.sqrt(1.0 - e) * math.cos(E / 2.0))
    r = o['a'] * (1.0 - e * math.cos(E))
    u = nu + math.radians(o['argp'])
    xx = r * math.cos(u)
    yy = r * math.sin(u) * math.cos(math.radians(o['i']))
    rho = math.hypot(xx, yy)
    theta = (math.degrees(math.atan2(yy, xx)) + o['node']) % 360.0
    th = math.radians(theta)
    return {'rho': rho, 'theta': theta,
            'x_e': rho * math.sin(th), 'y_n': rho * math.cos(th),
            'r': r, 'nu': nu, 'px': r * math.cos(nu), 'py': r * math.sin(nu),
            'phase': (M / (2.0 * math.pi)) % 1.0}


def _theta_equinox_of_date(theta, ra_deg, dec_deg, year):
    """Precess a position angle from the 2000 frame to the equinox of date
    (the convention of Orb6's ephemerides).  None within 0.5° of a pole."""
    if ra_deg is None or dec_deg is None or abs(dec_deg) > 89.5:
        return None
    return (theta + 0.00557 * math.sin(math.radians(ra_deg))
            / math.cos(math.radians(dec_deg)) * (year - 2000.0)) % 360.0


_ORB6_P_UNITS = {'y': _TROPICAL_Y, 'd': 1.0, 'c': _TROPICAL_Y * 100.0,
                 'h': 1.0 / 24.0, 'm': 1.0 / 1440.0}
_ORB6_A_UNITS = {'a': 1.0, 'm': 1e-3, 'M': 60.0, 'u': 1e-6}


def _orbit_from_orb6_row(row):
    """(orbit dict, None) for an Orb6 result row, or (None, reason) when the
    orbit cannot be drawn.  Unit codes follow Orb6's orb6format.txt; codes it
    does not document are refused rather than guessed."""
    def _f(k):
        m = re.match(r'\s*([-+]?\d+(?:\.\d*)?)', str(row.get(k) or ''))
        return float(m.group(1)) if m else None
    vals = {k: _f(k) for k in ('P', 'a', 'i', 'Omega', 'T0', 'e_ecc', 'omega')}
    if any(v is None for v in vals.values()):
        return None, 'this orbit has incomplete elements'
    pu = str(row.get('P_unit') or '').strip()
    au = str(row.get('_a_unit') or '').strip()
    tu = str(row.get('_T_unit') or '').strip()
    if pu not in _ORB6_P_UNITS:
        return None, f'the period unit code "{pu}" is not documented by Orb6'
    if au not in _ORB6_A_UNITS:
        return None, f'the semi-major-axis unit code "{au}" is not documented by Orb6'
    T = vals['T0']
    if tu == 'y':
        T_jd = _besselian_to_jd(T)
    elif tu == 'd':
        T_jd = T + 2400000.0
    elif tu == 'm':
        T_jd = T + 2400000.5
    elif tu == 'c':
        T_jd = _besselian_to_jd(T * 100.0)
    else:
        return None, f'the periastron-time unit code "{tu}" is not documented by Orb6'
    P_d, a, e = vals['P'] * _ORB6_P_UNITS[pu], vals['a'] * _ORB6_A_UNITS[au], vals['e_ecc']
    if P_d <= 0 or a <= 0 or not (0 <= e < 1):
        return None, 'the elements are outside the range an orbit can be drawn for'
    return {'P_d': P_d, 'a': a, 'e': e, 'i': vals['i'], 'node': vals['Omega'],
            'argp': vals['omega'], 'T_jd': T_jd}, None


def _gaia4_apply_pairs(by_id, got, _num, _fmt):
    """Fill resolved-pair (ρ/θ), optical-pair and resolved-pair-orbit fields.
    ρ/θ follow the double-star convention: the secondary relative to the
    primary, θ measured from north through east.  Gaia's ra_diff is a plain
    RA difference, so it is multiplied by cos(Dec) here (checked against
    gaia_source positions and Orb6 orbits)."""
    import math
    comp_ids = set()

    # ── Physically bound resolved pairs ──
    pairs = {}   # sid -> list of pair dicts
    seen = set()
    for m in got.get('rp1', []) + got.get('rp2', []):
        p, s = m.get('source_id'), m.get('source_id_secondary')
        if (p, s) in seen:
            continue
        seen.add((p, s))
        dra, ddec, dec0 = _num(m.get('ra_diff')), _num(m.get('dec_diff')), _num(m.get('dec_primary'))
        rho = theta = None
        if None not in (dra, ddec, dec0):
            x = dra * math.cos(math.radians(dec0)) * 3600.0
            y = ddec * 3600.0
            rho, theta = math.hypot(x, y), math.degrees(math.atan2(x, y)) % 360.0
        for sid, role, comp in ((p, 'primary', s), (s, 'secondary', p)):
            if sid in by_id:
                pairs.setdefault(sid, []).append({
                    'role': role, 'comp': comp or '', 'rho': rho, 'theta': theta,
                    'sep_au': _num(m.get('separation_au')),
                    'type': m.get('solution_type') or '',
                    'dpmra': _num(m.get('pmra_diff')), 'dpmdec': _num(m.get('pmdec_diff')),
                    # Catalog text, shown exactly as Gaia gives it:
                    'sep_mas_txt': _fmt(m.get('separation')),
                    'sep_au_txt': _fmt(m.get('separation_au')),
                    'dpmra_txt': _fmt(m.get('pmra_diff')), 'dpmdec_txt': _fmt(m.get('pmdec_diff')),
                    'dra_txt': _fmt(m.get('ra_diff')), 'ddec_txt': _fmt(m.get('dec_diff')),
                })
                if comp:
                    comp_ids.add(comp)

    # ── Chance-alignment (optical) pairs ──
    optical = {}
    seen = set()
    for m in got.get('opt1', []) + got.get('opt2', []):
        p, s = m.get('source_id'), m.get('source_id_secondary')
        if (p, s) in seen:
            continue
        seen.add((p, s))
        sep = _num(m.get('separation'))
        for sid, comp in ((p, s), (s, p)):
            if sid in by_id:
                # (sort key, companion, catalog separation text in mas)
                optical.setdefault(sid, []).append((sep, comp or '', _fmt(m.get('separation'))))

    # ── Relative orbits ──
    orbits = {}
    seen = set()
    t_now = _decimal_year_now()
    for m in got.get('rpo1', []) + got.get('rpo2', []):
        p, s = m.get('source_id'), m.get('source_id_secondary')
        if (p, s) in seen:
            continue
        seen.add((p, s))
        P = _num(m.get('period'))
        a = _num(m.get('semi_major_axis'))
        el = [_num(m.get(k)) for k in ('inclination', 'pos_ascending_node', 'eccentricity',
                                       'arg_periastron', 't_periastron')]
        o = {'P_d': P, 'P_yr': P / 365.25 if P else None, 'a': a / 1000.0 if a is not None else None,
             'e': el[2], 'i': el[0], 'node': el[1], 'argp': el[3],
             'T_yr': _GAIA4_REF_EPOCH + el[4] / 365.25 if el[4] is not None else None,
             'm1': _num(m.get('mass_primary')), 'm2': _num(m.get('mass_secondary')),
             'rho': None, 'theta': None, 'epoch': t_now, 'comp_p': p, 'comp_s': s,
             'txt': {k: _fmt(m.get(k)) for k in (
                 'period', 'semi_major_axis', 'eccentricity', 'inclination',
                 'pos_ascending_node', 'arg_periastron', 't_periastron',
                 'mass_primary', 'mass_secondary')}}
        if None not in (o['P_yr'], o['a'], o['e'], o['i'], o['node'], o['argp'], o['T_yr']):
            try:
                o['rho'], o['theta'] = _orbit_rho_theta(o['P_yr'], o['a'], o['i'], o['node'],
                                                        o['T_yr'], o['e'], o['argp'], t_now)
            except Exception:
                pass
        for sid in (p, s):
            if sid in by_id and sid not in orbits:
                orbits[sid] = o

    # ── Companion G magnitudes (from the results already in hand, else one lookup) ──
    comp_g = {c: by_id[c].get('GMag', '') for c in comp_ids if c in by_id}
    missing = [c for c in comp_ids if c not in comp_g and c.isdigit()]
    if missing:
        try:
            for m in _gaia4_post(f"SELECT source_id, phot_g_mean_mag FROM gaiadr4.gaia_source "
                                 f"WHERE source_id IN ({', '.join(missing)})",
                                 maxrec=5000, timeout=60):
                comp_g[m.get('source_id')] = _fmt(m.get('phot_g_mean_mag'))
        except Exception as exc:
            _log.warning(f'  ↳ Gaia DR4 companion magnitude lookup failed: {exc}')

    def _f(v, f):
        return format(v, f) if v is not None else ''

    for sid, lst in pairs.items():
        lst.sort(key=lambda d: d['rho'] if d['rho'] is not None else 1e9)
        for d in lst:
            d['compG'] = comp_g.get(d['comp'], '')
        r, d = by_id[sid], lst[0]
        r['_pairs']   = lst
        r['RPCount']  = str(len(lst))
        r['RPCompID'] = d['comp']
        r['RPRole']   = d['role']
        r['RPRho']    = d['sep_mas_txt']           # Gaia's separation (mas), exact
        r['RPTheta']  = _f(d['theta'], '.1f')      # computed by SOQyT from Gaia's offsets
        r['RPSepAU']  = d['sep_au_txt']
        r['RPType']   = d['type']
        r['RPdPMRA']  = d['dpmra_txt']
        r['RPdPMDec'] = d['dpmdec_txt']
        r['RPCompG']  = d['compG']

    for sid, lst in optical.items():
        lst.sort(key=lambda t: t[0] if t[0] is not None else 1e9)
        r = by_id[sid]
        r['_optical'] = lst
        r['OptCount'] = str(len(lst))
        r['OptCompID'] = lst[0][1]
        r['OptSep']   = lst[0][2]                  # Gaia's separation (mas), exact

    for sid, o in orbits.items():
        r = by_id[sid]
        if None not in (o['P_d'], o['a'], o['e'], o['i'], o['node'], o['argp'], o['T_yr']) \
                and o['P_d'] > 0 and o['a'] > 0 and 0 <= o['e'] < 1:
            r['_orbit_raw'] = {'P_d': o['P_d'], 'a': o['a'], 'e': o['e'], 'i': o['i'],
                               'node': o['node'], 'argp': o['argp'],
                               'T_jd': _julian_year_to_jd(o['T_yr']),
                               'comp_p': o['comp_p'], 'comp_s': o['comp_s']}
        r['RPOComp']   = o['comp_s'] if sid == o['comp_p'] else o['comp_p']
        # Elements exactly as Gaia gives them, in Gaia's units.
        t = o['txt']
        r['RPOPeriod'] = t['period']                # days
        r['RPOa']      = t['semi_major_axis']       # mas
        r['RPOe']      = t['eccentricity']
        r['RPOi']      = t['inclination']           # deg
        r['RPONode']   = t['pos_ascending_node']    # deg
        r['RPOArgP']   = t['arg_periastron']        # deg
        r['RPOTperi']  = t['t_periastron']          # days from 2017.5
        r['RPOM1']     = t['mass_primary']
        r['RPOM2']     = t['mass_secondary']
        r['RPORho']    = _f(o['rho'], '.3f')
        r['RPOTheta']  = _f(o['theta'], '.1f')
        r['RPOEpoch']  = _f(o['epoch'], '.2f')


def _gaia4_finish(rows, ra_center=None, dec_center=None, status_callback=None):
    results = _gaia_rows_to_results(rows, ra_center=ra_center, dec_center=dec_center)
    if ra_center is not None:
        results = _sort_by_dist(results)
    return _gaia4_enrich(results, status_callback)


def query_gaia4(ra_deg, dec_deg, radius_arcmin, status_callback, extra_cols=None):
    """Coordinate-based Gaia DR4 query."""
    if status_callback:
        status_callback("Querying Gaia DR4...")
    rows = _gaia4_cone_rows(ra_deg, dec_deg, radius_arcmin, extra_cols, maxrec=2000)
    return _gaia4_finish(rows, ra_deg, dec_deg, status_callback)


def query_gaia4_by_name(name, radius_arcmin, status_callback, extra_cols=None):
    """Name-based Gaia DR4 query.

    'Gaia DR4 N'          → direct DR4 source_id lookup
    'Gaia DR3 N'          → DR4 source(s) matched to that DR3 ID (dr3_neighbourhood)
    bare digits (≥10)     → try as a DR4 source_id, then as a DR3 source_id
    anything else         → resolve via SIMBAD, then cone search
    """
    if status_callback:
        status_callback("Querying Gaia DR4...")
    clean = name.strip()
    low = clean.lower()
    dr4_id = dr3_id = None
    if low.startswith('gaia dr4 ') and clean[9:].strip().isdigit():
        dr4_id = int(clean[9:].strip())
    elif low.startswith('gaia dr3 ') and clean[9:].strip().isdigit():
        dr3_id = int(clean[9:].strip())
    elif clean.isdigit() and len(clean) >= 10:
        dr4_id = dr3_id = int(clean)

    if dr4_id is not None:
        rows = _gaia4_post(f"SELECT {_gaia4_select(extra_cols)} FROM gaiadr4.gaia_source "
                           f"WHERE source_id = {dr4_id}", maxrec=10, timeout=60)
        if rows:
            return _gaia4_finish(rows, status_callback=status_callback)
    if dr3_id is not None:
        # dr3_neighbourhood is not indexed on dr3_source_id: searching it by
        # DR3 ID alone runs past a minute.  Instead: the star's DR3 position
        # (indexed) → a small DR4 cone around it (moved on by its proper
        # motion from DR3's 2016.0 to DR4's epoch) → the neighbourhood rows of
        # those DR4 sources (indexed on source_id), kept where they name this
        # DR3 ID.  Each step takes a few seconds.
        if status_callback:
            status_callback("Gaia DR4: finding the DR3 star's position...")
        d3 = _gaia4_post(f"SELECT ra, dec, pmra, pmdec FROM gaiadr3.gaia_source "
                         f"WHERE source_id = {dr3_id}", maxrec=1, timeout=60)
        if not d3:
            return []
        try:
            ra3, dec3 = float(d3[0]['ra']), float(d3[0]['dec'])
        except (KeyError, TypeError, ValueError):
            return []
        def _pm(k):
            try: return float(d3[0].get(k))
            except (TypeError, ValueError): return 0.0
        dt = _GAIA4_REF_EPOCH - 2016.0
        cosd = max(math.cos(math.radians(dec3)), 1e-6)
        ra4  = ra3 + _pm('pmra') * dt / 3.6e6 / cosd
        dec4 = dec3 + _pm('pmdec') * dt / 3.6e6
        pm_tot = math.hypot(_pm('pmra'), _pm('pmdec'))      # mas/yr
        r_arcsec = 3.0 + pm_tot * dt / 1000.0                # slack for PM errors
        if status_callback:
            status_callback("Querying Gaia DR4...")
        cone = _gaia4_cone_rows(ra4, dec4, r_arcsec / 60.0, extra_cols, maxrec=200)
        ids = [r['source_id'] for r in cone if str(r.get('source_id', '')).isdigit()]
        if not ids:
            return []
        nbr = _gaia4_post(f"SELECT source_id FROM gaiadr4.dr3_neighbourhood "
                          f"WHERE source_id IN ({', '.join(ids)}) "
                          f"AND dr3_source_id = {dr3_id}", maxrec=50, timeout=60)
        keep = {str(n.get('source_id')) for n in nbr}
        rows = [r for r in cone if str(r.get('source_id')) in keep]
        if not rows:
            return []
        res = _gaia4_finish(rows, status_callback=status_callback)
        # Closest DR4 counterpart of the DR3 star first.
        def _sep(r):
            try: return float(r.get('DR3Sep_mas'))
            except (TypeError, ValueError): return 1e12
        return sorted(res, key=_sep)

    if status_callback:
        status_callback("Resolving name via SIMBAD for Gaia DR4...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []
    rows = _gaia4_cone_rows(ra_deg, dec_deg, radius_arcmin, extra_cols, maxrec=200)
    return _gaia4_finish(rows, ra_deg, dec_deg, status_callback)


def query_gaia_by_name(name, radius_arcmin, status_callback, extra_cols=None):
    """Name-based Gaia DR3 query.
    If name looks like a Gaia source_id (all digits or 'Gaia DR3 XXXXX'), do a direct
    source_id lookup.  Otherwise resolve via SIMBAD and do a cone search.
    """
    if status_callback:
        status_callback("Querying Gaia DR3...")

    extra = extra_cols or []

    # Detect raw source_id or "Gaia DR3 XXXXX" prefix
    clean = name.strip()
    source_id_int = None
    if clean.lower().startswith('gaia dr3 '):
        candidate = clean[9:].strip()
        if candidate.isdigit():
            source_id_int = int(candidate)
    elif clean.isdigit() and len(clean) >= 10:
        source_id_int = int(clean)

    if source_id_int is not None:
        base_cols = ['gs.source_id', 'gs.ra', 'gs.dec', 'gs.phot_g_mean_mag']
        extra_prefixed = [f'gs.{c}' for c in extra]
        select = ', '.join(base_cols + extra_prefixed)
        adql = f"""
SELECT {select}
FROM gaiadr3.gaia_source AS gs
WHERE gs.source_id = {source_id_int}
""".strip()
        params = {
            'REQUEST': 'doQuery', 'LANG': 'ADQL', 'FORMAT': 'csv',
            'MAXREC': '10', 'QUERY': adql,
        }
        r = _http_post(GAIA_TAP, data=params, timeout=60)
        r.raise_for_status()
        data = _parse_gaia_csv(r.text)
        return _gaia_rows_to_results(data)

    # Resolve via SIMBAD, then box filter against gaia_source.
    if status_callback:
        status_callback("Resolving name via SIMBAD for Gaia...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []

    radius_deg = radius_arcmin / 60.0
    base_cols = ['source_id', 'ra', 'dec', 'phot_g_mean_mag']
    select = ', '.join(base_cols + extra)
    adql = f"""
SELECT {select}
FROM gaiadr3.gaia_source
WHERE ra  BETWEEN {ra_deg  - radius_deg} AND {ra_deg  + radius_deg}
  AND dec BETWEEN {dec_deg - radius_deg} AND {dec_deg + radius_deg}
""".strip()
    params = {
        'REQUEST': 'doQuery', 'LANG': 'ADQL', 'FORMAT': 'csv',
        'MAXREC': '200', 'QUERY': adql,
    }
    r = _http_post(GAIA_TAP, data=params, timeout=60)
    r.raise_for_status()
    data = _parse_gaia_csv(r.text)
    return _gaia_rows_to_results(data, ra_center=ra_deg, dec_center=dec_deg)


# ──────────────────────────────────────────────────────────────
# NASA Exoplanet Archive queries
# ──────────────────────────────────────────────────────────────

NEA_TAP    = "https://exoplanetarchive.ipac.caltech.edu/TAP/sync"
EXOFOP_URL = "https://exofop.ipac.caltech.edu/tess/download_toi.php"

_NEA_SELECT_BASE = """
pl_name, hostname, discoverymethod, disc_year, disc_facility,
pl_orbper, pl_orbsmax, pl_orbeccen, pl_orbincl, pl_tranmid, pl_imppar,
pl_rade, pl_bmasse, pl_eqt, pl_trandep, pl_trandur, pl_dens,
st_teff, st_logg, st_met, st_rad, st_mass, st_lum, st_age,
sy_snum, sy_pnum, sy_dist, sy_vmag, sy_kmag, sy_gaiamag,
disc_refname,
pl_orbper_reflink, pl_tranmid_reflink, pl_orbsmax_reflink,
pl_orbincl_reflink, pl_orbeccen_reflink, pl_imppar_reflink,
pl_rade_reflink, pl_bmasse_reflink, pl_eqt_reflink,
pl_trandep_reflink, pl_trandur_reflink, pl_dens_reflink,
st_teff_reflink, st_logg_reflink, st_met_reflink,
st_rad_reflink, st_mass_reflink, st_lum_reflink, st_age_reflink,
sy_dist_reflink, sy_vmag_reflink,
ra, dec
""".strip()

# Maps reflink column → human-readable parameter label (in display order)
_NEA_REF_LABELS = [
    ('disc_refname',       'Discovery'),
    ('pl_orbper_reflink',  'Period'),
    ('pl_tranmid_reflink', 'Transit epoch'),
    ('pl_orbsmax_reflink', 'Semi-major axis'),
    ('pl_orbincl_reflink', 'Inclination'),
    ('pl_orbeccen_reflink','Eccentricity'),
    ('pl_imppar_reflink',  'Impact param'),
    ('pl_rade_reflink',    'Planet radius'),
    ('pl_bmasse_reflink',  'Planet mass'),
    ('pl_eqt_reflink',     'Teq'),
    ('pl_trandep_reflink', 'Transit depth'),
    ('pl_trandur_reflink', 'Transit duration'),
    ('pl_dens_reflink',    'Planet density'),
    ('st_teff_reflink',    'Teff'),
    ('st_logg_reflink',    'log g'),
    ('st_met_reflink',     '[Fe/H]'),
    ('st_rad_reflink',     'R*'),
    ('st_mass_reflink',    'M*'),
    ('st_lum_reflink',     'Luminosity'),
    ('st_age_reflink',     'Stellar age'),
    ('sy_dist_reflink',    'Distance'),
    ('sy_vmag_reflink',    'V mag'),
]


def _nea_reflink_text(s):
    """Extract author-year display text from an NEA reflink HTML anchor."""
    import re as _re
    if not s:
        return ''
    m = _re.search(r'>([^<]+)</a>', str(s))
    return m.group(1).strip() if m else str(s).strip()


def _nea_reflink_url(s):
    """Extract the ADS URL from an NEA reflink HTML anchor."""
    import re as _re
    if not s:
        return None
    m = _re.search(r'href=["\']?([^"\'\s>]+)', str(s))
    return m.group(1) if m else None

def _parse_nea_csv(text):
    """Parse NEA TAP CSV response. Returns list of dicts keyed by column name."""
    import csv, io
    lines = text.strip().splitlines()
    if not lines:
        _log.warning('NEA returned an empty response body — possible proxy or firewall interference')
        raise RuntimeError(
            "NEA returned an empty response — possible proxy or firewall interference.\n"
            "Check the log file (Help → View Log) for network details."
        )
    first = lines[0].strip()
    if first.startswith('<'):
        raise RuntimeError(f"NEA: {first[:300]}")
    reader = csv.DictReader(io.StringIO(text))
    return [{k.strip(): (v.strip() if v and v.strip() != '' else None)
             for k, v in row.items() if k is not None} for row in reader]


def _nea_fmt_row(raw):
    """Normalize a raw NEA CSV dict for display (values exactly as the archive gives them)."""
    def _fmt(v, decimals=3):
        if v is None:
            return ''
        return _raw(v)   # exact catalog text, never rounded

    return {
        'pl_name':        raw.get('pl_name') or '',
        'hostname':       raw.get('hostname') or '',
        'discoverymethod':raw.get('discoverymethod') or '',
        'disc_year':      raw.get('disc_year') or '',
        'disc_facility':  raw.get('disc_facility') or '',
        'pl_orbper':      _fmt(raw.get('pl_orbper'), 5),
        'pl_orbsmax':     _fmt(raw.get('pl_orbsmax'), 5),
        'pl_orbeccen':    _fmt(raw.get('pl_orbeccen'), 4),
        'pl_orbincl':     _fmt(raw.get('pl_orbincl'), 2),
        'pl_tranmid':     _fmt(raw.get('pl_tranmid'), 4),
        'pl_imppar':      _fmt(raw.get('pl_imppar'), 3),
        'pl_rade':        _fmt(raw.get('pl_rade'), 3),
        'pl_bmasse':      _fmt(raw.get('pl_bmasse'), 3),
        'pl_eqt':         _fmt(raw.get('pl_eqt'), 0),
        'pl_trandep':     _fmt(raw.get('pl_trandep'), 6),
        'pl_trandur':     _fmt(raw.get('pl_trandur'), 4),
        'pl_dens':        _fmt(raw.get('pl_dens'), 3),
        'st_teff':        _fmt(raw.get('st_teff'), 0),
        'st_logg':        _fmt(raw.get('st_logg'), 3),
        'st_met':         _fmt(raw.get('st_met'), 3),
        'st_rad':         _fmt(raw.get('st_rad'), 3),
        'st_mass':        _fmt(raw.get('st_mass'), 3),
        'st_lum':         _fmt(raw.get('st_lum'), 3),
        'st_age':         _fmt(raw.get('st_age'), 2),
        'sy_snum':        raw.get('sy_snum') or '',
        'sy_pnum':        raw.get('sy_pnum') or '',
        'sy_dist':        _fmt(raw.get('sy_dist'), 1),
        'sy_vmag':        _fmt(raw.get('sy_vmag'), 2),
        'sy_kmag':        _fmt(raw.get('sy_kmag'), 2),
        'sy_gaiamag':     _fmt(raw.get('sy_gaiamag'), 2),
        'ra':             raw.get('ra') or '',
        'dec':            raw.get('dec') or '',
        **{col: _nea_reflink_text(raw.get(col)) for col, _ in _NEA_REF_LABELS},
        '_reflink_urls':  {col: _nea_reflink_url(raw.get(col))
                           for col, _ in _NEA_REF_LABELS if raw.get(col)},
    }


def _nea_query(where_clause, status_callback, top=None):
    """Run a NEA TAP query and return list of formatted planet dicts."""
    top_str = f"TOP {top} " if top else ""
    adql = f"SELECT {top_str}{_NEA_SELECT_BASE} FROM pscomppars WHERE {where_clause}"
    params = {
        'REQUEST': 'doQuery',
        'LANG':    'ADQL',
        'FORMAT':  'csv',
        'QUERY':   adql,
    }
    r = _http_post(NEA_TAP, data=params, timeout=60)
    r.raise_for_status()
    raw_rows = _parse_nea_csv(r.text)
    return [_nea_fmt_row(row) for row in raw_rows]


def query_nea_by_name(name, status_callback):
    """Search NEA by hostname or planet name.
    NEA (Oracle) comparisons are case-sensitive, so we UPPER() both sides
    to handle inputs like 'Wasp-36' matching stored 'WASP-36'.
    """
    if status_callback:
        status_callback("Querying NASA Exoplanet Archive...")
    if '*' in name:
        pattern = name.replace('*', '%').replace("'", "''").upper()
        where = f"UPPER(hostname) LIKE '{pattern}' OR UPPER(pl_name) LIKE '{pattern}'"
        return _nea_query(where, status_callback, top=100)
    safe_upper = name.replace("'", "''").upper()
    where = f"UPPER(hostname) = '{safe_upper}' OR UPPER(pl_name) = '{safe_upper}'"
    results = _nea_query(where, status_callback)
    if not results:
        # Try partial match on hostname
        where2 = f"UPPER(hostname) LIKE '%{safe_upper}%'"
        results = _nea_query(where2, status_callback)
    return results


def query_nea(ra_deg, dec_deg, radius_arcmin, status_callback):
    """Search NEA by coordinate box."""
    if status_callback:
        status_callback("Querying NASA Exoplanet Archive...")
    r = radius_arcmin / 60.0
    where = (f"ra BETWEEN {ra_deg - r} AND {ra_deg + r} "
             f"AND dec BETWEEN {dec_deg - r} AND {dec_deg + r}")
    return _nea_query(where, status_callback)


# ──────────────────────────────────────────────────────────────
# New catalog query stubs (v1.4.0) — full implementations TBD
# ──────────────────────────────────────────────────────────────

# ── CatalogUnavailableError ───────────────────────────────────
# Raised by query functions whose data sources are confirmed unavailable.
# _query_worker catches this and shows the "⚠ Catalog N/A" banner rather
# than the misleading "✗ No results" banner.

class CatalogUnavailableError(Exception):
    pass


# ── ASAS-SN Variable Stars ────────────────────────────────────

def query_asassn(ra_deg, dec_deg, radius_arcmin, status_callback):
    """ASAS-SN Variable Stars — VizieR II/366/catv2021 (combined AVSD catalog, Sep 2024)."""
    if status_callback:
        status_callback("Querying ASAS-SN Variable Stars...")
    radius_deg = radius_arcmin / 60.0
    adql = (f'SELECT "ASASSN-V", RAJ2000, DEJ2000, Type, Per, Vmag, Amp'
            f' FROM "II/366/catv2021"'
            f' WHERE CONTAINS(POINT(\'ICRS\', RAJ2000, DEJ2000),'
            f' CIRCLE(\'ICRS\', {ra_deg}, {dec_deg}, {radius_deg})) = 1')
    data = _vizier_post(adql)
    results = []
    for r in data:
        def _f(v, d=4):
            try: return _raw(v) if v is not None else ''
            except: return ''
        try: ra_f = float(r[1])
        except: ra_f = None
        try: dec_f = float(r[2])
        except: dec_f = None
        dist = arcsec_dist(ra_deg, dec_deg, ra_f, dec_f) if ra_f is not None else None
        results.append({
            'Name':        str(r[0]).strip() if r[0] else '',
            'RA_hms':      deg_to_hms(ra_f),
            'Dec_dms':     deg_to_dms(dec_f),
            'VarType':     str(r[3]).strip() if len(r) > 3 and r[3] else '',
            'Period':      _f(r[4] if len(r) > 4 else None),
            'Vmag':        _f(r[5] if len(r) > 5 else None, 3),
            'Amplitude':   _f(r[6] if len(r) > 6 else None, 3),
            'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
        })
    return _sort_by_dist(results)


def query_asassn_by_name(name, radius_arcmin, status_callback):
    if status_callback:
        status_callback("Resolving name for ASAS-SN...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []
    return query_asassn(ra_deg, dec_deg, radius_arcmin, status_callback)


# ── Pan-STARRS DR1 ────────────────────────────────────────────

def query_panstarrs(ra_deg, dec_deg, radius_arcmin, status_callback):
    """Pan-STARRS DR1 cone search — VizieR II/349/ps1."""
    if status_callback:
        status_callback("Querying Pan-STARRS DR1...")
    radius_deg = radius_arcmin / 60.0
    adql = (f'SELECT objID, RAJ2000, DEJ2000, gmag, rmag, imag, zmag, ymag,'
            f' e_gmag, e_rmag, e_imag, e_zmag, e_ymag, Qual'
            f' FROM "II/349/ps1"'
            f' WHERE CONTAINS(POINT(\'ICRS\', RAJ2000, DEJ2000),'
            f' CIRCLE(\'ICRS\', {ra_deg}, {dec_deg}, {radius_deg})) = 1')
    data = _vizier_post(adql)
    results = []
    for r in data:
        def _mag(v):
            try: return _raw(v)
            except: return ''
        try: ra_f = float(r[1])
        except: ra_f = None
        try: dec_f = float(r[2])
        except: dec_f = None
        dist = arcsec_dist(ra_deg, dec_deg, ra_f, dec_f) if ra_f is not None else None
        results.append({
            'Name':        str(r[0]).strip() if r[0] else '',
            'RA_hms':      deg_to_hms(ra_f),
            'Dec_dms':     deg_to_dms(dec_f),
            'gmag':        _mag(r[3]  if len(r) > 3  else None),
            'rmag':        _mag(r[4]  if len(r) > 4  else None),
            'imag':        _mag(r[5]  if len(r) > 5  else None),
            'zmag':        _mag(r[6]  if len(r) > 6  else None),
            'ymag':        _mag(r[7]  if len(r) > 7  else None),
            'e_gmag':      _mag(r[8]  if len(r) > 8  else None),
            'e_rmag':      _mag(r[9]  if len(r) > 9  else None),
            'e_imag':      _mag(r[10] if len(r) > 10 else None),
            'e_zmag':      _mag(r[11] if len(r) > 11 else None),
            'e_ymag':      _mag(r[12] if len(r) > 12 else None),
            'Qual':        str(r[13]).strip() if len(r) > 13 and r[13] else '',
            'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
        })
    return _sort_by_dist(results)


def query_panstarrs_by_name(name, radius_arcmin, status_callback):
    if status_callback:
        status_callback("Resolving name for Pan-STARRS...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []
    return query_panstarrs(ra_deg, dec_deg, radius_arcmin, status_callback)


# ── SkyMapper DR1.1 ───────────────────────────────────────────

def query_skymapper(ra_deg, dec_deg, radius_arcmin, status_callback):
    """SkyMapper Southern Sky Survey DR1.1 (Wolf et al. 2018) — VizieR II/358/smss."""
    if status_callback:
        status_callback("Querying SkyMapper DR1.1...")
    radius_deg = radius_arcmin / 60.0
    adql = (f'SELECT ObjectId, RAICRS, DEICRS, gPSF, rPSF, iPSF, uPSF, zPSF,'
            f' e_gPSF, e_rPSF, e_iPSF, e_uPSF, e_zPSF'
            f' FROM "II/358/smss"'
            f' WHERE CONTAINS(POINT(\'ICRS\', RAICRS, DEICRS),'
            f' CIRCLE(\'ICRS\', {ra_deg}, {dec_deg}, {radius_deg})) = 1')
    data = _vizier_post(adql)
    results = []
    for r in data:
        def _mag(v):
            try: return _raw(v)
            except: return ''
        try: ra_f = float(r[1])
        except: ra_f = None
        try: dec_f = float(r[2])
        except: dec_f = None
        dist = arcsec_dist(ra_deg, dec_deg, ra_f, dec_f) if ra_f is not None else None
        results.append({
            'Name':        str(r[0]).strip() if r[0] else '',
            'RA_hms':      deg_to_hms(ra_f),
            'Dec_dms':     deg_to_dms(dec_f),
            'gmag':        _mag(r[3]  if len(r) > 3  else None),
            'rmag':        _mag(r[4]  if len(r) > 4  else None),
            'imag':        _mag(r[5]  if len(r) > 5  else None),
            'umag':        _mag(r[6]  if len(r) > 6  else None),
            'zmag':        _mag(r[7]  if len(r) > 7  else None),
            'e_gmag':      _mag(r[8]  if len(r) > 8  else None),
            'e_rmag':      _mag(r[9]  if len(r) > 9  else None),
            'e_imag':      _mag(r[10] if len(r) > 10 else None),
            'e_umag':      _mag(r[11] if len(r) > 11 else None),
            'e_zmag':      _mag(r[12] if len(r) > 12 else None),
            'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
        })
    return _sort_by_dist(results)


def query_skymapper_by_name(name, radius_arcmin, status_callback):
    if status_callback:
        status_callback("Resolving name for SkyMapper...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []
    return query_skymapper(ra_deg, dec_deg, radius_arcmin, status_callback)


# ── SDSS DR17 ─────────────────────────────────────────────────

SDSS_SQL_URL = "https://skyserver.sdss.org/dr17/SkyServerWS/SearchTools/SqlSearch"

def query_sdss(ra_deg, dec_deg, radius_arcmin, status_callback):
    """SDSS DR17 photometry — SDSS SkyServer SQL API (cone via fGetNearbyObjEq)."""
    if status_callback:
        status_callback("Querying SDSS DR17...")
    sql = (f"SELECT p.objID, p.ra, p.dec, p.u, p.g, p.r, p.i, p.z,"
           f" p.err_u, p.err_g, p.err_r, p.err_i, p.err_z, p.type"
           f" FROM dbo.fGetNearbyObjEq({ra_deg},{dec_deg},{radius_arcmin}) n"
           f" JOIN PhotoPrimary p ON n.ObjID = p.ObjID")
    r = _http_get(SDSS_SQL_URL, params={'cmd': sql, 'format': 'csv'}, timeout=60)
    r.raise_for_status()
    rows = _parse_nea_csv(r.text)
    results = []
    for row in rows:
        def _mag(v):
            try: return _raw(v)
            except: return ''
        try: ra_f  = float(row.get('ra')  or 0)
        except: ra_f = None
        try: dec_f = float(row.get('dec') or 0)
        except: dec_f = None
        dist = arcsec_dist(ra_deg, dec_deg, ra_f, dec_f) if ra_f is not None else None
        cl_raw = str(row.get('type') or '').strip()
        cl_label = {'6': 'Star', '3': 'Galaxy'}.get(cl_raw, cl_raw)
        results.append({
            'Name':        str(row.get('objID') or '').strip(),
            'RA_hms':      deg_to_hms(ra_f),
            'Dec_dms':     deg_to_dms(dec_f),
            'umag':        _mag(row.get('u')),
            'gmag':        _mag(row.get('g')),
            'rmag':        _mag(row.get('r')),
            'imag':        _mag(row.get('i')),
            'zmag':        _mag(row.get('z')),
            'e_umag':      _mag(row.get('err_u')),
            'e_gmag':      _mag(row.get('err_g')),
            'e_rmag':      _mag(row.get('err_r')),
            'e_imag':      _mag(row.get('err_i')),
            'e_zmag':      _mag(row.get('err_z')),
            'Class':       cl_label,
            'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
        })
    return _sort_by_dist(results)


def query_sdss_by_name(name, radius_arcmin, status_callback):
    if status_callback:
        status_callback("Resolving name for SDSS...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []
    return query_sdss(ra_deg, dec_deg, radius_arcmin, status_callback)


# ── GALEX AIS ─────────────────────────────────────────────────

def query_galex(ra_deg, dec_deg, radius_arcmin, status_callback):
    """GALEX All-Sky Imaging Survey — VizieR II/335/galex_ais."""
    if status_callback:
        status_callback("Querying GALEX AIS...")
    radius_deg = radius_arcmin / 60.0
    adql = (f'SELECT objid, RAJ2000, DEJ2000, NUVmag, FUVmag, e_NUVmag, e_FUVmag'
            f' FROM "II/335/galex_ais"'
            f' WHERE CONTAINS(POINT(\'ICRS\', RAJ2000, DEJ2000),'
            f' CIRCLE(\'ICRS\', {ra_deg}, {dec_deg}, {radius_deg})) = 1')
    data = _vizier_post(adql)
    results = []
    for r in data:
        def _mag(v):
            try: return _raw(v)
            except: return ''
        try: ra_f = float(r[1])
        except: ra_f = None
        try: dec_f = float(r[2])
        except: dec_f = None
        dist = arcsec_dist(ra_deg, dec_deg, ra_f, dec_f) if ra_f is not None else None
        results.append({
            'Name':        str(r[0]).strip() if r[0] else '',
            'RA_hms':      deg_to_hms(ra_f),
            'Dec_dms':     deg_to_dms(dec_f),
            'NUVmag':      _mag(r[3] if len(r) > 3 else None),
            'FUVmag':      _mag(r[4] if len(r) > 4 else None),
            'e_NUVmag':    _mag(r[5] if len(r) > 5 else None),
            'e_FUVmag':    _mag(r[6] if len(r) > 6 else None),
            'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
        })
    return _sort_by_dist(results)


def query_galex_by_name(name, radius_arcmin, status_callback):
    if status_callback:
        status_callback("Resolving name for GALEX...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []
    return query_galex(ra_deg, dec_deg, radius_arcmin, status_callback)


# ── ROSAT All-Sky Survey ──────────────────────────────────────

def query_rosat(ra_deg, dec_deg, radius_arcmin, status_callback):
    """ROSAT All-Sky Survey Bright Source Catalog — VizieR IX/10A."""
    if status_callback:
        status_callback("Querying ROSAT All-Sky Survey...")
    radius_deg = radius_arcmin / 60.0
    adql = (f'SELECT "1RXS", RAJ2000, DEJ2000, "Count", e_Count, HR1, HR2, PosErr, Exp'
            f' FROM "IX/10A/1rxs"'
            f' WHERE CONTAINS(POINT(\'ICRS\', RAJ2000, DEJ2000),'
            f' CIRCLE(\'ICRS\', {ra_deg}, {dec_deg}, {radius_deg})) = 1')
    data = _vizier_post(adql)
    results = []
    for r in data:
        def _f(v, d=3):
            try: return _raw(v) if v is not None else ''
            except: return ''
        try: ra_f = float(r[1])
        except: ra_f = None
        try: dec_f = float(r[2])
        except: dec_f = None
        dist = arcsec_dist(ra_deg, dec_deg, ra_f, dec_f) if ra_f is not None else None
        results.append({
            'Name':        str(r[0]).strip() if r[0] else '',
            'RA_hms':      deg_to_hms(ra_f),
            'Dec_dms':     deg_to_dms(dec_f),
            'Count':       _f(r[3] if len(r) > 3 else None, 4),
            'e_Count':     _f(r[4] if len(r) > 4 else None, 4),
            'HR1':         _f(r[5] if len(r) > 5 else None, 2),
            'HR2':         _f(r[6] if len(r) > 6 else None, 2),
            'PosErr':      _f(r[7] if len(r) > 7 else None, 1),
            'Exp':         _f(r[8] if len(r) > 8 else None, 0),
            'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
        })
    return _sort_by_dist(results)


def query_rosat_by_name(name, radius_arcmin, status_callback):
    if status_callback:
        status_callback("Resolving name for ROSAT...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []
    return query_rosat(ra_deg, dec_deg, radius_arcmin, status_callback)


# ── ZTF Data Release ──────────────────────────────────────────

IRSA_TAP = "https://irsa.ipac.caltech.edu/TAP/sync"

def query_ztf(ra_deg, dec_deg, radius_arcmin, status_callback):
    """ZTF DR mean photometry + variability stats — IRSA TAP."""
    if status_callback:
        status_callback("Querying ZTF Data Release...")
    radius_deg = radius_arcmin / 60.0
    # Table: ztf_objects_dr24 (no schema prefix for IRSA ADQL)
    # Columns confirmed from tap_schema: oid, ra, dec, fid (1=g,2=r,3=i),
    #   medianmag, ngoodobsrel
    adql = (f'SELECT oid, ra, dec, fid, medianmag, ngoodobsrel'
            f' FROM ztf_objects_dr24'
            f' WHERE CONTAINS(POINT(\'ICRS\', ra, dec),'
            f' CIRCLE(\'ICRS\', {ra_deg}, {dec_deg}, {radius_deg})) = 1')
    params = {'REQUEST': 'doQuery', 'LANG': 'ADQL', 'FORMAT': 'votable', 'QUERY': adql}
    r = _http_post(IRSA_TAP, data=params, timeout=60)
    raw = _parse_votable(r.text, service='IRSA/ZTF')
    # raw is a list of row-lists: [oid, ra, dec, fid, medianmag, ngoodobsrel]
    rows = [{'oid': str(d[0] or ''), 'ra': d[1], 'dec': d[2],
             'fid': str(d[3] or ''), 'medianmag': d[4],
             'ngoodobsrel': d[5]}
            for d in raw]

    # Pivot per-filter rows into one row per sky position
    by_pos = {}
    for row in rows:
        try: ra_f  = float(row.get('ra')  or 0)
        except: continue
        try: dec_f = float(row.get('dec') or 0)
        except: continue
        key = (round(ra_f, 4), round(dec_f, 4))
        if key not in by_pos:
            by_pos[key] = {'oid': row.get('oid', ''), 'ra': ra_f, 'dec': dec_f,
                           'gmag': '', 'rmag': '', 'imag': '',
                           'gnobs': '', 'rnobs': '', 'inobs': ''}
        def _f(v, d=3):
            try: return _raw(v) if v is not None else ''
            except: return ''
        fid = str(row.get('fid', '')).strip()
        mag  = _f(row.get('medianmag'))
        nobs = str(int(float(row['ngoodobsrel']))) if row.get('ngoodobsrel') else ''
        if fid == '1':
            by_pos[key].update({'gmag': mag, 'gnobs': nobs})
        elif fid == '2':
            by_pos[key].update({'rmag': mag, 'rnobs': nobs})
        elif fid == '3':
            by_pos[key].update({'imag': mag, 'inobs': nobs})

    results = []
    for d in by_pos.values():
        dist = arcsec_dist(ra_deg, dec_deg, d['ra'], d['dec']) if ra_deg is not None else None
        results.append({
            'Name':        str(d['oid']),
            'RA_hms':      deg_to_hms(d['ra']),
            'Dec_dms':     deg_to_dms(d['dec']),
            'gmag':        d['gmag'],
            'rmag':        d['rmag'],
            'imag':        d['imag'],
            'gnobs':       d['gnobs'],
            'rnobs':       d['rnobs'],
            'inobs':       d['inobs'],
            'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
        })
    return _sort_by_dist(results)


def query_ztf_by_name(name, radius_arcmin, status_callback):
    if status_callback:
        status_callback("Resolving name for ZTF...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []
    return query_ztf(ra_deg, dec_deg, radius_arcmin, status_callback)



# ── TESS TOI ─────────────────────────────────────────────────

def _fmt_tess_toi_rows(rows, ra_center, dec_center):
    """Format raw NEA toi CSV rows into display dicts."""
    results = []
    for row in rows:
        try:    ra_f  = float(row.get('ra') or '')
        except: ra_f  = None
        try:    dec_f = float(row.get('dec') or '')
        except: dec_f = None
        dist = arcsec_dist(ra_center, dec_center, ra_f, dec_f) \
               if (ra_f is not None and ra_center is not None) else None
        def _f(k, d=3):
            v = row.get(k)
            if not v: return ''
            try:    return _raw(v)
            except: return str(v)
        results.append({
            'Name':         row.get('toi') or '',
            'TIC':          row.get('tid') or '',
            'RA_hms':       deg_to_hms(ra_f),
            'Dec_dms':      deg_to_dms(dec_f),
            'Tmag':         _f('st_tmag', 2),
            'Period':       _f('pl_orbper', 5),
            'Depth_ppm':    _f('pl_trandep', 1),
            'Duration_hr':  _f('pl_trandurh', 2),
            'TransitEpoch': _f('pl_tranmid', 4),
            'Disp':         row.get('tfopwg_disp') or '',
            'Sectors':      row.get('sectors') or '',
            'Dist_arcsec':  f"{dist:.1f}" if dist is not None else '',
        })
    return _sort_by_dist(results) if ra_center is not None else results


def query_tess_toi(ra_deg, dec_deg, radius_arcmin, status_callback):
    """TESS Objects of Interest — NEA TAP, table toi."""
    if status_callback:
        status_callback("Querying TESS TOI (NASA Exoplanet Archive)...")
    r = radius_arcmin / 60.0
    adql = (f"SELECT toi, tid, toipfx, ra, dec, st_tmag,"
            f" pl_orbper, pl_trandep, pl_trandurh, pl_tranmid, tfopwg_disp, sectors"
            f" FROM toi"
            f" WHERE ra BETWEEN {ra_deg - r} AND {ra_deg + r}"
            f" AND dec BETWEEN {dec_deg - r} AND {dec_deg + r}")
    params = {'REQUEST': 'doQuery', 'LANG': 'ADQL', 'FORMAT': 'csv', 'QUERY': adql}
    resp = _http_post(NEA_TAP, data=params, timeout=60)
    resp.raise_for_status()
    return _fmt_tess_toi_rows(_parse_nea_csv(resp.text), ra_deg, dec_deg)


def query_tess_toi_by_name(name, status_callback):
    """TESS TOI — search NEA toi table by TOI number prefix or host name."""
    if status_callback:
        status_callback("Querying TESS TOI (NASA Exoplanet Archive)...")
    import re as _re
    # Match "TOI-660", "TOI 660", "TOI-660.01", "660", "660.01"
    m = _re.match(r'^(?:TOI[-\s]*)?(\d+(?:\.\d+)?)$', name.strip(), _re.IGNORECASE)
    if m:
        num = m.group(1)
        if '.' in num:
            # Specific candidate e.g. "660.01" — exact char match
            where = f"toi = '{num}'"
        else:
            # Host prefix e.g. "660" — all candidates for that host
            where = f"toipfx = '{int(num)}'"
    else:
        safe = name.replace("'", "''").upper()
        where = f"UPPER(toipfx) = '{safe}'"
    adql = (f"SELECT toi, tid, toipfx, ra, dec, st_tmag,"
            f" pl_orbper, pl_trandep, pl_trandurh, pl_tranmid, tfopwg_disp, sectors"
            f" FROM toi WHERE {where}")
    params = {'REQUEST': 'doQuery', 'LANG': 'ADQL', 'FORMAT': 'csv', 'QUERY': adql}
    resp = _http_post(NEA_TAP, data=params, timeout=60)
    resp.raise_for_status()
    return _fmt_tess_toi_rows(_parse_nea_csv(resp.text), None, None)


# ── Kepler / K2 KOI ──────────────────────────────────────────

def _fmt_koi_rows(rows, ra_center, dec_center, table):
    """Format KOI or K2 rows into display dicts."""
    results = []
    for row in rows:
        try:    ra_f  = float(row.get('ra') or '')
        except: ra_f  = None
        try:    dec_f = float(row.get('dec') or '')
        except: dec_f = None
        dist = arcsec_dist(ra_center, dec_center, ra_f, dec_f) \
               if (ra_f is not None and ra_center is not None) else None
        def _f(k, d=5):
            v = row.get(k)
            if not v: return ''
            try:    return _raw(v)
            except: return str(v)
        if table == 'koi':
            koi_n = row.get('kepoi_name') or ''
            kep_n = row.get('kepler_name') or ''
            name_val = f"{koi_n} ({kep_n})" if kep_n else koi_n
            disp         = row.get('koi_disposition') or ''
            period       = _f('koi_period')
            transit_epoch= _f('koi_time0bk', 4)
            depth_ppm    = _f('koi_depth', 1)
            planet_rad   = _f('koi_prad', 2)
        else:   # k2 — k2pandc columns
            k2_n  = row.get('k2_name') or ''
            epic_n = row.get('epic_candname') or ''
            name_val = f"{epic_n} ({k2_n})" if k2_n else epic_n
            disp         = row.get('disposition') or ''
            period       = _f('pl_orbper')
            transit_epoch= ''
            depth_ppm    = ''
            planet_rad   = _f('pl_rade', 2)
        results.append({
            'Name':         name_val,
            'RA_hms':       deg_to_hms(ra_f),
            'Dec_dms':      deg_to_dms(dec_f),
            'Period':       period,
            'TransitEpoch': transit_epoch,
            'Depth_ppm':    depth_ppm,
            'PlanetRad':    planet_rad,
            'Disp':         disp,
            'Dist_arcsec':  f"{dist:.1f}" if dist is not None else '',
        })
    return results


def query_kepler_koi(ra_deg, dec_deg, radius_arcmin, status_callback):
    """Kepler KOI + K2 candidates — NEA TAP tables CUMULATIVE and k2pandc."""
    if status_callback:
        status_callback("Querying Kepler/K2 (NASA Exoplanet Archive)...")
    r = radius_arcmin / 60.0
    results = []
    for table, sel, period_col, disp_col, table_key in [
        ('CUMULATIVE',
         'kepoi_name, kepler_name, ra, dec, koi_time0bk, koi_depth, koi_prad',
         'koi_period', 'koi_disposition', 'koi'),
        ('k2pandc',
         'epic_candname, k2_name, ra, dec, pl_rade',
         'pl_orbper', 'disposition', 'k2'),
    ]:
        adql = (f"SELECT {sel}, {period_col}, {disp_col} FROM {table}"
                f" WHERE ra BETWEEN {ra_deg - r} AND {ra_deg + r}"
                f" AND dec BETWEEN {dec_deg - r} AND {dec_deg + r}")
        params = {'REQUEST': 'doQuery', 'LANG': 'ADQL', 'FORMAT': 'csv', 'QUERY': adql}
        try:
            resp = _http_post(NEA_TAP, data=params, timeout=60)
            resp.raise_for_status()
            results += _fmt_koi_rows(_parse_nea_csv(resp.text), ra_deg, dec_deg, table_key)
        except Exception as e:
            _log.warning(f'query_kepler_koi: {table} sub-query failed: {e}')
    return _sort_by_dist(results)


def query_kepler_koi_by_name(name, status_callback):
    """Kepler/K2 — search by KOI/EPIC designation or planet name."""
    if status_callback:
        status_callback("Querying Kepler/K2 (NASA Exoplanet Archive)...")
    safe = name.replace("'", "''")
    results = []
    # Kepler KOI — CUMULATIVE table; kepoi_name like "K00001.01", kepler_name like "Kepler-1 b"
    adql = (f"SELECT kepoi_name, kepler_name, ra, dec,"
            f" koi_period, koi_disposition, koi_time0bk, koi_depth, koi_prad"
            f" FROM CUMULATIVE"
            f" WHERE kepoi_name LIKE '%{safe}%'"
            f" OR kepler_name LIKE '%{safe}%'")
    params = {'REQUEST': 'doQuery', 'LANG': 'ADQL', 'FORMAT': 'csv', 'QUERY': adql}
    try:
        resp = _http_post(NEA_TAP, data=params, timeout=60)
        resp.raise_for_status()
        results += _fmt_koi_rows(_parse_nea_csv(resp.text), None, None, 'koi')
    except Exception as e:
        _log.warning(f'query_kepler_koi_by_name: CUMULATIVE query failed: {e}')
    # K2 candidates — k2pandc table
    adql2 = (f"SELECT epic_candname, k2_name, ra, dec, pl_orbper, disposition, pl_rade"
             f" FROM k2pandc"
             f" WHERE epic_candname LIKE '%{safe}%'"
             f" OR k2_name LIKE '%{safe}%'")
    params2 = {'REQUEST': 'doQuery', 'LANG': 'ADQL', 'FORMAT': 'csv', 'QUERY': adql2}
    try:
        resp2 = _http_post(NEA_TAP, data=params2, timeout=60)
        resp2.raise_for_status()
        results += _fmt_koi_rows(_parse_nea_csv(resp2.text), None, None, 'k2')
    except Exception as e:
        _log.warning(f'query_kepler_koi_by_name: k2pandc query failed: {e}')
    return results


# ── TESS TIC ─────────────────────────────────────────────────

def query_tess_tic(ra_deg, dec_deg, radius_arcmin, status_callback):
    """TESS Input Catalog v8.2 — VizieR IV/39/tic82."""
    if status_callback:
        status_callback("Querying TESS TIC (VizieR)...")
    radius_deg = radius_arcmin / 60.0
    adql = (f'SELECT TIC, RAJ2000, DEJ2000, Tmag, e_Tmag, Teff, logg, Rad, Mass, Dist, Ncont'
            f' FROM "IV/39/tic82"'
            f' WHERE CONTAINS(POINT(\'ICRS\', RAJ2000, DEJ2000),'
            f' CIRCLE(\'ICRS\', {ra_deg}, {dec_deg}, {radius_deg})) = 1')
    raw = _vizier_post(adql)
    # raw: [[TIC, RAJ2000, DEJ2000, Tmag, e_Tmag, Teff, logg, Rad, Mass, Dist, Ncont], ...]
    results = []
    for d in raw:
        try:    ra_f  = float(d[1]) if d[1] is not None else None
        except: ra_f  = None
        try:    dec_f = float(d[2]) if d[2] is not None else None
        except: dec_f = None
        dist = arcsec_dist(ra_deg, dec_deg, ra_f, dec_f) if ra_f is not None else None
        def _f(v, decimals=2):
            if v is None: return ''
            try:    return _raw(v)
            except: return ''
        results.append({
            'Name':        str(d[0]) if d[0] is not None else '',
            'RA_hms':      deg_to_hms(ra_f),
            'Dec_dms':     deg_to_dms(dec_f),
            'Tmag':        _f(d[3], 3),
            'e_Tmag':      _f(d[4], 3),
            'Teff':        _f(d[5], 0),
            'logg':        _f(d[6], 3),
            'Radius':      _f(d[7], 3),
            'Mass':        _f(d[8], 3),
            'Dist_pc':     _f(d[9], 1),
            'Ncont':       str(int(d[10])) if d[10] is not None else '',
            'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
        })
    return _sort_by_dist(results)


def query_tess_tic_by_name(name, radius_arcmin, status_callback):
    """TESS TIC by name — resolve via SIMBAD then cone search."""
    if status_callback:
        status_callback("Resolving name for TESS TIC...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []
    return query_tess_tic(ra_deg, dec_deg, radius_arcmin, status_callback)


# ── ExoFOP-TESS ───────────────────────────────────────────────

def _exofop_fetch_all(status_callback):
    """Download the full ExoFOP TOI list CSV. Returns list of dicts."""
    if status_callback:
        status_callback("Downloading ExoFOP TOI list...")
    resp = _http_get(EXOFOP_URL, params={'sort': 'toi', 'output': 'csv'}, timeout=60)
    resp.raise_for_status()
    rows = _parse_nea_csv(resp.text)
    if rows:
        _log.debug(f'ExoFOP columns ({len(rows[0])}): {list(rows[0].keys())}')
    return rows


def _fmt_exofop_rows(rows, ra_center, dec_center):
    """Format ExoFOP CSV rows into display dicts.
    RA/Dec are stored as sexagesimal strings (HH:MM:SS.ss / ±DD:MM:SS.s) in the CSV.
    """
    results = []
    for row in rows:
        # ExoFOP column names have spaces; strip for safety
        row_s = {k.strip(): v for k, v in row.items() if k}
        # RA/Dec: stored as HH:MM:SS / ±DD:MM:SS — use parse_ra/parse_dec
        ra_f  = parse_ra(row_s.get('RA') or row_s.get('RA (deg)'))
        dec_f = parse_dec(row_s.get('Dec') or row_s.get('Dec (deg)'))
        dist = arcsec_dist(ra_center, dec_center, ra_f, dec_f) \
               if (ra_f is not None and ra_center is not None) else None
        def _f(*keys, d=3):
            for k in keys:
                v = row_s.get(k)
                if v:
                    try:    return _raw(v)
                    except: return str(v)
            return ''
        results.append({
            'Name':        row_s.get('TOI') or '',
            'TIC':         row_s.get('TIC ID') or '',
            'RA_hms':      deg_to_hms(ra_f),
            'Dec_dms':     deg_to_dms(dec_f),
            'Tmag':        _f('TESS Mag', d=2),
            'Period':      _f('Period (days)', d=5),
            'Depth_ppm':   _f('Transit Depth (ppm)', d=1),
            'Duration_hr': _f('Duration (hrs)', d=2),
            'Disp':        row_s.get('TFOPWG Disposition') or '',
            'PlanetRad':   _f('Planet Radius (R_Earth)', d=2),
            'Sectors':     row_s.get('Sectors') or '',
            'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
        })
    return _sort_by_dist(results) if ra_center is not None else results


def query_exofop(ra_deg, dec_deg, radius_arcmin, status_callback):
    """ExoFOP-TESS — download TOI list and filter by coordinate proximity."""
    all_rows = _exofop_fetch_all(status_callback)
    nearby = []
    for row in all_rows:
        row_s = {k.strip(): v for k, v in row.items() if k}
        # RA/Dec are stored as HH:MM:SS / ±DD:MM:SS in the ExoFOP CSV
        ra_f  = parse_ra(row_s.get('RA') or row_s.get('RA (deg)'))
        dec_f = parse_dec(row_s.get('Dec') or row_s.get('Dec (deg)'))
        if ra_f is None or dec_f is None:
            continue
        dist = arcsec_dist(ra_deg, dec_deg, ra_f, dec_f)
        if dist is not None and dist <= radius_arcmin * 60:
            nearby.append(row)
    return _fmt_exofop_rows(nearby, ra_deg, dec_deg)


def query_exofop_by_name(name, status_callback):
    """ExoFOP-TESS — download TOI list and filter by TOI prefix or TIC ID."""
    import re as _re
    all_rows = _exofop_fetch_all(status_callback)
    m = _re.match(r'^(?:TOI[-\s]*)?(\d+(?:\.\d+)?)$', name.strip(), _re.IGNORECASE)
    matched = []
    if m:
        num_str = m.group(1)
        for row in all_rows:
            row_s = {k.strip(): v for k, v in row.items() if k}
            toi_val = (row_s.get('TOI') or '').strip()
            if '.' in num_str:
                if toi_val == num_str:
                    matched.append(row)
            else:
                # match all sub-candidates e.g. "660.01", "660.02"
                try:
                    if int(float(toi_val)) == int(num_str):
                        matched.append(row)
                except (ValueError, TypeError):
                    pass
    else:
        # Try TIC ID match
        safe = name.strip().upper()
        for row in all_rows:
            row_s = {k.strip(): v for k, v in row.items() if k}
            if (row_s.get('TIC ID') or '').strip().upper() == safe:
                matched.append(row)
    return _fmt_exofop_rows(matched, None, None)


# ── LAMOST DR11 ───────────────────────────────────────────────

def query_lamost(ra_deg, dec_deg, radius_arcmin, status_callback):
    """LAMOST DR11 stellar parameters catalog — VizieR V/162/dr11sl.

    Covers A/F/G/K stars with Teff, log g, [Fe/H], RV, [α/Fe], v sin i.
    Columns with special characters ([Fe/H], e_[Fe/H]) must be double-quoted in ADQL.
    """
    if status_callback:
        status_callback("Querying LAMOST DR11...")
    radius_deg = radius_arcmin / 60.0
    adql = (
        f'SELECT ObsID, Target, RAJ2000, DEJ2000, subClass,'
        f' Teff, e_Teff, logg, e_logg, "[Fe/H]", "e_[Fe/H]",'
        f' RV, e_RV, alpha, e_alpha, vsini, snrg, GaiaDR3, "Gmag"'
        f' FROM "V/162/dr11sl"'
        f' WHERE CONTAINS(POINT(\'ICRS\', RAJ2000, DEJ2000),'
        f' CIRCLE(\'ICRS\', {ra_deg}, {dec_deg}, {radius_deg})) = 1'
    )
    data = _vizier_post(adql)
    results = []
    for r in data:
        def _f(v, d=3):
            try: return _raw(v) if v is not None else ''
            except: return ''
        try: ra_f  = float(r[2])
        except: ra_f  = None
        try: dec_f = float(r[3])
        except: dec_f = None
        dist = arcsec_dist(ra_deg, dec_deg, ra_f, dec_f) if ra_f is not None else None
        results.append({
            'Name':       str(r[0]).strip() if r[0] else '',   # ObsID
            'Target':     str(r[1]).strip() if r[1] else '',
            'RA_hms':     deg_to_hms(ra_f),
            'Dec_dms':    deg_to_dms(dec_f),
            'SubClass':   str(r[4]).strip() if r[4] else '',
            'Teff':       _f(r[5],  0),
            'e_Teff':     _f(r[6],  0),
            'logg':       _f(r[7],  3),
            'e_logg':     _f(r[8],  3),
            'FeH':        _f(r[9],  3),   # [Fe/H]
            'e_FeH':      _f(r[10], 3),
            'RV':         _f(r[11], 2),
            'e_RV':       _f(r[12], 2),
            'Alpha':      _f(r[13], 3),   # [α/Fe]
            'e_Alpha':    _f(r[14], 3),
            'vsini':      _f(r[15], 1),
            'snrg':       _f(r[16], 1),
            'GaiaDR3':    str(r[17]).strip() if r[17] else '',
            'Gmag':       _f(r[18], 3),
            'Dist_arcsec': f"{dist:.1f}" if dist is not None else '',
        })
    return _sort_by_dist(results)


def query_lamost_by_name(name, radius_arcmin, status_callback):
    if status_callback:
        status_callback("Resolving name for LAMOST...")
    ra_deg, dec_deg = _resolve_name_simbad(name)
    if ra_deg is None:
        return []
    return query_lamost(ra_deg, dec_deg, radius_arcmin, status_callback)


# ──────────────────────────────────────────────────────────────
# Main App
# ──────────────────────────────────────────────────────────────

BG    = "#1e1e2e"
PANEL = "#2a2a3e"
ACC   = "#7c9fd4"
FG    = "#cdd6f4"
ENT   = "#313244"
SEL   = "#45475a"

BANNER_WORK_BG = "#3a3210"
BANNER_WORK_FG = "#f9e2af"
BANNER_OK_BG   = "#1a3a1a"
BANNER_OK_FG   = "#a6e3a1"
BANNER_ERR_BG  = "#3a1f10"
BANNER_ERR_FG  = "#fab387"
BANNER_NS_BG   = PANEL
BANNER_NS_FG   = "#888aaa"

VERSION   = "1.4.0"
COPYRIGHT = "© Art Trail 2026"

import platform as _platform
_SYS      = _platform.system()
UI_FONT   = 'Segoe UI'   if _SYS == 'Windows' else 'Helvetica Neue' if _SYS == 'Darwin' else 'DejaVu Sans'
MONO_FONT = 'Consolas'   if _SYS == 'Windows' else 'Menlo'          if _SYS == 'Darwin' else 'DejaVu Sans Mono'

# ──────────────────────────────────────────────────────────────
# Binary-orbit animation window
# ──────────────────────────────────────────────────────────────

class OrbitAnimator(tk.Toplevel):
    """Pop-out animation of a visual-binary orbit: the apparent orbit on the
    sky (N up, E left, primary fixed) beside the true orbit seen face-on.

    orbit: dict P_d, a (arcsec), e, i, node, argp, T_jd
    info:  title, subtitle, warnings (list), elements (list of lines),
           ra_deg, dec_deg, last_obs (year or None), plx_mas (or None),
           gaia_point (dict rho, theta, note) or None,
           gaia_lookup (True to search Gaia DR4 for a measured point)"""

    FRAME_MS = 30
    C_ORBIT, C_PRIM, C_SEC = '#7c9fd4', '#f9e2af', '#fab387'
    C_TODAY, C_GAIA, C_DIM = '#a6e3a1', '#f5c2e7', '#6c7086'

    def __init__(self, master, orbit, info):
        super().__init__(master)
        self.o, self.info = orbit, info
        self.title(f"Orbit Animation — {info.get('title', '')}")
        self.configure(bg=BG)
        self.geometry('1180x760')
        self.minsize(900, 600)
        try:
            self.iconbitmap(_resource_path('SOQyT.ico'))
        except Exception:
            pass
        self.P_yr = orbit['P_d'] / 365.25
        self.jd_today = _jd_now()
        self.jd0 = self.jd_today - orbit['P_d'] / 2.0      # slider spans one period
        self.t = self.jd_today
        self.playing = False
        self._job = None
        self._slider_busy = False
        self.gaia_pt = info.get('gaia_point')
        self.plx = info.get('plx_mas')
        self._build_ui()
        self._fit_window()
        self._precompute()
        self.protocol('WM_DELETE_WINDOW', self._close)
        self.after(50, self._redraw_all)
        if info.get('gaia_lookup') and self.gaia_pt is None:
            self._gaia_status.config(text='Looking up the Gaia DR4 measurement…')
            self._gaia_result = None
            threading.Thread(target=self._gaia_lookup_worker, daemon=True).start()
            self.after(200, self._poll_gaia)

    # ── UI ────────────────────────────────────────────────────
    def _build_ui(self):
        hdr = tk.Frame(self, bg=PANEL)
        hdr.pack(fill='x')
        tk.Label(hdr, text=self.info.get('title', ''), bg=PANEL, fg=ACC,
                 font=(UI_FONT, 14, 'bold')).pack(anchor='w', padx=12, pady=(8, 0))
        tk.Label(hdr, text=self.info.get('subtitle', ''), bg=PANEL, fg=FG,
                 font=(UI_FONT, 10)).pack(anchor='w', padx=12, pady=(0, 6))
        for w in self.info.get('warnings', []):
            tk.Label(hdr, text='⚠ ' + w, bg=BANNER_ERR_BG, fg=BANNER_ERR_FG, anchor='w',
                     justify='left', wraplength=1100,
                     font=(UI_FONT, 10)).pack(fill='x', padx=12, pady=(0, 6))

        body = tk.Frame(self, bg=BG)
        body.pack(fill='both', expand=True, padx=8, pady=6)
        body.columnconfigure(0, weight=1)
        body.columnconfigure(1, weight=1)
        body.columnconfigure(2, weight=0)
        body.rowconfigure(1, weight=1)
        tk.Label(body, text='Sky view — as seen from Earth (N up, E left)', bg=BG, fg=FG,
                 font=(UI_FONT, 10, 'bold')).grid(row=0, column=0, sticky='w', padx=4)
        tk.Label(body, text='Face-on — the true orbit shape, seen from above its plane',
                 bg=BG, fg=FG, font=(UI_FONT, 10, 'bold')).grid(row=0, column=1, sticky='w', padx=4)
        self.sky = tk.Canvas(body, bg='#11111b', highlightthickness=1, highlightbackground=SEL)
        self.face = tk.Canvas(body, bg='#11111b', highlightthickness=1, highlightbackground=SEL)
        self.sky.grid(row=1, column=0, sticky='nsew', padx=4)
        self.face.grid(row=1, column=1, sticky='nsew', padx=4)
        self.sky.bind('<Configure>', lambda e: self._redraw_all())
        self.face.bind('<Configure>', lambda e: self._redraw_all())

        side = tk.Frame(body, bg=PANEL, width=300)
        side.grid(row=0, column=2, rowspan=2, sticky='ns', padx=(6, 0))
        tk.Label(side, text='NOW SHOWING', bg=PANEL, fg=ACC,
                 font=(UI_FONT, 10, 'bold')).pack(anchor='w', padx=10, pady=(10, 2))
        self._readout = tk.Label(side, text='', bg=PANEL, fg=FG, justify='left', anchor='w',
                                 font=(MONO_FONT, 10))
        self._readout.pack(anchor='w', padx=10)
        tk.Label(side, text='ORBITAL ELEMENTS', bg=PANEL, fg=ACC,
                 font=(UI_FONT, 10, 'bold')).pack(anchor='w', padx=10, pady=(12, 2))
        fields = self.info.get('edit_fields') or []
        if fields and self.info.get('build_orbit'):
            # Editable: each box starts with the catalog's own value and unit.
            grid = tk.Frame(side, bg=PANEL)
            grid.pack(anchor='w', padx=10)
            self._edit_vars = {}
            for r, (fk, lbl, unit, default) in enumerate(fields):
                tk.Label(grid, text=lbl, bg=PANEL, fg=FG, anchor='w',
                         font=(MONO_FONT, 10)).grid(row=r, column=0, sticky='w')
                var = tk.StringVar(value=default)
                ent = tk.Entry(grid, textvariable=var, width=13, bg=ENT, fg=FG,
                               insertbackground=FG, relief='flat', font=(MONO_FONT, 10))
                ent.grid(row=r, column=1, sticky='w', padx=4, pady=1)
                ent.bind('<Return>', lambda e: self._apply_edits())
                tk.Label(grid, text=unit, bg=PANEL, fg='#888aaa', anchor='w',
                         font=(UI_FONT, 8)).grid(row=r, column=2, sticky='w')
                self._edit_vars[fk] = (var, default, ent)
            for line in self.info.get('elements_extra', []):
                tk.Label(side, text=line, bg=PANEL, fg=FG, justify='left', anchor='w',
                         font=(MONO_FONT, 10)).pack(anchor='w', padx=10)
            brow = tk.Frame(side, bg=PANEL)
            brow.pack(anchor='w', padx=10, pady=(4, 0))
            sbkw = dict(bg=ENT, fg=FG, relief='flat', font=(UI_FONT, 9), activebackground=ACC,
                        activeforeground=BG, padx=8, pady=1, cursor='hand2')
            tk.Button(brow, text='Apply', command=self._apply_edits, **sbkw).pack(side='left')
            tk.Button(brow, text=f"Reset to {self.info.get('source_name', 'catalog')}",
                      command=self._reset_edits, **sbkw).pack(side='left', padx=(6, 0))
            self._edit_status = tk.Label(side, text='', bg=PANEL, fg='#888aaa', justify='left',
                                         wraplength=280, font=(UI_FONT, 9))
            self._edit_status.pack(anchor='w', padx=10, pady=(2, 0))
        else:
            tk.Label(side, text='\n'.join(self.info.get('elements', [])), bg=PANEL, fg=FG,
                     justify='left', anchor='w', font=(MONO_FONT, 10)).pack(anchor='w', padx=10)
        tk.Label(side, text='KEY', bg=PANEL, fg=ACC,
                 font=(UI_FONT, 10, 'bold')).pack(anchor='w', padx=10, pady=(12, 2))
        for colour, txt in ((self.C_PRIM, 'Primary (A)'), (self.C_SEC, 'Secondary (B)'),
                            (self.C_TODAY, 'Today'), (self.C_GAIA, 'Gaia DR4 measurement, 2017.5'),
                            (self.C_DIM, 'Line of nodes  ·  ◆ periastron')):
            row = tk.Frame(side, bg=PANEL)
            row.pack(anchor='w', padx=10)
            tk.Label(row, text='●', bg=PANEL, fg=colour, font=(UI_FONT, 11)).pack(side='left')
            tk.Label(row, text=txt, bg=PANEL, fg=FG, font=(UI_FONT, 9)).pack(side='left')
        self._gaia_status = tk.Label(side, text='', bg=PANEL, fg='#888aaa', justify='left',
                                     wraplength=280, font=(UI_FONT, 9))
        self._gaia_status.pack(anchor='w', padx=10, pady=(8, 10))

        ctl = tk.Frame(self, bg=PANEL)
        # Packed before the body so the controls never get squeezed off the
        # bottom of the window.
        ctl.pack(fill='x', side='bottom', before=body)
        bkw = dict(bg=ENT, fg=FG, relief='flat', font=(UI_FONT, 11), activebackground=ACC,
                   activeforeground=BG, padx=12, pady=3, cursor='hand2')
        self._play_btn = tk.Button(ctl, text='▶  Play', command=self._toggle_play, **bkw)
        self._play_btn.pack(side='left', padx=(12, 4), pady=8)
        tk.Button(ctl, text='◀ Step', command=lambda: self._step(-1), **bkw).pack(side='left', padx=2)
        tk.Button(ctl, text='Step ▶', command=lambda: self._step(1), **bkw).pack(side='left', padx=2)
        tk.Button(ctl, text='Today', command=self._goto_today, **bkw).pack(side='left', padx=(4, 12))
        tk.Label(ctl, text='Date', bg=PANEL, fg=FG, font=(UI_FONT, 10)).pack(side='left')
        y0 = _jd_to_julian_year(self.jd0)
        self._date_var = tk.DoubleVar(value=_jd_to_julian_year(self.t))
        self._slider = tk.Scale(ctl, from_=y0, to=y0 + self.P_yr, orient='horizontal',
                                resolution=max(self.P_yr / 2000.0, 1e-4), showvalue=False,
                                variable=self._date_var, command=self._on_slide,
                                bg=PANEL, fg=FG, troughcolor=ENT, highlightthickness=0,
                                length=360)
        self._slider.pack(side='left', fill='x', expand=True, padx=6)
        tk.Label(ctl, text='Seconds per orbit', bg=PANEL, fg=FG,
                 font=(UI_FONT, 10)).pack(side='left', padx=(12, 4))
        self._speed = tk.Scale(ctl, from_=3, to=120, orient='horizontal', resolution=1,
                               bg=PANEL, fg=FG, troughcolor=ENT, highlightthickness=0, length=160)
        self._speed.set(20)
        self._speed.pack(side='left', padx=(0, 12))

    def _fit_window(self):
        """Open large enough to show every control and the whole side panel
        (never smaller than 1180×760, never larger than the screen)."""
        # Size with the readout and Gaia note at their full height (they are
        # filled in after the window opens).
        ro, gs = self._readout.cget('text'), self._gaia_status.cget('text')
        self._readout.config(text='\n'.join(['X' * 24] * 10))
        self._gaia_status.config(text='\n'.join(['X'] * 5))
        self.update_idletasks()
        self._readout.config(text=ro)
        self._gaia_status.config(text=gs)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = max(1180, self.winfo_reqwidth() + 20)
        h = max(760, self.winfo_reqheight() + 20)
        w, h = min(w, sw - 40), min(h, sh - 80)
        x, y = max((sw - w) // 2, 0), max((sh - h) // 2 - 20, 0)
        self.geometry(f'{w}x{h}+{x}+{y}')

    # ── Geometry ──────────────────────────────────────────────
    def _precompute(self):
        o = self.o
        n = 720
        self.sky_pts, self.face_pts = [], []
        for k in range(n + 1):
            jd = o['T_jd'] + o['P_d'] * k / n
            s = _orbit_state(o, jd)
            self.sky_pts.append((s['x_e'], s['y_n']))
            self.face_pts.append((s['px'], s['py']))
        self.s_today = _orbit_state(o, self.jd_today)
        self.s_peri = _orbit_state(o, o['T_jd'])
        lo = self.info.get('last_obs')
        self.s_last = None
        if lo:
            try:
                self.s_last = (float(lo), _orbit_state(o, _besselian_to_jd(float(lo))))
            except (TypeError, ValueError):
                pass

    @staticmethod
    def _fit(pts, w, h, margin=46):
        xs = [p[0] for p in pts] + [0.0]
        ys = [p[1] for p in pts] + [0.0]
        xmin, xmax, ymin, ymax = min(xs), max(xs), min(ys), max(ys)
        span = max(xmax - xmin, ymax - ymin, 1e-9)
        s = min((w - 2 * margin) / max(xmax - xmin, span * 0.05),
                (h - 2 * margin) / max(ymax - ymin, span * 0.05))
        return s, (xmin + xmax) / 2.0, (ymin + ymax) / 2.0

    @staticmethod
    def _nice(x):
        """Largest 1/2/5×10^n not above x."""
        if x <= 0:
            return 0
        p = 10 ** math.floor(math.log10(x))
        for m in (5, 2, 1):
            if m * p <= x:
                return m * p
        return p

    def _fmt_ang(self, v):
        return f'{v * 1000:.0f} mas' if v < 0.1 else (f'{v:.2f}″' if v < 10 else f'{v:.0f}″')

    def _scale_bar(self, cv, s, w, h, extra=''):
        target = self._nice((w * 0.25) / s)
        if not target:
            return
        L = target * s
        x0, y0 = 18, h - 20
        cv.create_line(x0, y0, x0 + L, y0, fill=FG, width=2)
        cv.create_line(x0, y0 - 4, x0, y0 + 4, fill=FG)
        cv.create_line(x0 + L, y0 - 4, x0 + L, y0 + 4, fill=FG)
        label = self._fmt_ang(target)
        if self.plx and self.plx > 0:
            label += f'  ({target * 1000.0 / self.plx:.3g} AU)'
        cv.create_text(x0 + L / 2, y0 - 10, text=label + extra, fill=FG, font=(UI_FONT, 9))

    # ── Static drawing ────────────────────────────────────────
    def _redraw_all(self):
        if not self.winfo_exists():
            return
        self._draw_sky_static()
        self._draw_face_static()
        self._draw_dynamic()

    def _sky_xy(self, x_e, y_n):
        return self._sky_cx - (x_e - self._sky_mx) * self._sky_s, self._sky_cy - (y_n - self._sky_my) * self._sky_s

    def _draw_sky_static(self):
        cv = self.sky
        cv.delete('all')
        w, h = max(cv.winfo_width(), 50), max(cv.winfo_height(), 50)
        pts = list(self.sky_pts)
        if self.gaia_pt:
            th = math.radians(self.gaia_pt['theta'])
            pts.append((self.gaia_pt['rho'] * math.sin(th), self.gaia_pt['rho'] * math.cos(th)))
        s, mx, my = self._fit(pts, w, h)
        self._sky_s, self._sky_mx, self._sky_my = s, mx, my
        self._sky_cx, self._sky_cy = w / 2.0, h / 2.0
        # line of nodes through the primary
        L = 2.0 * max(w, h) / s
        nd = math.radians(self.o['node'])
        a = self._sky_xy(L * math.sin(nd), L * math.cos(nd))
        b = self._sky_xy(-L * math.sin(nd), -L * math.cos(nd))
        cv.create_line(*a, *b, fill=self.C_DIM, dash=(4, 4))
        cv.create_line(*[c for p in pts[:721] for c in self._sky_xy(*p)], fill=self.C_ORBIT, width=2,
                       smooth=False)
        # direction-of-motion arrow (at the point opposite periastron)
        j = 360
        p1, p2 = self._sky_xy(*self.sky_pts[j]), self._sky_xy(*self.sky_pts[j + 6])
        cv.create_line(*p1, *p2, fill=self.C_ORBIT, width=2, arrow='last', arrowshape=(10, 12, 4))
        # periastron
        px, py = self._sky_xy(self.s_peri['x_e'], self.s_peri['y_n'])
        cv.create_polygon(px, py - 6, px + 6, py, px, py + 6, px - 6, py, fill=self.C_DIM, outline='')
        # last observation used in the orbit
        if self.s_last:
            yr, st = self.s_last
            lx, ly = self._sky_xy(st['x_e'], st['y_n'])
            cv.create_oval(lx - 3, ly - 3, lx + 3, ly + 3, outline=FG)
            cv.create_text(lx + 8, ly, text=f'last obs {yr:.0f}', fill=FG, anchor='w', font=(UI_FONT, 8))
        # today
        tx, ty = self._sky_xy(self.s_today['x_e'], self.s_today['y_n'])
        cv.create_oval(tx - 7, ty - 7, tx + 7, ty + 7, outline=self.C_TODAY, width=2)
        cv.create_text(tx + 10, ty - 10, text='today', fill=self.C_TODAY, anchor='w', font=(UI_FONT, 9))
        # Gaia measured point
        if self.gaia_pt:
            th = math.radians(self.gaia_pt['theta'])
            gx, gy = self._sky_xy(self.gaia_pt['rho'] * math.sin(th), self.gaia_pt['rho'] * math.cos(th))
            cv.create_line(gx - 6, gy - 6, gx + 6, gy + 6, fill=self.C_GAIA, width=2)
            cv.create_line(gx - 6, gy + 6, gx + 6, gy - 6, fill=self.C_GAIA, width=2)
            cv.create_text(gx - 9, gy - 12, text='Gaia 2017.5', fill=self.C_GAIA, anchor='e',
                           font=(UI_FONT, 9))
        # primary
        ox, oy = self._sky_xy(0.0, 0.0)
        cv.create_oval(ox - 8, oy - 8, ox + 8, oy + 8, fill=self.C_PRIM, outline='')
        cv.create_text(ox, oy + 16, text='A', fill=self.C_PRIM, font=(UI_FONT, 9, 'bold'))
        # compass (N up, E left)
        cx, cy = w - 40, 40
        cv.create_line(cx, cy, cx, cy - 26, fill=FG, arrow='last')
        cv.create_text(cx, cy - 33, text='N', fill=FG, font=(UI_FONT, 9, 'bold'))
        cv.create_line(cx, cy, cx - 26, cy, fill=FG, arrow='last')
        cv.create_text(cx - 34, cy, text='E', fill=FG, font=(UI_FONT, 9, 'bold'))
        self._scale_bar(cv, s, w, h)

    def _face_xy(self, x, y):
        return self._face_cx + (x - self._face_mx) * self._face_s, self._face_cy - (y - self._face_my) * self._face_s

    def _draw_face_static(self):
        cv = self.face
        cv.delete('all')
        w, h = max(cv.winfo_width(), 50), max(cv.winfo_height(), 50)
        s, mx, my = self._fit(self.face_pts, w, h)
        self._face_s, self._face_mx, self._face_my = s, mx, my
        self._face_cx, self._face_cy = w / 2.0, h / 2.0
        # line of nodes: in the orbital plane the ascending node lies at ν = −ω
        L = 2.0 * max(w, h) / s
        ang = -math.radians(self.o['argp'])
        a = self._face_xy(L * math.cos(ang), L * math.sin(ang))
        b = self._face_xy(-L * math.cos(ang), -L * math.sin(ang))
        cv.create_line(*a, *b, fill=self.C_DIM, dash=(4, 4))
        cv.create_line(*[c for p in self.face_pts for c in self._face_xy(*p)],
                       fill=self.C_ORBIT, width=2)
        j = 360
        p1, p2 = self._face_xy(*self.face_pts[j]), self._face_xy(*self.face_pts[j + 6])
        cv.create_line(*p1, *p2, fill=self.C_ORBIT, width=2, arrow='last', arrowshape=(10, 12, 4))
        e, a_ = self.o['e'], self.o['a']
        px, py = self._face_xy(a_ * (1 - e), 0.0)
        cv.create_polygon(px, py - 6, px + 6, py, px, py + 6, px - 6, py, fill=self.C_DIM, outline='')
        cv.create_text(px, py + 16, text='periastron', fill=FG, font=(UI_FONT, 8))
        qx, qy = self._face_xy(-a_ * (1 + e), 0.0)
        cv.create_text(qx, qy + 16, text='apastron', fill=FG, font=(UI_FONT, 8))
        tx, ty = self._face_xy(self.s_today['px'], self.s_today['py'])
        cv.create_oval(tx - 7, ty - 7, tx + 7, ty + 7, outline=self.C_TODAY, width=2)
        ox, oy = self._face_xy(0.0, 0.0)
        cv.create_oval(ox - 8, oy - 8, ox + 8, oy + 8, fill=self.C_PRIM, outline='')
        cv.create_text(ox, oy - 18, text='A (at the focus)', fill=self.C_PRIM, font=(UI_FONT, 9, 'bold'))
        cv.create_text(10, 12, anchor='w', fill=self.C_DIM, font=(UI_FONT, 8),
                       text=f"Tilt to our line of sight: i = {self.o['i']:.1f}°")
        self._scale_bar(cv, s, w, h)

    # ── Animated part ─────────────────────────────────────────
    def _draw_dynamic(self):
        st = _orbit_state(self.o, self.t)
        for cv, xy, (x, y) in ((self.sky, self._sky_xy, (st['x_e'], st['y_n'])),
                               (self.face, self._face_xy, (st['px'], st['py']))):
            cv.delete('dyn')
            ox, oy = xy(0.0, 0.0)
            sx, sy = xy(x, y)
            cv.create_line(ox, oy, sx, sy, fill=self.C_DIM, tags='dyn')
            cv.create_oval(sx - 6, sy - 6, sx + 6, sy + 6, fill=self.C_SEC, outline='', tags='dyn')
            cv.create_text(sx, sy - 14, text='B', fill=self.C_SEC, font=(UI_FONT, 9, 'bold'), tags='dyn')
        yr = _jd_to_julian_year(self.t)
        th_eq = _theta_equinox_of_date(st['theta'], self.info.get('ra_deg'), self.info.get('dec_deg'), yr)
        next_peri = self.o['T_jd'] + math.ceil((self.t - self.o['T_jd']) / self.o['P_d']) * self.o['P_d']
        lines = [f"Date        {yr:.2f}",
                 f"            {_jd_to_date_str(self.t)}",
                 f"ρ           {self._fmt_ang(st['rho'])}",
                 f"θ (J2000)   {st['theta']:.1f}°"]
        if th_eq is not None:
            lines.append(f"θ (of date) {th_eq:.1f}°")
        true_sep = self._fmt_ang(st['r'])
        if self.plx and self.plx > 0:
            true_sep += f"  ({st['r'] * 1000.0 / self.plx:.3g} AU)"
        lines += [f"True sep    {true_sep}",
                  f"Phase       {st['phase']:.3f}",
                  f"Next peri.  {_jd_to_julian_year(next_peri):.2f}"]
        self._readout.config(text='\n'.join(lines))
        self._slider_busy = True
        self._date_var.set(yr)
        self._slider_busy = False

    # ── Controls ──────────────────────────────────────────────
    def _tick(self):
        self._job = None
        if not self.playing or not self.winfo_exists():
            return
        self.t += self.o['P_d'] * (self.FRAME_MS / 1000.0) / max(float(self._speed.get()), 1.0)
        if self.t > self.jd0 + self.o['P_d']:
            self.t = self.jd0
        self._draw_dynamic()
        self._job = self.after(self.FRAME_MS, self._tick)

    def _toggle_play(self):
        self.playing = not self.playing
        self._play_btn.config(text='⏸  Pause' if self.playing else '▶  Play')
        if self.playing and self._job is None:
            self._job = self.after(self.FRAME_MS, self._tick)

    def _step(self, sign):
        self.t += sign * self.o['P_d'] / 50.0
        if self.t > self.jd0 + self.o['P_d']:
            self.t -= self.o['P_d']
        elif self.t < self.jd0:
            self.t += self.o['P_d']
        self._draw_dynamic()

    def _goto_today(self):
        self.t = self.jd_today
        self._draw_dynamic()

    def _on_slide(self, val):
        if self._slider_busy:
            return
        try:
            yr = float(val)
        except ValueError:
            return
        # Tk may echo programmatic updates back through this callback; ignore
        # values within one slider step of the current date.
        if abs(yr - _jd_to_julian_year(self.t)) <= float(self._slider.cget('resolution')):
            return
        self.t = _julian_year_to_jd(yr)
        self._draw_dynamic()

    def _close(self):
        self.playing = False
        if self._job is not None:
            try:
                self.after_cancel(self._job)
            except Exception:
                pass
        self.destroy()

    # ── Editing the elements ──────────────────────────────────
    def _apply_edits(self):
        vals = {k: v[0].get().strip() for k, v in self._edit_vars.items()}
        labels = {fk: lbl for fk, lbl, _, _ in self.info.get('edit_fields', [])}
        for k, v in vals.items():
            try:
                float(v)
            except ValueError:
                self._edit_status.config(text=f"Not applied: {labels.get(k, k)} is not a number.",
                                         fg=BANNER_ERR_FG)
                return
        orbit, why = self.info['build_orbit'](vals)
        if orbit is None:
            self._edit_status.config(text=f"Not applied: {why}.", fg=BANNER_ERR_FG)
            return
        changed = [k for k, (var, default, _) in self._edit_vars.items()
                   if var.get().strip() != default]
        for k, (var, default, ent) in self._edit_vars.items():
            ent.config(bg=('#4a3f2a' if k in changed else ENT))
        src = self.info.get('source_name', 'catalog')
        if changed:
            self._edit_status.config(
                text=f"Showing your edited orbit, not the {src} orbit "
                     f"({len(changed)} element{'s' if len(changed) != 1 else ''} changed).",
                fg='#E8A33D')
        else:
            self._edit_status.config(text=f"Showing the {src} orbit.", fg='#888aaa')
        self._set_orbit(orbit)

    def _reset_edits(self):
        for var, default, ent in self._edit_vars.values():
            var.set(default)
        self._apply_edits()

    def _set_orbit(self, orbit):
        """Switch to a new set of elements, keeping the date shown."""
        self.o = orbit
        self.P_yr = orbit['P_d'] / 365.25
        self.jd0 = self.jd_today - orbit['P_d'] / 2.0
        if not (self.jd0 <= self.t <= self.jd0 + orbit['P_d']):
            self.t = self.jd_today
        y0 = _jd_to_julian_year(self.jd0)
        self._slider_busy = True
        self._slider.config(from_=y0, to=y0 + self.P_yr,
                            resolution=max(self.P_yr / 2000.0, 1e-4))
        self._slider_busy = False
        self._precompute()
        self._redraw_all()

    # ── Gaia DR4 measured point (for Orb6 orbits) ─────────────
    def _gaia_lookup_worker(self):
        msg, pt = '', None
        try:
            ra, dec = self.info.get('ra_deg'), self.info.get('dec_deg')
            rows = _gaia4_post(
                "SELECT p.source_id, p.source_id_secondary, p.ra_diff, p.dec_diff, p.dec_primary, "
                "g.parallax FROM gaiadr4.gaia_source g JOIN gaiadr4.nss_resolved_pair p "
                "ON p.source_id = g.source_id WHERE 1 = CONTAINS(POINT('ICRS', g.ra, g.dec), "
                f"CIRCLE('ICRS', {ra}, {dec}, {20.0 / 3600.0}))", maxrec=50, timeout=60)
            pred = _orbit_state(self.o, _julian_year_to_jd(_GAIA4_REF_EPOCH))
            best = None
            for m in rows:
                try:
                    dra, ddec, d0 = float(m['ra_diff']), float(m['dec_diff']), float(m['dec_primary'])
                except (TypeError, ValueError, KeyError):
                    continue
                x = dra * math.cos(math.radians(d0)) * 3600.0
                y = ddec * 3600.0
                for sgn in (1, -1):
                    dist = math.hypot(sgn * x - pred['x_e'], sgn * y - pred['y_n'])
                    if best is None or dist < best[0]:
                        best = (dist, sgn * x, sgn * y, sgn == -1, m)
            if best and best[0] <= max(0.3, 0.5 * pred['rho']):
                _, x, y, swapped, m = best
                pt = {'rho': math.hypot(x, y), 'theta': math.degrees(math.atan2(x, y)) % 360.0}
                msg = (f"Gaia DR4 2017.5: ρ {self._fmt_ang(pt['rho'])}, θ {pt['theta']:.1f}°  "
                       f"(orbit predicts {self._fmt_ang(pred['rho'])}, {pred['theta']:.1f}°). "
                       f"Gaia source {m.get('source_id')}.")
                if swapped:
                    msg += " Gaia's A/B labels are the reverse of Orb6's; shown here to match Orb6."
                try:
                    plx = float(m.get('parallax'))
                    if plx > 0 and not self.plx:
                        self.plx = plx
                        msg += f" Parallax {plx:.2f} mas (used for the AU scale)."
                except (TypeError, ValueError):
                    pass
            elif rows:
                msg = ('Gaia DR4 has resolved pairs near this position, but none matches '
                       'this orbit, so no Gaia point is shown.')
            else:
                msg = 'Gaia DR4 has no resolved pair at this position.'
        except Exception as exc:
            _log.warning(f'  ↳ Orbit animator Gaia lookup failed: {exc}')
            msg = 'The Gaia DR4 lookup failed (see the log).'
        # Hand the result to the GUI thread via an attribute that _poll_gaia
        # picks up (no Tk calls from this worker thread).
        self._gaia_result = (pt, msg)

    def _poll_gaia(self):
        try:
            if not self.winfo_exists():
                return
        except Exception:
            return
        res = getattr(self, '_gaia_result', None)
        if res is None:
            self.after(200, self._poll_gaia)
            return
        pt, msg = res
        self.gaia_pt = pt
        self._gaia_status.config(text=msg)
        self._redraw_all()


def _open_orbit_animator(master, key, row):
    """Build the orbit + info for an Orb6 or Gaia DR4 row and open the window."""
    if key == 'orb6':
        orbit, why = _orbit_from_orb6_row(row)
        if orbit is None:
            messagebox.showinfo('Orbit Animation', f"This orbit can't be animated: {why}.",
                                parent=master)
            return
        g = str(row.get('Grade') or '').strip()
        grade_txt = _ORB6_GRADES.get(g)
        warnings = []
        if g == '4':
            warnings.append('Grade 4 (preliminary) orbit: the elements may change substantially.')
        elif g == '5':
            warnings.append('Grade 5 (indeterminate) orbit: the motion shown may be far from the real one.')
        elif g == '9':
            warnings.append('Astrometric orbit: this traces the photocentre around the barycentre, '
                            'not the companion around the primary.')
        elif not grade_txt:
            warnings.append(f'Orb6 grade "{g}" is not defined in the Orb6 documentation.')
        last = str(row.get('LastObs') or '').strip()
        info = {
            'title': row.get('Name', ''),
            'subtitle': (f"Orb6 orbit — grade {g}" + (f" ({grade_txt})" if grade_txt else '')
                         + (f" — {row.get('Ref')}" if row.get('Ref') else '')
                         + (f" — last observation used: {last}" if last else '')),
            'warnings': warnings,
            'ra_deg': row.get('_ra_deg'), 'dec_deg': row.get('_dec_deg'),
            'last_obs': last if last.isdigit() else None,
            'gaia_lookup': row.get('_ra_deg') is not None,
        }
        mags = ' / '.join(m for m in (row.get('Mag1'), row.get('Mag2')) if m)
        # Editable elements, in Orb6's own units (its unit codes are kept).
        pu = str(row.get('P_unit') or '').strip()
        au = str(row.get('_a_unit') or '').strip()
        tu = str(row.get('_T_unit') or '').strip()
        p_unit = {'y': 'years', 'd': 'days', 'c': 'centuries', 'h': 'hours', 'm': 'minutes'}.get(pu, pu)
        a_unit = {'a': 'arcsec', 'm': 'mas', 'M': 'arcmin', 'u': 'µas'}.get(au, au)
        t_unit = {'y': 'Besselian year', 'd': 'JD − 2400000', 'm': 'MJD',
                  'c': 'Besselian year / 100'}.get(tu, tu)
        def _num_txt(k):
            m = re.match(r'\s*([-+]?\d+(?:\.\d*)?)', str(row.get(k) or ''))
            return m.group(1) if m else ''
        info['source_name'] = 'Orb6'
        info['edit_fields'] = [
            ('P', 'P', p_unit, _num_txt('P')),
            ('a', 'a', a_unit, _num_txt('a')),
            ('e_ecc', 'e', '', _num_txt('e_ecc')),
            ('i', 'i', 'deg', _num_txt('i')),
            ('Omega', 'Ω', 'deg', _num_txt('Omega')),
            ('omega', 'ω', 'deg', _num_txt('omega')),
            ('T0', 'T', t_unit, _num_txt('T0')),
        ]
        info['build_orbit'] = lambda vals, _row=row: _orbit_from_orb6_row({**_row, **vals})
    else:
        orbit = row.get('_orbit_raw')
        if not orbit:
            messagebox.showinfo('Orbit Animation', 'This star has no Gaia DR4 orbit.', parent=master)
            return
        gaia_pt = None
        comp = orbit['comp_s'] if row.get('source_id') == orbit['comp_p'] else orbit['comp_p']
        for d in row.get('_pairs') or []:
            if d.get('comp') == comp and d.get('rho') is not None:
                gaia_pt = {'rho': d['rho'], 'theta': d['theta']}
                break
        try:
            plx = float(row.get('Parallax'))
        except (TypeError, ValueError):
            plx = None
        info = {
            'title': f"Gaia DR4 {orbit['comp_p']} + {orbit['comp_s']}",
            'subtitle': 'Gaia DR4 relative orbit (resolved_pair_orbit)',
            'warnings': ['Gaia DR4 orbit from its mass–luminosity verification sample. For pairs '
                         'closer than about 0.3″, these orbits predicted separations 20–40% larger '
                         'than Gaia\'s own measured offsets in tests.'] if orbit['a'] < 0.3 else [],
            'ra_deg': parse_ra(row.get('RA_hms')), 'dec_deg': parse_dec(row.get('Dec_dms')),
            'last_obs': None, 'gaia_point': gaia_pt, 'plx_mas': plx if plx and plx > 0 else None,
            'gaia_lookup': False,
        }
        mags = ''
        # Editable elements, in Gaia's own units.
        info['source_name'] = 'Gaia'
        info['edit_fields'] = [
            ('P', 'P', 'days', row.get('RPOPeriod') or ''),
            ('a', 'a', 'mas', row.get('RPOa') or ''),
            ('e', 'e', '', row.get('RPOe') or ''),
            ('i', 'i', 'deg', row.get('RPOi') or ''),
            ('node', 'Ω', 'deg', row.get('RPONode') or ''),
            ('argp', 'ω', 'deg', row.get('RPOArgP') or ''),
            ('T', 'T', 'days from 2017.5', row.get('RPOTperi') or ''),
        ]
        def _build_gaia(vals, _o=orbit):
            try:
                P_d, a_mas, e = float(vals['P']), float(vals['a']), float(vals['e'])
                i, node, argp, T = (float(vals[k]) for k in ('i', 'node', 'argp', 'T'))
            except (TypeError, ValueError):
                return None, 'every element needs a number'
            if P_d <= 0 or a_mas <= 0 or not (0 <= e < 1):
                return None, 'the elements are outside the range an orbit can be drawn for'
            return {'P_d': P_d, 'a': a_mas / 1000.0, 'e': e, 'i': i, 'node': node, 'argp': argp,
                    'T_jd': _julian_year_to_jd(_GAIA4_REF_EPOCH + T / 365.25),
                    'comp_p': _o.get('comp_p'), 'comp_s': _o.get('comp_s')}, None
        info['build_orbit'] = _build_gaia
    P_yr = orbit['P_d'] / 365.25
    info['elements'] = [
        f"P      {P_yr:.4g} yr" + (f"  ({orbit['P_d']:.1f} d)" if P_yr < 3 else ''),
        f"a      {orbit['a']:.4g}″",
        f"e      {orbit['e']:.3f}",
        f"i      {orbit['i']:.1f}°",
        f"Ω      {orbit['node']:.1f}°",
        f"ω      {orbit['argp']:.1f}°",
        f"T      {_jd_to_julian_year(orbit['T_jd']):.3f}",
    ] + ([f"Mags   {mags}"] if mags else [])
    info['elements_extra'] = [f"Mags   {mags}"] if mags else []
    OrbitAnimator(master, orbit, info)


# Auto-run server cooldown: pause for _COOLDOWN_SECS every _COOLDOWN_EVERY targets
_COOLDOWN_EVERY = 150
_COOLDOWN_SECS  = 45

# ──────────────────────────────────────────────────────────────
# Update check
# ──────────────────────────────────────────────────────────────
_GH_API_LATEST = 'https://api.github.com/repos/ArtTrail/SOQyT/releases/latest'


def _version_is_newer(latest: str, current: str) -> bool:
    """Return True if latest is strictly greater than current (semantic versioning)."""
    def _parts(v):
        try:
            return tuple(int(x) for x in v.strip().split('.'))
        except (ValueError, AttributeError):
            return (0,)
    return _parts(latest) > _parts(current)


def _get_update_platform():
    """Return the platform token used in SOQyT asset filenames."""
    s = _platform.system()
    if s == 'Windows': return 'win64'
    if s == 'Darwin':
        # Separate Apple Silicon and Intel downloads (from v1.4.0).
        return 'macos_arm64' if _platform.machine() == 'arm64' else 'macos_x64'
    return 'linux'


def _check_for_update(ignore_skip=False):
    """Query GitHub releases API.
    Returns (version, asset_name, download_url) or None.
    Respects 'check_for_updates' and 'skip_version' config keys unless ignore_skip=True.
    """
    cfg = _load_config()
    if not cfg.get('check_for_updates', True):
        _log.info('Update check: disabled by user preference')
        return None
    try:
        r = requests.get(_GH_API_LATEST,
                         headers={'User-Agent': 'SOQyT-UpdateChecker'},
                         timeout=15)
        if r.status_code != 200:
            _log.warning(f'Update check: HTTP {r.status_code}')
            return None
        data = r.json()
        tag  = data.get('tag_name', '').lstrip('v')
        if not tag:
            return None
        _log.info(f'Update check: latest={tag!r} current={VERSION!r}')
        if not _version_is_newer(tag, VERSION):
            _log.info('Update check: already up to date')
            return None
        if not ignore_skip and cfg.get('skip_version') == tag:
            _log.info(f'Update check: v{tag} skipped by user preference')
            return None
        # Find the platform-appropriate release asset
        plat   = _get_update_platform()
        assets = data.get('assets', [])
        asset_name = download_url = ''
        for a in assets:
            name = a.get('name', '')
            url  = a.get('browser_download_url', '')
            if plat in name.lower():
                asset_name, download_url = name, url
                break
        _log.info(f'Update check: v{tag} available | asset={asset_name!r}')
        return tag, asset_name, download_url
    except Exception as exc:
        _log.warning(f'Update check failed: {exc}')
    return None


class StarQueryApp(tk.Tk):

    TABS = [
        ('simbad',        'SIMBAD',         SIMBAD_COLS),
        ('varstars',      'Variable Stars',  None),
        ('photometry',    'Photometry',      None),
        ('gaia',          'Gaia DR3',        GAIA_COLS),
        ('gaia4',         'Gaia DR4',        GAIA_COLS),
        ('spectroscopy',  'Spectroscopy',    None),
        ('exoplanets',    'Exoplanets',      None),
    ]

    VARSTARS_SUBTABS = [
        ('vsx',    'AAVSO VSX', VSX_COLS),
        ('asassn', 'ASAS-SN',   ASASSN_COLS),
    ]

    PHOTOMETRY_SUBTABS = [
        ('tmass',     '2MASS',      TMASS_COLS),
        ('wise',      'AllWISE',    WISE_COLS),
        ('apass',     'APASS',      APASS_COLS),
        ('tycho2',    'Tycho-2',    TYCHO2_COLS),
        ('panstarrs', 'Pan-STARRS', PANSTARRS_COLS),
        ('skymapper', 'SkyMapper DR1.1', SKYMAPPER_COLS),
        ('sdss',      'SDSS',       SDSS_COLS),
        ('galex',     'GALEX',      GALEX_COLS),
        ('rosat',     'ROSAT',      ROSAT_COLS),
        ('ztf',       'ZTF',        ZTF_COLS),
        ('wds',       'WDS',        WDS_COLS),
        ('orb6',      'Orb6',       ORB6_COLS),
    ]

    EXOPLANETS_SUBTABS = [
        ('nea',       'NEA',       NEA_OVERVIEW_COLS),
        ('tesstoi',   'TESS TOI',  TESSTOI_COLS),
        ('keplerkoi', 'Kepler/K2', KEPLERKOI_COLS),
        ('tesstlc',   'TESS TIC',  TESSTLC_COLS),
        ('exofop',    'ExoFOP',    EXOFOP_COLS),
    ]

    SPECTROSCOPY_SUBTABS = [
        ('lamost', 'LAMOST DR11', LAMOST_COLS),
    ]

    # Maps outer tab key → its subtab list
    SUBTAB_GROUPS = {
        'varstars':      VARSTARS_SUBTABS,
        'photometry':    PHOTOMETRY_SUBTABS,
        'spectroscopy':  SPECTROSCOPY_SUBTABS,
        'exoplanets':    EXOPLANETS_SUBTABS,
    }

    # Legacy alias so any remaining code that references VIZIER_SUBTABS still works
    VIZIER_SUBTABS = PHOTOMETRY_SUBTABS

    # Full field export definitions for each catalog tab (used by batch export)
    _BATCH_EXPORT_COLS = {
        'simbad': [
            ('Name','Name'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('OType','Object Type Code'), ('OType_label','Object Type'), ('VarType','Var Sub-type'),
            ('Period','Period (d)'), ('MaxMag','Max Mag'), ('MinMag','Min Mag'), ('MagBand','Band'),
            ('Dist_arcsec','Dist (")'), ('N_refs','N Refs'),
        ],
        'vsx': [
            ('Name','Name'), ('AUID','AUID'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('VarType','Var Type'), ('SpectralType','Spectral Type'), ('Period','Period (d)'),
            ('MaxMag','Max Mag'), ('MinMag','Min Mag'), ('MagBand','Band'),
            ('Epoch','Epoch (HJD)'), ('Constellation','Constellation'), ('Discoverer','Discoverer'),
            ('Dist_arcsec','Dist (")'),
        ],
        'tmass': [
            ('Name','2MASS ID'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('Jmag','J mag'), ('e_Jmag','e_J'), ('Hmag','H mag'), ('e_Hmag','e_H'),
            ('Kmag','K mag'), ('e_Kmag','e_K'),
            ('Qflg','Quality'), ('Rflg','Read Flags'), ('Cflg','Contamination'),
            ('Dist_arcsec','Dist (")'),
        ],
        'wise': [
            ('Name','AllWISE ID'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('W1mag','W1'), ('e_W1mag','e_W1'), ('W2mag','W2'), ('e_W2mag','e_W2'),
            ('W3mag','W3'), ('e_W3mag','e_W3'), ('W4mag','W4'), ('e_W4mag','e_W4'),
            ('J2m','2MASS J'), ('H2m','2MASS H'), ('K2m','2MASS K'),
            ('qph','Quality'), ('ccf','CC Flags'), ('ex','Ext Flag'), ('var','Var Flag'),
            ('pmRA','PM RA (mas/yr)'), ('pmDE','PM Dec (mas/yr)'), ('Dist_arcsec','Dist (")'),
        ],
        'apass': [
            ('Name','APASS ID'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('Vmag','V mag'), ('e_Vmag','e_V'), ('Bmag','B mag'), ('e_Bmag','e_B'),
            ('BV','B-V'), ('e_BV','e_(B-V)'), ('nobs','N Fields'), ('mobs','N Meas'),
            ('Dist_arcsec','Dist (")'),
        ],
        'tycho2': [
            ('Name','Tycho-2 ID'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('BTmag','BT mag'), ('e_BTmag','e_BT'), ('VTmag','VT mag'), ('e_VTmag','e_VT'),
            ('pmRA','PM RA (mas/yr)'), ('e_pmRA','e_PM RA'),
            ('pmDE','PM Dec (mas/yr)'), ('e_pmDE','e_PM Dec'),
            ('HIP','HIP'), ('prox',"Prox (0.1')"), ('Dist_arcsec','Dist (")'),
        ],
        'wds': [
            ('Name','WDS ID'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('WDS','WDS Desig'), ('Disc','Discoverer'), ('Comp','Components'),
            ('Obs1','First Obs'), ('Obs2','Last Obs'), ('Nobs','N Obs'),
            ('PA1','PA First (°)'), ('PA2','PA Last (°)'),
            ('Sep1','Sep First (")'), ('Sep2','Sep Last (")'),
            ('Mag1','Mag 1'), ('Mag2','Mag 2'), ('SpType','Spectral Type'),
            ('Dist_arcsec','Dist (")'),
        ],
        'orb6': [
            ('Name','Orb6 ID'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('WDS','WDS Desig'), ('Disc','Discoverer'), ('ADS','ADS'), ('HD','HD'), ('HIP','HIP'),
            ('Mag1','Mag 1'), ('Mag2','Mag 2'),
            ('P','Period'), ('P_unit','P Unit'), ('e_P','e_P'),
            ('T0','Epoch T0 (yr)'), ('e_T0','e_T0'),
            ('a','Semi-major axis (")'), ('e_a','e_a'),
            ('i','Inclination (°)'), ('e_i','e_i'),
            ('Omega','Omega (°)'), ('e_Omega','e_Omega'),
            ('e_ecc','Eccentricity'), ('e_e_ecc','e_Eccentricity'),
            ('omega','omega (°)'), ('e_omega','e_omega'),
            ('Equinox','Equinox'), ('LastObs','Last Obs'), ('Grade','Grade'), ('Ref','Reference'),
            ('Dist_arcsec','Dist (")'), ('PlotURL','Plot URL'),
        ],
        'gaia': [
            ('source_id','Source ID'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('GMag','G mag'), ('BPMag','BP mag'), ('RPMag','RP mag'), ('BPRP','BP-RP'),
            ('Parallax','Parallax (mas)'), ('PlxErr','e_Parallax'),
            ('PMRA','PM RA (mas/yr)'), ('PMRAErr','e_PM RA'),
            ('PMDec','PM Dec (mas/yr)'), ('PMDecErr','e_PM Dec'),
            ('RV','RV (km/s)'), ('RVErr','e_RV'), ('RUWE','RUWE'),
            ('Dist_arcsec','Dist (")'),
        ],
        'gaia4': [
            ('source_id','DR4 Source ID'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('Epoch','Ref Epoch'),
            ('GMag','G mag'), ('BPMag','BP mag'), ('RPMag','RP mag'), ('BPRP','BP-RP'),
            ('GRVS','G_RVS mag'),
            ('Parallax','Parallax (mas)'), ('PlxErr','e_Parallax'),
            ('PMRA','PM RA (mas/yr)'), ('PMRAErr','e_PM RA'),
            ('PMDec','PM Dec (mas/yr)'), ('PMDecErr','e_PM Dec'),
            ('RV','RV (km/s)'), ('RVErr','e_RV'), ('RUWE','RUWE'),
            ('VBroad','v_broad (km/s)'), ('VBroadErr','e_v_broad'),
            ('Teff','Teff (K)'), ('logg','log g'), ('MH','[M/H]'), ('APOrigin','Param Source'),
            ('DistGSP','Dist GSP-Phot (pc)'), ('AG','A_G (mag)'), ('EBPRP','E(BP-RP)'),
            ('VarFlag','Variability Flag'), ('VarClass','Variability Class'),
            ('VarScore','Variability Score'),
            ('UnrelAstro','Unreliable Astrometry'), ('UnrelGPhot','Unreliable G Phot'),
            ('DR3ID','DR3 Source ID'), ('DR3Sep_mas','DR3 Sep (mas)'),
            ('DR3dG','DR3 ΔG (mag)'), ('DR3Probable','DR3 Probable Match'),
            ('ExoCandID','Gaia Exoplanet Cand'), ('ExoConfID','Gaia Confirmed ID'),
            ('ExoKnown','Known System'), ('ExoOrigin','Cand Origin'),
            ('ExoSolution','Cand Solution'), ('ExoComments','Cand Comments'),
            ('TrPeriod','Transit Period (d)'), ('TrDepth','Transit Depth (mmag)'),
            ('TrDur','Transit Dur (d)'), ('TrRefTime','Transit Ref Time (d)'),
            ('TrNIn','N In-Transit'),
            ('NSSType','NSS Solution'), ('NSSPeriod','NSS Period (d)'),
            ('NSSPerErr','e_NSS Period'), ('NSSEcc','NSS Ecc'), ('NSSEccErr','e_NSS Ecc'),
            ('NSSK1','NSS K1 (km/s)'), ('NSSq','NSS Mass Ratio'), ('NSSSig','NSS Significance'),
            ('RPCompID','Pair Companion ID'), ('RPRole','This Star Is'),
            ('RPCompG','Companion G (mag)'),
            ('RPRho','Pair ρ (mas, 2017.5)'), ('RPTheta','Pair θ (°, 2017.5)'),
            ('RPSepAU','Pair Sep (AU)'), ('RPdPMRA','Rel PM RA (mas/yr)'),
            ('RPdPMDec','Rel PM Dec (mas/yr)'), ('RPType','Pair Model'), ('RPCount','N Pairs'),
            ('RPOComp','Orbit Companion ID'), ('RPOPeriod','Orbit P (d)'), ('RPOa','Orbit a (mas)'),
            ('RPOe','Orbit e'), ('RPOi','Orbit i (°)'), ('RPONode','Orbit Ω (°)'),
            ('RPOArgP','Orbit ω (°)'), ('RPOTperi','Orbit T (d from 2017.5)'),
            ('RPOM1','Mass A (M☉)'), ('RPOM2','Mass B (M☉)'),
            ('RPORho','Orbit ρ now (″)'), ('RPOTheta','Orbit θ now (°)'), ('RPOEpoch','Orbit Epoch'),
            ('OptCompID','Optical Neighbour ID'), ('OptSep','Optical Sep (mas)'), ('OptCount','N Optical'),
            ('Dist_arcsec','Dist (")'),
        ],
        'nea': [
            ('pl_name','Planet'), ('hostname','Host Star'), ('discoverymethod','Method'),
            ('disc_year','Year'), ('disc_facility','Facility'),
            ('pl_orbper','Orb Period (d)'), ('pl_orbsmax','Semi-major axis (AU)'),
            ('pl_orbeccen','Eccentricity'), ('pl_orbincl','Inclination (°)'),
            ('pl_imppar','Impact Param'), ('pl_rade','Radius (R⊕)'), ('pl_bmasse','Mass (M⊕)'),
            ('pl_eqt','Eq Temp (K)'), ('pl_trandep','Transit Depth (ppm)'),
            ('pl_trandur','Transit Dur (hr)'), ('pl_dens','Density (g/cm³)'),
            ('st_teff','Teff (K)'), ('st_logg','log g'), ('st_met','[Fe/H]'),
            ('st_rad','Stellar Rad (R☉)'), ('st_mass','Stellar Mass (M☉)'),
            ('st_lum','Luminosity (L☉)'), ('st_age','Age (Gyr)'),
            ('sy_dist','Distance (pc)'), ('sy_vmag','V mag'), ('sy_pnum','N Planets'),
        ],
        'lamost': [
            ('Name','Obs ID'), ('Target','Target Name'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('SubClass','Sp Type'),
            ('Teff','Teff (K)'), ('e_Teff','e_Teff'), ('logg','log g'), ('e_logg','e_log g'),
            ('FeH','[Fe/H]'), ('e_FeH','e_[Fe/H]'),
            ('RV','RV (km/s)'), ('e_RV','e_RV'),
            ('Alpha','[α/Fe]'), ('e_Alpha','e_[α/Fe]'),
            ('vsini','v sin i (km/s)'), ('snrg','SNR g-band'),
            ('GaiaDR3','Gaia DR3 ID'), ('Gmag','Gaia G mag'),
            ('Dist_arcsec','Dist (")'),
        ],
        'asassn': [
            ('Name','ASAS-SN ID'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('VarType','Var Type'), ('Period','Period (d)'), ('Vmag','V mag'),
            ('Amplitude','Amplitude (mag)'), ('Dist_arcsec','Dist (")'),
        ],
        'panstarrs': [
            ('Name','objID'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('gmag','g mag'), ('e_gmag','e_g'),
            ('rmag','r mag'), ('e_rmag','e_r'),
            ('imag','i mag'), ('e_imag','e_i'),
            ('zmag','z mag'), ('e_zmag','e_z'),
            ('ymag','y mag'), ('e_ymag','e_y'),
            ('Qual','Quality'), ('Dist_arcsec','Dist (")'),
        ],
        'skymapper': [
            ('Name','object_id'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('umag','u mag'), ('e_umag','e_u'),
            ('gmag','g mag'), ('e_gmag','e_g'),
            ('rmag','r mag'), ('e_rmag','e_r'),
            ('imag','i mag'), ('e_imag','e_i'),
            ('zmag','z mag'), ('e_zmag','e_z'),
            ('Dist_arcsec','Dist (")'),
        ],
        'sdss': [
            ('Name','objID'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('umag','u mag'), ('e_umag','e_u'),
            ('gmag','g mag'), ('e_gmag','e_g'),
            ('rmag','r mag'), ('e_rmag','e_r'),
            ('imag','i mag'), ('e_imag','e_i'),
            ('zmag','z mag'), ('e_zmag','e_z'),
            ('Class','Type'), ('Dist_arcsec','Dist (")'),
        ],
        'galex': [
            ('Name','GALEX objid'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('NUVmag','NUV mag'), ('e_NUVmag','e_NUV'),
            ('FUVmag','FUV mag'), ('e_FUVmag','e_FUV'),
            ('Dist_arcsec','Dist (")'),
        ],
        'rosat': [
            ('Name','1RXS Name'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('Count','Count Rate (ct/s)'), ('e_Count','e_Count (ct/s)'),
            ('HR1','HR1'), ('HR2','HR2'),
            ('PosErr','Pos Error (")'), ('Exp','Exposure (s)'),
            ('Dist_arcsec','Dist (")'),
        ],
        'ztf': [
            ('Name','ZTF oid'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('gmag','g mean mag'), ('rmag','r mean mag'), ('imag','i mean mag'),
            ('gnobs','g N obs'), ('rnobs','r N obs'), ('inobs','i N obs'),
            ('Dist_arcsec','Dist (")'),
        ],
        'tesstoi': [
            ('Name','TOI'), ('TIC','TIC ID'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('Tmag','T mag'), ('Period','Period (d)'),
            ('Depth_ppm','Transit Depth (ppm)'), ('Duration_hr','Duration (hr)'),
            ('TransitEpoch','Transit Epoch (BJD)'),
            ('Disp','TFOPWG Disp'), ('Sectors','Sectors'),
            ('Dist_arcsec','Dist (")'),
        ],
        'keplerkoi': [
            ('Name','KOI / EPIC'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('Period','Period (d)'), ('TransitEpoch','Transit Epoch (BKJD)'),
            ('Depth_ppm','Transit Depth (ppm)'), ('PlanetRad','Planet Rad (R⊕)'),
            ('Disp','Disposition'), ('Dist_arcsec','Dist (")'),
        ],
        'tesstlc': [
            ('Name','TIC ID'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('Tmag','T mag'), ('e_Tmag','e_Tmag'),
            ('Teff','Teff (K)'), ('logg','log g'),
            ('Radius','Radius (R☉)'), ('Mass','Mass (M☉)'),
            ('Dist_pc','Dist (pc)'), ('Ncont','N Contam'),
            ('Dist_arcsec','Dist (")'),
        ],
        'exofop': [
            ('Name','TOI'), ('TIC','TIC ID'), ('RA_hms','RA (hms)'), ('Dec_dms','Dec (dms)'),
            ('Tmag','T mag'), ('Period','Period (d)'),
            ('Depth_ppm','Transit Depth (ppm)'), ('Duration_hr','Duration (hr)'),
            ('PlanetRad','Planet Rad (R⊕)'),
            ('Disp','TFOPWG Disp'), ('Sectors','Sectors'),
            ('Dist_arcsec','Dist (")'),
        ],
    }

    def __init__(self):
        super().__init__()
        self.title(f"SOQyT — Stellar Object Query Tool  v{VERSION}")

        _log.info('=' * 70)
        _log.info(f'SOQyT v{VERSION} started')
        _log.info(f'Platform : {_platform.system()} {_platform.release()} ({_platform.version()})')
        _log.info(f'Python   : {_sys.version.split()[0]}')
        _log.info(f'Log file : {_LOG_PATH}')
        _log.info('=' * 70)
        self.geometry("1700x1450")
        self.minsize(1300, 1100)
        self.configure(bg=BG)
        try:
            self.iconbitmap(_resource_path('SOQyT.ico'))
        except Exception:
            pass  # Icon is non-critical; silently skip if unavailable

        _all_keys = (
            [k for k, _, _ in self.TABS if k not in self.SUBTAB_GROUPS] +
            [k for subtabs in self.SUBTAB_GROUPS.values() for k, _, _ in subtabs]
        )
        self._results      = {k: [] for k in _all_keys}
        self._sort_col     = {k: None for k in _all_keys}
        self._sort_asc     = {k: True for k in _all_keys}
        self._anim_job     = {k: None for k in _all_keys}
        self._anim_idx     = {k: 0    for k in _all_keys}
        self._banner_label = {}
        self._banner_outer = {}
        self._progress_bar = {}
        self._trees        = {}
        self._tab_cols     = {}
        self._notebook     = None
        self._sub_notebooks = {}   # outer_key → sub-Notebook widget
        self._cfg          = _load_config()
        self._active_simbad_row = None
        self._active_vsx_row    = None
        self._wildcard_mode     = False
        self._year_filter_job   = None
        # Batch query state
        self._batch_rows     = []
        self._batch_index    = -1
        self._batch_results  = {}
        self._batch_mode     = None
        self._batch_name_col  = None
        self._batch_ra_col    = None
        self._batch_dec_col   = None
        self._batch_label_col = None
        self._batch_radius    = 1.0
        self._auto_run           = False
        self._auto_run_after_id  = None
        self._auto_run_start_time = None
        self._batch_filename     = ''
        self._query_pending  = 0
        self._query_stop     = threading.Event()
        self._run_btn        = None   # reference set in _build_left_panel

        self._update_version      = ''
        self._update_asset_name   = ''
        self._update_download_url = ''
        self._dont_check_var      = None   # BooleanVar created when banner is shown

        self._build_ui()
        self._refresh_tab_indicators()   # reserve the status-dot space on every tab
        self.bind('<Return>', lambda e: self._run_query())
        self.after(200, self._auto_size_pane)

        # Background update check — runs after UI is ready, does not block startup
        threading.Thread(target=self._bg_update_check, daemon=True).start()

    # ──────────────────────────────────────────────────────────
    # Update check
    # ──────────────────────────────────────────────────────────

    def _bg_update_check(self):
        """Background thread: check GitHub and show banner if a newer version exists."""
        result = _check_for_update()
        if result:
            version, asset_name, download_url = result
            self.after(0, self._show_update_banner, version, asset_name, download_url)

    def _show_update_banner(self, version, asset_name, download_url):
        """Store update info and show the 'available' state banner (main thread)."""
        self._update_version      = version
        self._update_asset_name   = asset_name
        self._update_download_url = download_url
        self._show_banner_available()

    def _banner_bg(self, color):
        """Set banner frame background and place it in the grid (row 1)."""
        self._update_banner.config(bg=color)
        self._update_banner.grid(row=1, column=0, columnspan=2,
                                 sticky='ew', padx=8, pady=(0, 4))

    def _clear_banner(self):
        for w in self._update_banner.winfo_children():
            w.destroy()
        self._update_banner.columnconfigure(0, weight=1)

    # ── Banner state: available ───────────────────────────────
    def _show_banner_available(self):
        self._clear_banner()
        bg, fg = '#2d3b22', '#a6e3a1'
        abg     = '#3d5c2e'
        btn_kw  = dict(bg=bg, fg=fg, relief='flat', font=(UI_FONT, 13),
                       activebackground=abg, activeforeground='#cdd6f4',
                       cursor='hand2', padx=8, pady=2)
        tk.Label(self._update_banner,
                 text=f'✦  SOQyT v{self._update_version} is available',
                 bg=bg, fg=fg, font=(UI_FONT, 13, 'bold'),
                 anchor='w', padx=16).grid(row=0, column=0, sticky='ew')
        tk.Button(self._update_banner, text='Download',
                  command=self._download_update, **btn_kw).grid(row=0, column=1, padx=4)
        # Skip + "Don't check again" grouped in a sub-frame
        skip_fr = tk.Frame(self._update_banner, bg=bg)
        skip_fr.grid(row=0, column=2, padx=(4, 12))
        tk.Button(skip_fr, text='Skip this release',
                  command=self._skip_update, **btn_kw).pack(side='left')
        self._dont_check_var = tk.BooleanVar(value=False)
        tk.Checkbutton(skip_fr, text="Don't check again",
                       variable=self._dont_check_var,
                       bg=bg, fg=fg, selectcolor=abg,
                       activebackground=bg, activeforeground=fg,
                       font=(UI_FONT, 12)).pack(side='left', padx=(10, 0))
        self._banner_bg(bg)

    # ── Banner state: downloading ─────────────────────────────
    def _show_banner_downloading(self):
        self._clear_banner()
        bg, fg = '#1a3a4a', '#87ceeb'
        self._dl_status_var   = tk.StringVar(value='Downloading…')
        self._dl_progress_var = tk.DoubleVar(value=0)
        tk.Label(self._update_banner,
                 textvariable=self._dl_status_var,
                 bg=bg, fg=fg, font=(UI_FONT, 13),
                 anchor='w', padx=16).grid(row=0, column=0, sticky='ew')
        ttk.Progressbar(self._update_banner,
                         variable=self._dl_progress_var,
                         maximum=100, length=220,
                         mode='determinate').grid(row=0, column=1, padx=(0, 16))
        self._banner_bg(bg)

    def _update_download_progress(self, done, total):
        pct = done / total * 100 if total else 0
        self._dl_status_var.set(
            f'Downloading…  {done / 1_048_576:.1f} MB / {total / 1_048_576:.1f} MB')
        self._dl_progress_var.set(pct)

    # ── Banner state: done ────────────────────────────────────
    def _show_banner_done(self, dest_path):
        self._clear_banner()
        bg, fg = '#2d3b22', '#a6e3a1'
        tk.Label(self._update_banner,
                 text=f'✔  Downloaded to {dest_path} — extract to update.',
                 bg=bg, fg=fg, font=(UI_FONT, 13),
                 anchor='w', padx=16).grid(row=0, column=0, sticky='ew')
        tk.Button(self._update_banner, text='OK',
                  bg=bg, fg=fg, relief='flat', font=(UI_FONT, 13),
                  activebackground='#3d5c2e', activeforeground='#cdd6f4',
                  cursor='hand2', padx=8, pady=2,
                  command=self._update_banner.grid_remove
                  ).grid(row=0, column=1, padx=(0, 16))
        self._banner_bg(bg)

    # ── Banner state: error ───────────────────────────────────
    def _show_banner_dl_error(self, msg):
        self._clear_banner()
        bg, fg = '#4a1a1a', BANNER_ERR_FG
        tk.Label(self._update_banner,
                 text=f'✗  Download failed: {msg[:120]}',
                 bg=bg, fg=fg, font=(UI_FONT, 13),
                 anchor='w', padx=16).grid(row=0, column=0, sticky='ew')
        tk.Button(self._update_banner, text='OK',
                  bg=bg, fg=fg, relief='flat', font=(UI_FONT, 13),
                  activebackground='#6a2a2a', activeforeground='#cdd6f4',
                  cursor='hand2', padx=8, pady=2,
                  command=self._update_banner.grid_remove
                  ).grid(row=0, column=1, padx=(0, 16))
        self._banner_bg(bg)

    # ── Actions ───────────────────────────────────────────────
    def _download_update(self):
        folder = filedialog.askdirectory(parent=self, title='Choose download folder')
        if not folder:
            return
        dest_path = os.path.join(folder, self._update_asset_name)
        self._show_banner_downloading()
        _log.info(f'[Update] Downloading v{self._update_version} → {dest_path}')

        def _do_download():
            try:
                with requests.get(self._update_download_url, stream=True,
                                  headers={'User-Agent': 'SOQyT-UpdateChecker'},
                                  timeout=(15, 300)) as r:
                    r.raise_for_status()
                    total = int(r.headers.get('Content-Length', 0))
                    done  = 0
                    with open(dest_path, 'wb') as f:
                        for chunk in r.iter_content(chunk_size=65536):
                            if chunk:
                                f.write(chunk)
                                done += len(chunk)
                                if total:
                                    self.after(0, self._update_download_progress,
                                               done, total)
                _log.info(f'[Update] Download complete: {dest_path}')
                self.after(0, self._show_banner_done, dest_path)
            except Exception as exc:
                _log.error(f'[Update] Download failed: {exc}', exc_info=True)
                self.after(0, self._show_banner_dl_error, str(exc))

        threading.Thread(target=_do_download, daemon=True).start()

    def _skip_update(self):
        if self._dont_check_var and self._dont_check_var.get():
            _save_config({'check_for_updates': False})
            _log.info('[Update] User disabled future update checks')
        else:
            _save_config({'skip_version': self._update_version})
            _log.info(f'[Update] User skipped v{self._update_version}')
        self._update_banner.grid_remove()

    def _manual_check_for_updates(self):
        """Help-menu triggered update check — ignores skip_version."""
        _log.info('[Update] Manual check triggered')
        self._set_status('Checking for updates…')

        def _check():
            result = _check_for_update(ignore_skip=True)
            if result:
                version, asset_name, download_url = result
                self.after(0, self._show_update_banner, version, asset_name, download_url)
            else:
                def _notify():
                    self._set_status('SOQyT is up to date.')
                    messagebox.showinfo(
                        "SOQyT — Check for Updates",
                        f"You are running the latest version of SOQyT ({VERSION})."
                    )
                self.after(0, _notify)

        threading.Thread(target=_check, daemon=True).start()

    # ──────────────────────────────────────────────────────────
    # UI construction
    # ──────────────────────────────────────────────────────────

    def _setup_styles(self):
        style = ttk.Style(self)
        style.theme_use('default')

        style.configure('TFrame',       background=BG)
        style.configure('Panel.TFrame', background=PANEL)

        style.configure('TLabel',  background=BG,    foreground=FG, font=(UI_FONT, 11))
        style.configure('Panel.TLabel', background=PANEL, foreground=FG, font=(UI_FONT, 11))
        style.configure('Header.TLabel', background=PANEL, foreground=ACC,
                        font=(UI_FONT, 11, 'bold'))

        style.configure('TRadiobutton', background=PANEL, foreground=FG,
                        font=(UI_FONT, 11), indicatorcolor=ENT, selectcolor=ACC)
        style.map('TRadiobutton',
                  background=[('active', PANEL)],
                  foreground=[('active', FG)])

        style.configure('TCheckbutton', background=PANEL, foreground=FG,
                        font=(UI_FONT, 11))
        style.map('TCheckbutton',
                  background=[('active', PANEL)],
                  foreground=[('active', FG)])

        style.configure('TEntry', fieldbackground=ENT, foreground=FG,
                        insertcolor=FG, font=(UI_FONT, 11))

        style.configure('TCombobox', fieldbackground=ENT, foreground=FG,
                        background=ENT, selectbackground=SEL, insertcolor='white',
                        font=(UI_FONT, 11))
        style.map('TCombobox',
                  fieldbackground=[('readonly', ENT)],
                  foreground=[('readonly', FG)])

        style.configure('TSeparator', background=SEL)

        style.configure('TNotebook', background=BG, borderwidth=0)
        style.configure('TNotebook.Tab', background=PANEL, foreground=FG,
                        padding=[12, 6], font=(UI_FONT, 11))
        style.map('TNotebook.Tab',
                  background=[('selected', ACC)],
                  foreground=[('selected', BG)])

        style.configure('Treeview', background=BG, fieldbackground=BG,
                        foreground=FG, font=(UI_FONT, TREE_FONT_SIZE),
                        rowheight=TREE_ROW_H, borderwidth=0)
        style.configure('Treeview.Heading', background=PANEL, foreground=ACC,
                        font=(UI_FONT, 11, 'bold'), relief='flat')
        style.map('Treeview',
                  background=[('selected', SEL)],
                  foreground=[('selected', FG)])
        style.map('Treeview.Heading',
                  background=[('active', SEL)])

        style.configure('Vertical.TScrollbar',   background=PANEL, troughcolor=BG,
                        arrowcolor=FG,  borderwidth=0)
        style.configure('Horizontal.TScrollbar', background=PANEL, troughcolor=BG,
                        arrowcolor=FG,  borderwidth=0)

        style.configure('Accent.TButton', background=ACC, foreground=BG,
                        font=(UI_FONT, 11, 'bold'), padding=[8, 6])
        style.map('Accent.TButton',
                  background=[('active', FG)],
                  foreground=[('active', BG)])

        style.configure('Stop.TButton', background='#c0392b', foreground='white',
                        font=(UI_FONT, 11, 'bold'), padding=[8, 6])
        style.map('Stop.TButton',
                  background=[('active', '#e74c3c')],
                  foreground=[('active', 'white')])

        style.configure('TButton', background=PANEL, foreground=FG,
                        font=(UI_FONT, 11), padding=[8, 6])
        style.map('TButton',
                  background=[('active', SEL)],
                  foreground=[('active', FG)])

        style.configure('TProgressbar', troughcolor=ENT, background=ACC, borderwidth=0)

    def _build_ui(self):
        self._setup_styles()
        self._build_menu()
        self.columnconfigure(1, weight=1)
        self.rowconfigure(0, weight=1)

        # Left panel — scrollable canvas so it never clips on small screens
        left_outer = tk.Frame(self, bg=PANEL, width=290)
        left_outer.grid(row=0, column=0, sticky='nsew', padx=(8, 0), pady=8)
        left_outer.grid_propagate(False)
        left_outer.columnconfigure(0, weight=1)
        left_outer.rowconfigure(0, weight=1)

        left_sb = tk.Scrollbar(left_outer, orient='vertical', bg=PANEL,
                               troughcolor=BG, width=12)
        left_sb.grid(row=0, column=1, sticky='ns')

        left_canvas = tk.Canvas(left_outer, bg=PANEL, bd=0, highlightthickness=0,
                                yscrollcommand=left_sb.set)
        left_canvas.grid(row=0, column=0, sticky='nsew')
        left_sb.config(command=left_canvas.yview)

        left = tk.Frame(left_canvas, bg=PANEL)
        _left_win = left_canvas.create_window((0, 0), window=left, anchor='nw')

        def _left_configure(event):
            left_canvas.configure(scrollregion=left_canvas.bbox('all'))

        def _left_canvas_width(event):
            left_canvas.itemconfig(_left_win, width=event.width)

        left.bind('<Configure>', _left_configure)
        left_canvas.bind('<Configure>', _left_canvas_width)

        def _left_mousewheel(event):
            left_canvas.yview_scroll(int(-1 * (event.delta / 120)), 'units')

        def _bind_left_scroll(event):
            left_canvas.bind_all('<MouseWheel>', _left_mousewheel)

        def _unbind_left_scroll(event):
            left_canvas.unbind_all('<MouseWheel>')

        left_canvas.bind('<Enter>', _bind_left_scroll)
        left_canvas.bind('<Leave>', _unbind_left_scroll)
        left.bind('<Enter>', _bind_left_scroll)
        left.bind('<Leave>', _unbind_left_scroll)

        self._build_left_panel(left)

        # Right panel
        right = ttk.Frame(self)
        right.grid(row=0, column=1, sticky='nsew', padx=8, pady=8)
        right.columnconfigure(0, weight=1)
        right.rowconfigure(0, weight=1)
        self._build_right_panel(right)

        # Update banner — multi-state container; hidden until update found
        self._update_banner = tk.Frame(self, pady=4)
        # Not placed in grid yet; _show_banner_available() does grid(row=1, ...)

        # Footer: status bar (left) + copyright (right)
        footer = tk.Frame(self, bg=PANEL)
        footer.grid(row=2, column=0, columnspan=2, sticky='ew', pady=(0, 8), padx=8)
        footer.columnconfigure(0, weight=1)

        self._status_var = tk.StringVar(value="Ready.")
        tk.Label(footer, textvariable=self._status_var,
                 bg=PANEL, fg=FG, font=(UI_FONT, 20),
                 anchor='w', padx=16).grid(row=0, column=0, sticky='ew')

        tk.Label(footer, text=f"{COPYRIGHT}  |  github.com/ArtTrail/SOQyT",
                 bg=PANEL, fg=BANNER_NS_FG, font=(UI_FONT, 18),
                 anchor='e', padx=16).grid(row=0, column=1, sticky='e')

        # Global query progress bar — spans full footer width, always visible
        self._global_pb = ttk.Progressbar(footer, mode='indeterminate', length=400)
        self._global_pb.grid(row=1, column=0, columnspan=2, sticky='ew',
                             padx=16, pady=(0, 4))

    def _collapsible_section(self, parent, title, default_open=True):
        """Return a body frame under a clickable toggle header."""
        open_state = [default_open]

        # Container always stays in parent's pack order; only body inside it is toggled.
        container = tk.Frame(parent, bg=PANEL)
        container.pack(fill='x')

        header = tk.Frame(container, bg=PANEL, cursor='hand2')
        header.pack(fill='x', padx=10, pady=(6, 0))

        arrow = tk.Label(header, text='▼' if default_open else '▶',
                         bg=PANEL, fg=ACC, font=(UI_FONT, 10, 'bold'), cursor='hand2')
        arrow.pack(side='left')

        tk.Label(header, text=f'  {title}', bg=PANEL, fg=ACC,
                 font=(UI_FONT, 11, 'bold'), cursor='hand2').pack(side='left')

        body = tk.Frame(container, bg=PANEL)
        if default_open:
            body.pack(fill='x')

        def toggle(e=None):
            open_state[0] = not open_state[0]
            if open_state[0]:
                body.pack(fill='x')
                arrow.config(text='▼')
            else:
                body.pack_forget()
                arrow.config(text='▶')

        for w in (header, arrow, header.winfo_children()[-1]):
            w.bind('<Button-1>', toggle)

        return body

    def _center_popup(self, pop):
        """Center a Toplevel on the main window and give it focus."""
        pop.update_idletasks()
        pw = pop.winfo_reqwidth()
        ph = pop.winfo_reqheight()
        x = self.winfo_rootx() + (self.winfo_width()  - pw) // 2
        y = self.winfo_rooty() + (self.winfo_height() - ph) // 2
        pop.geometry(f"+{x}+{y}")
        pop.focus_force()

    def _show_gaia_params_popup(self):
        """Open the Gaia DR3 parameters configuration popup."""
        if hasattr(self, '_gaia_popup') and self._gaia_popup.winfo_exists():
            self._gaia_popup.lift()
            self._gaia_popup.focus_force()
            return

        pop = tk.Toplevel(self)
        pop.title("Gaia Parameters")
        pop.configure(bg=PANEL)
        pop.transient(self)
        self._gaia_popup = pop

        tk.Label(pop, text="Gaia Parameters (DR3 & DR4)", bg=PANEL, fg=ACC,
                 font=(UI_FONT, 11, 'bold')).pack(padx=16, pady=(12, 6))

        ttk.Separator(pop, orient='horizontal').pack(fill='x', padx=16, pady=4)

        for key, label, _ in GAIA_PARAM_OPTS:
            tk.Checkbutton(pop, text=label, variable=self._gaia_param_vars[key],
                           bg=PANEL, fg=FG, selectcolor=ENT,
                           activebackground=PANEL, activeforeground=FG,
                           anchor='w', font=(UI_FONT, 11)).pack(fill='x', padx=16, pady=2)

        ttk.Separator(pop, orient='horizontal').pack(fill='x', padx=16, pady=(8, 4))
        ttk.Button(pop, text="Close", command=pop.destroy).pack(padx=16, pady=(0, 12))

        self._center_popup(pop)

    def _show_simbad_meas_popup(self):
        """Open the SIMBAD detail measurement sections configuration popup."""
        if hasattr(self, '_simbad_meas_popup') and self._simbad_meas_popup.winfo_exists():
            self._simbad_meas_popup.lift()
            self._simbad_meas_popup.focus_force()
            return

        pop = tk.Toplevel(self)
        pop.title("SIMBAD Detail Sections")
        pop.configure(bg=PANEL)
        pop.transient(self)
        self._simbad_meas_popup = pop

        tk.Label(pop, text="SIMBAD Detail Sections", bg=PANEL, fg=ACC,
                 font=(UI_FONT, 11, 'bold')).pack(padx=16, pady=(12, 6))
        ttk.Separator(pop, orient='horizontal').pack(fill='x', padx=16, pady=4)

        for key, label in SIMBAD_MEAS_OPTS:
            tk.Checkbutton(pop, text=label, variable=self._simbad_meas_vars[key],
                           bg=PANEL, fg=FG, selectcolor=ENT,
                           activebackground=PANEL, activeforeground=FG,
                           anchor='w', font=(UI_FONT, 11),
                           command=self._rerender_simbad_detail).pack(fill='x', padx=16, pady=2)

        ttk.Separator(pop, orient='horizontal').pack(fill='x', padx=16, pady=(8, 4))
        ttk.Button(pop, text="Close", command=pop.destroy).pack(padx=16, pady=(0, 12))

        self._center_popup(pop)

    def _rerender_simbad_detail(self):
        """Re-render the current SIMBAD detail row (called when measurement vars change)."""
        if self._active_tab_key() != 'simbad':
            return
        tv = self._trees.get('simbad')
        if tv is None:
            return
        sel = tv.selection()
        if not sel:
            return
        idx = int(sel[0])
        rows = self._results.get('simbad', [])
        if 0 <= idx < len(rows):
            self._render_simbad_detail(rows[idx])

    def _build_left_panel(self, parent):
        pad = {'padx': 10, 'pady': 3}

        # Header
        tk.Label(parent, text="SEARCH PARAMETERS", bg=PANEL, fg=ACC,
                 font=(UI_FONT, 11, 'bold')).pack(fill='x', padx=10, pady=(10, 4))

        ttk.Separator(parent, orient='horizontal').pack(fill='x', padx=10, pady=2)

        # Mode radio buttons
        self._mode_var = tk.StringVar(value='name')
        mode_frame = tk.Frame(parent, bg=PANEL)
        mode_frame.pack(fill='x', **pad)
        tk.Radiobutton(mode_frame, text="By Name", variable=self._mode_var, value='name',
                       bg=PANEL, fg=FG, selectcolor=ENT, activebackground=PANEL,
                       activeforeground=FG, font=(UI_FONT, 11),
                       command=self._toggle_mode).pack(side='left', padx=(0, 12))
        tk.Radiobutton(mode_frame, text="By Coordinates", variable=self._mode_var, value='coords',
                       bg=PANEL, fg=FG, selectcolor=ENT, activebackground=PANEL,
                       activeforeground=FG, font=(UI_FONT, 11),
                       command=self._toggle_mode).pack(side='left')

        # Name entry (with recent-search history dropdown)
        tk.Label(parent, text="Star Name:", bg=PANEL, fg=FG,
                 font=(UI_FONT, 10)).pack(fill='x', padx=10, pady=(6, 0))
        self._name_var = tk.StringVar()
        self._name_entry = ttk.Combobox(parent, textvariable=self._name_var,
                                        values=self._cfg.get('name_history', []))
        self._name_entry.pack(fill='x', **pad)
        self._name_hint = tk.Label(
            parent,
            text='e.g.  RR Lyr   WASP-24   GJ 3470   HD 216963   Gaia DR3 1234567890',
            bg=PANEL, fg=BANNER_NS_FG, font=(UI_FONT, 9, 'italic'),
            anchor='w', justify='left', wraplength=260)
        self._name_hint.pack(fill='x', padx=10, pady=(0, 1))

        self._resolved_var = tk.StringVar()
        self._resolved_label = tk.Label(
            parent, textvariable=self._resolved_var,
            bg=PANEL, fg=ACC, font=(UI_FONT, 9),
            anchor='w', padx=0)
        self._resolved_label.pack(fill='x', padx=10, pady=(0, 2))

        # RA / Dec / Radius entries
        tk.Label(parent, text="RA (deg or hms):", bg=PANEL, fg=FG,
                 font=(UI_FONT, 10)).pack(fill='x', padx=10, pady=(6, 0))
        self._ra_var = tk.StringVar()
        self._ra_entry = ttk.Entry(parent, textvariable=self._ra_var)
        self._ra_entry.pack(fill='x', **pad)

        tk.Label(parent, text="Dec (deg or dms):", bg=PANEL, fg=FG,
                 font=(UI_FONT, 10)).pack(fill='x', padx=10, pady=(4, 0))
        self._dec_var = tk.StringVar()
        self._dec_entry = ttk.Entry(parent, textvariable=self._dec_var)
        self._dec_entry.pack(fill='x', **pad)

        tk.Label(parent, text="Search Radius (arcmin):", bg=PANEL, fg=FG,
                 font=(UI_FONT, 10)).pack(fill='x', padx=10, pady=(4, 0))
        self._radius_var = tk.StringVar(value=self._cfg.get('last_radius', '0.1'))
        self._radius_entry = ttk.Entry(parent, textvariable=self._radius_var)
        self._radius_entry.pack(fill='x', **pad)

        ttk.Separator(parent, orient='horizontal').pack(fill='x', padx=10, pady=6)

        # Primary action buttons — above Data Sources
        self._run_btn = ttk.Button(parent, text="▶  Run Query", style='Accent.TButton',
                                   command=self._run_query)
        self._run_btn.pack(fill='x', padx=10, pady=2)
        ttk.Button(parent, text="📂  Import Batch…",
                   command=self._import_batch).pack(fill='x', padx=10, pady=(2, 6))

        ttk.Separator(parent, orient='horizontal').pack(fill='x', padx=10, pady=4)

        # Gaia param vars must exist before the DATA SOURCES rows are built
        self._gaia_param_vars = {}
        for key, label, _ in GAIA_PARAM_OPTS:
            self._gaia_param_vars[key] = tk.BooleanVar(value=True)

        # DATA SOURCES (collapsible)
        body_src = self._collapsible_section(parent, "DATA SOURCES")

        self._src_vars = {}
        for key, label, _ in self.TABS:
            if key in self.SUBTAB_GROUPS:
                # Group tab: collapsible sub-section with individual checkboxes
                group_body = self._collapsible_section(body_src, label)
                for vk, vlabel, _ in self.SUBTAB_GROUPS[key]:
                    vvar = tk.BooleanVar(value=True)
                    self._src_vars[vk] = vvar
                    tk.Checkbutton(group_body, text=vlabel, variable=vvar,
                                   bg=PANEL, fg=FG, selectcolor=ENT,
                                   activebackground=PANEL, activeforeground=FG,
                                   anchor='w', font=(UI_FONT, 11)).pack(
                                       fill='x', padx=(22, 4), pady=1)
                    if vk == 'vsx':
                        self._build_vsx_filters(group_body)
                    if vk == 'wds':
                        self._build_wds_filters(group_body)
                continue
            # Plain main tab (SIMBAD, Gaia DR3)
            var = tk.BooleanVar(value=True)
            self._src_vars[key] = var
            row_f = tk.Frame(body_src, bg=PANEL)
            row_f.pack(fill='x', padx=4, pady=1)
            tk.Checkbutton(row_f, text=label, variable=var,
                           bg=PANEL, fg=FG, selectcolor=ENT,
                           activebackground=PANEL, activeforeground=FG,
                           anchor='w', font=(UI_FONT, 11)).pack(side='left', fill='x', expand=True)
            if key == 'simbad':
                tk.Button(row_f, text='⚙', bg=PANEL, fg=ACC,
                          relief='flat', bd=0, font=(UI_FONT, 12),
                          activebackground=PANEL, activeforeground=FG,
                          cursor='hand2',
                          command=self._show_simbad_meas_popup).pack(side='right', padx=(0, 6))
                self._build_simbad_filters(body_src)
            if key in ('gaia', 'gaia4'):
                tk.Button(row_f, text='⚙', bg=PANEL, fg=ACC,
                          relief='flat', bd=0, font=(UI_FONT, 12),
                          activebackground=PANEL, activeforeground=FG,
                          cursor='hand2',
                          command=self._show_gaia_params_popup).pack(side='right', padx=(0, 6))

        ttk.Separator(parent, orient='horizontal').pack(fill='x', padx=10, pady=8)

        # Secondary action buttons — below Data Sources
        ttk.Button(parent, text="⬇  Export to Excel",
                   command=self._export_excel).pack(fill='x', padx=10, pady=2)
        ttk.Button(parent, text="⬇  Export to CSV",
                   command=self._export_csv).pack(fill='x', padx=10, pady=2)
        ttk.Button(parent, text="✕  Clear Results",
                   command=self._clear_all).pack(fill='x', padx=10, pady=(2, 8))

        # Batch navigator (hidden until a batch is loaded)
        self._batch_nav_frame = tk.Frame(parent, bg=PANEL, relief='flat', bd=0)

        tk.Label(self._batch_nav_frame, text="─── BATCH QUERY ───────────────────",
                 bg=PANEL, fg=ACC, font=(UI_FONT, 9, 'bold')).pack(fill='x', padx=10, pady=(6, 2))

        nav_row = tk.Frame(self._batch_nav_frame, bg=PANEL)
        nav_row.pack(fill='x', padx=10, pady=2)
        self._batch_prev_btn = tk.Button(
            nav_row, text="◀", bg=PANEL, fg=FG, relief='flat', bd=0,
            font=(UI_FONT, 13), activebackground=PANEL, cursor='hand2',
            command=lambda: self._batch_go(-1))
        self._batch_prev_btn.pack(side='left')
        self._batch_nav_label = tk.Label(
            nav_row, text="", bg=PANEL, fg=FG,
            font=(UI_FONT, 10), anchor='center', wraplength=180)
        self._batch_nav_label.pack(side='left', fill='x', expand=True)
        self._batch_next_btn = tk.Button(
            nav_row, text="▶", bg=PANEL, fg=FG, relief='flat', bd=0,
            font=(UI_FONT, 13), activebackground=PANEL, cursor='hand2',
            command=lambda: self._batch_go(1))
        self._batch_next_btn.pack(side='right')

        self._batch_timer_label = tk.Label(
            self._batch_nav_frame, text="", bg=PANEL, fg=BANNER_NS_FG,
            font=(UI_FONT, 9), anchor='center')
        # not packed initially — shown only during auto-run

        self._batch_export_btn = ttk.Button(
            self._batch_nav_frame, text="⬇  Export Batch Results",
            command=self._export_batch)
        self._batch_export_btn.pack(fill='x', padx=10, pady=(4, 2))

        self._batch_cancel_auto_btn = tk.Button(
            self._batch_nav_frame, text="⏹  Cancel Auto-Run",
            bg=PANEL, fg='#e08080', relief='flat', bd=0,
            font=(UI_FONT, 10), cursor='hand2',
            activebackground=PANEL,
            command=self._cancel_auto_run)
        # not packed initially — shown only during auto-run

        self._batch_close_btn = tk.Button(
            self._batch_nav_frame, text="✕  Close Batch",
            bg=PANEL, fg='#888', relief='flat', bd=0,
            font=(UI_FONT, 10), cursor='hand2',
            activebackground=PANEL,
            command=self._close_batch)
        self._batch_close_btn.pack(padx=10, pady=(0, 8))

        self._toggle_mode()

    def _build_wds_filters(self, parent):
        """Build the collapsible WDS filter sub-section in the left panel."""
        # ── toggle header ─────────────────────────────────────────
        container = tk.Frame(parent, bg=PANEL)
        container.pack(fill='x', padx=(36, 4), pady=(0, 4))

        open_state = [False]
        arrow = tk.Label(container, text='▶  WDS Filters',
                         bg=PANEL, fg=ACC, font=(UI_FONT, 9, 'bold'),
                         cursor='hand2', anchor='w')
        arrow.pack(fill='x')

        body = tk.Frame(container, bg=PANEL)
        # not packed initially (collapsed by default)

        def _toggle(e=None):
            open_state[0] = not open_state[0]
            if open_state[0]:
                body.pack(fill='x')
                arrow.config(text='▼  WDS Filters')
            else:
                body.pack_forget()
                arrow.config(text='▶  WDS Filters')
        arrow.bind('<Button-1>', _toggle)

        # ── helpers ───────────────────────────────────────────────
        def _range_row(label_text, var_from, var_to):
            tk.Label(body, text=label_text, bg=PANEL, fg=FG,
                     font=(UI_FONT, 10)).pack(fill='x', pady=(3, 0))
            rf = tk.Frame(body, bg=PANEL)
            rf.pack(fill='x', pady=1)
            ttk.Entry(rf, textvariable=var_from, width=9).pack(side='left')
            tk.Label(rf, text=' – ', bg=PANEL, fg=FG,
                     font=(UI_FONT, 10)).pack(side='left')
            ttk.Entry(rf, textvariable=var_to, width=9).pack(side='left')

        def _single_row(label_text, var, width=9):
            rf = tk.Frame(body, bg=PANEL)
            rf.pack(fill='x', pady=(3, 1))
            tk.Label(rf, text=label_text, bg=PANEL, fg=FG,
                     font=(UI_FONT, 10)).pack(side='left')
            ttk.Entry(rf, textvariable=var, width=width).pack(side='left', padx=(4, 0))

        # ── filter vars & widgets ─────────────────────────────────
        self._wds_ra_from_var  = tk.StringVar()
        self._wds_ra_to_var    = tk.StringVar()
        _range_row("RA (h):", self._wds_ra_from_var, self._wds_ra_to_var)

        self._wds_dec_from_var = tk.StringVar()
        self._wds_dec_to_var   = tk.StringVar()
        _range_row("Dec (°):", self._wds_dec_from_var, self._wds_dec_to_var)

        self._wds_sep_min_var  = tk.StringVar()
        self._wds_sep_max_var  = tk.StringVar()
        _range_row('Sep ("):',   self._wds_sep_min_var,  self._wds_sep_max_var)

        self._wds_mag1_min_var = tk.StringVar()
        self._wds_mag1_max_var = tk.StringVar()
        _range_row("Mag primary:", self._wds_mag1_min_var, self._wds_mag1_max_var)

        self._wds_mag2_min_var = tk.StringVar()
        self._wds_mag2_max_var = tk.StringVar()
        _range_row("Mag secondary:", self._wds_mag2_min_var, self._wds_mag2_max_var)

        self._wds_pa_min_var   = tk.StringVar()
        self._wds_pa_max_var   = tk.StringVar()
        _range_row("PA (°):",   self._wds_pa_min_var,   self._wds_pa_max_var)

        self._wds_nobs_min_var = tk.StringVar()
        _single_row("N obs ≥:",  self._wds_nobs_min_var)

        self._wds_year_from_var = tk.StringVar()
        self._wds_year_to_var   = tk.StringVar()
        _range_row("Last obs year:", self._wds_year_from_var, self._wds_year_to_var)

        # Clear button
        def _clear_wds_filters():
            for v in (self._wds_ra_from_var, self._wds_ra_to_var,
                      self._wds_dec_from_var, self._wds_dec_to_var,
                      self._wds_sep_min_var, self._wds_sep_max_var,
                      self._wds_mag1_min_var, self._wds_mag1_max_var,
                      self._wds_mag2_min_var, self._wds_mag2_max_var,
                      self._wds_pa_min_var, self._wds_pa_max_var,
                      self._wds_nobs_min_var,
                      self._wds_year_from_var, self._wds_year_to_var):
                v.set('')
        tk.Button(body, text="Clear WDS Filters", bg=PANEL, fg='#888',
                  relief='flat', bd=0, font=(UI_FONT, 9), cursor='hand2',
                  activebackground=PANEL,
                  command=_clear_wds_filters).pack(anchor='w', pady=(6, 2))

    def _build_simbad_filters(self, parent):
        """Build the collapsible SIMBAD filter sub-section in the left panel."""
        # ── toggle header ─────────────────────────────────────────
        container = tk.Frame(parent, bg=PANEL)
        container.pack(fill='x', padx=(24, 4), pady=(0, 4))

        open_state = [False]
        arrow = tk.Label(container, text='▶  SIMBAD Filters',
                         bg=PANEL, fg=ACC, font=(UI_FONT, 9, 'bold'),
                         cursor='hand2', anchor='w')
        arrow.pack(fill='x')

        body = tk.Frame(container, bg=PANEL)
        # not packed initially (collapsed by default)

        def _toggle(e=None):
            open_state[0] = not open_state[0]
            if open_state[0]:
                body.pack(fill='x')
                arrow.config(text='▼  SIMBAD Filters')
            else:
                body.pack_forget()
                arrow.config(text='▶  SIMBAD Filters')
        arrow.bind('<Button-1>', _toggle)

        # ── helpers ───────────────────────────────────────────────
        def _range_row(label_text, var_from, var_to):
            tk.Label(body, text=label_text, bg=PANEL, fg=FG,
                     font=(UI_FONT, 10)).pack(fill='x', pady=(3, 0))
            rf = tk.Frame(body, bg=PANEL)
            rf.pack(fill='x', pady=1)
            ttk.Entry(rf, textvariable=var_from, width=7).pack(side='left')
            tk.Label(rf, text=' – ', bg=PANEL, fg=FG,
                     font=(UI_FONT, 10)).pack(side='left')
            ttk.Entry(rf, textvariable=var_to, width=7).pack(side='left')

        # ── filter vars & widgets ─────────────────────────────────
        tk.Label(body, text="Object Type:", bg=PANEL, fg=FG,
                 font=(UI_FONT, 10)).pack(fill='x', pady=(2, 0))
        otype_vals = ['All', 'RR*', 'Ce*', 'dS*', 'RV*', 'LP*', 'SR*',
                      'Mi*', 'Ell*', 'Ro*', 'EB*', 'WV*']
        self._otype_var   = tk.StringVar(value='All')
        self._otype_combo = ttk.Combobox(body, textvariable=self._otype_var,
                                         values=otype_vals, state='readonly')
        self._otype_combo.pack(fill='x', pady=2)

        self._period_min_var = tk.StringVar()
        self._period_max_var = tk.StringVar()
        _range_row("Period range (days):", self._period_min_var, self._period_max_var)

        self._mag_min_var = tk.StringVar()
        self._mag_max_var = tk.StringVar()
        _range_row("Max Mag range:", self._mag_min_var, self._mag_max_var)

        self._ref_year_from_var = tk.StringVar()
        self._ref_year_to_var   = tk.StringVar(value=str(datetime.date.today().year))
        _range_row("Ref year range:", self._ref_year_from_var, self._ref_year_to_var)
        self._ref_year_from_var.trace_add('write', self._on_ref_year_filter_change)
        self._ref_year_to_var.trace_add('write', self._on_ref_year_filter_change)

        # Clear button
        def _clear_simbad_filters():
            self._otype_var.set('All')
            for v in (self._period_min_var, self._period_max_var,
                      self._mag_min_var, self._mag_max_var,
                      self._ref_year_from_var):
                v.set('')
            self._ref_year_to_var.set(str(datetime.date.today().year))
        tk.Button(body, text="Clear SIMBAD Filters", bg=PANEL, fg='#888',
                  relief='flat', bd=0, font=(UI_FONT, 9), cursor='hand2',
                  activebackground=PANEL,
                  command=_clear_simbad_filters).pack(anchor='w', pady=(6, 2))

    def _build_vsx_filters(self, parent):
        """Build the collapsible VSX filter sub-section in the left panel."""
        # ── toggle header ─────────────────────────────────────────
        container = tk.Frame(parent, bg=PANEL)
        container.pack(fill='x', padx=(24, 4), pady=(0, 4))

        open_state = [False]
        arrow = tk.Label(container, text='▶  VSX Filters',
                         bg=PANEL, fg=ACC, font=(UI_FONT, 9, 'bold'),
                         cursor='hand2', anchor='w')
        arrow.pack(fill='x')

        body = tk.Frame(container, bg=PANEL)
        # not packed initially (collapsed by default)

        def _toggle(e=None):
            open_state[0] = not open_state[0]
            if open_state[0]:
                body.pack(fill='x')
                arrow.config(text='▼  VSX Filters')
            else:
                body.pack_forget()
                arrow.config(text='▶  VSX Filters')
        arrow.bind('<Button-1>', _toggle)

        # ── helpers ───────────────────────────────────────────────
        def _range_row(label_text, var_from, var_to):
            tk.Label(body, text=label_text, bg=PANEL, fg=FG,
                     font=(UI_FONT, 10)).pack(fill='x', pady=(3, 0))
            rf = tk.Frame(body, bg=PANEL)
            rf.pack(fill='x', pady=1)
            ttk.Entry(rf, textvariable=var_from, width=7).pack(side='left')
            tk.Label(rf, text=' – ', bg=PANEL, fg=FG,
                     font=(UI_FONT, 10)).pack(side='left')
            ttk.Entry(rf, textvariable=var_to, width=7).pack(side='left')

        def _single_row(label_text, var, width=9):
            rf = tk.Frame(body, bg=PANEL)
            rf.pack(fill='x', pady=(3, 1))
            tk.Label(rf, text=label_text, bg=PANEL, fg=FG,
                     font=(UI_FONT, 10)).pack(side='left')
            ttk.Entry(rf, textvariable=var, width=width).pack(side='left', padx=(4, 0))

        # ── filter vars & widgets ─────────────────────────────────
        tk.Label(body, text="Var Type:", bg=PANEL, fg=FG,
                 font=(UI_FONT, 10)).pack(fill='x', pady=(2, 0))
        vsx_vartypes = [
            'All',
            # ── RR Lyrae ─────────────────────────────────────────
            'RR', 'RRAB', 'RRC', 'RRD',
            # ── Cepheids ─────────────────────────────────────────
            'CEP', 'DCEP', 'DCEPS', 'CW', 'CWA', 'CWB', 'BLBOO',
            # ── Other pulsating ──────────────────────────────────
            'DSCT', 'DSCTC', 'HADS', 'SXPHE',
            'GDOR', 'BCEP', 'BCEPS', 'ACYG', 'PVTEL',
            'RV', 'RVA', 'RVB',
            'SR', 'SRA', 'SRB', 'SRC', 'SRD', 'LPV',
            'M', 'L', 'LB', 'LC',
            'ZZ', 'ZZA', 'ZZB', 'ZZO',
            # ── Eclipsing / binary ───────────────────────────────
            'E', 'EA', 'EB', 'EW', 'EP', 'EP+BY', 'EP+RS',
            'GS', 'RS', 'RSCVN', 'ELL',
            # ── Rotating ─────────────────────────────────────────
            'ACV', 'ACVO', 'BY', 'FKCOM', 'SXARI', 'PSR',
            # ── Eruptive ─────────────────────────────────────────
            'UV', 'UVN', 'GCAS', 'SDOR', 'WR', 'BE', 'FU',
            'INT', 'IN', 'INA', 'INB',
            'IS', 'ISA', 'ISB', 'IA', 'IB', 'I',
            # ── Cataclysmic ──────────────────────────────────────
            'CV', 'UG', 'UGSS', 'UGSU', 'UGZ',
            'AM', 'DQ', 'AMCVN', 'NL', 'NI',
            'N', 'NA', 'NB', 'NC', 'NR',
            'SN', 'SNA', 'SNB',
            'ZAND',
            # ── X-ray ────────────────────────────────────────────
            'X', 'XB', 'XF', 'XI', 'XJ', 'XM',
            'XND', 'XNG', 'XP', 'XPR',
            # ── Miscellaneous ────────────────────────────────────
            'PN', 'R',
        ]
        self._vsx_vartype_var = tk.StringVar(value='All')
        ttk.Combobox(body, textvariable=self._vsx_vartype_var,
                     values=vsx_vartypes).pack(fill='x', pady=2)

        self._vsx_period_min_var = tk.StringVar()
        self._vsx_period_max_var = tk.StringVar()
        _range_row("Period range (days):", self._vsx_period_min_var, self._vsx_period_max_var)

        self._vsx_mag_min_var = tk.StringVar()
        self._vsx_mag_max_var = tk.StringVar()
        _range_row("Max Mag range:", self._vsx_mag_min_var, self._vsx_mag_max_var)

        self._vsx_amp_min_var = tk.StringVar()
        _single_row("Amplitude ≥ (mag):", self._vsx_amp_min_var, width=7)

        # Clear button
        def _clear_vsx_filters():
            self._vsx_vartype_var.set('All')
            for v in (self._vsx_period_min_var, self._vsx_period_max_var,
                      self._vsx_mag_min_var,    self._vsx_mag_max_var,
                      self._vsx_amp_min_var):
                v.set('')
        tk.Button(body, text="Clear VSX Filters", bg=PANEL, fg='#888',
                  relief='flat', bd=0, font=(UI_FONT, 9), cursor='hand2',
                  activebackground=PANEL,
                  command=_clear_vsx_filters).pack(anchor='w', pady=(6, 2))

    def _build_right_panel(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, weight=1)

        pane = tk.PanedWindow(parent, orient='vertical', bg=BG,
                              sashwidth=5, sashrelief='flat', bd=0)
        pane.grid(row=0, column=0, sticky='nsew')
        self._right_pane = pane

        # Top pane: results notebook
        nb_frame = ttk.Frame(pane)
        pane.add(nb_frame, stretch='always', minsize=80)
        nb_frame.columnconfigure(0, weight=1)
        nb_frame.rowconfigure(0, weight=1)

        nb = ttk.Notebook(nb_frame)
        nb.grid(row=0, column=0, sticky='nsew')
        self._notebook = nb
        nb.bind('<<NotebookTabChanged>>', self._on_tab_changed)

        for key, label, cols in self.TABS:
            if key in self.SUBTAB_GROUPS:
                self._build_subtab_group(key, label, self.SUBTAB_GROUPS[key])
            else:
                self._build_tab(key, label, cols)

        # SIMBAD measurement section toggle vars
        self._simbad_meas_vars = {}
        for key, _ in SIMBAD_MEAS_OPTS:
            self._simbad_meas_vars[key] = tk.BooleanVar(value=True)

        # Bottom pane: detail panel
        detail_outer = tk.Frame(pane, bg=PANEL, bd=0)
        pane.add(detail_outer, stretch='always', minsize=150)
        detail_outer.columnconfigure(0, weight=1)
        detail_outer.rowconfigure(1, weight=1)

        tk.Label(detail_outer, text="Selected Star Detail", bg=PANEL, fg=ACC,
                 font=(UI_FONT, 10, 'bold')).grid(row=0, column=0, sticky='w', padx=8, pady=(4, 0))

        detail_inner = tk.Frame(detail_outer, bg=ENT)
        detail_inner.grid(row=1, column=0, sticky='nsew', padx=8, pady=(2, 6))
        detail_inner.columnconfigure(0, weight=1)
        detail_inner.rowconfigure(0, weight=1)

        self._detail_text = tk.Text(detail_inner, bg=ENT, fg=FG,
                                     font=(MONO_FONT, 17), relief='flat',
                                     state='disabled', wrap='word', padx=8, pady=4,
                                     insertbackground=FG)
        detail_vsb = ttk.Scrollbar(detail_inner, orient='vertical',
                                    command=self._detail_text.yview)
        self._detail_text.configure(yscrollcommand=detail_vsb.set)
        self._detail_text.grid(row=0, column=0, sticky='nsew')
        detail_vsb.grid(row=0, column=1, sticky='ns')

    def _build_subtab_group(self, outer_key, outer_label, subtabs):
        """Build an outer tab containing a sub-notebook for each sub-catalog."""
        _NEA_NOTE = (
            "Source: NASA Exoplanet Archive — Planetary Systems Composite Parameters (pscomppars). "
            "One row per planet; each parameter drawn from the most authoritative reference "
            "as curated by the NEA team."
        )
        tab_frame = ttk.Frame(self._notebook)
        tab_frame.columnconfigure(0, weight=1)
        tab_frame.rowconfigure(0, weight=1)
        self._notebook.add(tab_frame, text=outer_label)

        sub_nb = ttk.Notebook(tab_frame)
        sub_nb.grid(row=0, column=0, sticky='nsew')
        self._sub_notebooks[outer_key] = sub_nb
        sub_nb.bind('<<NotebookTabChanged>>',
                    lambda e, ok=outer_key: self._on_subtab_changed(ok))

        for key, label, cols in subtabs:
            note = _NEA_NOTE if key == 'nea' else None
            self._build_tab(key, label, cols, notebook=sub_nb, note_text=note)

    def _build_tab(self, key, label, cols, notebook=None, note_text=None):
        nb = notebook if notebook is not None else self._notebook
        tab_frame = ttk.Frame(nb)
        tab_frame.columnconfigure(0, weight=1)
        nb.add(tab_frame, text=label)

        cur_row = 0
        if note_text:
            tk.Label(tab_frame, text=note_text, bg=BG, fg=ACC,
                     font=(UI_FONT, 11), wraplength=900, justify='left', anchor='w'
                     ).grid(row=cur_row, column=0, sticky='ew', padx=10, pady=(4, 2))
            cur_row += 1

        tab_frame.rowconfigure(cur_row + 1, weight=1)

        # Banner frame
        banner_outer = tk.Frame(tab_frame, bg=PANEL, height=48)
        banner_outer.grid(row=cur_row, column=0, sticky='ew')
        banner_outer.grid_propagate(False)
        banner_outer.columnconfigure(0, weight=1)
        self._banner_outer[key] = banner_outer
        cur_row += 1

        lbl = tk.Label(banner_outer, text="Ready", bg=PANEL, fg=BANNER_NS_FG,
                       font=(UI_FONT, 13, 'bold'), anchor='w', padx=12)
        lbl.grid(row=0, column=0, sticky='ew', pady=4)
        self._banner_label[key] = lbl

        pb = ttk.Progressbar(banner_outer, mode='indeterminate', length=200)
        # Don't grid it yet — shown only during query
        self._progress_bar[key] = pb

        # Treeview
        tree_frame = ttk.Frame(tab_frame)
        tree_frame.grid(row=cur_row, column=0, sticky='nsew')
        tree_frame.columnconfigure(0, weight=1)
        tree_frame.rowconfigure(0, weight=1)

        col_ids = [c[0] for c in cols]
        tree = ttk.Treeview(tree_frame, columns=col_ids, show='headings',
                            selectmode='browse')
        tree.tag_configure('odd',  background='#25253a')
        tree.tag_configure('even', background=BG)

        for cid, cheader, cwidth in cols:
            tree.heading(cid, text=cheader,
                         command=lambda c=cid, k=key: self._sort(k, c))
            tree.column(cid, width=cwidth, minwidth=50, stretch=False)

        vsb = ttk.Scrollbar(tree_frame, orient='vertical',   command=tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient='horizontal',  command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        hsb.grid(row=1, column=0, sticky='ew')

        tree.bind('<<TreeviewSelect>>', lambda e, k=key: self._on_double_click(k, e))

        self._trees[key] = tree
        self._tab_cols[key] = cols

    # ──────────────────────────────────────────────────────────
    # Banner methods
    # ──────────────────────────────────────────────────────────

    def _stop_spinner(self, key):
        if self._anim_job[key] is not None:
            try:
                self.after_cancel(self._anim_job[key])
            except Exception:
                pass
            self._anim_job[key] = None

    def _start_spinner(self, key, msg):
        self._anim_idx[key] = 0

        def tick():
            frame = SPINNER_FRAMES[self._anim_idx[key] % len(SPINNER_FRAMES)]
            self._anim_idx[key] += 1
            try:
                self._banner_label[key].config(text=f"{frame}  {msg}")
                self._anim_job[key] = self.after(100, tick)
            except Exception:
                pass

        tick()

    def _banner_working(self, key, msg="Querying..."):
        self._stop_spinner(key)
        outer = self._banner_outer[key]
        outer.config(bg=BANNER_WORK_BG)
        lbl = self._banner_label[key]
        lbl.config(bg=BANNER_WORK_BG, fg=BANNER_WORK_FG)

        pb = self._progress_bar[key]
        pb.grid(row=0, column=1, padx=(0, 12), pady=8, sticky='e')
        pb.start(15)

        self._start_spinner(key, msg)
        self._set_tab_state(key, 'run')

    def _banner_done(self, key, n):
        self._stop_spinner(key)
        pb = self._progress_bar[key]
        pb.stop()
        pb.grid_remove()

        if n > 0:
            outer = self._banner_outer[key]
            outer.config(bg=BANNER_OK_BG)
            lbl = self._banner_label[key]
            lbl.config(bg=BANNER_OK_BG, fg=BANNER_OK_FG,
                       text=f"✓  {n} result{'s' if n != 1 else ''}")
        else:
            outer = self._banner_outer[key]
            outer.config(bg=BANNER_ERR_BG)
            lbl = self._banner_label[key]
            lbl.config(bg=BANNER_ERR_BG, fg=BANNER_ERR_FG, text="✗  No results")
        self._set_tab_state(key, 'ok' if n > 0 else 'none')

    def _banner_ready(self, key):
        self._stop_spinner(key)
        pb = self._progress_bar[key]
        pb.stop()
        pb.grid_remove()
        outer = self._banner_outer[key]
        outer.config(bg=PANEL)
        lbl = self._banner_label[key]
        lbl.config(bg=PANEL, fg=BANNER_NS_FG, text="Ready")
        self._set_tab_state(key, None)

    def _banner_not_searched(self, key):
        self._stop_spinner(key)
        pb = self._progress_bar[key]
        pb.stop()
        pb.grid_remove()
        outer = self._banner_outer[key]
        outer.config(bg=BANNER_NS_BG)
        lbl = self._banner_label[key]
        lbl.config(bg=BANNER_NS_BG, fg=BANNER_NS_FG, text="Not searched")
        self._set_tab_state(key, None)

    def _banner_unavailable(self, key):
        """Show when a catalog's data source is confirmed inaccessible."""
        self._stop_spinner(key)
        pb = self._progress_bar[key]
        pb.stop()
        pb.grid_remove()
        outer = self._banner_outer[key]
        outer.config(bg=BANNER_NS_BG)
        lbl = self._banner_label[key]
        lbl.config(bg=BANNER_NS_BG, fg=BANNER_NS_FG, text="⚠  Catalog N/A")
        self._set_tab_state(key, 'none')
        self._on_query_complete()

    def _banner_error(self, key, msg):
        self._stop_spinner(key)
        pb = self._progress_bar[key]
        pb.stop()
        pb.grid_remove()
        outer = self._banner_outer[key]
        outer.config(bg=BANNER_ERR_BG)
        lbl = self._banner_label[key]
        # Truncate long error messages
        short_msg = msg[:80] + '...' if len(msg) > 80 else msg
        lbl.config(bg=BANNER_ERR_BG, fg=BANNER_ERR_FG, text=f"✗  Error: {short_msg}")
        self._set_tab_state(key, 'err')
        self._on_query_complete()

    # ──────────────────────────────────────────────────────────
    # Mode toggle
    # ──────────────────────────────────────────────────────────

    def _toggle_mode(self):
        mode = self._mode_var.get()
        if mode == 'name':
            self._name_entry.config(state='normal')
            self._name_hint.config(fg=BANNER_NS_FG)
            self._ra_entry.config(state='disabled')
            self._dec_entry.config(state='disabled')
            self._radius_entry.config(state='normal')   # always editable
        else:
            self._name_entry.config(state='disabled')
            self._name_hint.config(fg='#555577')
            self._ra_entry.config(state='normal')
            self._dec_entry.config(state='normal')
            self._radius_entry.config(state='normal')

    # ──────────────────────────────────────────────────────────
    # Query execution
    # ──────────────────────────────────────────────────────────

    def _get_filters(self):
        def _f(var):
            v = var.get().strip()
            return _try_float(v)

        return {
            'period_min': _f(self._period_min_var),
            'period_max': _f(self._period_max_var),
            'mag_min':    _f(self._mag_min_var),
            'mag_max':    _f(self._mag_max_var),
            'otype':      self._otype_var.get(),
        }

    def _get_vsx_filters(self):
        """Parse VSX filter fields from the left-panel UI."""
        def _f(var):
            v = var.get().strip()
            return _try_float(v)
        return {
            'vartype':    self._vsx_vartype_var.get().strip(),
            'period_min': _f(self._vsx_period_min_var),
            'period_max': _f(self._vsx_period_max_var),
            'mag_min':    _f(self._vsx_mag_min_var),
            'mag_max':    _f(self._vsx_mag_max_var),
            'amp_min':    _f(self._vsx_amp_min_var),
        }

    def _get_wds_filters(self):
        """Parse WDS filter fields from the left-panel UI.
        Returns a dict; any field that is blank or unparseable is None (= no filter)."""
        def _f(var):
            v = var.get().strip()
            return _try_float(v)
        def _i(var):
            v = var.get().strip()
            try:
                return int(v) if v else None
            except ValueError:
                return None
        def _ra(var):
            """RA entered in decimal hours (e.g. 14.0); convert to degrees."""
            v = var.get().strip()
            try:
                return float(v) * 15.0 if v else None
            except ValueError:
                return None
        def _dec(var):
            """Dec entered in decimal degrees (e.g. -30.5)."""
            v = var.get().strip()
            try:
                return float(v) if v else None
            except ValueError:
                return None

        return {
            'ra_from':   _ra(self._wds_ra_from_var),
            'ra_to':     _ra(self._wds_ra_to_var),
            'dec_from':  _dec(self._wds_dec_from_var),
            'dec_to':    _dec(self._wds_dec_to_var),
            'sep_min':   _f(self._wds_sep_min_var),
            'sep_max':   _f(self._wds_sep_max_var),
            'mag1_min':  _f(self._wds_mag1_min_var),
            'mag1_max':  _f(self._wds_mag1_max_var),
            'mag2_min':  _f(self._wds_mag2_min_var),
            'mag2_max':  _f(self._wds_mag2_max_var),
            'pa_min':    _f(self._wds_pa_min_var),
            'pa_max':    _f(self._wds_pa_max_var),
            'nobs_min':  _i(self._wds_nobs_min_var),
            'year_from': _i(self._wds_year_from_var),
            'year_to':   _i(self._wds_year_to_var),
        }

    def _run_query(self):
        if self._batch_index >= 0:
            if not messagebox.askyesno("Clear Batch",
                    "Starting a manual search will discard the current batch. Continue?"):
                return
            self._close_batch(confirm=False)

        mode = self._mode_var.get()
        flt  = self._get_filters()

        if mode == 'name':
            name = self._name_var.get().strip()
            if not name:
                messagebox.showwarning("Input Required", "Please enter a star name.")
                return
            history = [n for n in self._cfg.get('name_history', []) if n != name]
            history.insert(0, name)
            history = history[:5]
            self._cfg['name_history'] = history
            _save_config({'name_history': history})
            self._name_entry['values'] = history
            ra_deg = dec_deg = None
            try:
                radius = float(self._radius_var.get().strip())
            except (ValueError, TypeError):
                radius = 1.0
        else:
            ra_str     = self._ra_var.get().strip()
            dec_str    = self._dec_str = self._dec_var.get().strip()
            radius_str = self._radius_var.get().strip()
            if not ra_str or not dec_str:
                # Allow proceeding without a center point when a catalog can supply
                # its own search constraint without needing RA/Dec.
                # WDS: RA/Dec range filters act as a sky-area scan.
                # SIMBAD: period/mag/otype filters alone are sufficient for a filter-only scan.
                # All other catalogs are gracefully skipped in this mode.
                wds_flt_pre = self._get_wds_filters()
                wds_has_range = any(wds_flt_pre.get(k) is not None
                                    for k in ('ra_from', 'ra_to', 'dec_from', 'dec_to'))
                wds_ok = self._src_vars.get('wds', tk.BooleanVar()).get() and wds_has_range

                simbad_flt_pre = self._get_filters()
                simbad_has_filter = (
                    simbad_flt_pre.get('period_min') is not None or
                    simbad_flt_pre.get('period_max') is not None or
                    simbad_flt_pre.get('mag_min')    is not None or
                    simbad_flt_pre.get('mag_max')    is not None or
                    simbad_flt_pre.get('otype', 'All') not in ('', 'All')
                )
                simbad_ok = (self._src_vars.get('simbad', tk.BooleanVar(value=True)).get()
                             and simbad_has_filter)

                if not (wds_ok or simbad_ok):
                    messagebox.showwarning("Input Required", "Please enter RA and Dec.")
                    return
                ra_deg = dec_deg = None
            else:
                ra_deg = parse_ra(ra_str)
                dec_deg = parse_dec(dec_str)
                if ra_deg is None or dec_deg is None:
                    messagebox.showerror("Parse Error", "Could not parse RA or Dec. Please check format.")
                    return
            try:
                radius = float(radius_str)
            except ValueError:
                radius = 30.0
            _save_config({'last_radius': radius_str})
            name = None

        self._fire_query(mode, name, ra_deg, dec_deg, radius, flt)

    def _fire_query(self, mode, name, ra_deg, dec_deg, radius, flt=None, gaia_extra=None):
        """Dispatch queries to all selected data sources."""
        if flt is None:
            flt = self._get_filters()
        if gaia_extra is None:
            gaia_extra = []
            for opt_key, _, col_list in GAIA_PARAM_OPTS:
                if self._gaia_param_vars[opt_key].get():
                    gaia_extra.extend(col_list)

        self._query_stop.clear()
        self._set_status("Running query...")
        self._resolved_var.set('')
        self._last_query_mode = mode
        self._wildcard_mode = (mode == 'name' and bool(name) and '*' in name)
        if self._wildcard_mode:
            self._resolved_var.set("Wildcard search — up to 100 results per source")

        # Count threads about to be fired (for batch completion tracking)
        pending = 0
        for key, label, cols in self.TABS:
            if key in self.SUBTAB_GROUPS:
                pending += sum(1 for vk, _, _ in self.SUBTAB_GROUPS[key]
                               if self._src_vars.get(vk, tk.BooleanVar(value=True)).get())
            elif self._src_vars.get(key, tk.BooleanVar(value=True)).get():
                pending += 1
        self._query_pending = pending
        if pending > 0:
            self._global_pb.start(15)
            if self._run_btn:
                self._run_btn.config(text="⬛  Stop Query", style='Stop.TButton',
                                     command=self._stop_query)

        for key, label, cols in self.TABS:
            if key in self.SUBTAB_GROUPS:
                for vk, vlabel, _ in self.SUBTAB_GROUPS[key]:
                    if not self._src_vars.get(vk, tk.BooleanVar(value=True)).get():
                        self._clear_tab(vk)
                        self._banner_not_searched(vk)
                        self._update_tab_text(vk, vlabel, None)
                    else:
                        self._clear_tab(vk, silent=True)
                        self._banner_working(vk)
                        self._update_tab_text(vk, vlabel, None)
                        threading.Thread(
                            target=self._query_worker,
                            args=(vk, vlabel, mode, name, ra_deg, dec_deg, radius, flt, gaia_extra),
                            daemon=True,
                        ).start()
            else:
                if not self._src_vars.get(key, tk.BooleanVar(value=True)).get():
                    self._clear_tab(key)
                    self._banner_not_searched(key)
                    self._update_tab_text(key, label, None)
                else:
                    self._clear_tab(key, silent=True)
                    self._banner_working(key)
                    self._update_tab_text(key, label, None)
                    threading.Thread(
                        target=self._query_worker,
                        args=(key, label, mode, name, ra_deg, dec_deg, radius, flt, gaia_extra),
                        daemon=True,
                    ).start()

    def _query_worker(self, key, label, mode, name, ra_deg, dec_deg, radius, flt, gaia_extra=None):
        # If stop was requested before this thread got the chance to run, cancel immediately.
        if self._query_stop.is_set():
            self.after(0, self._banner_not_searched, key)
            self.after(0, self._update_tab_text, key, label, None)
            self.after(0, self._on_query_complete)
            return

        pm  = flt['period_min']
        pM  = flt['period_max']
        mm  = flt['mag_min']
        mM  = flt['mag_max']
        ot  = flt['otype']

        # Coords mode was allowed through with ra_deg=None when a catalog can supply
        # its own search constraint (WDS RA/Dec range filters; SIMBAD period/mag/otype filters).
        # Skip all other catalogs gracefully so they show "not searched" rather than crashing.
        if mode == 'coords' and ra_deg is None:
            simbad_has_filter = (pm is not None or pM is not None or
                                 mm is not None or mM is not None or
                                 (ot and ot != 'All'))
            if key == 'simbad' and simbad_has_filter:
                pass   # runs with filter-only ADQL (no spatial constraint)
            elif key == 'wds':
                # Only run WDS if it has its own RA/Dec range filters.
                # Without them, _wds_adql_with_filters() produces no WHERE clause
                # and returns all 157k+ WDS objects.
                wds_flt_chk = self._get_wds_filters()
                wds_has_range = any(wds_flt_chk.get(k) is not None
                                    for k in ('ra_from', 'ra_to', 'dec_from', 'dec_to'))
                if not wds_has_range:
                    self.after(0, self._banner_not_searched, key)
                    self.after(0, self._update_tab_text, key, label, None)
                    self.after(0, self._on_query_complete)
                    return
            else:
                self.after(0, self._banner_not_searched, key)
                self.after(0, self._update_tab_text, key, label, None)
                self.after(0, self._on_query_complete)
                return

        if mode == 'name':
            _log.info(f'QUERY {key} | name={name!r} | radius={radius} arcmin')
        elif ra_deg is not None:
            _log.info(f'QUERY {key} | coords=({ra_deg:.5f}, {dec_deg:.5f}) | radius={radius} arcmin')
        elif key == 'simbad':
            _log.info(f'QUERY {key} | filter-only scan (period/mag/otype, no coords)')
        else:
            _log.info(f'QUERY {key} | WDS sky-area scan (RA/Dec range filters)')

        def status_cb(msg):
            self.after(0, self._set_status, msg)

        try:
            if key == 'simbad':
                if mode == 'name':
                    results = query_simbad_by_name(name, pm, pM, mm, mM, status_cb, otype_filter=ot)
                elif ra_deg is None:
                    results = query_simbad_no_coords(ot, pm, pM, mm, mM, status_cb)
                else:
                    results = query_simbad(ra_deg, dec_deg, radius, ot, pm, pM, mm, mM, status_cb)

            elif key == 'vsx':
                vsx_flt = self._get_vsx_filters()
                if mode == 'name':
                    results = query_vsx_by_name(
                        name,
                        vsx_flt['period_min'], vsx_flt['period_max'],
                        vsx_flt['mag_min'],    vsx_flt['mag_max'],
                        vsx_flt['amp_min'],    vsx_flt['vartype'],
                        status_cb)
                else:
                    results = query_vsx(
                        ra_deg, dec_deg, radius,
                        vsx_flt['period_min'], vsx_flt['period_max'],
                        vsx_flt['mag_min'],    vsx_flt['mag_max'],
                        vsx_flt['amp_min'],    vsx_flt['vartype'],
                        status_cb)

            elif key == 'tmass':
                if mode == 'name':
                    results = query_tmass_by_name(name, radius, status_cb)
                else:
                    results = query_tmass(ra_deg, dec_deg, radius, status_cb)

            elif key == 'wise':
                if mode == 'name':
                    results = query_wise_by_name(name, radius, status_cb)
                else:
                    results = query_wise(ra_deg, dec_deg, radius, status_cb)

            elif key == 'apass':
                if mode == 'name':
                    results = query_apass_by_name(name, radius, status_cb)
                else:
                    results = query_apass(ra_deg, dec_deg, radius, status_cb)

            elif key == 'tycho2':
                if mode == 'name':
                    results = query_tycho2_by_name(name, radius, status_cb)
                else:
                    results = query_tycho2(ra_deg, dec_deg, radius, status_cb)

            elif key == 'wds':
                wds_flt = self._get_wds_filters()
                has_sky_area = (wds_flt.get('ra_from')  is not None or
                                wds_flt.get('ra_to')    is not None or
                                wds_flt.get('dec_from') is not None or
                                wds_flt.get('dec_to')   is not None)
                if has_sky_area:
                    # RA/Dec range filter defines the spatial constraint directly —
                    # no center point or cone radius needed.
                    results = query_wds(None, None, None, status_cb, wds_flt=wds_flt)
                elif mode == 'name':
                    results = query_wds_by_name(name, radius, status_cb, wds_flt=wds_flt)
                else:
                    results = query_wds(ra_deg, dec_deg, radius, status_cb, wds_flt=wds_flt)

            elif key == 'orb6':
                if mode == 'name':
                    results = query_orb6_by_name(name, radius, status_cb)
                else:
                    results = query_orb6(ra_deg, dec_deg, radius, status_cb)

            elif key == 'gaia':
                if mode == 'name':
                    results = query_gaia_by_name(name, radius, status_cb, extra_cols=gaia_extra)
                else:
                    results = query_gaia(ra_deg, dec_deg, radius, status_cb, extra_cols=gaia_extra)

            elif key == 'gaia4':
                if mode == 'name':
                    results = query_gaia4_by_name(name, radius, status_cb, extra_cols=gaia_extra)
                else:
                    results = query_gaia4(ra_deg, dec_deg, radius, status_cb, extra_cols=gaia_extra)

            elif key == 'nea':
                if mode == 'name':
                    results = query_nea_by_name(name, status_cb)
                else:
                    results = query_nea(ra_deg, dec_deg, radius, status_cb)
                _log.info(f'RESULT nea | {len(results)} result(s)')
                self.after(0, self._populate_nea, results)
                self.after(0, self._update_tab_text, 'nea', 'NEA', len(results))
                return

            # ── New VizieR / IRSA catalogs (v1.4.0) ──
            elif key == 'asassn':
                if mode == 'name':
                    results = query_asassn_by_name(name, radius, status_cb)
                else:
                    results = query_asassn(ra_deg, dec_deg, radius, status_cb) if ra_deg is not None else []
            elif key == 'panstarrs':
                if mode == 'name':
                    results = query_panstarrs_by_name(name, radius, status_cb)
                else:
                    results = query_panstarrs(ra_deg, dec_deg, radius, status_cb) if ra_deg is not None else []
            elif key == 'skymapper':
                if mode == 'name':
                    results = query_skymapper_by_name(name, radius, status_cb)
                else:
                    results = query_skymapper(ra_deg, dec_deg, radius, status_cb) if ra_deg is not None else []
            elif key == 'sdss':
                if mode == 'name':
                    results = query_sdss_by_name(name, radius, status_cb)
                else:
                    results = query_sdss(ra_deg, dec_deg, radius, status_cb) if ra_deg is not None else []
            elif key == 'galex':
                if mode == 'name':
                    results = query_galex_by_name(name, radius, status_cb)
                else:
                    results = query_galex(ra_deg, dec_deg, radius, status_cb) if ra_deg is not None else []
            elif key == 'rosat':
                if mode == 'name':
                    results = query_rosat_by_name(name, radius, status_cb)
                else:
                    results = query_rosat(ra_deg, dec_deg, radius, status_cb) if ra_deg is not None else []
            elif key == 'ztf':
                if mode == 'name':
                    results = query_ztf_by_name(name, radius, status_cb)
                else:
                    results = query_ztf(ra_deg, dec_deg, radius, status_cb) if ra_deg is not None else []
            elif key == 'tesstoi':
                if mode == 'name':
                    results = query_tess_toi_by_name(name, status_cb)
                else:
                    results = query_tess_toi(ra_deg, dec_deg, radius, status_cb) if ra_deg is not None else []
            elif key == 'keplerkoi':
                if mode == 'name':
                    results = query_kepler_koi_by_name(name, status_cb)
                else:
                    results = query_kepler_koi(ra_deg, dec_deg, radius, status_cb) if ra_deg is not None else []
            elif key == 'tesstlc':
                if mode == 'name':
                    results = query_tess_tic_by_name(name, radius, status_cb)
                else:
                    results = query_tess_tic(ra_deg, dec_deg, radius, status_cb) if ra_deg is not None else []
            elif key == 'exofop':
                if mode == 'name':
                    results = query_exofop_by_name(name, status_cb)
                else:
                    results = query_exofop(ra_deg, dec_deg, radius, status_cb) if ra_deg is not None else []
            elif key == 'lamost':
                if mode == 'name':
                    results = query_lamost_by_name(name, radius, status_cb)
                else:
                    results = query_lamost(ra_deg, dec_deg, radius, status_cb) if ra_deg is not None else []

            else:
                results = []

            _log.info(f'RESULT {key} | {len(results)} result(s)')
            self.after(0, self._populate, key, results)
            self.after(0, self._update_tab_text, key, label, len(results))

        except CatalogUnavailableError as e:
            _log.info(f'UNAVAILABLE {key} | {e}')
            self.after(0, self._banner_unavailable, key)
            self.after(0, self._update_tab_text, key, label, 0)

        except Exception as e:
            _log.error(f'ERROR {key} | {type(e).__name__}: {e}', exc_info=True)
            self.after(0, self._banner_error, key, str(e))
            self.after(0, self._update_tab_text, key, label, 0)
            self.after(0, self._set_status, f"Error querying {label}: {e}")

    # ──────────────────────────────────────────────────────────
    # Populate / sort / clear
    # ──────────────────────────────────────────────────────────

    def _populate(self, key, results):
        self._results[key] = results
        self._refresh_tree(key)
        self._banner_done(key, len(results))
        self._set_status(f"{key.upper()}: {len(results)} result(s) loaded.")
        if key == 'simbad' and getattr(self, '_last_query_mode', '') == 'name' and results:
            if not self._wildcard_mode:
                main_id = results[0].get('Name', '')
                if main_id:
                    self._resolved_var.set(f"SIMBAD → {main_id}")
        if key == 'simbad' and results and not getattr(self, '_wildcard_mode', False):
            for result_row in results[:10]:
                mid = result_row.get('Name', '')
                if mid and result_row.get('_extended_detail') is None:
                    result_row['_extended_detail'] = '_fetching'
                    threading.Thread(
                        target=self._fetch_simbad_detail,
                        args=(mid, '', result_row),
                        daemon=True,
                    ).start()
        self._auto_size_pane()
        if len(results) == 1:
            tree = self._trees[key]
            children = tree.get_children()
            if children:
                tree.selection_set(children[0])
                tree.focus(children[0])
                try:
                    active = self._active_tab_key()
                except Exception:
                    active = None
                if active == key:
                    self._show_row_detail(key, 0)
        self._on_query_complete()

    def _populate_nea(self, results):
        """Populate the NEA treeview."""
        self._results['nea'] = results
        self._refresh_tree('nea')
        n = len(results)
        self._banner_done('nea', n)
        self._set_status(f"NEA: {n} planet(s) found.")
        self._auto_size_pane()
        if n == 1 and self._active_tab_key() == 'nea':
            tree = self._trees['nea']
            children = tree.get_children()
            if children:
                tree.selection_set(children[0])
                tree.focus(children[0])
                self._show_row_detail('nea', 0)
        self._on_query_complete()

    def _refresh_tree(self, key):
        tree = self._trees[key]
        cols = self._tab_cols[key]
        col_ids = [c[0] for c in cols]

        tree.delete(*tree.get_children())

        results = self._results[key]
        for i, row in enumerate(results):
            values = [row.get(cid, '') for cid in col_ids]
            tag = 'odd' if i % 2 == 1 else 'even'
            tree.insert('', 'end', iid=str(i), values=values, tags=(tag,))
        self._autosize_columns(key)

    def _autosize_columns(self, key):
        """Widen (or narrow) each results column to fit its heading and the
        longest value, so nothing is cut off.  Measures at most the first
        500 rows to stay quick on large results."""
        tree = self._trees[key]
        cols = self._tab_cols[key]
        if not hasattr(self, '_tree_fonts'):
            self._tree_fonts = (tkfont.Font(family=UI_FONT, size=TREE_FONT_SIZE),
                                tkfont.Font(family=UI_FONT, size=11, weight='bold'))
        f_row, f_head = self._tree_fonts
        rows = self._results.get(key) or []
        for cid, cheader, cwidth in cols:
            w = f_head.measure(cheader) + 30          # room for a sort arrow
            for row in rows[:500]:
                v = row.get(cid, '')
                if v:
                    w = max(w, f_row.measure(str(v)) + 24)
            if not rows:
                w = max(w, cwidth)
            tree.column(cid, width=w, minwidth=50, stretch=False)

    def _clear_tab(self, key, silent=False):
        tree = self._trees[key]
        tree.delete(*tree.get_children())
        self._results[key] = []
        self._sort_col[key] = None
        self._sort_asc[key] = True
        # Reset headings (remove sort arrows)
        for cid, cheader, _ in self._tab_cols[key]:
            self._trees[key].heading(cid, text=cheader)
        # Clear detail
        self._set_detail('')
        if not silent:
            self._banner_ready(key)

    def _clear_all(self):
        for key, label, cols in self.TABS:
            if key in self.SUBTAB_GROUPS:
                for vk, vlabel, _ in self.SUBTAB_GROUPS[key]:
                    self._clear_tab(vk)
                    self._update_tab_text(vk, vlabel, None)
            else:
                self._clear_tab(key)
                self._update_tab_text(key, label, None)
        self._set_status("Results cleared.")

    def _sort(self, key, col):
        if self._sort_col[key] == col:
            self._sort_asc[key] = not self._sort_asc[key]
        else:
            self._sort_col[key] = col
            self._sort_asc[key] = True

        asc = self._sort_asc[key]
        is_numeric = col in NUMERIC_COLS

        def sort_key(row):
            val = row.get(col, '')
            if is_numeric:
                try:
                    return (0, float(val))
                except (ValueError, TypeError):
                    return (1, 0.0)  # empty/invalid sorts last
            else:
                return (0 if val else 1, str(val).lower())

        self._results[key].sort(key=sort_key, reverse=not asc)
        self._refresh_tree(key)

        # Update headings to show sort arrow
        for cid, cheader, _ in self._tab_cols[key]:
            if cid == col:
                arrow = '▲' if asc else '▼'
                self._trees[key].heading(cid, text=f"{cheader} {arrow}")
            else:
                self._trees[key].heading(cid, text=cheader)

    # ── Tab status dots ──────────────────────────────────────
    # amber = still searching, green = results, grey = no results / N/A,
    # red = failed, none (transparent) = not searched.  A group tab shows the
    # most urgent state of its catalogs and how many are still running.
    _TAB_DOT_COLORS = {'run': '#E8A33D', 'ok': '#5FBF6F', 'none': '#7A7F95',
                       'err': '#E05A5A', None: None}
    _TAB_STATE_RANK = ('run', 'err', 'ok', 'none')

    def _tab_dot(self, state):
        if not hasattr(self, '_tab_dots'):
            self._tab_dots = {}
            size, r = 12, 4.5
            for st, color in self._TAB_DOT_COLORS.items():
                img = tk.PhotoImage(width=size, height=size)   # transparent
                if color:
                    c = (size - 1) / 2.0
                    for yy in range(size):
                        for xx in range(size):
                            if (xx - c) ** 2 + (yy - c) ** 2 <= r * r:
                                img.put(color, (xx, yy))
                self._tab_dots[st] = img
        return self._tab_dots.get(state, self._tab_dots[None])

    def _set_tab_state(self, key, state):
        if not hasattr(self, '_tab_state'):
            self._tab_state = {}
        self._tab_state[key] = state
        try:
            self._refresh_tab_indicators()
        except Exception as exc:
            _log.debug(f'tab indicator refresh failed: {exc}')

    def _refresh_tab_indicators(self):
        states = getattr(self, '_tab_state', {})
        nb = self._notebook
        for i, (k, lbl, _) in enumerate(self.TABS):
            subtabs = self.SUBTAB_GROUPS.get(k)
            if subtabs:
                sub_nb = self._sub_notebooks.get(k)
                sub_states = []
                for j, (sk, _, _) in enumerate(subtabs):
                    st = states.get(sk)
                    sub_states.append(st)
                    if sub_nb is not None:
                        sub_nb.tab(j, image=self._tab_dot(st), compound='left')
                group = next((s for s in self._TAB_STATE_RANK if s in sub_states), None)
                total = sum(len(self._results.get(sk) or []) for sk, _, _ in subtabs)
                running = sub_states.count('run')
                raw = lbl if total == 0 else f"{lbl} ({total})"
                if running:
                    raw += f" · {running} running"
                nb.tab(i, text=raw.ljust(16), image=self._tab_dot(group), compound='left')
            else:
                nb.tab(i, image=self._tab_dot(states.get(k)), compound='left')

    def _update_tab_text(self, key, base_label, n):
        def _tab_text(text, min_w):
            return text.ljust(min_w)

        # Check if this key belongs to a sub-tab group
        for outer_key, subtabs in self.SUBTAB_GROUPS.items():
            if any(k == key for k, _, _ in subtabs):
                sub_nb = self._sub_notebooks.get(outer_key)
                if sub_nb:
                    for i, (k, lbl, _) in enumerate(subtabs):
                        if k == key:
                            raw = lbl if n is None else f"{lbl} ({n})"
                            sub_nb.tab(i, text=_tab_text(raw, 14))
                            break
                # Outer tab: total count + running count + status dot
                self._refresh_tab_indicators()
                return

        # Plain main tab (SIMBAD, Gaia DR3)
        nb = self._notebook
        for i, (k, lbl, _) in enumerate(self.TABS):
            if k == key:
                raw = base_label if n is None else f"{base_label} ({n})"
                nb.tab(i, text=_tab_text(raw, 16))
                break

    def _active_tab_key(self):
        nb = self._notebook
        idx = nb.index(nb.select())
        key = self.TABS[idx][0]
        if key in self.SUBTAB_GROUPS:
            sub_nb = self._sub_notebooks.get(key)
            if sub_nb is not None:
                try:
                    sub_idx = sub_nb.index(sub_nb.select())
                    return self.SUBTAB_GROUPS[key][sub_idx][0]
                except Exception:
                    return self.SUBTAB_GROUPS[key][0][0]
        return key

    # ──────────────────────────────────────────────────────────
    # Detail panel
    # ──────────────────────────────────────────────────────────

    def _set_detail(self, text):
        self._detail_text.config(state='normal')
        self._detail_text.delete('1.0', 'end')
        if text:
            self._detail_text.insert('1.0', text)
        self._detail_text.config(state='disabled')

    def _show_row_detail(self, key, idx):
        if idx >= len(self._results[key]):
            return
        row = self._results[key][idx]
        basic_text = self._format_detail(key, row)
        if key == 'simbad':
            self._active_simbad_row = row
            cached = row.get('_extended_detail')
            if isinstance(cached, dict):
                self._render_simbad_detail(row)
            elif cached == '_fetching':
                self._set_detail(basic_text + "\n\n  Loading extended data…")
            else:
                self._set_detail(basic_text + "\n\n  Loading extended data…")
                main_id = row.get('Name', '')
                if main_id:
                    threading.Thread(
                        target=self._fetch_simbad_detail,
                        args=(main_id, basic_text, row),
                        daemon=True,
                    ).start()
        elif key == 'nea':
            self._active_simbad_row = None
            self._render_nea_detail(row)
        elif key == 'vsx':
            self._active_simbad_row = None
            self._active_vsx_row    = row
            self._render_vsx_detail(row)
        elif key in self._VIZIER_CAT_REFS or key == 'gaia4':
            self._active_simbad_row = None
            self._render_vizier_detail(key, row)
        else:
            self._active_simbad_row = None
            self._set_detail(basic_text)

    def _on_double_click(self, key, event):
        """Called on <<TreeviewSelect>> (single click)."""
        try:
            if self._active_tab_key() != key:
                return   # selection change on a background tab — ignore
        except Exception:
            pass
        tree = self._trees[key]
        sel  = tree.selection()
        if not sel:
            return
        try:
            idx = int(sel[0])
        except ValueError:
            return
        self._show_row_detail(key, idx)

    def _on_subtab_changed(self, outer_key, event=None):
        """Update detail panel when the user switches sub-tabs in any group tab."""
        self.after(10, self._auto_size_pane)
        sub_nb = self._sub_notebooks.get(outer_key)
        if sub_nb is None:
            return
        subtabs = self.SUBTAB_GROUPS[outer_key]
        try:
            sub_idx = sub_nb.index(sub_nb.select())
            key = subtabs[sub_idx][0]
        except Exception:
            return
        tree = self._trees[key]
        sel  = tree.selection()
        if sel:
            try:
                self._show_row_detail(key, int(sel[0]))
            except (ValueError, IndexError):
                self._set_detail('')
        elif len(self._results[key]) == 1:
            children = tree.get_children()
            if children:
                tree.selection_set(children[0])
                self._show_row_detail(key, 0)
        else:
            self._set_detail('')

    def _on_tab_changed(self, event=None):
        """Update detail panel when the user switches tabs."""
        self.after(10, self._auto_size_pane)
        try:
            nb  = self._notebook
            idx = nb.index(nb.select())
            key = self.TABS[idx][0]
        except Exception:
            return
        if key in self.SUBTAB_GROUPS:
            self._on_subtab_changed(key)
            return
        tree = self._trees[key]
        sel  = tree.selection()
        if sel:
            try:
                self._show_row_detail(key, int(sel[0]))
            except (ValueError, IndexError):
                self._set_detail('')
        elif len(self._results[key]) == 1:
            children = tree.get_children()
            if children:
                tree.selection_set(children[0])
                self._show_row_detail(key, 0)
        else:
            self._set_detail('')

    def _fetch_simbad_detail(self, main_id, basic_text, result_row=None):
        """Background: fetch extended SIMBAD data and store as raw data dict."""
        safe_id = main_id.replace("'", "''")
        params_base = {'REQUEST': 'doQuery', 'LANG': 'ADQL', 'FORMAT': 'json'}

        def _q(adql):
            try:
                r = _simbad_post(
                               data={**params_base, 'QUERY': adql}, timeout=30)
                if not r.ok:
                    import re as _re
                    _msg = _re.search(r'value="ERROR">(.*?)</INFO>', r.text or '', _re.S)
                    _log.warning(f'  ↳ SIMBAD detail HTTP {r.status_code}: '
                                 f'{(_msg.group(1).strip() if _msg else r.text[:120]).strip()}')
                    return []
                return r.json().get('data', [])
            except Exception as _exc:
                _log.warning(f'  ↳ SIMBAD detail exception: {_exc}')
                return []

        adql_ext = f"""
SELECT b.sp_type, b.plx_value, b.plx_err, b.pmra, b.pmdec,
       b.rvz_radvel, b.rvz_err, b.nbref
FROM basic b
WHERE b.main_id = '{safe_id}'
""".strip()

        adql_flux = f"""
SELECT m.filter, m.flux, m.flux_err, m.bibcode
FROM flux m
JOIN basic b ON m.oidref = b.oid
WHERE b.main_id = '{safe_id}'
""".strip()

        adql_sptype = f"""
SELECT m.sptype, m.bibcode
FROM mesSpT m
JOIN basic b ON m.oidref = b.oid
WHERE b.main_id = '{safe_id}'
""".strip()

        adql_plx = f"""
SELECT m.plx, m.plx_err, m.bibcode
FROM mesPLX m
JOIN basic b ON m.oidref = b.oid
WHERE b.main_id = '{safe_id}'
""".strip()

        adql_pm = f"""
SELECT m.pmra, m.pmde, m.pmra_err, m.pmde_err, m.bibcode
FROM mesPM m
JOIN basic b ON m.oidref = b.oid
WHERE b.main_id = '{safe_id}'
""".strip()

        adql_rv = f"""
SELECT m.velvalue, m.veltype, m.meanerror, m.bibcode
FROM mesVelocities m
JOIN basic b ON m.oidref = b.oid
WHERE b.main_id = '{safe_id}'
""".strip()

        adql_feh = f"""
SELECT m.teff, m.log_g, m.fe_h, m.bibcode
FROM mesFe_H m
JOIN basic b ON m.oidref = b.oid
WHERE b.main_id = '{safe_id}'
""".strip()

        adql_rot = f"""
SELECT m.vsini, m.vsini_err, m.bibcode
FROM mesRot m
JOIN basic b ON m.oidref = b.oid
WHERE b.main_id = '{safe_id}'
""".strip()

        adql_dist = f"""
SELECT m.dist, m.plus_err, m.unit, m.bibcode
FROM mesDistance m
JOIN basic b ON m.oidref = b.oid
WHERE b.main_id = '{safe_id}'
""".strip()

        adql_ident = f"""
SELECT i.id FROM ident i
JOIN basic b ON i.oidref = b.oid
WHERE b.main_id = '{safe_id}'
""".strip()

        ext_data    = _q(adql_ext)
        flux_data   = _q(adql_flux)
        sptype_data = _q(adql_sptype)
        plx_data    = _q(adql_plx)
        pm_data     = _q(adql_pm)
        rv_data     = _q(adql_rv)
        feh_data    = _q(adql_feh)
        rot_data    = _q(adql_rot)
        dist_data   = _q(adql_dist)
        ident_data  = _q(adql_ident)

        # Full bibliography + titles via ref + has_ref TAP join
        # (r.oidbib links ref → has_ref.oidbibref; r.oidbibref does NOT exist)
        refs_set   = set()
        ref_titles = {}
        _adql_refs = (
            f"SELECT r.bibcode, r.title "
            f"FROM ref r "
            f"JOIN has_ref h ON r.oidbib = h.oidbibref "
            f"JOIN basic b ON h.oidref = b.oid "
            f"WHERE b.main_id = '{safe_id}'"
        )
        for _row in _q(_adql_refs):
            if _row[0]:
                _bc = str(_row[0]).strip()
                refs_set.add(_bc)
                if _row[1]:
                    ref_titles[_bc] = str(_row[1]).strip()

        if not refs_set:
            # Fallback: ASCII scrape (no titles)
            _BIBPAT = re.compile(r'[12]\d{3}[A-Za-z&][A-Za-z0-9&.]{13}[A-Z]')
            try:
                _simid_resp = _simbad_request(
                    'GET',
                    "/simbad/sim-id"
                    f"?output.format=ASCII&Ident={urllib.parse.quote(main_id)}",
                    timeout=20
                )
                _simid_resp.raise_for_status()
                refs_set = set(_BIBPAT.findall(_simid_resp.text))
            except Exception:
                pass
        refs_set.discard('')

        # nbref from basic
        nbref = None
        if ext_data and ext_data[0][7] is not None:
            try:
                nbref = int(ext_data[0][7])
            except (ValueError, TypeError):
                pass

        # Parse spectral type measurements
        sptype_rows = []
        for r in sptype_data:
            sp = str(r[0]).strip() if r[0] else None
            bc = str(r[1]).strip() if r[1] else None
            if sp:
                sptype_rows.append((sp, bc))

        # Parse parallax measurements (sorted best-first by plx_err)
        plx_rows = []
        for r in plx_data:
            try:
                plx  = _rf(r[0])
                err  = _rf(r[1]) if r[1] is not None else None
                bc   = str(r[2]).strip() if r[2] else None
                dist = 1000.0 / plx if plx > 0 else None
                plx_rows.append((plx, err, dist, bc))
            except (ValueError, TypeError):
                pass

        # Parse proper motion measurements
        pm_rows = []
        for r in pm_data:
            try:
                pmra = _rf(r[0]);  pmde = _rf(r[1])
                era  = _rf(r[2]) if r[2] is not None else None
                ede  = _rf(r[3]) if r[3] is not None else None
                bc   = str(r[4]).strip() if r[4] else None
                pm_rows.append((pmra, pmde, era, ede, bc))
            except (ValueError, TypeError):
                pass

        # Parse radial velocity measurements
        rv_rows = []
        for r in rv_data:
            try:
                vel   = _rf(r[0])
                vtype = str(r[1]).strip() if r[1] else ''
                err   = _rf(r[2]) if r[2] is not None else None
                bc    = str(r[3]).strip() if r[3] else None
                rv_rows.append((vel, vtype, err, bc))
            except (ValueError, TypeError):
                pass

        # Parse individual flux measurements (filter, flux, err, bibcode)
        flux_rows = []
        for r in flux_data:
            try:
                band = str(r[0]).strip() if r[0] else None
                val  = _rf(r[1]) if r[1] is not None else None
                err  = _rf(r[2]) if r[2] is not None else None
                bc   = str(r[3]).strip() if r[3] else None
                if band and val is not None:
                    flux_rows.append((band, val, err, bc))
            except (ValueError, TypeError):
                pass

        # Parse mesFe_H
        fe_h_rows = []
        for r in feh_data:
            teff    = _rf(r[0]) if r[0] is not None else None
            log_g   = _rf(r[1]) if r[1] is not None else None
            fe_h    = _rf(r[2]) if r[2] is not None else None
            bibcode = str(r[3]).strip() if r[3] else None
            if any(v is not None for v in (teff, log_g, fe_h)):
                fe_h_rows.append((teff, log_g, fe_h, bibcode))

        # Parse mesRot
        rot_rows = []
        for r in rot_data:
            try:
                vsini = _rf(r[0]) if r[0] is not None else None
                err   = _rf(r[1]) if r[1] is not None else None
                bc    = str(r[2]).strip() if r[2] else None
                if vsini is not None:
                    rot_rows.append((vsini, err, bc))
            except (ValueError, TypeError):
                pass

        # Parse mesDistance
        dist_rows = []
        for r in dist_data:
            try:
                dist = _rf(r[0]) if r[0] is not None else None
                err  = _rf(r[1]) if r[1] is not None else None
                unit = str(r[2]).strip() if r[2] else 'pc'
                bc   = str(r[3]).strip() if r[3] else None
                if dist is not None:
                    dist_rows.append((dist, err, unit, bc))
            except (ValueError, TypeError):
                pass

        # Parse identifiers and refs
        identifiers = sorted({str(r[0]).strip() for r in ident_data if r[0]} - {''})
        refs = sorted(refs_set, reverse=True)

        data = {
            'nbref':       nbref,
            'sptype_rows': sptype_rows,
            'plx_rows':    plx_rows,
            'pm_rows':     pm_rows,
            'rv_rows':     rv_rows,
            'flux_rows':   flux_rows,
            'fe_h_rows':   fe_h_rows,
            'rot_rows':    rot_rows,
            'dist_rows':   dist_rows,
            'identifiers': identifiers,
            'refs':        refs,
            'ref_titles':  ref_titles,
        }

        if result_row is not None:
            result_row['_extended_detail'] = data
        self.after(0, self._render_simbad_detail, result_row)

    def _dash(self, val):
        return val if val else '—'

    def _gaia4_detail_lines(self, row, _fld, _meas):
        """Extra detail-panel sections for a Gaia DR4 row (sections with no
        data are omitted)."""
        g = row.get
        out = ['', _fld('Ref epoch', g('Epoch'))]
        if g('GRVS'):
            out.append(_fld('G_RVS mag', g('GRVS'), 'mag'))
        if g('VBroad'):
            out.append(_meas('Line broadening', 'VBroad', 'VBroadErr', 'km/s'))
        flags = [lbl for lbl, k in (('astrometry', 'UnrelAstro'), ('G photometry', 'UnrelGPhot'))
                 if str(g(k, '')).lower() == 'true']
        if flags:
            out.append(_fld('⚠ Unreliable', ', '.join(flags)))

        if any(g(k) for k in ('Teff', 'logg', 'MH', 'DistGSP', 'AG')):
            out += ['', '─── ASTROPHYSICAL PARAMETERS ───']
            if g('Teff'):    out.append(_fld('Teff', g('Teff'), 'K'))
            if g('logg'):    out.append(_fld('log g', g('logg')))
            if g('MH'):      out.append(_fld('[M/H]', g('MH'), 'dex'))
            if g('APOrigin'): out.append(_fld('Param source', g('APOrigin')))
            if g('DistGSP'): out.append(_fld('Distance (GSP)', g('DistGSP'), 'pc'))
            if g('AG'):      out.append(_fld('A_G', g('AG'), 'mag'))
            if g('EBPRP'):   out.append(_fld('E(BP-RP)', g('EBPRP'), 'mag'))

        if g('VarFlag') or g('VarClass'):
            out += ['', '─── VARIABILITY ───']
            out.append(_fld('Flag', g('VarFlag')))
            if g('VarClass'):
                out.append(_fld('Best class', g('VarClass')))
            if g('VarScore'):
                out.append(_fld('Score', g('VarScore')))

        if g('TrPeriod'):
            out += ['', '─── GAIA PLANETARY TRANSIT ───',
                    _fld('Period', g('TrPeriod'), 'd'),
                    _fld('Depth', g('TrDepth'), 'mmag'),
                    _fld('Duration', g('TrDur'), 'd'),
                    _fld('Ref time', g('TrRefTime'), 'd'),
                    _fld('N in transit', g('TrNIn'))]

        if g('ExoCandID'):
            out += ['', '─── GAIA EXOPLANET CANDIDATE ───',
                    _fld('Candidate ID', g('ExoCandID'))]
            if g('ExoConfID'):   out.append(_fld('Confirmed ID', g('ExoConfID')))
            if g('ExoKnown'):    out.append(_fld('Known system', g('ExoKnown')))
            if g('ExoOrigin'):   out.append(_fld('Origin', g('ExoOrigin')))
            if g('ExoSolution'): out.append(_fld('Solution', g('ExoSolution')))
            if g('ExoComments'): out.append(_fld('Comments', g('ExoComments')))

        if g('NSSType'):
            out += ['', '─── BINARY ORBIT (NSS) ───',
                    _fld('Solution', g('NSSType')),
                    _meas('Period', 'NSSPeriod', 'NSSPerErr', 'd')]
            if g('NSSEcc'): out.append(_meas('Eccentricity', 'NSSEcc', 'NSSEccErr', ''))
            if g('NSSK1'):  out.append(_fld('K1', g('NSSK1'), 'km/s'))
            if g('NSSq'):   out.append(_fld('Mass ratio', g('NSSq')))
            if g('NSSSig'): out.append(_fld('Significance', g('NSSSig')))

        for i, d in enumerate(g('_pairs') or []):
            hdr = '─── RESOLVED DOUBLE (physical pair) ───' if i == 0 else '─── RESOLVED DOUBLE (another pair) ───'
            prim = 'this star' if d['role'] == 'primary' else d['comp']
            sec  = d['comp'] if d['role'] == 'primary' else 'this star'
            out += ['', hdr,
                    _fld('Primary (A)', prim),
                    _fld('Secondary (B)', sec)]
            if d.get('compG'):
                out.append(_fld('Companion G', d['compG'], 'mag'))
            out += [_fld('Separation ρ', d.get('sep_mas_txt', ''), 'mas'),
                    _fld('Offsets (B−A)', f"ΔRA {d.get('dra_txt') or '—'}°, ΔDec {d.get('ddec_txt') or '—'}°"
                                          if (d.get('dra_txt') or d.get('ddec_txt')) else ''),
                    _fld('Position angle θ', format(d['theta'], '.1f') + '°  (calculated from the offsets)'
                                             if d['theta'] is not None else ''),
                    _fld('Epoch', f'{_GAIA4_REF_EPOCH}  (B relative to A, θ from N through E)')]
            if d.get('sep_au_txt'):
                out.append(_fld('Separation', d['sep_au_txt'], 'AU'))
            if d.get('dpmra_txt') or d.get('dpmdec_txt'):
                out.append(_fld('Relative PM (B−A)',
                                f"RA {d.get('dpmra_txt') or '—'}, Dec {d.get('dpmdec_txt') or '—'}",
                                'mas/yr'))
            out.append(_fld('Gaia model', d['type']))

        if g('RPOPeriod'):
            out += ['', '─── RESOLVED-PAIR ORBIT (Gaia DR4) ───',
                    _fld('Companion', g('RPOComp')),
                    _fld('Period', g('RPOPeriod'), 'd'),
                    _fld('Semi-major axis', g('RPOa'), 'mas'),
                    _fld('Eccentricity', g('RPOe')),
                    _fld('Inclination', g('RPOi') + '°' if g('RPOi') else ''),
                    _fld('Node (Ω)', g('RPONode') + '°' if g('RPONode') else ''),
                    _fld('Periastron arg (ω)', g('RPOArgP') + '°' if g('RPOArgP') else ''),
                    _fld('Periastron (T)', g('RPOTperi'), 'd from 2017.5')]
            if g('RPOM1'): out.append(_fld('Mass A', g('RPOM1'), 'M☉'))
            if g('RPOM2'): out.append(_fld('Mass B', g('RPOM2'), 'M☉'))
            if g('RPORho'):
                out.append(_fld('ρ / θ now',
                                f"{g('RPORho')}″ / {g('RPOTheta')}°  (predicted for {g('RPOEpoch')})"))

        for i, (_sep, comp, sep_txt) in enumerate(g('_optical') or []):
            if i == 0:
                out += ['', '─── OPTICAL PAIR (chance alignment) ───']
            out.append(_fld('Neighbour', f"{comp}  at {sep_txt or '—'} mas"))

        if g('DR3ID'):
            out += ['', '─── GAIA DR3 CROSS-MATCH ───',
                    _fld('DR3 source ID', g('DR3ID')),
                    _fld('Separation', g('DR3Sep_mas'), 'mas'),
                    _fld('ΔG', g('DR3dG'), 'mag'),
                    _fld('Probable match', g('DR3Probable'))]
        return out

    def _format_detail(self, key, row):
        d = self._dash
        if key == 'simbad':
            return (
                f"Name: {d(row.get('Name'))}    RA: {_ra_with_deg(d(row.get('RA_hms')))}    "
                f"Dec: {_dec_with_deg(d(row.get('Dec_dms')))}    Type: {d(row.get('OType_label'))}    "
                f"Var Sub-type: {d(row.get('VarType'))}\n"
                f"Period: {d(row.get('Period'))} d    "
                f"Max Mag: {d(row.get('MaxMag'))}    Min Mag: {d(row.get('MinMag'))}    "
                f"Band: {d(row.get('MagBand'))}    "
                f"Dist: {d(row.get('Dist_arcsec'))}\"    N refs: {d(row.get('N_refs'))}"
            )
        elif key == 'vsx':
            W = 18
            def _fld(lbl, val, unit=''):
                v = d(val)
                return f"{(lbl + ':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            others = row.get('OtherNames', [])
            others_str = '   '.join(others) if others else '—'
            lines = [
                _fld('Name',          row.get('Name')),
                _fld('AUID',          row.get('AUID')),
                _fld('Constellation', row.get('Constellation')),
                _fld('RA',            _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',           _dec_with_deg(row.get('Dec_dms'))),
                _fld('Dist',          row.get('Dist_arcsec'), '"'),
                '',
                _fld('Var type',      row.get('VarType')),
                _fld('Spectral type', row.get('SpectralType')),
                _fld('Period',        row.get('Period'), 'd' if row.get('Period') else ''),
                _fld('Max mag',       row.get('MaxMag')),
                _fld('Min mag',       row.get('MinMag')),
                _fld('Band',          row.get('MagBand')),
                _fld('Epoch (HJD)',   row.get('Epoch')),
                _fld('Rise/Ecl dur',  row.get('RiseDuration')),
                _fld('Discoverer',    row.get('Discoverer')),
                '',
                _fld('Other names',   others_str),
            ]
            return '\n'.join(lines)
        elif key == 'tmass':
            W = 18
            def _fld(lbl, val, unit=''):
                v = d(val)
                return f"{(lbl + ':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            def _phot(band, mag_key, err_key):
                v = d(row.get(mag_key))
                e = row.get(err_key, '')
                return f"{(band + ':'):<{W}}{v}" + (f" ± {e}" if e else '')
            lines = [
                _fld('Name',  row.get('Name')),
                _fld('RA',    _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',   _dec_with_deg(row.get('Dec_dms'))),
                _fld('Dist',  row.get('Dist_arcsec'), '"'),
                '',
                _phot('J', 'Jmag', 'e_Jmag'),
                _phot('H', 'Hmag', 'e_Hmag'),
                _phot('K', 'Kmag', 'e_Kmag'),
            ]
            if any(row.get(k) for k in ('Qflg', 'Rflg', 'Cflg')):
                lines.append('')
                if row.get('Qflg'): lines.append(_fld('Quality',      row['Qflg']))
                if row.get('Rflg'): lines.append(_fld('Read flags',   row['Rflg']))
                if row.get('Cflg'): lines.append(_fld('Contamination',row['Cflg']))
            return '\n'.join(lines)
        elif key == 'wise':
            W = 18
            def _fld(lbl, val, unit=''):
                v = d(val)
                return f"{(lbl + ':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            def _phot(band, mag_key, err_key):
                v = d(row.get(mag_key))
                e = row.get(err_key, '')
                return f"{(band + ':'):<{W}}{v}" + (f" ± {e}" if e else '')
            lines = [
                _fld('Name', row.get('Name')),
                _fld('RA',   _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',  _dec_with_deg(row.get('Dec_dms'))),
                _fld('Dist', row.get('Dist_arcsec'), '"'),
                '',
                _phot('W1', 'W1mag', 'e_W1mag'),
                _phot('W2', 'W2mag', 'e_W2mag'),
                _phot('W3', 'W3mag', 'e_W3mag'),
                _phot('W4', 'W4mag', 'e_W4mag'),
            ]
            if any(row.get(k) for k in ('J2m', 'H2m', 'K2m')):
                lines += [
                    '',
                    _fld('2MASS J (X-ref)', row.get('J2m')),
                    _fld('2MASS H (X-ref)', row.get('H2m')),
                    _fld('2MASS K (X-ref)', row.get('K2m')),
                ]
            if any(row.get(k) for k in ('qph', 'ccf', 'ex', 'var')):
                lines.append('')
                if row.get('qph'): lines.append(_fld('Quality',  row['qph']))
                if row.get('ccf'): lines.append(_fld('CC flags', row['ccf']))
                if row.get('ex'):  lines.append(_fld('Ext flag', row['ex']))
                if row.get('var'): lines.append(_fld('Var flag', row['var']))
            if row.get('pmRA') or row.get('pmDE'):
                lines += [
                    '',
                    _fld('PM RA',  row.get('pmRA'),  'mas/yr'),
                    _fld('PM Dec', row.get('pmDE'),  'mas/yr'),
                ]
            return '\n'.join(lines)
        elif key == 'apass':
            W = 18
            def _fld(lbl, val, unit=''):
                v = d(val)
                return f"{(lbl + ':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            def _phot(band, mag_key, err_key):
                v = d(row.get(mag_key))
                e = row.get(err_key, '')
                return f"{(band + ':'):<{W}}{v}" + (f" ± {e}" if e else '')
            lines = [
                _fld('Name', row.get('Name')),
                _fld('RA',   _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',  _dec_with_deg(row.get('Dec_dms'))),
                _fld('Dist', row.get('Dist_arcsec'), '"'),
                '',
                _phot('V',   'Vmag',  'e_Vmag'),
                _phot('B',   'Bmag',  'e_Bmag'),
                _phot('B-V', 'BV',    'e_BV'),
            ]
            if row.get('nobs') or row.get('mobs'):
                lines += [
                    '',
                    _fld('Fields observed', row.get('nobs')),
                    _fld('Measurements',    row.get('mobs')),
                ]
            return '\n'.join(lines)
        elif key == 'tycho2':
            W = 18
            def _fld(lbl, val, unit=''):
                v = d(val)
                return f"{(lbl + ':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            def _phot(band, mag_key, err_key):
                v = d(row.get(mag_key))
                e = row.get(err_key, '')
                return f"{(band + ':'):<{W}}{v}" + (f" ± {e}" if e else '')
            def _pm(lbl, val_key, err_key):
                v = d(row.get(val_key))
                e = row.get(err_key, '')
                return f"{(lbl + ':'):<{W}}{v}" + (f" ± {e}" if e else '') + (' mas/yr' if v != '—' else '')
            lines = [
                _fld('Name', row.get('Name')),
                _fld('RA',   _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',  _dec_with_deg(row.get('Dec_dms'))),
                _fld('Dist', row.get('Dist_arcsec'), '"'),
                '',
                _phot('BT', 'BTmag', 'e_BTmag'),
                _phot('VT', 'VTmag', 'e_VTmag'),
                '',
                _pm('PM RA',  'pmRA', 'e_pmRA'),
                _pm('PM Dec', 'pmDE', 'e_pmDE'),
            ]
            if row.get('HIP') or row.get('prox'):
                lines.append('')
                if row.get('HIP'):  lines.append(_fld('HIP',       row['HIP']))
                if row.get('prox'): lines.append(_fld('Proximity', row['prox'], "(0.1')"))
            return '\n'.join(lines)
        elif key == 'wds':
            W = 18
            def _fld(lbl, val, unit=''):
                v = d(val)
                return f"{(lbl + ':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            lines = [
                _fld('WDS',          ('WDS J' + row['WDS']) if row.get('WDS') else row.get('Name', '')),
                _fld('Components',   row.get('Comp')),
                _fld('Discoverer',   row.get('Disc')),
                _fld('RA',           _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',          _dec_with_deg(row.get('Dec_dms'))),
                _fld('Dist',         row.get('Dist_arcsec'), '"'),
                '',
                _fld('First obs',    row.get('Obs1')),
                _fld('Last obs',     row.get('Obs2')),
                _fld('N obs',        row.get('Nobs')),
                '',
                _fld('PA (first)',   row.get('PA1')),
                _fld('PA (last)',    row.get('PA2')),
                '',
                _fld('Sep (first)',  row.get('Sep1'), '"'),
                _fld('Sep (last)',   row.get('Sep2'), '"'),
                '',
                _fld('Mag primary',  row.get('Mag1')),
                _fld('Mag secondary',row.get('Mag2')),
            ]
            if row.get('SpType'):
                lines.extend(['', _fld('Spectral type', row.get('SpType'))])
            return '\n'.join(lines)
        elif key == 'orb6':
            W = 20
            def _fld(lbl, val, unit=''):
                v = d(val)
                return f"{(lbl + ':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            def _meas(lbl, val, err, unit=''):
                v = d(val)
                s = f"{(lbl + ':'):<{W}}{v}"
                if err and str(err).strip() and v != '—':
                    s += f" ± {str(err).strip()}"
                if unit and v != '—':
                    s += f" {unit}"
                return s
            wds        = row.get('WDS', '')
            grade_code = row.get('Grade', '')
            grade_label = _ORB6_GRADES.get(grade_code, grade_code)
            p_unit     = row.get('P_unit', 'yr') or 'yr'
            lines = [
                _fld('WDS', ('WDS J' + wds) if wds else row.get('Name', '')),
                _fld('Discoverer', row.get('Disc')),
                _fld('RA',  _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec', _dec_with_deg(row.get('Dec_dms'))),
            ]
            if row.get('ADS'): lines.append(_fld('ADS', row['ADS']))
            if row.get('HD'):  lines.append(_fld('HD',  row['HD']))
            if row.get('HIP'): lines.append(_fld('HIP', row['HIP']))
            lines += [
                '',
                _fld('Mag 1', row.get('Mag1')),
                _fld('Mag 2', row.get('Mag2')),
                '',
                '─── ORBITAL ELEMENTS ───────────────────────────────────────',
                _meas('Period',        row.get('P'),     row.get('e_P'),     p_unit),
                _meas('Epoch T₀',      row.get('T0'),    row.get('e_T0'),    'yr'),
                _meas('Semi-major axis', row.get('a'),   row.get('e_a'),     '"'),
                _meas('Inclination',   row.get('i'),     row.get('e_i'),     '°'),
                _meas('Ω (asc. node)', row.get('Omega'), row.get('e_Omega'), '°'),
                _meas('Eccentricity',  row.get('e_ecc'), row.get('e_e_ecc'), ''),
                _meas('ω (arg. peri.)', row.get('omega'), row.get('e_omega'), '°'),
            ]
            if row.get('Equinox'):
                lines.append(_fld('Equinox', row['Equinox']))
            lines += [
                '',
                _fld('Last obs', row.get('LastObs')),
                _fld('Grade', (f"{grade_code} — {grade_label}") if grade_label and grade_label != grade_code else grade_code),
                _fld('Reference', row.get('Ref')),
            ]
            return '\n'.join(lines)
        elif key in ('gaia', 'gaia4'):
            W = 20
            def _fld(lbl, val, unit=''):
                v = d(val)
                return f"{(lbl + ':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            def _meas(lbl, val_key, err_key, unit):
                v = d(row.get(val_key))
                e = row.get(err_key, '')
                s = f"{(lbl + ':'):<{W}}{v}"
                if e and v != '—':
                    s += f" ± {e}"
                if v != '—':
                    s += f" {unit}"
                return s
            lines = [
                _fld('Source ID', row.get('source_id')),
                _fld('RA',        _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',       _dec_with_deg(row.get('Dec_dms'))),
                _fld('Dist',      row.get('Dist_arcsec'), '"'),
                '',
                _meas('G mag',    'GMag',  '',         'mag'),
            ]
            if row.get('BPMag'):  lines.append(_meas('BP mag',  'BPMag', '',        'mag'))
            if row.get('RPMag'):  lines.append(_meas('RP mag',  'RPMag', '',        'mag'))
            if row.get('BPRP'):   lines.append(_fld('BP-RP',    row.get('BPRP')))
            if row.get('Parallax'):
                lines += ['', _meas('Parallax', 'Parallax', 'PlxErr', 'mas')]
            if row.get('PMRA') or row.get('PMDec'):
                lines += [
                    '' if not row.get('Parallax') else None,
                    _meas('PM RA',  'PMRA',  'PMRAErr',  'mas/yr'),
                    _meas('PM Dec', 'PMDec', 'PMDecErr', 'mas/yr'),
                ]
                lines = [l for l in lines if l is not None]
            if row.get('RV'):
                lines += ['', _meas('Radial velocity', 'RV', 'RVErr', 'km/s')]
            if row.get('RUWE'):
                lines.append(_fld('RUWE', row.get('RUWE')))
            if key == 'gaia4':
                lines += self._gaia4_detail_lines(row, _fld, _meas)
            return '\n'.join(lines)
        elif key == 'nea':
            return self._format_detail_nea(row)

        # ── New v1.4.0 catalogs ────────────────────────────────
        elif key == 'asassn':
            W = 18
            def _fld(lbl, val, unit=''):
                v = d(val); return f"{(lbl+':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            return '\n'.join([
                _fld('Name',      row.get('Name')),
                _fld('RA',        _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',       _dec_with_deg(row.get('Dec_dms'))),
                _fld('Dist',      row.get('Dist_arcsec'), '"'),
                '',
                _fld('Var type',  row.get('VarType')),
                _fld('Period',    row.get('Period'), 'd'),
                _fld('V mag',     row.get('Vmag')),
                _fld('Amplitude', row.get('Amplitude'), 'mag'),
            ])

        elif key == 'panstarrs':
            W = 18
            def _fld(lbl, val, unit=''):
                v = d(val); return f"{(lbl+':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            def _phot(band, mk, ek):
                v = d(row.get(mk)); e = row.get(ek, '')
                return f"{(band+':'):<{W}}{v}" + (f" ± {e}" if e else '')
            return '\n'.join([
                _fld('Name', row.get('Name')),
                _fld('RA',   _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',  _dec_with_deg(row.get('Dec_dms'))),
                _fld('Dist', row.get('Dist_arcsec'), '"'),
                '',
                _phot('g', 'gmag', 'e_gmag'),
                _phot('r', 'rmag', 'e_rmag'),
                _phot('i', 'imag', 'e_imag'),
                _phot('z', 'zmag', 'e_zmag'),
                _phot('y', 'ymag', 'e_ymag'),
            ])

        elif key == 'skymapper':
            W = 18
            def _fld(lbl, val, unit=''):
                v = d(val); return f"{(lbl+':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            def _phot(band, mk, ek):
                v = d(row.get(mk)); e = row.get(ek, '')
                return f"{(band+':'):<{W}}{v}" + (f" ± {e}" if e else '')
            return '\n'.join([
                _fld('Name', row.get('Name')),
                _fld('RA',   _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',  _dec_with_deg(row.get('Dec_dms'))),
                _fld('Dist', row.get('Dist_arcsec'), '"'),
                '',
                _phot('u', 'umag', 'e_umag'),
                _phot('g', 'gmag', 'e_gmag'),
                _phot('r', 'rmag', 'e_rmag'),
                _phot('i', 'imag', 'e_imag'),
                _phot('z', 'zmag', 'e_zmag'),
            ])

        elif key == 'sdss':
            W = 18
            def _fld(lbl, val, unit=''):
                v = d(val); return f"{(lbl+':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            def _phot(band, mk, ek):
                v = d(row.get(mk)); e = row.get(ek, '')
                return f"{(band+':'):<{W}}{v}" + (f" ± {e}" if e else '')
            return '\n'.join([
                _fld('Name', row.get('Name')),
                _fld('RA',   _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',  _dec_with_deg(row.get('Dec_dms'))),
                _fld('Dist', row.get('Dist_arcsec'), '"'),
                '',
                _phot('u', 'umag', 'e_umag'),
                _phot('g', 'gmag', 'e_gmag'),
                _phot('r', 'rmag', 'e_rmag'),
                _phot('i', 'imag', 'e_imag'),
                _phot('z', 'zmag', 'e_zmag'),
            ])

        elif key == 'galex':
            W = 18
            def _fld(lbl, val, unit=''):
                v = d(val); return f"{(lbl+':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            def _phot(band, mk, ek):
                v = d(row.get(mk)); e = row.get(ek, '')
                return f"{(band+':'):<{W}}{v}" + (f" ± {e}" if e else '')
            return '\n'.join([
                _fld('Name', row.get('Name')),
                _fld('RA',   _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',  _dec_with_deg(row.get('Dec_dms'))),
                _fld('Dist', row.get('Dist_arcsec'), '"'),
                '',
                _phot('NUV (231 nm)', 'NUVmag', 'e_NUVmag'),
                _phot('FUV (153 nm)', 'FUVmag', 'e_FUVmag'),
            ])

        elif key == 'rosat':
            W = 18
            def _fld(lbl, val, unit=''):
                v = d(val); return f"{(lbl+':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            return '\n'.join([
                _fld('Name',       row.get('Name')),
                _fld('RA',         _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',        _dec_with_deg(row.get('Dec_dms'))),
                _fld('Dist',       row.get('Dist_arcsec'), '"'),
                '',
                _fld('Count rate', row.get('Count'), 'ct/s'),
                _fld('e_Count',    row.get('e_Count'), 'ct/s'),
                _fld('HR1',        row.get('HR1')),
                _fld('HR2',        row.get('HR2')),
                _fld('Pos error',  row.get('PosErr'), '"'),
                _fld('Exposure',   row.get('Exp'), 's'),
            ])

        elif key == 'ztf':
            W = 18
            def _fld(lbl, val, unit=''):
                v = d(val); return f"{(lbl+':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            lines = [
                _fld('ZTF oid',  row.get('Name')),
                _fld('RA',       _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',      _dec_with_deg(row.get('Dec_dms'))),
                _fld('Dist',     row.get('Dist_arcsec'), '"'),
                '',
            ]
            for band, k in (('g', 'gmag'), ('r', 'rmag'), ('i', 'imag')):
                if row.get(k):
                    lines.append(_fld(f'{band} mean mag', row[k]))
            for band, k in (('g', 'gnobs'), ('r', 'rnobs'), ('i', 'inobs')):
                if row.get(k):
                    lines.append(_fld(f'{band} N obs', row[k]))
            return '\n'.join(lines)

        elif key == 'tesstoi':
            W = 20
            def _fld(lbl, val, unit=''):
                v = d(val); return f"{(lbl+':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            return '\n'.join([
                _fld('TOI',           row.get('Name')),
                _fld('TIC ID',        row.get('TIC')),
                _fld('RA',            _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',           _dec_with_deg(row.get('Dec_dms'))),
                _fld('T mag',         row.get('Tmag')),
                '',
                _fld('TFOPWG disp',   row.get('Disp')),
                _fld('Period',        row.get('Period'), 'd'),
                _fld('Transit epoch', row.get('TransitEpoch'), 'BJD'),
                _fld('Depth',         row.get('Depth_ppm'), 'ppm'),
                _fld('Duration',      row.get('Duration_hr'), 'hr'),
                _fld('Sectors',       row.get('Sectors')),
            ])

        elif key == 'keplerkoi':
            W = 20
            def _fld(lbl, val, unit=''):
                v = d(val); return f"{(lbl+':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            lines = [
                _fld('KOI / EPIC',    row.get('Name')),
                _fld('RA',            _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',           _dec_with_deg(row.get('Dec_dms'))),
                '',
                _fld('Disposition',   row.get('Disp')),
                _fld('Period',        row.get('Period'), 'd'),
            ]
            if row.get('TransitEpoch'):
                lines.append(_fld('Transit epoch', row.get('TransitEpoch'), 'BKJD'))
            if row.get('Depth_ppm'):
                lines.append(_fld('Transit depth', row.get('Depth_ppm'), 'ppm'))
            if row.get('PlanetRad'):
                lines.append(_fld('Planet radius', row.get('PlanetRad'), 'R⊕'))
            return '\n'.join(lines)

        elif key == 'tesstlc':
            W = 20
            def _fld(lbl, val, unit=''):
                v = d(val); return f"{(lbl+':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            return '\n'.join([
                _fld('TIC ID',       row.get('Name')),
                _fld('RA',           _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',          _dec_with_deg(row.get('Dec_dms'))),
                _fld('Dist',         row.get('Dist_arcsec'), '"'),
                '',
                _fld('T mag',        row.get('Tmag')),
                _fld('e_Tmag',       row.get('e_Tmag')),
                _fld('Teff',         row.get('Teff'), 'K'),
                _fld('log g',        row.get('logg')),
                _fld('Radius',       row.get('Radius'), 'R☉'),
                _fld('Mass',         row.get('Mass'), 'M☉'),
                _fld('Distance',     row.get('Dist_pc'), 'pc'),
                _fld('N contam.',    row.get('Ncont')),
            ])

        elif key == 'exofop':
            W = 20
            def _fld(lbl, val, unit=''):
                v = d(val); return f"{(lbl+':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            return '\n'.join([
                _fld('TOI',          row.get('Name')),
                _fld('TIC ID',       row.get('TIC')),
                _fld('RA',           _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',          _dec_with_deg(row.get('Dec_dms'))),
                '',
                _fld('TFOPWG disp',  row.get('Disp')),
                _fld('T mag',        row.get('Tmag')),
                _fld('Period',       row.get('Period'), 'd'),
                _fld('Transit depth',row.get('Depth_ppm'), 'ppm'),
                _fld('Duration',     row.get('Duration_hr'), 'hr'),
                _fld('Planet radius',row.get('PlanetRad'), 'R⊕'),
                _fld('Sectors',      row.get('Sectors')),
            ])

        elif key == 'lamost':
            W = 22
            def _fld(lbl, val, unit=''):
                v = d(val); return f"{(lbl+':'):<{W}}{v}" + (f" {unit}" if unit and v != '—' else '')
            def _fpm(lbl, vk, ek, unit=''):
                v = d(row.get(vk)); e = row.get(ek, '')
                line = f"{(lbl+':'):<{W}}{v}"
                if e and v != '—':
                    line += f" ± {e}"
                if unit and v != '—':
                    line += f" {unit}"
                return line
            lines = [
                _fld('Obs ID',        row.get('Name')),
            ]
            if row.get('Target'):
                lines.append(_fld('Target name', row.get('Target')))
            lines += [
                _fld('RA',            _ra_with_deg(row.get('RA_hms'))),
                _fld('Dec',           _dec_with_deg(row.get('Dec_dms'))),
                _fld('Dist',          row.get('Dist_arcsec'), '"'),
                '',
                _fld('Spectral type', row.get('SubClass')),
                _fpm('Teff',          'Teff',  'e_Teff',  'K'),
                _fpm('log g',         'logg',  'e_logg'),
                _fpm('[Fe/H]',        'FeH',   'e_FeH'),
                _fpm('RV',            'RV',    'e_RV',    'km/s'),
                _fpm('[α/Fe]',        'Alpha', 'e_Alpha'),
                _fld('v sin i',       row.get('vsini'),   'km/s'),
                '',
                _fld('SNR (g-band)',  row.get('snrg')),
                _fld('Gaia DR3 ID',   row.get('GaiaDR3')),
                _fld('Gaia G mag',    row.get('Gmag')),
            ]
            return '\n'.join(lines)

        return ''

    def _format_detail_nea(self, row):
        d = self._dash
        def _v(k, unit='', fmt=None):
            v = row.get(k)
            if not v:
                return '\u2014'
            try:
                fv = float(v)
                return str(v) + (f' {unit}' if unit else '')   # never rounded
            except (ValueError, TypeError):
                return str(v) + (f' {unit}' if unit else '')

        deg_sym  = '\u00b0'
        gcm3_sym = 'g/cm\u00b3'
        rsun_sym = 'R\u2609'
        msun_sym = 'M\u2609'
        lsun_sym = 'L\u2609'
        hr_orb = '\u2500\u2500\u2500 ORBITAL PARAMETERS \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500'
        hr_pl  = '\u2500\u2500\u2500 PLANET PARAMETERS \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500'
        hr_st  = '\u2500\u2500\u2500 STELLAR PARAMETERS \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500'
        hr_sys = '\u2500\u2500\u2500 SYSTEM \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500'
        lines = [
            f"Planet: {d(row.get('pl_name'))}    Host: {d(row.get('hostname'))}",
            f"Discovery: {d(row.get('discoverymethod'))} | {d(row.get('disc_year'))} | {d(row.get('disc_facility'))}",
            "",
            hr_orb,
            f"Period:       {_v('pl_orbper', 'd')}    T0 (BJD):  {_v('pl_tranmid')}",
            f"Semi-major:   {_v('pl_orbsmax', 'AU')}    Incl:      {_v('pl_orbincl', deg_sym)}",
            f"Eccentricity: {_v('pl_orbeccen')}    Impact:    {_v('pl_imppar')}",
            "",
            hr_pl,
            f"Radius:  {_v('pl_rade', 'RE')}    Mass:    {_v('pl_bmasse', 'ME')}",
            f"Teq:     {_v('pl_eqt', 'K')}    Density: {_v('pl_dens', gcm3_sym)}",
            f"Trans Depth: {_v('pl_trandep')}    Duration: {_v('pl_trandur', 'h')}",
            "",
            hr_st,
            f"Teff:  {_v('st_teff', 'K')}    log g: {_v('st_logg')}    [Fe/H]: {_v('st_met')}",
            f"R*:    {_v('st_rad', rsun_sym)}    M*:    {_v('st_mass', msun_sym)}    L*: {_v('st_lum', lsun_sym)}",
            f"Age:   {_v('st_age', 'Gyr')}",
            "",
            hr_sys,
            f"Distance: {_v('sy_dist', 'pc')}    # Stars: {_v('sy_snum')}    # Planets: {_v('sy_pnum')}",
            f"V mag: {_v('sy_vmag')}    K mag: {_v('sy_kmag')}    Gaia mag: {_v('sy_gaiamag')}",
        ]
        return '\n'.join(lines)

    @staticmethod
    def _nea_ref_groups(row):
        """Return OrderedDict of ref_text -> {'params': [...], 'url': str|None}."""
        from collections import OrderedDict
        groups = OrderedDict()
        urls = row.get('_reflink_urls', {})
        for col, param_label in _NEA_REF_LABELS:
            ref_text = row.get(col)
            if ref_text:
                if ref_text not in groups:
                    groups[ref_text] = {'params': [], 'url': urls.get(col)}
                groups[ref_text]['params'].append(param_label)
        return groups

    # Catalog-level ADS references for tabs without per-row ref columns
    _VIZIER_CAT_REFS = {
        'tmass':  ('Cutri et al. 2003',                    '2003yCat.2246....0C'),
        'wise':   ('Cutri et al. 2013',                    '2013yCat.2328....0C'),
        'apass':  ('Henden et al. 2016',                   '2016yCat.2336....0H'),
        'tycho2': ('Høg et al. 2000',                      '2000A&A...355L..27H'),
        'gaia':   ('Gaia Collaboration (Vallenari+) 2023', '2023A&A...674A...1G'),
        'wds':    ('Mason et al. 2001',                    '2001AJ....122.3466M'),
        'orb6':   ('Hartkopf et al. 2001',                 '2001AJ....122.3472H'),
    }

    def _render_vsx_detail(self, result_row):
        """Render VSX detail: columnar text + remarks + references (fetched in background)."""
        if self._active_tab_key() != 'vsx':
            return
        row = result_row
        plain = self._format_detail('vsx', row)
        txt = self._detail_text
        txt.config(state='normal')
        txt.delete('1.0', 'end')
        txt.insert('end', plain)

        fetched = row.get('_vsx_refs') is not None  # True once background fetch completes

        def _link_seg(label, url, bibcode=''):
            tag = f"_vsxr_{abs(hash(label + (url or ''))  % 0xFFFFFF)}"
            txt.tag_configure(tag, foreground=ACC, underline=True)
            txt.tag_bind(tag, '<Button-1>', lambda e, u=url: webbrowser.open(u))
            txt.tag_bind(tag, '<Enter>',    lambda e: txt.config(cursor='hand2'))
            txt.tag_bind(tag, '<Leave>',    lambda e: txt.config(cursor='arrow'))
            txt.insert('end', label, tag)
            if bibcode:
                txt.insert('end', f'  ({bibcode})')
            txt.insert('end', '\n')

        if not fetched:
            txt.insert('end', '\n\n─── REMARKS / REFERENCES (VSX) ─────────────────────────────\n')
            txt.insert('end', '  Loading…')
        else:
            # ── Remarks ──────────────────────────────────────────────────
            remarks = row.get('_vsx_remarks', [])
            txt.insert('end', '\n\n─── REMARKS (VSX) ───────────────────────────────────────────\n')
            if not remarks:
                txt.insert('end', '  None.\n')
            else:
                for rem in remarks:
                    submitter = rem.get('submitter', '')
                    text      = rem.get('text', '')
                    if submitter:
                        txt.insert('end', f'{submitter}:\n')
                    txt.insert('end', f'  {text}\n\n')

            # ── References ───────────────────────────────────────────────
            refs = row.get('_vsx_refs', [])
            txt.insert('end', '─── REFERENCES (VSX) ───────────────────────────────────────\n')
            if not refs:
                txt.insert('end', '  None.\n')
            else:
                for ref in refs:
                    citation = ref['citation']
                    bibcode  = ref.get('bibcode', '')
                    url      = ref.get('url')
                    if url:
                        _link_seg(citation, url, bibcode)
                    else:
                        txt.insert('end', citation)
                        if bibcode:
                            txt.insert('end', f'  ({bibcode})')
                        txt.insert('end', '\n')

        # VSX star page link
        oid = row.get('_vsx_oid', '')
        if oid:
            star_url = f"https://www.aavso.org/vsx/index.php?view=detail.top&oid={oid}"
        else:
            star_url = f"https://www.aavso.org/vsx/index.php?view=results.get&ident={urllib.parse.quote(row.get('Name', ''))}"
        ptag = f"_vsxp_{abs(hash(star_url)) % 0xFFFFFF}"
        txt.tag_configure(ptag, foreground=ACC, underline=True)
        txt.tag_bind(ptag, '<Button-1>', lambda e, u=star_url: webbrowser.open(u))
        txt.tag_bind(ptag, '<Enter>',    lambda e: txt.config(cursor='hand2'))
        txt.tag_bind(ptag, '<Leave>',    lambda e: txt.config(cursor='arrow'))
        txt.insert('end', '\nAAVSO VSX star page', ptag)
        txt.config(state='disabled')

        # Start background fetch if not yet loaded
        if not fetched:
            oid = row.get('_vsx_oid', '')
            if oid:
                threading.Thread(
                    target=self._fetch_vsx_page_data,
                    args=(oid, row),
                    daemon=True,
                ).start()

    def _fetch_vsx_page_data(self, oid, result_row):
        """Background thread: fetch VSX star page and parse Remarks + References."""
        try:
            url = f"https://www.aavso.org/vsx/index.php?view=detail.top&oid={oid}"
            r = _http_get(url, timeout=30)
            r.raise_for_status()
            html = r.text
            result_row['_vsx_remarks'] = _parse_vsx_page_remarks(html)
            result_row['_vsx_refs']    = _parse_vsx_page_refs(html)
        except Exception:
            result_row['_vsx_remarks'] = []
            result_row['_vsx_refs']    = []
        if self._active_vsx_row is result_row:
            self.after(0, self._render_vsx_detail, result_row)

    def _render_vizier_detail(self, key, row):
        """Render a VizieR/Gaia-tab detail panel with columnar text + hyperlinked catalog ref."""
        plain = self._format_detail(key, row)
        txt = self._detail_text
        txt.config(state='normal')
        txt.delete('1.0', 'end')
        txt.insert('end', plain)
        ref_info = self._VIZIER_CAT_REFS.get(key)
        if ref_info:
            label, bib = ref_info
            txt.insert('end', '\n\n─── CATALOG REFERENCE ──────────────────────────────────\n')
            link_tag = self._make_link_tag(txt, bib)
            txt.insert('end', label, link_tag)
            txt.insert('end', f'  ({bib})')
        if key == 'gaia4':
            txt.insert('end', '\n\n─── CATALOG REFERENCE ──────────────────────────────────\n')
            gtag = '_gaia4_dr_link'
            txt.tag_configure(gtag, foreground=ACC, underline=True)
            txt.tag_bind(gtag, '<Button-1>', lambda e: webbrowser.open(GAIA4_DR_URL))
            txt.tag_bind(gtag, '<Enter>', lambda e: txt.config(cursor='hand2'))
            txt.tag_bind(gtag, '<Leave>', lambda e: txt.config(cursor='arrow'))
            txt.insert('end', 'Gaia Data Release 4 (ESA)', gtag)
        if key == 'orb6':
            pngfile = row.get('_pngfile', '').strip()
            if pngfile:
                plot_url = _ORB6_PLOT_BASE + pngfile
                txt.insert('end', '\n\n─── ORBITAL PLOT ───────────────────────────────────────\n')
                ptag = f"_orb6plot_{abs(hash(plot_url)) % 0xFFFFFF}"
                txt.tag_configure(ptag, foreground=ACC, underline=True)
                txt.tag_bind(ptag, '<Button-1>', lambda e, u=plot_url: webbrowser.open(u))
                txt.tag_bind(ptag, '<Enter>', lambda e: txt.config(cursor='hand2'))
                txt.tag_bind(ptag, '<Leave>', lambda e: txt.config(cursor='arrow'))
                txt.insert('end', 'View orbital plot (GSU/WDS)', ptag)
        if key == 'orb6' or (key == 'gaia4' and row.get('_orbit_raw')):
            txt.insert('end', '\n\n─── ORBIT ANIMATION ────────────────────────────────────\n')
            atag = f"_orbanim_{id(row)}"
            txt.tag_configure(atag, foreground=ACC, underline=True)
            txt.tag_bind(atag, '<Button-1>', lambda e, k=key, r=row: _open_orbit_animator(self, k, r))
            txt.tag_bind(atag, '<Enter>', lambda e: txt.config(cursor='hand2'))
            txt.tag_bind(atag, '<Leave>', lambda e: txt.config(cursor='arrow'))
            txt.insert('end', '▶ Animate this orbit (sky view + face-on)', atag)
        txt.config(state='disabled')

    def _render_nea_detail(self, row):
        """Render NEA detail with hyperlinked references into the detail Text widget."""
        plain = self._format_detail_nea(row)
        txt = self._detail_text
        txt.config(state='normal')
        txt.delete('1.0', 'end')
        txt.insert('end', plain)

        ref_groups = self._nea_ref_groups(row)
        if ref_groups:
            hr_ref = '\n─── REFERENCES (PSCP) ────────────────────────────────────\n'
            txt.insert('end', hr_ref)
            for ref_text, info in ref_groups.items():
                url = info['url']
                params = info['params']
                if url:
                    tag_name = f"_nea_{abs(hash(url)) % 0xFFFFFF}"
                    txt.tag_configure(tag_name, foreground=ACC, underline=True)
                    txt.tag_bind(tag_name, '<Button-1>',
                                 lambda e, u=url: webbrowser.open(u))
                    txt.tag_bind(tag_name, '<Enter>',
                                 lambda e: txt.config(cursor='hand2'))
                    txt.tag_bind(tag_name, '<Leave>',
                                 lambda e: txt.config(cursor='arrow'))
                    txt.insert('end', ref_text, tag_name)
                else:
                    txt.insert('end', ref_text)
                txt.insert('end', '\n')
                # Wrap param list at ~70 chars
                joined, line, limit = [], '', 70
                for p in params:
                    seg = (' · ' if line else '') + p
                    if line and len(line) + len(seg) > limit:
                        joined.append(line)
                        line = p
                    else:
                        line += seg
                if line:
                    joined.append(line)
                txt.insert('end', '  ' + '\n  '.join(joined) + '\n\n')

        txt.config(state='disabled')

    # ──────────────────────────────────────────────────────────
    # Export
    # ──────────────────────────────────────────────────────────

    def _export_excel(self):
        if not HAS_OPENPYXL:
            messagebox.showerror("Missing Library", "openpyxl is not installed.\nRun: pip install openpyxl")
            return

        key = self._active_tab_key()
        results = self._results[key]
        if not results:
            messagebox.showinfo("No Results", "No results to export for the active tab.")
            return

        path = filedialog.asksaveasfilename(
            defaultextension='.xlsx',
            filetypes=[('Excel files', '*.xlsx'), ('All files', '*.*')],
            title="Export to Excel",
        )
        if not path:
            return

        cols = self._tab_cols[key]
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = key.upper()
        ws.append([cheader for _, cheader, _ in cols])
        for row in results:
            ws.append([row.get(cid, '') for cid, _, _ in cols])
        wb.save(path)
        self._set_status(f"Exported {len(results)} rows to {os.path.basename(path)}")

    def _export_csv(self):
        import csv

        key = self._active_tab_key()
        results = self._results[key]
        if not results:
            messagebox.showinfo("No Results", "No results to export for the active tab.")
            return

        path = filedialog.asksaveasfilename(
            defaultextension='.csv',
            filetypes=[('CSV files', '*.csv'), ('All files', '*.*')],
            title="Export to CSV",
        )
        if not path:
            return

        cols = self._tab_cols[key]
        _csv_note = ("Note: Catalog matches are positional — nearest source within the "
                     "search radius is returned. Verify results in crowded fields or for close binaries.")
        with open(path, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow([cheader for _, cheader, _ in cols])
            for row in results:
                writer.writerow([row.get(cid, '') for cid, _, _ in cols])
            writer.writerow([])
            writer.writerow([_csv_note])

        self._set_status(f"Exported {len(results)} rows to {os.path.basename(path)}")

    # ── Help menu ─────────────────────────────────────────────
    def _build_menu(self):
        mb_kw   = dict(bg=PANEL, fg=FG, tearoff=False,
                       activebackground=ACC, activeforeground=BG)
        item_kw = dict(bg=BG, fg=FG, tearoff=False,
                       activebackground=ACC, activeforeground=BG)

        menubar = tk.Menu(self, **mb_kw)
        self.config(menu=menubar)

        hm = tk.Menu(menubar, **item_kw)
        menubar.add_cascade(label="Help", menu=hm)
        hm.add_command(label="User Guide",          command=self._show_user_guide)
        hm.add_command(label="Revision History",   command=self._show_revision_history)
        hm.add_separator()
        hm.add_command(label="Check for Updates",  command=self._manual_check_for_updates)
        hm.add_command(label="View Log…",          command=self._show_log_viewer)
        hm.add_separator()
        hm.add_command(label="About SOQyT…",       command=self._show_about)

    def _show_log_viewer(self):
        """Open a scrollable viewer for the SOQyT log file."""
        win = tk.Toplevel(self)
        win.title("SOQyT Log Viewer")
        win.geometry("1000x640")
        win.minsize(700, 400)
        win.configure(bg=BG)

        # ── Toolbar ──────────────────────────────────────────────
        tb = tk.Frame(win, bg=PANEL, pady=5)
        tb.pack(fill='x')

        txt_ref = [None]  # mutable ref for callbacks

        def _refresh():
            t = txt_ref[0]
            if t is None:
                return
            t.config(state='normal')
            t.delete('1.0', 'end')
            try:
                with open(_LOG_PATH, 'r', encoding='utf-8', errors='replace') as f:
                    content = f.read()
            except FileNotFoundError:
                content = '(log file not found)'
            for line in content.splitlines():
                if '[ERROR  ]' in line or '[CRITICAL]' in line:
                    tag = 'err'
                elif '[WARNING]' in line:
                    tag = 'warn'
                elif '[DEBUG  ]' in line:
                    tag = 'dbg'
                elif '=' * 10 in line:
                    tag = 'sep'
                else:
                    tag = 'info'
                t.insert('end', line + '\n', tag)
            t.config(state='disabled')
            t.see('end')

        def _copy_all():
            t = txt_ref[0]
            if t is None:
                return
            self.clipboard_clear()
            self.clipboard_append(t.get('1.0', 'end'))

        def _save_log():
            path = filedialog.asksaveasfilename(
                parent=win,
                title='Save Log File',
                defaultextension='.log',
                initialfile='soqyt_log.log',
                filetypes=[('Log files', '*.log'),
                           ('Text files', '*.txt'),
                           ('All files',  '*.*')],
            )
            if not path:
                return
            try:
                import shutil
                shutil.copy2(_LOG_PATH, path)
            except Exception as e:
                messagebox.showerror('Save Failed', str(e), parent=win)

        btn_kw = dict(bg=PANEL, fg=FG, relief='flat', font=(UI_FONT, 11),
                      activebackground=ACC, activeforeground=BG, padx=10, pady=2)
        tk.Button(tb, text='↻  Refresh',  command=_refresh,  **btn_kw).pack(side='left', padx=6)
        tk.Button(tb, text='⧉  Copy All', command=_copy_all, **btn_kw).pack(side='left', padx=2)
        tk.Button(tb, text='💾  Save…',   command=_save_log, **btn_kw).pack(side='left', padx=2)
        tk.Label(tb, text=f'  {_LOG_PATH}', bg=PANEL, fg='#6c7086',
                 font=(UI_FONT, 10)).pack(side='right', padx=10)

        # ── Text area ─────────────────────────────────────────────
        frm = tk.Frame(win, bg=BG)
        frm.pack(fill='both', expand=True, padx=8, pady=(4, 8))

        xsb = tk.Scrollbar(frm, orient='horizontal', bg=PANEL)
        xsb.pack(side='bottom', fill='x')
        ysb = tk.Scrollbar(frm, bg=PANEL)
        ysb.pack(side='right', fill='y')

        txt = tk.Text(frm, bg=ENT, fg=FG, font=(MONO_FONT, 10), wrap='none',
                      yscrollcommand=ysb.set, xscrollcommand=xsb.set,
                      state='disabled', relief='flat', cursor='arrow')
        txt.pack(fill='both', expand=True)
        ysb.config(command=txt.yview)
        xsb.config(command=txt.xview)

        txt.tag_config('err',  foreground='#f38ba8')
        txt.tag_config('warn', foreground='#f9e2af')
        txt.tag_config('info', foreground=FG)
        txt.tag_config('dbg',  foreground='#6c7086')
        txt.tag_config('sep',  foreground=ACC)

        txt_ref[0] = txt
        _refresh()

    def _show_about(self):
        win = tk.Toplevel(self)
        win.title("About Stellar Object Query Tool")
        win.configure(bg=BG)
        win.resizable(False, False)
        win.transient(self)
        win.grab_set()

        tk.Label(win, text="Stellar Object Query Tool", bg=PANEL, fg=ACC,
                 font=("Segoe UI", 14, "bold"), pady=10).pack(fill="x")

        tk.Label(win, text=f"Version {VERSION}", bg=BG,
                 font=("Segoe UI", 11, "bold"), fg=FG).pack(pady=(16, 2))
        tk.Label(win, text="Multi-Database Stellar Object Query Tool", bg=BG,
                 font=("Segoe UI", 11), fg=FG).pack()

        tk.Frame(win, bg=ACC, height=1).pack(fill="x", padx=36, pady=14)

        tk.Label(win, text="Art Trail", bg=BG,
                 font=("Segoe UI", 11, "bold"), fg=FG).pack()
        tk.Label(win, text=COPYRIGHT, bg=BG,
                 font=("Segoe UI", 9), fg=BANNER_NS_FG).pack(pady=(2, 0))
        em_lbl = tk.Label(win, text="art.trail@icloud.com", bg=BG,
                          font=("Segoe UI", 9, "underline"), fg=ACC, cursor="hand2")
        em_lbl.pack(pady=(2, 0))
        em_lbl.bind("<Button-1>", lambda e: webbrowser.open("mailto:art.trail@icloud.com"))
        gh_lbl = tk.Label(win, text="github.com/ArtTrail/SOQyT", bg=BG,
                          font=("Segoe UI", 9, "underline"), fg=ACC, cursor="hand2")
        gh_lbl.pack(pady=(2, 0))
        gh_lbl.bind("<Button-1>", lambda e: webbrowser.open("https://github.com/ArtTrail/SOQyT"))

        tk.Frame(win, bg=ACC, height=1).pack(fill="x", padx=36, pady=14)

        tk.Button(win, text="Close", command=win.destroy,
                  bg=PANEL, fg=FG, relief="flat",
                  font=("Segoe UI", 11), cursor="hand2", padx=16, pady=4
                  ).pack(pady=(0, 16))

        win.update_idletasks()
        px, py = self.winfo_x(), self.winfo_y()
        pw, ph = self.winfo_width(), self.winfo_height()
        ww, wh = win.winfo_width(), win.winfo_height()
        win.geometry(f"+{px + (pw - ww) // 2}+{py + (ph - wh) // 2}")

    # ──────────────────────────────────────────────────────────────
    # Batch import / navigate / export
    # ──────────────────────────────────────────────────────────────

    def _on_query_complete(self):
        """Called by _populate, _populate_nea, and _banner_error when a tab finishes."""
        self._query_pending = max(0, self._query_pending - 1)
        if self._query_pending == 0:
            self._global_pb.stop()
            # Restore Run Query button (only if not manually stopped — stop restores it immediately)
            if not self._query_stop.is_set() and self._run_btn:
                self._run_btn.config(text="▶  Run Query", style='Accent.TButton',
                                     command=self._run_query)
            if self._batch_index >= 0:
                if self._auto_run:
                    self._auto_run_after_id = self.after(1000, self._auto_run_next)
                else:
                    self._update_batch_nav()

    def _stop_query(self):
        """Immediately cancel pending queries that haven't started their HTTP request yet."""
        self._query_stop.set()
        self._query_pending = 0
        self._global_pb.stop()
        if self._run_btn:
            self._run_btn.config(text="▶  Run Query", style='Accent.TButton',
                                 command=self._run_query)
        self._set_status("Query stopped.")

    def _import_batch(self):
        import csv as _csv
        path = filedialog.askopenfilename(
            title="Import Batch File",
            filetypes=[('All files', '*.*'), ('CSV files', '*.csv'),
                       ('Excel files', '*.xlsx *.xls')],
        )
        if not path:
            return
        try:
            ext = os.path.splitext(path)[1].lower()
            if ext == '.xlsx':
                if not HAS_OPENPYXL:
                    messagebox.showerror("Missing Library",
                        "openpyxl is required to read .xlsx files.\nRun: pip install openpyxl")
                    return
                wb = openpyxl.load_workbook(path, data_only=True)
                ws = wb.active
                raw = list(ws.iter_rows(values_only=True))
                if not raw:
                    messagebox.showerror("Empty File", "The selected file contains no data.")
                    return
                headers = [str(c) if c is not None else '' for c in raw[0]]
                data_rows = [
                    {headers[i]: (str(v) if v is not None else '') for i, v in enumerate(row)}
                    for row in raw[1:] if any(v is not None for v in row)
                ]
            elif ext == '.xls':
                try:
                    import xlrd
                except ImportError:
                    messagebox.showerror("Missing Library",
                        "xlrd is required to read .xls files.\n"
                        "Run: pip install xlrd\n"
                        "Or save the file as .xlsx and re-import.")
                    return
                def _xv(v):
                    if isinstance(v, float) and v == int(v):
                        return str(int(v))
                    return str(v) if v != '' else ''
                wb = xlrd.open_workbook(path)
                ws = wb.sheet_by_index(0)
                if ws.nrows == 0:
                    messagebox.showerror("Empty File", "The selected file contains no data.")
                    return
                headers = [_xv(ws.cell_value(0, c)) for c in range(ws.ncols)]
                data_rows = [
                    {headers[i]: _xv(ws.cell_value(r, i)) for i in range(ws.ncols)}
                    for r in range(1, ws.nrows)
                    if any(ws.cell_value(r, c) != '' for c in range(ws.ncols))
                ]
            else:
                with open(path, newline='', encoding='utf-8-sig') as f:
                    reader = _csv.DictReader(f)
                    headers = list(reader.fieldnames or [])
                    data_rows = [dict(r) for r in reader]
            if not headers or not data_rows:
                messagebox.showerror("Empty File", "No data found in the file.")
                return
            self._batch_filename = os.path.splitext(os.path.basename(path))[0]
            self._show_batch_col_dialog(headers, data_rows, os.path.basename(path))
        except Exception as e:
            messagebox.showerror("Import Error", f"Could not read file:\n{e}")

    def _show_batch_col_dialog(self, headers, rows, filename):
        win = tk.Toplevel(self)
        win.title("Configure Batch Import")
        win.configure(bg=BG)
        win.resizable(False, False)
        win.grab_set()

        tk.Label(win, text="Configure Batch Import", bg=PANEL, fg=ACC,
                 font=(UI_FONT, 11, 'bold'), pady=8).pack(fill='x')
        tk.Label(win, text=f"File: {filename}", bg=BG, fg=FG,
                 font=(UI_FONT, 10)).pack(padx=14, pady=(8, 0), anchor='w')
        tk.Label(win, text=f"{len(rows)} row(s) found", bg=BG, fg=FG,
                 font=(UI_FONT, 10)).pack(padx=14, pady=(0, 4), anchor='w')

        ttk.Separator(win, orient='horizontal').pack(fill='x', padx=14, pady=6)

        tk.Label(win, text="Search mode:", bg=BG, fg=FG,
                 font=(UI_FONT, 10, 'bold')).pack(padx=14, anchor='w')
        mode_var = tk.StringVar(value='name')
        rb_f = tk.Frame(win, bg=BG)
        rb_f.pack(padx=14, fill='x', pady=4)
        tk.Radiobutton(rb_f, text="By Star Name", variable=mode_var, value='name',
                       bg=BG, fg=FG, selectcolor=ENT, activebackground=BG,
                       font=(UI_FONT, 11)).pack(side='left', padx=(0, 20))
        tk.Radiobutton(rb_f, text="By Coordinates", variable=mode_var, value='coords',
                       bg=BG, fg=FG, selectcolor=ENT, activebackground=BG,
                       font=(UI_FONT, 11)).pack(side='left')

        # Stable container — sits between mode radios and auto-run row so that
        # switching modes never pushes the buttons below the field widgets.
        content_frame = tk.Frame(win, bg=BG)
        content_frame.pack(padx=14, fill='x', pady=4)

        # Name mode widgets
        name_frame = tk.Frame(content_frame, bg=BG)
        tk.Label(name_frame, text="Star Name column:", bg=BG, fg=FG,
                 font=(UI_FONT, 10)).pack(anchor='w')
        name_col_var = tk.StringVar(value=headers[0] if headers else '')
        ttk.Combobox(name_frame, textvariable=name_col_var, values=headers,
                     state='readonly', width=30).pack(anchor='w', pady=2)
        tk.Label(name_frame, text="Search radius (arcmin):", bg=BG, fg=FG,
                 font=(UI_FONT, 10)).pack(anchor='w', pady=(4, 0))
        name_radius_var = tk.StringVar(value=self._radius_var.get())
        ttk.Entry(name_frame, textvariable=name_radius_var, width=10).pack(anchor='w', pady=2)

        # Coords mode widgets
        coords_frame = tk.Frame(content_frame, bg=BG)
        tk.Label(coords_frame, text="RA column:", bg=BG, fg=FG,
                 font=(UI_FONT, 10)).pack(anchor='w')
        ra_col_var = tk.StringVar(value=headers[0] if headers else '')
        ttk.Combobox(coords_frame, textvariable=ra_col_var, values=headers,
                     state='readonly', width=30).pack(anchor='w', pady=2)
        tk.Label(coords_frame, text="Dec column:", bg=BG, fg=FG,
                 font=(UI_FONT, 10)).pack(anchor='w', pady=(4, 0))
        dec_col_var = tk.StringVar(value=headers[1] if len(headers) > 1 else (headers[0] if headers else ''))
        ttk.Combobox(coords_frame, textvariable=dec_col_var, values=headers,
                     state='readonly', width=30).pack(anchor='w', pady=2)
        tk.Label(coords_frame, text="Search radius (arcmin):", bg=BG, fg=FG,
                 font=(UI_FONT, 10)).pack(anchor='w', pady=(4, 0))
        radius_var = tk.StringVar(value=self._radius_var.get())
        ttk.Entry(coords_frame, textvariable=radius_var, width=10).pack(anchor='w', pady=2)
        tk.Label(coords_frame, text="Target name column (optional):", bg=BG, fg=FG,
                 font=(UI_FONT, 10)).pack(anchor='w', pady=(4, 0))
        label_col_var = tk.StringVar(value='')
        ttk.Combobox(coords_frame, textvariable=label_col_var,
                     values=['(none)'] + headers,
                     state='readonly', width=30).pack(anchor='w', pady=2)
        label_col_var.set('(none)')

        def _toggle(*_):
            if mode_var.get() == 'name':
                coords_frame.pack_forget()
                name_frame.pack(fill='x')
            else:
                name_frame.pack_forget()
                coords_frame.pack(fill='x')
        mode_var.trace_add('write', _toggle)
        name_frame.pack(fill='x')  # start in name mode

        auto_var = tk.BooleanVar(value=False)
        auto_chk_f = tk.Frame(win, bg=BG)
        auto_chk_f.pack(padx=14, fill='x', pady=(8, 0))
        tk.Checkbutton(auto_chk_f, text="Auto-Run all targets",
                       variable=auto_var, bg=BG, fg=FG, selectcolor=ENT,
                       activebackground=BG,
                       font=(UI_FONT, 11)).pack(side='left')
        tk.Label(auto_chk_f,
                 text="  (queries every row, then prompts to export)",
                 bg=BG, fg='#888', font=(UI_FONT, 9)).pack(side='left')

        ttk.Separator(win, orient='horizontal').pack(fill='x', padx=14, pady=8)

        btn_f = tk.Frame(win, bg=BG)
        btn_f.pack(padx=14, pady=(0, 12), fill='x')

        def _load():
            m = mode_var.get()
            if m == 'name':
                nc = name_col_var.get()
                if not nc:
                    messagebox.showwarning("Column Required",
                        "Please select a Star Name column.", parent=win)
                    return
                try:
                    name_rad = float(name_radius_var.get())
                except ValueError:
                    name_rad = 1.0
                win.destroy()
                self._start_batch(rows, 'name', name_col=nc, radius=name_rad, auto_run=auto_var.get())
            else:
                rc, dc = ra_col_var.get(), dec_col_var.get()
                if not rc or not dc:
                    messagebox.showwarning("Column Required",
                        "Please select RA and Dec columns.", parent=win)
                    return
                try:
                    rad = float(radius_var.get())
                except ValueError:
                    rad = 1.0
                lc = label_col_var.get()
                lc = lc if lc and lc != '(none)' else None
                win.destroy()
                self._start_batch(rows, 'coords', ra_col=rc, dec_col=dc, radius=rad,
                                  label_col=lc, auto_run=auto_var.get())

        ttk.Button(btn_f, text="Load Batch", style='Accent.TButton',
                   command=_load).pack(side='left', padx=(0, 8))
        ttk.Button(btn_f, text="Cancel", command=win.destroy).pack(side='left')

        # Center over the main window
        win.update_idletasks()
        px, py = self.winfo_x(), self.winfo_y()
        pw, ph = self.winfo_width(), self.winfo_height()
        ww, wh = win.winfo_width(), win.winfo_height()
        win.geometry(f"+{px + (pw - ww) // 2}+{py + (ph - wh) // 2}")

    def _start_batch(self, rows, mode, name_col=None, ra_col=None, dec_col=None, radius=1.0, label_col=None, auto_run=False):
        if self._batch_index >= 0:
            self._close_batch(confirm=False)
        self._batch_rows      = rows
        self._batch_index     = 0
        self._batch_results   = {}
        self._batch_mode      = mode
        self._batch_name_col  = name_col
        self._batch_ra_col    = ra_col
        self._batch_dec_col   = dec_col
        self._batch_label_col = label_col
        self._batch_radius    = radius
        self._auto_run            = auto_run
        self._auto_run_after_id   = None
        self._auto_run_start_time = datetime.datetime.now() if auto_run else None
        self._batch_nav_frame.pack(fill='x', padx=0, pady=(0, 4))
        if auto_run:
            self._batch_cancel_auto_btn.pack(padx=10, pady=(0, 2),
                                             before=self._batch_close_btn)
            self._batch_timer_label.pack(fill='x', padx=10, pady=(0, 2),
                                         before=self._batch_cancel_auto_btn)
            self._tick_batch_timer()
        self._update_batch_nav()
        self._batch_query_current()

    def _batch_label(self, index):
        if index < 0 or index >= len(self._batch_rows):
            return ''
        row = self._batch_rows[index]
        if self._batch_mode == 'name':
            return str(row.get(self._batch_name_col, f'Row {index+1}')).strip() or f'Row {index+1}'
        if self._batch_label_col:
            val = str(row.get(self._batch_label_col, '')).strip()
            if val:
                return val
        ra  = str(row.get(self._batch_ra_col,  '')).strip()
        dec = str(row.get(self._batch_dec_col, '')).strip()
        return f"{ra}, {dec}" if ra and dec else f'Row {index+1}'

    def _batch_save_current(self):
        if self._batch_index < 0:
            return
        label = self._batch_label(self._batch_index)
        all_keys = ([k for k, _, _ in self.TABS if k != 'vizier'] +
                    [k for k, _, _ in self.VIZIER_SUBTABS])
        self._batch_results[label] = {k: list(self._results.get(k, [])) for k in all_keys}

    def _batch_load_stored(self, label):
        stored = self._batch_results.get(label, {})
        all_keys = ([k for k, _, _ in self.TABS if k != 'vizier'] +
                    [k for k, _, _ in self.VIZIER_SUBTABS])
        key_to_label = {k: lbl for k, lbl, _ in self.TABS if k != 'vizier'}
        key_to_label.update({k: lbl for k, lbl, _ in self.VIZIER_SUBTABS})

        # First pass: restore all results and treeviews
        for key in all_keys:
            results = stored.get(key, [])
            self._results[key] = results
            self._refresh_tree(key)
            if results:
                self._banner_done(key, len(results))
            else:
                self._banner_ready(key)

        # Second pass: update tab labels (all self._results now current)
        for key in all_keys:
            self._update_tab_text(key, key_to_label.get(key, key), len(self._results[key]))

        self._set_detail('')
        self._resolved_var.set('')

        # Auto-select single-result rows and show detail for the active tab
        try:
            active_key = self._active_tab_key()
        except Exception:
            active_key = None
        for key in all_keys:
            if len(self._results[key]) == 1:
                tree = self._trees[key]
                children = tree.get_children()
                if children:
                    tree.selection_set(children[0])
                    tree.focus(children[0])
                    if key == active_key:
                        self._show_row_detail(key, 0)

        self._auto_size_pane()
        self._set_status(f"Batch: {label}")

    def _batch_query_current(self):
        if self._batch_index < 0 or self._batch_index >= len(self._batch_rows):
            return
        label = self._batch_label(self._batch_index)
        row = self._batch_rows[self._batch_index]
        if self._batch_mode == 'name':
            name = str(row.get(self._batch_name_col, '')).strip()
            if not name:
                self._set_status(f"Batch: skipping empty name at row {self._batch_index + 1}")
                self._query_pending = 0
                self._update_batch_nav()
                if self._auto_run:
                    self._auto_run_after_id = self.after(200, self._auto_run_next)
                return
            self._fire_query('name', name, None, None, self._batch_radius)
        else:
            ra_str  = str(row.get(self._batch_ra_col,  '')).strip()
            dec_str = str(row.get(self._batch_dec_col, '')).strip()
            ra_deg  = parse_ra(ra_str)
            dec_deg = parse_dec(dec_str)
            if ra_deg is None or dec_deg is None:
                self._set_status(
                    f"Batch: could not parse coordinates for row {self._batch_index + 1}")
                self._query_pending = 0
                self._update_batch_nav()
                if self._auto_run:
                    self._auto_run_after_id = self.after(200, self._auto_run_next)
                return
            self._fire_query('coords', None, ra_deg, dec_deg, self._batch_radius)

    def _batch_go(self, delta):
        if self._query_pending > 0:
            return
        self._batch_save_current()
        new_idx = self._batch_index + delta
        if new_idx < 0 or new_idx >= len(self._batch_rows):
            return
        self._batch_index = new_idx
        self._update_batch_nav()
        label = self._batch_label(new_idx)
        if label in self._batch_results:
            self._batch_load_stored(label)
            self._query_pending = 0
            self._update_batch_nav()
        else:
            self._batch_query_current()

    def _update_batch_nav(self):
        if self._batch_index < 0:
            return
        n     = len(self._batch_rows)
        label = self._batch_label(self._batch_index)
        if self._auto_run:
            self._batch_nav_label.config(
                text=f"Auto-running:  {self._batch_index + 1} / {n}  —  {label}")
        else:
            self._batch_nav_label.config(text=f"{self._batch_index + 1} / {n}:  {label}")
        busy     = self._query_pending > 0 or self._auto_run
        prev_ok  = not busy and self._batch_index > 0
        next_ok  = not busy and self._batch_index < n - 1
        self._batch_prev_btn.config(state='normal' if prev_ok else 'disabled',
                                     fg=FG if prev_ok else '#555')
        self._batch_next_btn.config(state='normal' if next_ok else 'disabled',
                                     fg=FG if next_ok else '#555')
        self._batch_export_btn.config(
            state='normal' if self._batch_results else 'disabled')

    def _elapsed_str(self):
        """Return elapsed time since auto-run started as 'Xh Ym Zs' string."""
        if self._auto_run_start_time is None:
            return ''
        delta = datetime.datetime.now() - self._auto_run_start_time
        total = int(delta.total_seconds())
        h, rem = divmod(total, 3600)
        m, s   = divmod(rem, 60)
        if h:
            return f"{h}h {m:02d}m {s:02d}s"
        if m:
            return f"{m}m {s:02d}s"
        return f"{s}s"

    def _tick_batch_timer(self):
        """Update the timer label every second while auto-run is active."""
        if not self._auto_run or self._auto_run_start_time is None:
            return
        start_str = self._auto_run_start_time.strftime('%H:%M:%S')
        self._batch_timer_label.config(
            text=f"Started: {start_str}   Elapsed: {self._elapsed_str()}")
        self.after(1000, self._tick_batch_timer)

    def _stop_batch_timer(self):
        """Hide the timer label and clear the start time."""
        self._batch_timer_label.pack_forget()
        self._auto_run_start_time = None

    def _auto_run_next(self):
        self._auto_run_after_id = None
        if not self._auto_run or self._batch_index < 0:
            return
        self._batch_save_current()
        next_idx = self._batch_index + 1
        n = len(self._batch_rows)
        if next_idx >= n:
            elapsed = self._elapsed_str()
            self._auto_run = False
            self._batch_cancel_auto_btn.pack_forget()
            self._stop_batch_timer()
            self._update_batch_nav()
            self._set_status(f"Auto-run complete — {n} target(s) queried in {elapsed}")
            if self._batch_results:
                if messagebox.askyesno("Auto-Run Complete",
                        f"All {n} target(s) queried in {elapsed}.\n\nExport results now?",
                        parent=self):
                    self._export_batch()
            return
        self._batch_index = next_idx
        # Server cooldown: pause every _COOLDOWN_EVERY targets
        if next_idx > 0 and next_idx % _COOLDOWN_EVERY == 0:
            self._update_batch_nav()
            self._auto_run_cooldown(_COOLDOWN_SECS)
            return
        label = self._batch_label(next_idx)
        if label in self._batch_results:
            self._update_batch_nav()
            self._auto_run_after_id = self.after(100, self._auto_run_next)
        else:
            self._update_batch_nav()
            self._batch_query_current()

    def _auto_run_cooldown(self, secs_remaining):
        if not self._auto_run:
            return
        if secs_remaining <= 0:
            self._set_status("Server cooldown complete — resuming auto-run…")
            self._auto_run_after_id = self.after(500, self._auto_run_next)
            return
        self._set_status(
            f"Server cooldown — resuming in {secs_remaining}s  "
            f"({self._batch_index} / {len(self._batch_rows)} targets completed)")
        self._auto_run_after_id = self.after(
            1000, self._auto_run_cooldown, secs_remaining - 1)

    def _cancel_auto_run(self):
        elapsed = self._elapsed_str()
        self._auto_run = False
        if self._auto_run_after_id:
            self.after_cancel(self._auto_run_after_id)
            self._auto_run_after_id = None
        self._batch_cancel_auto_btn.pack_forget()
        self._stop_batch_timer()
        self._update_batch_nav()
        msg = f"Auto-run cancelled — elapsed {elapsed}" if elapsed else "Auto-run cancelled"
        self._set_status(msg)

    def _close_batch(self, confirm=True):
        if self._auto_run:
            self._cancel_auto_run()
        if confirm and self._batch_results:
            if not messagebox.askyesno("Close Batch",
                    "Discard accumulated batch results and close?"):
                return
        self._batch_rows     = []
        self._batch_index    = -1
        self._batch_results  = {}
        self._batch_mode     = None
        self._batch_name_col  = None
        self._batch_ra_col    = None
        self._batch_dec_col   = None
        self._batch_label_col = None
        self._batch_nav_frame.pack_forget()
        self._set_status("Batch closed.")

    def _export_batch(self):
        if not HAS_OPENPYXL:
            messagebox.showerror("Missing Library",
                "openpyxl is required to export Excel files.\nRun: pip install openpyxl")
            return
        if not self._batch_results:
            messagebox.showinfo("No Results", "No batch results to export yet.")
            return
        import datetime
        _ts        = datetime.datetime.now().strftime('%m_%d_%Y_%H_%M_%S')
        _mode_str  = 'Name' if self._batch_mode == 'name' else 'Coord'
        _stem      = self._batch_filename or 'batch'
        _default   = f"{_stem}_SOQyT_Query_by_{_mode_str}_{_ts}"
        path = filedialog.asksaveasfilename(
            defaultextension='.xlsx',
            filetypes=[('Excel files', '*.xlsx'), ('All files', '*.*')],
            title="Export Batch Results",
            initialfile=_default,
        )
        if not path:
            return

        from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        # (header_hex, alt_row_hex) per export key
        _PALETTE = {
            'simbad':       ('4472C4', 'DCE6F1'),
            'simbad_meas':  ('2E75B6', 'DEEAF1'),
            'simbad_phot':  ('1F4E79', 'D6E4F0'),
            'simbad_stpar': ('0070C0', 'CCE5F4'),
            'simbad_ident': ('005B8E', 'CCE0F0'),
            'simbad_refs':  ('002060', 'D0DEF0'),
            'vsx':          ('ED7D31', 'FCE4D6'),
            'tmass':        ('C55A11', 'F8CBAD'),
            'wise':         ('375623', 'E2EFDA'),
            'apass':        ('70AD47', 'EBF5E0'),
            'tycho2':       ('7030A0', 'E2D0F5'),
            'wds':          ('005B8E', 'CCE5FF'),
            'orb6':         ('BF8F00', 'FFF2CC'),
            'gaia':         ('C00000', 'FFDDD9'),
            'gaia4':        ('8B0000', 'F8D7D3'),
            'nea':          ('375623', 'E2EFDA'),
            'lamost':       ('006B6B', 'CCF0EF'),
            'asassn':       ('C55A11', 'FCEBD6'),
            'panstarrs':    ('2E75B6', 'DEEAF1'),
            'skymapper':    ('31849B', 'DDEBF7'),
            'sdss':         ('8064A2', 'E9DFF5'),
            'galex':        ('9C2091', 'F0D5EE'),
            'rosat':        ('BE4B48', 'F5DDDD'),
            'ztf':          ('538135', 'E8F2E0'),
            'tesstoi':      ('1F4E79', 'D6E4F0'),
            'keplerkoi':    ('4472C4', 'EAF0FB'),
            'tesstlc':      ('0070C0', 'D9ECF9'),
            'exofop':       ('00548A', 'CCE5F4'),
        }

        def _coerce_val(val):
            """Convert numeric strings to native numbers; preserve leading-zero codes."""
            if val is None or val == '':
                return ''
            if isinstance(val, (int, float)):
                return val
            s = str(val)
            # Preserve codes like '000', '042' (leading zero, no decimal)
            if len(s) > 1 and s[0] == '0' and s[1] != '.':
                return s
            # More than 15 significant digits cannot be held exactly by an
            # Excel number — keep those as text so nothing is rounded.
            if len(re.sub(r'[^0-9]', '', s.split('e')[0].split('E')[0]).lstrip('0')) > 15:
                return s
            try:
                f = float(s)
                if '.' not in s and 'e' not in s.lower():
                    try:
                        return int(s)
                    except (OverflowError, ValueError):
                        pass
                return f
            except (ValueError, TypeError):
                return s

        def _get_val(row, k):
            # Pull actual reference count from extended detail when available
            if k == 'N_refs':
                ext = row.get('_extended_detail')
                if isinstance(ext, dict) and ext.get('nbref') is not None:
                    return ext['nbref']
            # Gaia source IDs are 18-19 digit integers that exceed Excel's float precision;
            # force text so the full ID is preserved exactly.
            if k in ('source_id', 'DR3ID', 'RPCompID', 'RPOComp', 'OptCompID'):
                return str(row.get(k, ''))
            return _coerce_val(row.get(k, ''))

        def _style_ws(ws, palette_key):
            hdr_hex, alt_hex = _PALETTE.get(palette_key, ('4472C4', 'DCE6F1'))
            hdr_fill = PatternFill('solid', fgColor=hdr_hex)
            alt_fill = PatternFill('solid', fgColor=alt_hex)
            hdr_font = Font(bold=True, color='FFFFFF', name=UI_FONT, size=10)
            dat_font = Font(name=UI_FONT, size=10)
            ctr      = Alignment(horizontal='center', vertical='center')
            thin_sd  = Side(style='thin', color='D0D0D0')
            hdr_brd  = Border(bottom=thin_sd)
            for cell in ws[1]:
                cell.fill      = hdr_fill
                cell.font      = hdr_font
                cell.alignment = ctr
                cell.border    = hdr_brd
            for row_idx, ws_row in enumerate(ws.iter_rows(min_row=2), start=2):
                fill = alt_fill if row_idx % 2 == 0 else None
                for cell in ws_row:
                    cell.font      = dat_font
                    cell.alignment = ctr
                    if fill:
                        cell.fill = fill
            ws.freeze_panes = 'B2'
            for col_cells in ws.columns:
                max_len = max((len(str(c.value or '')) for c in col_cells), default=8)
                ws.column_dimensions[
                    get_column_letter(col_cells[0].column)
                ].width = min(max(max_len + 3, 10), 60)

        _NOTE_TEXT = (
            "Note: Catalog matches are positional — nearest source within the search "
            "radius is returned. Verify results in crowded fields or for close binaries."
        )

        def _add_note_row(ws):
            ncols = ws.max_column or 1
            ws.append([''] * ncols)
            note_row = ws.max_row
            ws.cell(note_row, 1).value = _NOTE_TEXT
            if ncols > 1:
                ws.merge_cells(start_row=note_row, start_column=1,
                               end_row=note_row, end_column=ncols)
            nc = ws.cell(note_row, 1)
            nc.fill      = PatternFill('solid', fgColor='FFF2CC')
            nc.font      = Font(name=UI_FONT, size=9, italic=True, color='7F6000')
            nc.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            ws.row_dimensions[note_row].height = 28

        def _apply_url_col(ws, col_idx):
            url_font = Font(name=UI_FONT, size=10, color='0563C1', underline='single')
            for ws_row in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
                cell = ws_row[0]
                if cell.value:
                    cell.hyperlink = str(cell.value)
                    cell.font = url_font

        def _apply_bibcode_cols(ws):
            """Hyperlink every 'Bibcode' column to NASA ADS (abs/{bibcode})."""
            bib_font = Font(name=UI_FONT, size=10, color='0563C1', underline='single')
            bib_col_indices = [c.column for c in ws[1] if c.value == 'Bibcode']
            for col_idx in bib_col_indices:
                for ws_row in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
                    cell = ws_row[0]
                    if cell.value:
                        bib = str(cell.value).strip()
                        cell.hyperlink = (
                            f"https://ui.adsabs.harvard.edu/abs/"
                            f"{urllib.parse.quote(bib)}"
                        )
                        cell.font = bib_font

        tab_labels = {k: lbl for k, lbl, _ in self.TABS if k != 'vizier'}
        for subtabs in self.SUBTAB_GROUPS.values():
            tab_labels.update({k: lbl for k, lbl, _ in subtabs})

        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        written = 0

        # Positional photometric catalogs: export only the nearest match per target.
        # (Results are already sorted nearest-first by _sort_by_dist.)
        _NEAREST_ONLY = {'tmass', 'wise', 'apass', 'tycho2'}

        for key, col_defs in self._BATCH_EXPORT_COLS.items():
            all_rows = []
            for target_label, tab_data in self._batch_results.items():
                rows_for_target = tab_data.get(key, [])
                if key in _NEAREST_ONLY and rows_for_target:
                    rows_for_target = rows_for_target[:1]
                for row in rows_for_target:
                    all_rows.append((target_label, row))
            if not all_rows:
                continue
            sheet_name = tab_labels.get(key, key.upper())[:31]
            ws = wb.create_sheet(title=sheet_name)
            ws.append(['Target'] + [h for _, h in col_defs])
            for target_label, row in all_rows:
                ws.append([target_label] + [_get_val(row, k) for k, _ in col_defs])
                # Show each number with exactly the decimals the catalog gave
                # (Excel's General format would hide trailing zeros and cut
                # long values).
                for ci, (k, _) in enumerate(col_defs, start=2):
                    fmt = _excel_exact_format(row.get(k))
                    if fmt:
                        ws.cell(row=ws.max_row, column=ci).number_format = fmt
            _style_ws(ws, key)
            if key == 'orb6':
                url_col_idx = next(
                    (i + 2 for i, (k, _) in enumerate(col_defs) if k == 'PlotURL'),
                    None,
                )
                if url_col_idx:
                    _apply_url_col(ws, url_col_idx)
            _add_note_row(ws)
            written += 1

        # ── SIMBAD extended sheets ────────────────────────────────────────────
        # Always written after the main loop so they appear even when the main
        # SIMBAD query returned no rows (e.g. coord-mode on non-variable stars).
        ext_rows = []
        for tgt_lbl, tab_data in self._batch_results.items():
            for sim_row in tab_data.get('simbad', []):
                ext = sim_row.get('_extended_detail')
                if isinstance(ext, dict):
                    ext_rows.append((tgt_lbl, sim_row.get('Name', ''), ext))

        def _write_meas_sheet(title, headers, rows):
            nonlocal written
            ws_x = wb.create_sheet(title=title)
            ws_x.append(headers)
            if rows:
                for r in rows:
                    ws_x.append(r)
            else:
                ncols = len(headers)
                ws_x.append(['No data available for these targets in this SIMBAD measurement table.']
                             + [''] * (ncols - 1))
                nd_row = ws_x.max_row
                if ncols > 1:
                    ws_x.merge_cells(start_row=nd_row, start_column=1,
                                     end_row=nd_row, end_column=ncols)
                nd_cell = ws_x.cell(nd_row, 1)
                nd_cell.font      = Font(name=UI_FONT, size=10, italic=True, color='888888')
                nd_cell.alignment = Alignment(horizontal='center', vertical='center')
                ws_x.row_dimensions[nd_row].height = 20
            _style_ws(ws_x, 'simbad_meas')
            _apply_bibcode_cols(ws_x)
            _add_note_row(ws_x)
            written += 1

        # ── Spectral Type ────────────────────────────────────────────────────
        spt_out = []
        for tgt, mid, ext in ext_rows:
            for sp, bc in ext.get('sptype_rows', []):
                spt_out.append([tgt, mid, sp, bc or ''])
        _write_meas_sheet('SIMBAD SpT',
                          ['Target', 'Main ID', 'SpType', 'Bibcode'],
                          spt_out)

        # ── Parallax ─────────────────────────────────────────────────────────
        plx_out = []
        for tgt, mid, ext in ext_rows:
            for plx, err, dist_pc, bc in ext.get('plx_rows', []):
                plx_out.append([tgt, mid, plx,
                                err if err is not None else '',
                                dist_pc if dist_pc is not None else '',
                                bc or ''])
        _write_meas_sheet('SIMBAD Plx',
                          ['Target', 'Main ID', 'Plx (mas)', 'e_Plx (mas)',
                           'Dist (pc)', 'Bibcode'],
                          plx_out)

        # ── Distance ─────────────────────────────────────────────────────────
        dist_out = []
        for tgt, mid, ext in ext_rows:
            for d, derr, unit, bc in ext.get('dist_rows', []):
                dist_out.append([tgt, mid, d,
                                 derr if derr is not None else '',
                                 unit or '', bc or ''])
        _write_meas_sheet('SIMBAD Dist',
                          ['Target', 'Main ID', 'Dist', 'e_Dist', 'Unit', 'Bibcode'],
                          dist_out)

        # ── Proper Motion ─────────────────────────────────────────────────────
        pm_out = []
        for tgt, mid, ext in ext_rows:
            for pmra, pmde, era, ede, bc in ext.get('pm_rows', []):
                pm_out.append([tgt, mid, pmra,
                               era if era is not None else '',
                               pmde,
                               ede if ede is not None else '',
                               bc or ''])
        _write_meas_sheet('SIMBAD PM',
                          ['Target', 'Main ID', 'pmRA (mas/yr)', 'e_pmRA',
                           'pmDec (mas/yr)', 'e_pmDec', 'Bibcode'],
                          pm_out)

        # ── Radial Velocity ───────────────────────────────────────────────────
        rv_out = []
        for tgt, mid, ext in ext_rows:
            for vel, vtype, err, bc in ext.get('rv_rows', []):
                rv_out.append([tgt, mid, vel,
                               err if err is not None else '',
                               vtype or '', bc or ''])
        _write_meas_sheet('SIMBAD RV',
                          ['Target', 'Main ID', 'RV (km/s)', 'e_RV', 'Type', 'Bibcode'],
                          rv_out)

        # ── Rotation ─────────────────────────────────────────────────────────
        rot_out = []
        for tgt, mid, ext in ext_rows:
            for vsini, err, bc in ext.get('rot_rows', []):
                rot_out.append([tgt, mid, vsini,
                                err if err is not None else '',
                                bc or ''])
        _write_meas_sheet('SIMBAD Rot',
                          ['Target', 'Main ID', 'v sin i (km/s)', 'e_v sin i', 'Bibcode'],
                          rot_out)

        # ── Photometry (conditional) ──────────────────────────────────────────
        phot = []
        for tgt, mid, ext in ext_rows:
            for band, flux, err, bc in ext.get('flux_rows', []):
                phot.append([tgt, mid, band, flux,
                             (err if err is not None else ''), bc or ''])
        if phot:
            ws_p = wb.create_sheet(title='SIMBAD Photometry')
            ws_p.append(['Target', 'Main ID', 'Filter', 'Flux', 'e_Flux', 'Bibcode'])
            for r in phot: ws_p.append(r)
            _style_ws(ws_p, 'simbad_phot')
            _apply_bibcode_cols(ws_p)
            _add_note_row(ws_p)
            written += 1

        # ── Stellar Parameters (conditional) ─────────────────────────────────
        stpar = []
        for tgt, mid, ext in ext_rows:
            for teff, logg, feh, bc in ext.get('fe_h_rows', []):
                stpar.append([tgt, mid,
                              (teff if teff is not None else ''),
                              (logg if logg is not None else ''),
                              (feh  if feh  is not None else ''),
                              bc or ''])
        if stpar:
            ws_sp = wb.create_sheet(title='SIMBAD Stell Params')
            ws_sp.append(['Target', 'Main ID', 'Teff (K)', 'log g', '[Fe/H]', 'Bibcode'])
            for r in stpar: ws_sp.append(r)
            _style_ws(ws_sp, 'simbad_stpar')
            _apply_bibcode_cols(ws_sp)
            _add_note_row(ws_sp)
            written += 1

        # ── Identifiers (conditional) ─────────────────────────────────────────
        idents = []
        for tgt, mid, ext in ext_rows:
            for ident in ext.get('identifiers', []):
                idents.append([tgt, mid, ident])
        if idents:
            ws_i = wb.create_sheet(title='SIMBAD Identifiers')
            ws_i.append(['Target', 'Main ID', 'Identifier'])
            for r in idents: ws_i.append(r)
            _style_ws(ws_i, 'simbad_ident')
            _add_note_row(ws_i)
            written += 1

        # ── References (conditional) ──────────────────────────────────────────
        refs = []
        for tgt, mid, ext in ext_rows:
            ref_titles = ext.get('ref_titles', {})
            for bc in ext.get('refs', []):
                refs.append([tgt, mid, bc, ref_titles.get(bc, '')])
        if refs:
            ws_r = wb.create_sheet(title='SIMBAD References')
            ws_r.append(['Target', 'Main ID', 'Bibcode', 'Title'])
            for r in refs: ws_r.append(r)
            _style_ws(ws_r, 'simbad_refs')
            _apply_bibcode_cols(ws_r)
            _add_note_row(ws_r)
            written += 1

        if written == 0:
            messagebox.showinfo("No Data", "All catalogs returned empty results.")
            return
        # Reorder sheets: all SIMBAD sheets together first, then other catalogs
        _SHEET_ORDER = [
            'SIMBAD', 'SIMBAD SpT', 'SIMBAD Plx', 'SIMBAD Dist',
            'SIMBAD PM', 'SIMBAD RV', 'SIMBAD Rot',
            'SIMBAD Photometry', 'SIMBAD Stell Params',
            'SIMBAD Identifiers', 'SIMBAD References',
            'AAVSO VSX', 'ASAS-SN',
            '2MASS', 'AllWISE', 'APASS', 'Tycho-2',
            'Pan-STARRS', 'SkyMapper DR1.1', 'SDSS', 'GALEX', 'ROSAT', 'ZTF',
            'WDS', 'Orb6',
            'Gaia DR3', 'Gaia DR4', 'LAMOST DR11',
            'NEA', 'TESS TOI', 'Kepler/K2', 'TESS TIC', 'ExoFOP',
        ]
        existing = {ws.title: ws for ws in wb.worksheets}
        ordered  = [existing[t] for t in _SHEET_ORDER if t in existing]
        for ws in wb.worksheets:
            if ws not in ordered:
                ordered.append(ws)
        wb._sheets = ordered

        for ws in wb.worksheets:
            ws.freeze_panes = 'B2'
        wb.save(path)
        total = sum(
            len(rows)
            for td in self._batch_results.values()
            for rows in td.values()
        )
        self._set_status(
            f"Batch export: {total} total rows across {written} sheets → "
            f"{os.path.basename(path)}")

    def _show_revision_history(self):
        win = tk.Toplevel(self)
        win.title("Revision History — Stellar Object Query Tool")
        win.configure(bg=BG)
        win.resizable(True, True)
        win.geometry("680x500")

        tk.Label(win, text="Revision History", bg=PANEL, fg=ACC,
                 font=("Segoe UI", 11, "bold"), pady=8).pack(fill="x")

        tf = tk.Frame(win, bg=BG)
        tf.pack(fill="both", expand=True, padx=12, pady=8)

        txt = tk.Text(tf, bg=ENT, fg=FG, font=("Segoe UI", 11),
                      relief="flat", wrap="word", cursor="arrow", padx=10, pady=8)
        vsb = ttk.Scrollbar(tf, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        txt.pack(fill="both", expand=True)

        txt.tag_configure("ver",    foreground=ACC, font=("Segoe UI", 11, "bold"))
        txt.tag_configure("bullet", foreground=FG,  font=("Segoe UI", 11))

        def entry(version, date, bullets):
            txt.insert("end", f"{version}  —  {date}\n", "ver")
            for b in bullets:
                txt.insert("end", f"  •  {b}\n\n", "bullet")
            txt.insert("end", "\n")

        entry("v1.4.0", "2026-12-10", [
            "Tab structure redesigned: the results area is now organised into five main "
            "tabs — SIMBAD, Variable Stars, Photometry, Gaia DR3, and Exoplanets — each "
            "containing its own set of sub-tabs. The former standalone AAVSO VSX, VizieR, "
            "and NEA tabs are now sub-tabs inside their respective main tabs.",
            "Variable Stars tab: ASAS-SN Variable Stars added as a new sub-tab alongside "
            "AAVSO VSX. Data sourced from the ASAS-SN combined variable-star catalog "
            "(VizieR II/366/catv2021, Sep 2024), which covers ~700,000 variables "
            "with period, amplitude, V magnitude, and classification (SR, ROT, DSCT, "
            "ECL, etc.). Both the AAVSO VSX and ASAS-SN checkboxes in the Data Sources "
            "panel can be toggled independently.",
            "Photometry tab: six new photometric catalogs added alongside the existing "
            "2MASS, AllWISE, APASS, Tycho-2, and WDS sub-tabs. (1) Pan-STARRS DR1 "
            "(VizieR II/349/ps1) — grizy photometry for ~1.9 billion objects in the "
            "3π survey (δ > −30°). (2) SkyMapper DR1.1 (VizieR II/358/smss) — ugriz "
            "photometry for the southern sky (δ < +2°), complementing Pan-STARRS for "
            "southern targets. (3) SDSS DR17 — ugriz photometry via the SDSS SkyServer "
            "SQL API (fGetNearbyObjEq cone search); footprint ~35% of the northern sky. "
            "(4) GALEX All-Sky Imaging Survey (VizieR II/335/galex_ais) — UV photometry "
            "in the NUV (~231 nm) and FUV (~153 nm) bands; useful for hot stars, white "
            "dwarfs, and chromospheric activity indicators. (5) ROSAT All-Sky Survey "
            "Bright Source Catalog (VizieR IX/10A) — X-ray count rates and hardness "
            "ratios; useful for coronal activity, X-ray binaries, and cataclysmic "
            "variables. (6) ZTF Data Release (IRSA TAP, ztf_objects_dr24) — g/r/i "
            "mean photometry plus variability statistics (N observations, χ², "
            "concentration index) for ~4 billion objects (δ > −30°). All six new "
            "sub-tabs have independent on/off checkboxes in the Data Sources panel.",
            "Exoplanets tab (new): replaces the standalone NASA Exoplanet Archive tab; "
            "NEA becomes the first sub-tab. Four new sub-tabs added: (1) TESS TOI — "
            "human-vetted TESS Objects of Interest from NEA TAP (toi table), showing "
            "TOI number, TIC ID, period, transit depth and duration, TFOPWG disposition "
            "(PC/CP/FP/EB/KP), TESS magnitude, and observed sectors. Both coordinate "
            "and name/TOI-number searches are supported. (2) Kepler/K2 — Kepler Objects "
            "of Interest (NEA CUMULATIVE table) and K2 planet candidates (NEA k2pandc "
            "table), with KOI/EPIC ID, disposition, period, and depth. (3) TESS TIC — "
            "TESS Input Catalog v8.2 (VizieR IV/39/tic82), showing stellar parameters "
            "(Teff, log g, radius, mass, distance, Tmag, and neighbour-count Ncont) for "
            "all-sky targets regardless of whether TESS observed them. (4) ExoFOP-TESS — "
            "community follow-up observations for TESS TOIs from the IPAC REST/CSV API, "
            "showing TOI number, TIC ID, TESS magnitude, period, planet radius, TFOPWG "
            "disposition, and observed sectors.",
            "Stop Query button: while a query is running, the Run Query button transforms "
            "into a red Stop Query button. Clicking it cancels any catalog queries that "
            "have not yet started; queries already in flight are allowed to finish. The "
            "button reverts to Run Query automatically when all threads complete.",
            "HTTP error diagnostics: when a catalog server returns an HTTP ≥ 400 error, "
            "the first 500 characters of the error response body are now written to the "
            "log at WARNING level, making it easier to distinguish malformed queries from "
            "server-side outages.",
            "Spectroscopy tab (new): LAMOST DR11 (VizieR V/162/dr11sl, 108.6 million "
            "observations) added as a new top-level tab. Columns include spectral "
            "sub-class, Teff ± err, log g ± err, [Fe/H] ± err, RV ± err, [α/Fe] ± err, "
            "v sin i, g-band SNR, and Gaia DR3 cross-ID. Coordinate and name searches "
            "are both supported.",
            "Catalog data audit: comprehensive review of all catalogs for missing "
            "available columns. Fixes applied: (1) Pan-STARRS — photometric errors "
            "e_imag, e_zmag, e_ymag now stored and displayed (were fetched from server "
            "but silently discarded). (2) SkyMapper — photometric errors e_imag, e_umag, "
            "e_zmag added; e_uPSF and e_zPSF now included in the VizieR query. "
            "(3) SDSS — photometric errors e_imag and e_zmag now stored. (4) ROSAT — "
            "position error (PosErr), count-rate error (e_Count), and exposure time "
            "(Exp) added to the query and detail panel. (5) ZTF — i-band observation "
            "count (inobs) now tracked alongside the g- and r-band counts. (6) TESS TIC "
            "— Tmag error (e_Tmag) added to the query and detail panel. (7) TESS TOI — "
            "transit epoch (pl_tranmid, BJD) added to both coordinate and name queries. "
            "(8) Kepler/K2 — transit epoch (BKJD), transit depth (ppm), and planet "
            "radius (R⊕) added to KOI queries; planet radius added for K2 candidates. "
            "(9) ExoFOP — transit depth (ppm) and transit duration (hr) now stored from "
            "the CSV download.",
            "Batch export: eleven catalogs that were missing from the Excel export are "
            "now included — ASAS-SN, Pan-STARRS, SkyMapper, SDSS, GALEX, ROSAT, ZTF, "
            "TESS TOI, Kepler/K2, TESS TIC, and ExoFOP. Each gets its own styled "
            "worksheet with all available columns. Sheet order follows the tab layout.",
            "Name resolver fix: 'Gaia NNNN' identifiers (omitting 'DR3') now resolve "
            "correctly. Added a substring LIKE fallback in the SIMBAD identifier search "
            "and a dedicated shortcut that queries the Gaia TAP directly when the "
            "input is of the form 'Gaia <source_id>'.",
            "Orb6 restored: the Sixth Orbit Catalog sub-tab was unintentionally "
            "dropped when the tabs were reorganised. It is back in the Photometry "
            "tab next to WDS, with its Data Sources checkbox.",
            "Orb6 fix: systems with more than one published orbit (for example "
            "α Cen AB and AC) previously showed only the last orbit listed in the "
            "catalog, hiding about 370 of the ~4,050 orbits. All orbits are now "
            "returned.",
            "SIMBAD mirror failover: if the primary SIMBAD server (CDS Strasbourg) "
            "is unavailable, queries automatically retry on the official mirrors at "
            "CfA Harvard and IDIA (South Africa). The app keeps using whichever "
            "server last answered, so later queries don't wait on a dead server. "
            "Name resolution for every tab depends on SIMBAD, so this keeps name "
            "searches working during CDS outages.",
            "Gaia DR4 tab (new): queries ESA's Gaia Data Release 4 alongside the "
            "existing Gaia DR3 tab. Shows the same photometry and astrometry (the "
            "Gaia ⚙ parameter choices apply to both tabs) at DR4's 2017.5 reference "
            "epoch, plus astrophysical parameters (Teff, log g, [M/H], GSP-Phot "
            "distance, A_G, E(BP-RP)), Gaia's photometric variability flag, best "
            "class and score, line broadening, G_RVS magnitude, and unreliable-"
            "astrometry/photometry warnings. Each result is cross-matched to its "
            "Gaia DR3 source ID, and the detail panel adds Gaia exoplanet-candidate, "
            "planetary-transit, and two-body binary-orbit (NSS) solutions when the "
            "source has them. Name search accepts 'Gaia DR4 <id>', 'Gaia DR3 <id>' "
            "(mapped to the matching DR4 source), or any SIMBAD name. All fields are "
            "included in the Excel export as a 'Gaia DR4' sheet.",
            "Gaia DR4 double stars: for resolved pairs that Gaia classes as physically "
            "bound, the detail panel shows separation (ρ) and position angle (θ) of the "
            "secondary relative to the primary at epoch 2017.5, the companion's Gaia ID "
            "and G magnitude, separation in AU, relative proper motion, and Gaia's pair "
            "model. For pairs with a Gaia relative orbit (resolved_pair_orbit), the orbital "
            "elements, component masses, and ρ/θ predicted for the current date are shown. "
            "Close neighbours that Gaia classes as chance alignments are listed as optical "
            "pairs. All fields are included in the Excel export.",
            "Orbit animation (new): Orb6 orbits, and Gaia DR4 stars with a Gaia relative "
            "orbit, have an 'Animate this orbit' link in the detail panel. It opens a window "
            "showing the apparent orbit on the sky (north up, east left, primary fixed) beside "
            "the true orbit seen face-on, with play/pause, step, a date slider spanning one "
            "period, and an adjustable speed. A readout gives the date, ρ, θ (J2000 and "
            "equinox of date), true separation, phase, and next periastron. Today's position, "
            "periastron, the line of nodes, and the last observation used in the orbit are "
            "marked. For Orb6 orbits, Gaia DR4 is searched for a matching resolved pair and "
            "its measured 2017.5 position is plotted against the orbit. Grade 4, 5 and 9 "
            "orbits carry a warning, and orbits with unit codes Orb6 does not document are "
            "not animated. Orbit positions were checked against Orb6's published ephemerides.",
            "Orb6 detail panel: grades 8 (interferometric orbit) and 9 (astrometric binary) "
            "are now named, as defined in the Orb6 documentation.",
            "VizieR mirror failover: when the CDS Strasbourg VizieR service is unreachable "
            "(as during the CDS outage that began in late 2026), VizieR-based tabs now query "
            "the VizieR mirrors at CfA Harvard, IDIA (South Africa) and China-VO instead. "
            "This restores 2MASS, AllWISE, APASS, Tycho-2, GALEX, ROSAT, WDS (including its "
            "filters and sky-area scan), ASAS-SN, LAMOST and TESS TIC. Pan-STARRS and "
            "SkyMapper are not served by the mirrors, so those tabs show 'Catalog N/A' "
            "instead of an empty result. After a failed connection the app uses the mirrors "
            "for 10 minutes before trying Strasbourg again, so searches no longer wait on "
            "the unreachable server for every tab.",
            "No rounding of catalog values: every number from a catalog (magnitudes, "
            "parallaxes, proper motions, periods, orbital elements, stellar parameters, "
            "SIMBAD measurements, NEA/TOI/KOI/TIC/ExoFOP values and the decimal-degree "
            "coordinates) is now shown and exported exactly as the catalog gives it. Excel "
            "exports keep the catalog's decimals, trailing zeros included, and values with "
            "more than 15 significant digits are written as text so Excel cannot round them. "
            "Gaia DR4 pair and orbit values are now shown in Gaia's own units (separations "
            "in mas, period in days, semi-major axis in mas, periastron time in days from "
            "2017.5), with the RA/Dec offsets the position angle is calculated from. Values "
            "the app calculates itself (distance from the search centre, h m s coordinates, "
            "position angles, orbit predictions) are labelled as such.",
            "Gaia DR4 search by Gaia DR3 ID no longer times out: the app now finds the DR3 "
            "star's position, searches DR4 around it and keeps the DR4 sources Gaia links to "
            "that DR3 ID, closest first (about 10-20 seconds instead of over a minute).",
            "Results tables: columns now size themselves to fit their heading and longest "
            "value, so IDs and values are no longer cut off, and the table text is smaller "
            "(13 pt instead of 18 pt) so more fits on screen.",
            "Search progress on the tabs: each catalog tab shows a coloured dot — amber while "
            "it is still being searched, green when it found results, grey for no results or "
            "catalog not available, red if the search failed. Group tabs (Variable Stars, "
            "Photometry, Spectroscopy, Exoplanets) show the most urgent state of their "
            "catalogs and how many are still running.",
            "Orbit animation: the orbital elements can now be edited. Each box starts with the "
            "catalog's own value in the catalog's own units (Orb6 or Gaia); change any of them "
            "and press Apply (or Enter) to redraw the orbit, or 'Reset to Orb6' / 'Reset to "
            "Gaia' to go back. Edited boxes are highlighted and a note says the orbit shown is "
            "no longer the catalog's. The window now opens large enough to show every "
            "control, and the playback controls stay visible if the window is made smaller.",
            "User Guide updated for exact catalog values, Gaia DR4 units and DR3-ID search, "
            "tab status dots, column sizing, editable orbit elements and the VizieR mirrors.",
            "Downloads: Windows installer (per-user, no admin rights needed) and portable "
            "Windows zip; separate macOS disk images for Apple Silicon and Intel Macs; Linux "
            "tar.gz. The update check now picks the right Mac download for the machine. The "
            "Mac app keeps its settings and log in ~/Library/Application Support/SOQyT "
            "instead of inside the app.",
        ])

        entry("v1.3.2", "2026-06-04", [
            "Bug fix: batch queries containing WDS designations now return results from "
            "all catalogs, not only the WDS tab. When a WDS name is queried by name and "
            "SIMBAD does not return a position, the app now performs a small VizieR "
            "lookup to retrieve the precise catalog RA/Dec for that WDS entry. Those "
            "coordinates are then used for the cone searches on SIMBAD, VSX, 2MASS, "
            "AllWISE, APASS, Tycho-2, Gaia, and NEA, so all catalogs return results "
            "normally.",
            "VizieR sub-catalogs (2MASS, AllWISE, APASS, Tycho-2, WDS, Orb6) now have "
            "individual checkboxes in the Data Sources panel, replacing the single "
            "VizieR on/off toggle. Each sub-catalog can be enabled or disabled "
            "independently.",
            "WDS query filters: a collapsible 'WDS Filters' section has been added "
            "under the WDS checkbox. Filters include RA range (decimal hours), Dec "
            "range (decimal degrees), separation (most recent, arcsec), primary and "
            "secondary magnitude, position angle (most recent, degrees), minimum "
            "number of observations, and last-observation year range. All fields are "
            "optional; blank fields are ignored. When RA/Dec range filters are set, "
            "the WDS query runs as a sky-area scan with no center point required — "
            "the other catalogs are gracefully skipped in this mode.",
            "SIMBAD query filters moved into a collapsible 'SIMBAD Filters' panel "
            "under the SIMBAD checkbox (same style as WDS Filters). Includes Object "
            "Type, Period range, Max Mag range, and Ref year range. When any SIMBAD "
            "filter is set and RA/Dec is left blank, SIMBAD runs a catalog-wide "
            "filter-only scan with no spatial constraint; other catalogs are skipped.",
            "Bug fix: when a SIMBAD filter-only scan was active with no RA/Dec, WDS "
            "was incorrectly running an unconstrained query and returning all 157,000+ "
            "catalog entries. WDS now correctly shows 'Not searched' unless its own "
            "RA/Dec range filters are set.",
            "AAVSO VSX query filters: a collapsible 'VSX Filters' panel added under "
            "the AAVSO VSX checkbox. Includes Var Type (dropdown with 74 standard VSX "
            "types plus free-text entry), Period range (days), Max Mag range, and "
            "Amplitude ≥ (mag, computed as MinMag − MaxMag). Var Type is sent "
            "server-side to the VSX API; period, mag, and amplitude are applied "
            "client-side. VSX requires coordinates (RA/Dec) — filter-only scanning "
            "without a position is not supported by the VSX API. SIMBAD and VSX "
            "filters are independent of each other.",
            "Batch auto-run timer: when auto-run is active, the batch panel now shows "
            "the start time and a live elapsed time counter (updated every second). "
            "Elapsed time is also shown in the completion and cancellation messages. "
            "Format is Xh Ym Zs, with hours and minutes omitted when zero.",
            "Application icon: SOQyT.ico is now shown in the title bar, taskbar, and "
            "embedded in the Windows executable.",
            "Bug fix: in the Configure Batch Import dialog, switching to 'By "
            "Coordinates' mode no longer pushes the Auto-Run checkbox and Load "
            "Batch / Cancel buttons below the coordinate field dropdowns. The "
            "buttons now remain at the bottom of the dialog in both modes.",
            "User Guide: Table of Contents links now scroll the selected section to "
            "the top of the view.",
            "Help → Check for Updates: when already running the latest version, a "
            "confirmation dialog is now shown. Previously the result was only "
            "reflected silently in the status bar.",
        ])

        entry("v1.3.1", "2026-05-24", [
            "Bug fix: NASA Exoplanet Archive queries are now case-insensitive. "
            "NEA's Oracle database uses case-sensitive string comparison by default, "
            "so a search for 'Wasp-36' would not match the stored 'WASP-36', returning "
            "0 results. All NEA name comparisons now use UPPER() on both the input and "
            "the database column, so any capitalisation (wasp-36, Wasp-36, WASP-36) "
            "will return results correctly.",
        ])

        entry("v1.3.0", "2026-05-23", [
            "Comprehensive error logging: every HTTP request (URL, ADQL query preview, "
            "HTTP status, response size, elapsed time) and every exception with full "
            "traceback is now written to soqyt_log.log alongside the executable. "
            "The five most recent session logs are kept as soqyt_log_YYYY-MM-DD_HHMMSS.log.",
            "Log viewer: Help → View Log opens a scrollable, colour-coded log window "
            "with Refresh, Copy All, and Save buttons for easy diagnostics and sharing "
            "with support.",
            "Automatic update check: SOQyT queries the GitHub releases API at startup "
            "in a background thread (startup is never delayed). If a newer version is "
            "available, a green banner appears below the menu bar with Download and "
            "Skip this release buttons. Download prompts for a save folder then streams "
            "the platform zip with a live progress bar. Skip this release records the "
            "version so the banner does not reappear; ticking 'Don't check again' "
            "disables future automatic checks. Help → Check for Updates triggers a "
            "manual check at any time (ignoring any skipped-version preference).",
            "Each query start (catalog, mode, search term / coordinates, radius) and "
            "result count are logged at INFO level; HTTP details at DEBUG level; "
            "failures at ERROR level with full Python traceback.",
            "App startup now logs SOQyT version, OS, and Python version.",
            "NEA empty-response guard: an empty HTTP response body from the NASA "
            "Exoplanet Archive now raises a descriptive error (shown as a red banner "
            "in the NEA tab) rather than silently returning 0 results — this makes "
            "proxy or firewall interference immediately visible.",
            "Fixed two SIMBAD detail query bugs that silently failed for every star: "
            "(1) ORDER BY m.plx_err ASC was rejected by the SIMBAD TAP parser — "
            "parallax measurements were missing from the detail panel; "
            "(2) the distance table was renamed from mesDist to mesDistance (column "
            "dist_err → plus_err) — distance measurements were missing from the "
            "detail panel. Both now return data correctly.",
            "Log viewer error lines are now shown in red; warnings in yellow; "
            "debug lines in muted grey. SIMBAD detail sub-query failures are now "
            "logged as warnings with the server error text instead of being silently "
            "discarded.",
            "Left search-parameter panel is now scrollable — content is no longer "
            "clipped when the window is resized smaller than the panel height.",
        ])

        entry("v1.2.1", "2026-05-22", [
            "Bug fix: application failed to launch on Windows with 'name UI_FONT is not "
            "defined' error — the Windows font name strings ('Segoe UI' / 'Consolas') were "
            "accidentally replaced with self-references during v1.2.0 development.",
        ])

        entry("v1.2.0", "2026-05-21", [
            "SIMBAD extended data (spectral type, parallax, proper motion, radial velocity, "
            "photometry, stellar parameters, identifiers, references) now pre-fetched in the "
            "background as soon as SIMBAD results arrive — no longer requires opening the "
            "SIMBAD tab first.",
            "Batch backward navigation fixed: left arrow now correctly restores all results "
            "and tab counts for previously visited targets.",
            "Progress indicators now run continuously until every catalog query has "
            "completed, rather than stopping after the first few tabs finish.",
            "Batch file browser now defaults to All Files instead of CSV.",
            "Batch column setup dialog now opens centred over the app window.",
            "WDS results pane now auto-sizes to fit the row count (no scrolling required "
            "for typical result sets).",
            "SOQyT acronym added to the title bar.",
            "User Guide restyled: proportional Segoe UI font, word-wrap, live search bar "
            "with Find Next / Clear, coloured section headers matching the app accent colour.",
            "Batch export: all numeric values (magnitudes, parallaxes, periods, etc.) now "
            "written as native Excel numbers, eliminating green-arrow warnings.",
            "Batch export: N Refs column now shows the true total SIMBAD reference count "
            "(nbref) instead of the variability-bibcode count from the initial query.",
            "Batch export: five additional SIMBAD sheets — Meas (spectral type, parallax, "
            "distance, proper motion, radial velocity, v sin i), Photometry, Stell Params "
            "(Teff / log g / [Fe/H]), Identifiers, and References — written immediately "
            "after the main SIMBAD sheet when extended data is available.",
            "Batch export: bibcode cells in SIMBAD extended sheets are hyperlinked to "
            "NASA ADS (ui.adsabs.harvard.edu/abs/…).",
            "Batch export: per-sheet styling — distinct coloured headers with white bold "
            "text, alternating row shading, frozen header row, and auto-fit column widths.",
            "Batch export: Orb6 sheet gains a Plot URL column; each cell is a clickable "
            "hyperlink to the GSU orbital-plot PNG.",
            "Name resolution: 'Gaia DR3 XXXXXX' names now fall back to a direct Gaia "
            "source_id position lookup if SIMBAD resolution fails, so Orb6 and WDS cone "
            "searches succeed in name-mode batch runs even when SIMBAD is unresponsive.",
            "About dialog: GitHub URL is now a clickable hyperlink.",
            "About dialog: contact email (art.trail@icloud.com) added as a clickable "
            "mailto link; dialog now opens centred over the app window.",
            "Auto-Run batch mode: new checkbox in the batch import dialog runs all "
            "targets sequentially without user interaction, then prompts to export. "
            "A Cancel Auto-Run button is shown in the batch nav bar during the run; "
            "a 1-second courtesy delay separates targets.",
            "VizieR and WDS cone-search results are now sorted by angular distance from "
            "the query centre — the closest catalog source is always returned first, "
            "eliminating cases where an off-axis neighbour was silently substituted for "
            "the intended target.",
            "Batch export and single-tab CSV export: a note row appended to every sheet "
            "warns that positional matches return the nearest source within the search "
            "radius, and to verify results in crowded fields or for close binaries.",
            "Batch export filename now defaults to the original input filename plus "
            "_SOQyT_Query_by_Name/Coord and a date/time stamp.",
            "SIMBAD Object Type Code (OType) column fixed — was always blank due to a "
            "missing dict key in the result row builder.",
            "Batch export: SIMBAD measurement data split into six typed sheets (SpT, Plx, "
            "Dist, PM, RV, Rot) with proper SIMBAD column names; all six are always written "
            "— empty sheets show a 'no data' message rather than being omitted.",
            "Batch export: all sheets have frozen header row and column A, with center-aligned "
            "data cells.",
            "Batch export: Gaia DR3 Source ID now written as a text string to preserve full "
            "18-19 digit precision (previously truncated by float conversion).",
            "Batch export: positional photometric catalogs (2MASS, AllWISE, APASS, Tycho-2) "
            "export only the nearest match per target when multiple sources fall within the "
            "search radius.",
            "Batch export: SIMBAD sheets are always grouped together at the front of the "
            "workbook regardless of query mode.",
            "Coord-mode SIMBAD query changed from INNER JOIN to LEFT JOIN mesVar — now "
            "returns all stellar objects, not variables only.",
            "Batch config dialog: search radius field added to Name mode (previously used "
            "the main panel radius silently).",
            f"Auto-Run server cooldown: a {_COOLDOWN_SECS}-second pause is automatically "
            f"inserted every {_COOLDOWN_EVERY} targets during Auto-Run to prevent catalog "
            f"server rate-limit errors. A countdown is shown in the status bar.",
        ])
        entry("v1.1.0", "2026-05-19", [
            "Name entry hint expanded to show catalog-specific format examples "
            "(RR Lyr, WASP-24, GJ 3470, HD 216963, Gaia DR3 …).",
            "Resolved name display: after a name-mode search, the SIMBAD canonical "
            "main_id is shown below the search field (e.g. 'SIMBAD → HD 216963').",
            "AAVSO VSX detail panel: Remarks section (submitter + text) fetched from "
            "the VSX star page alongside References; both displayed with clickable links.",
            "AAVSO VSX detail panel: reorganised to columnar label:value layout; "
            "added clickable AAVSO VSX star page link.",
            "Gaia DR3 detail panel: reorganised to columnar label:value layout; "
            "added clickable catalog reference (Gaia Collaboration 2023, ADS).",
            "VizieR detail panels (2MASS, AllWISE, APASS DR9, Tycho-2): reorganised to "
            "columnar layout with clickable catalog references (ADS).",
            "VizieR queries expanded: 2MASS adds e_JHK, quality/contamination flags; "
            "AllWISE adds errors, 2MASS cross-ref, quality/PM flags; APASS adds B-V and "
            "errors; Tycho-2 adds errors, HIP cross-ID, proximity flag.",
            "SIMBAD Other Names: fixed-width column layout (3 per row, aligned on "
            "longest name) replaces ragged pipe-separated format.",
            "NEA detail tab source note font increased to match tab label size.",
            "Added Help menu with User Guide, Revision History, and About.",
            "Added version number to title bar and copyright to footer.",
            "Added SOQyT GitHub repo link in About dialog.",
            "SIMBAD detail panel expanded: per-measurement source citations for spectral "
            "type, parallax, proper motion, radial velocity, photometry, and stellar "
            "parameters — each value shows its bibcode as a hyperlink to NASA ADS.",
            "SIMBAD references: full bibliography (71+ entries) via ref + has_ref TAP join "
            "with paper titles shown inline; titles word-wrap aligned under the title start. "
            "Bibcodes are hyperlinks to NASA ADS.",
            "Reference year-range filter (debounced) with default upper bound = current year.",
            "Recent star name history: last 5 searches saved to config and recalled via "
            "Combobox dropdown.",
            "Results pane auto-sizes to fit the active tab row count; detail panel "
            "fills remaining space (replaces fixed 50/50 split).",
            "Left panel declutter: DATA SOURCES and FILTERS sections are now collapsible "
            "(▼/▶ toggle, both open by default).",
            "Gaia DR3 parameters moved to a ⚙ popup (click gear icon on Gaia DR3 row); "
            "added BP-RP color as a selectable Gaia parameter.",
            "SIMBAD detail measurement sections (SpT, Plx, Distance, PM, Radial Velocity, "
            "Rotation (v sin i), Photometry, Stellar Parameters) individually togglable "
            "via ⚙ popup (click gear icon on SIMBAD row).",
            "SIMBAD: fixed detail panel overwriting other tabs when a background fetch "
            "completes while a non-SIMBAD tab is active.",
            "AAVSO VSX: fixed RA parsing for decimal-degree format; added Constellation, "
            "Spectral Type, Discoverer, Epoch, Rise Duration, and Other Names to detail panel.",
            "NEA: replaced 5 sub-tabs (Overview / Orbital / Planet / Star / System) with a "
            "single flat results tab; all data remains accessible in the detail panel.",
            "NEA: added per-parameter references from pscomppars _reflink columns (22 "
            "parameters: discovery, orbital, planet, stellar, system). References appear in "
            "the detail panel grouped by unique paper with parameter lists.",
            "VizieR: added Washington Double Star Catalog (WDS, B/wds/wds) as a fifth "
            "sub-tab. Shows components, discoverer, first/last obs year, position angle, "
            "separation, magnitudes, and spectral type.",
            "VizieR: added Sixth Orbit Catalog (orb6) as a sixth sub-tab. Data fetched "
            "directly from the GSU/WDS website. Detail panel shows full orbital elements "
            "(period, epoch, semi-major axis, inclination, node, eccentricity, argument of "
            "periastron), grade, last obs year, and reference. If an orbital plot is "
            "available, a clickable link opens it in the browser.",
            "Star Name field: wildcard searches using * (e.g. RR*) trigger LIKE queries "
            "on SIMBAD and NEA, capped at 100 results per source.",
            "Star Name field: WDS identifiers auto-normalised — 'WDS 00001+5400' is "
            "silently corrected to 'WDS J00001+5400' before querying.",
            "SIMBAD filters (Object Type, Period range, Max Mag range, Ref year range) "
            "moved under the SIMBAD row in DATA SOURCES; standalone FILTERS section removed.",
            "Star Name cursor colour changed to white for visibility on dark background.",
            "Batch import: load a CSV or XLSX target list and query all catalogs line by "
            "line. Import via '📂 Import Batch…' button; choose a Star Name column or RA "
            "and Dec columns. Navigate targets with ◀ / ▶ buttons — results for each "
            "target are cached so you can step back without re-querying. Export all "
            "accumulated results to a multi-sheet XLSX (one sheet per catalog, with a "
            "'Target' column prepended) using '⬇ Export Batch Results'.",
            "Detail panels: RA and Dec now show decimal degrees in parentheses alongside "
            "the sexagesimal value (e.g. 20 17 34.66  (304.3944°)). Applies to all tabs: "
            "SIMBAD, VSX, 2MASS, AllWISE, APASS DR9, Tycho-2, WDS, Orb6, and Gaia DR3. "
            "Orb6 detail panel also gains RA and Dec fields (previously absent).",
        ])
        entry("v1.0.0", "2026-05-10", [
            "Initial release. Queries SIMBAD, AAVSO VSX, VizieR (2MASS, AllWISE, "
            "APASS DR9, Tycho-2), Gaia DR3, and NASA Exoplanet Archive. Search by "
            "name or coordinates. Filters for object type, period, and magnitude. "
            "Export to Excel and CSV.",
        ])

        txt.config(state="disabled")

        tk.Button(win, text="Close", command=win.destroy,
                  bg=PANEL, fg=FG, relief="flat",
                  font=("Segoe UI", 11), cursor="hand2", padx=12, pady=4
                  ).pack(pady=(0, 8))

    def _show_user_guide(self):
        win = tk.Toplevel(self)
        win.title("User Guide — Stellar Object Query Tool")
        win.configure(bg=BG)
        win.resizable(True, True)
        win.geometry("860x980")

        tk.Label(win, text="Stellar Object Query Tool — User Guide", bg=PANEL, fg=ACC,
                 font=("Segoe UI", 14, "bold"), pady=8).pack(fill="x")

        # Search bar
        sb = tk.Frame(win, bg=PANEL, padx=8, pady=5)
        sb.pack(fill="x")
        tk.Label(sb, text="Search:", bg=PANEL, fg=FG,
                 font=("Segoe UI", 12)).pack(side="left", padx=(0, 4))
        search_var = tk.StringVar()
        search_entry = tk.Entry(sb, textvariable=search_var, bg=ENT, fg=FG,
                                insertbackground=FG, font=("Segoe UI", 12),
                                width=28, relief="flat")
        search_entry.pack(side="left", padx=(0, 6))
        _find_btn = tk.Button(sb, text="Find Next",
                              bg=PANEL, fg=FG, activebackground=ACC, activeforeground=BG,
                              relief="flat", font=("Segoe UI", 11),
                              cursor="hand2", padx=8, pady=2)
        _find_btn.pack(side="left", padx=(0, 4))
        _clr_btn = tk.Button(sb, text="Clear",
                             bg=PANEL, fg=FG, activebackground=ACC, activeforeground=BG,
                             relief="flat", font=("Segoe UI", 11),
                             cursor="hand2", padx=8, pady=2)
        _clr_btn.pack(side="left", padx=(0, 8))
        search_lbl = tk.Label(sb, text="", bg=PANEL, fg=FG,
                              font=("Segoe UI", 11), width=14, anchor="w")
        search_lbl.pack(side="left")

        tf = tk.Frame(win, bg=BG)
        tf.pack(fill="both", expand=True, padx=8, pady=8)

        txt = tk.Text(tf, bg=ENT, fg=FG, font=("Segoe UI", 14),
                      relief="flat", wrap="word", cursor="arrow",
                      padx=14, pady=10, spacing1=2, spacing2=2)
        vsb = ttk.Scrollbar(tf, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        txt.pack(fill="both", expand=True)

        txt.tag_configure("h2",   foreground=ACC, font=("Segoe UI", 14, "bold"),
                          spacing1=14, spacing3=4)
        txt.tag_configure("bold", font=("Segoe UI", 14, "bold"))
        txt.tag_configure("i1",   lmargin1=22, lmargin2=22)
        txt.tag_configure("i2",   lmargin1=44, lmargin2=44)
        txt.tag_configure("shi",  background="#4a6b9f", foreground="white")
        txt.tag_configure("scur", background=ACC, foreground=BG)

        search_matches = []
        search_idx = [0]

        def _do_search(*_):
            txt.tag_remove("shi",  "1.0", "end")
            txt.tag_remove("scur", "1.0", "end")
            search_matches.clear()
            q = search_var.get().strip()
            if not q:
                search_lbl.config(text="")
                return
            start = "1.0"
            while True:
                pos = txt.search(q, start, stopindex="end", nocase=True)
                if not pos:
                    break
                end_pos = f"{pos}+{len(q)}c"
                txt.tag_add("shi", pos, end_pos)
                search_matches.append(pos)
                start = end_pos
            if search_matches:
                search_idx[0] = 0
                _highlight_current()
                search_lbl.config(text=f"1 / {len(search_matches)}")
            else:
                search_lbl.config(text="Not found")

        def _find_next(*_):
            if not search_matches:
                _do_search()
                return
            search_idx[0] = (search_idx[0] + 1) % len(search_matches)
            _highlight_current()
            search_lbl.config(text=f"{search_idx[0]+1} / {len(search_matches)}")

        def _highlight_current():
            txt.tag_remove("scur", "1.0", "end")
            if not search_matches:
                return
            pos = search_matches[search_idx[0]]
            q = search_var.get()
            end_pos = f"{pos}+{len(q)}c"
            txt.tag_add("scur", pos, end_pos)
            txt.see(pos)

        def _clear_search(*_):
            search_var.set("")
            search_matches.clear()
            search_idx[0] = 0
            search_lbl.config(text="")

        _find_btn.config(command=_find_next)
        _clr_btn.config(command=_clear_search)
        search_entry.bind("<Return>", _find_next)
        search_var.trace_add("write", _do_search)

        sections = [
            ("1.  Search Modes",     "sec_modes"),
            ("2.  Data Sources",     "sec_sources"),
            ("3.  Filters",          "sec_filters"),
            ("4.  Results & Detail", "sec_results"),
            ("5.  Exporting",        "sec_export"),
            ("6.  Batch Import",     "sec_batch"),
        ]

        # _section_lines maps mark name → line number, recorded just before each
        # heading is inserted.  _jump_to() uses this at click time to scroll the
        # heading to the exact top of the visible area using dlineinfo().
        _section_lines = {}

        def _jump_to(line_no):
            """Scroll so line_no is at the very top of the visible area.

            Strategy: scroll to the end of the document first so the target
            line is guaranteed to be *above* the viewport, then call see().
            When the target is above the viewport, Tkinter's see() scrolls up
            just enough to place the line at the TOP of the view — exactly
            what we want.  Because there is no update_idletasks() between the
            two calls the user never sees the intermediate bottom position.
            """
            idx = f"{line_no}.0"
            txt.yview_moveto(1.0)   # target is now above the viewport
            txt.see(idx)            # above → see() brings it to the TOP

        txt.insert("end", "TABLE OF CONTENTS\n", "h2")
        txt.insert("end", "\n")
        for label, mark in sections:
            tag = f"toc_{mark}"
            txt.insert("end", f"  {label}\n", tag)
            txt.tag_configure(tag, foreground=ACC, font=("Segoe UI", 14),
                              underline=True, lmargin1=16, lmargin2=16)
            txt.tag_bind(tag, "<Button-1>",
                         lambda e, m=mark: _jump_to(_section_lines[m]))
            txt.tag_bind(tag, "<Enter>",    lambda e: txt.config(cursor="hand2"))
            txt.tag_bind(tag, "<Leave>",    lambda e: txt.config(cursor="arrow"))
        txt.insert("end", "\n")

        def _h2(title, mark):
            # Record the exact line number before inserting the heading so _jump_to()
            # can scroll it precisely to the top of the view at click time.
            _section_lines[mark] = int(txt.index("end").split('.')[0])
            txt.insert("end", title + "\n", "h2")

        # Section 1 — Search Modes
        _h2("1.  SEARCH MODES", "sec_modes")
        txt.insert("end", "• ", "i1"); txt.insert("end", "By Name", ("i1", "bold"))
        txt.insert("end", " — enter a star name or identifier (e.g. \"RR Lyr\","
                   " \"V* AB Aur\", \"HIP 91262\", \"20176+2622\")."
                   " Searches all selected databases for that object.\n", "i1")
        txt.insert("end", "• ", "i1"); txt.insert("end", "By Coordinates", ("i1", "bold"))
        txt.insert("end", " — enter RA and Dec (degrees or hms/dms) and a search radius"
                   " in arcminutes. Returns all objects within that cone from all"
                   " selected databases.\n", "i1")
        txt.insert("end", "\n")

        # Section 2 — Data Sources
        _h2("2.  DATA SOURCES", "sec_sources")
        txt.insert("end", "• ", "i1"); txt.insert("end", "SIMBAD", ("i1", "bold"))
        txt.insert("end", " — CDS Strasbourg; broad object types, spectral types,"
                   " parallax, proper motion, and cross-identifiers.\n", "i1")
        txt.insert("end", "• ", "i1"); txt.insert("end", "AAVSO VSX", ("i1", "bold"))
        txt.insert("end", " — Variable Star Index; period, variability type, magnitude."
                   " Supports query filters — see Section 3.\n", "i1")
        txt.insert("end", "• ", "i1"); txt.insert("end", "VizieR", ("i1", "bold"))
        txt.insert("end", " — Six catalogues, each with its own checkbox so they can be"
                   " enabled or disabled independently:\n", "i1")
        for _cname, _cdesc in [
            ("2MASS",     "J, H, K near-infrared magnitudes."),
            ("AllWISE",   "W1–W4 mid-infrared magnitudes."),
            ("APASS DR9", "V and B optical magnitudes."),
            ("Tycho-2",   "BT, VT magnitudes and proper motions."),
            ("WDS",       "Washington Double Star Catalog (position angle, separation,"
                          " component magnitudes, discoverer). Supports query filters —"
                          " see Section 3."),
            ("Orb6",      "Sixth Orbit Catalog; computed visual binary orbits (period,"
                          " semi-major axis, inclination, eccentricity)."
                          " Clicking a row shows a link to the orbital plot and an"
                          " 'Animate this orbit' link that opens a sky-view and face-on"
                          " animation of the orbit. In the animation window the orbital"
                          " elements (P, a, e, i, Ω, ω, T) are editable: each box starts with"
                          " the catalog's own value and unit; change any of them and press"
                          " Apply (or Enter) to redraw, or 'Reset to Orb6' to go back. Edited"
                          " boxes are highlighted and a note says the orbit shown is no longer"
                          " the catalog's. Gaia DR4 orbits can be edited the same way."),
        ]:
            txt.insert("end", "  • ", "i2"); txt.insert("end", _cname, ("i2", "bold"))
            txt.insert("end", f" — {_cdesc}\n", "i2")
        txt.insert("end", "  VizieR and WDS results are positional — the app performs a cone"
                   " search centred on the resolved coordinates and returns all sources within"
                   " the search radius, sorted by angular distance (closest first). The"
                   " nearest source is therefore always listed at the top, but it may not"
                   " be the intended target in crowded fields or for close binaries. Always"
                   " check the Dist(\") column and verify identifications where separation"
                   " from the query centre is larger than expected. SIMBAD, Gaia DR3 (name"
                   " mode), VSX, and NEA use name- or ID-based resolution and are not"
                   " subject to this ambiguity.\n", "i1")
        txt.insert("end", "  VizieR mirrors: if the CDS Strasbourg VizieR service cannot be"
                   " reached (as during the CDS outage that began in late 2026), the"
                   " VizieR-based tabs automatically use the VizieR mirrors at CfA Harvard,"
                   " IDIA (South Africa) and China-VO, then try Strasbourg again after 10"
                   " minutes. Pan-STARRS and SkyMapper are not carried by the mirrors, so"
                   " while Strasbourg is down those tabs show 'Catalog N/A'. On the"
                   " mirrors the ROSAT exposure time may be blank.\n", "i1")
        txt.insert("end", "\n")
        txt.insert("end", "• ", "i1"); txt.insert("end", "Gaia DR3", ("i1", "bold"))
        txt.insert("end", " — ESA; parallax, proper motion, BP/RP magnitudes, RUWE,"
                   " radial velocity. Select columns via the Gaia ⚙ button.\n", "i1")
        txt.insert("end", "• ", "i1"); txt.insert("end", "Gaia DR4", ("i1", "bold"))
        txt.insert("end", " — ESA's fourth data release (reference epoch 2017.5). Same"
                   " columns as DR3 (the ⚙ button applies to both), plus Teff, log g,"
                   " [M/H], distance and extinction; Gaia's variability flag and best"
                   " class; the matching DR3 source ID; and, where present, Gaia"
                   " exoplanet-candidate, planetary-transit and binary-orbit (NSS)"
                   " solutions. For double stars Gaia resolves, the detail panel"
                   " shows separation (ρ) and position angle (θ) at 2017.5, the"
                   " companion, and, for pairs with a Gaia orbit, ρ/θ predicted for"
                   " today, with a link to animate the orbit. Pair and orbit values are"
                   " shown in Gaia's own units: separations in mas, period in days,"
                   " semi-major axis in mas and periastron time in days from 2017.5; θ is"
                   " calculated by the app from Gaia's RA/Dec offsets, which are also"
                   " shown. Name search also accepts 'Gaia DR4 <id>' and 'Gaia DR3 <id>'"
                   " (or a bare ID number). A DR3 ID is mapped to the DR4 source(s) Gaia"
                   " links to it, closest first; this takes about 10–20 seconds.\n", "i1")
        txt.insert("end", "• ", "i1"); txt.insert("end", "NEA", ("i1", "bold"))
        txt.insert("end", " — NASA Exoplanet Archive; planet and host-star parameters"
                   " (orbital, physical, stellar, system, references).\n", "i1")
        txt.insert("end", "\n")

        # Section 3 — Filters
        _h2("3.  FILTERS", "sec_filters")
        txt.insert("end", "Each catalog with a collapsible filter panel has a small arrow"
                   " (▶) below its checkbox. Click the arrow to expand or collapse the"
                   " filters. All filter fields are optional; blank or default fields are"
                   " ignored. Filters from different catalogs are fully independent.\n")
        txt.insert("end", "\n")
        txt.tag_configure("note", background="#3a2a00", foreground="#ffcc44",
                          font=("Segoe UI", 13, "bold"),
                          lmargin1=10, lmargin2=10, spacing1=6, spacing3=6)
        txt.insert("end",
                   "  ⚠  IMPORTANT — Filter-only searches (no RA/Dec entered) require"
                   " \"By Coordinates\" mode. Switch to By Coordinates, leave RA and Dec"
                   " blank, set your filter values, and click Run Query. The app will run"
                   " only the catalogs whose filters are set (SIMBAD or WDS); all others"
                   " will show \"Not searched\".\n", "note")
        txt.insert("end", "\n")

        txt.insert("end", "• ", "i1"); txt.insert("end", "SIMBAD Filters", ("i1", "bold"))
        txt.insert("end", " — collapsible panel under the SIMBAD checkbox."
                   " Available filters:\n", "i1")
        for _sf, _sd in [
            ("Object Type",      "Restrict to a SIMBAD object type code (e.g. RR* for "
                                 "RR Lyrae, V* for all variable stars). Select from the "
                                 "dropdown or type any SIMBAD otype code."),
            ("Period range",     "Period in days — min and/or max."),
            ("Max Mag range",    "Maximum (brightest) magnitude — min and/or max."),
            ("Ref year range",   "Year range for the variability reference epoch."),
        ]:
            txt.insert("end", "  • ", "i2"); txt.insert("end", _sf, ("i2", "bold"))
            txt.insert("end", f" — {_sd}\n", "i2")
        txt.insert("end", "  When any SIMBAD filter is set and RA/Dec is left blank, SIMBAD"
                   " runs a catalog-wide filter-only scan with no spatial constraint (results"
                   " capped at 500). Other catalogs are skipped in this mode.\n", "i1")
        txt.insert("end", "\n")

        txt.insert("end", "• ", "i1"); txt.insert("end", "VSX Filters", ("i1", "bold"))
        txt.insert("end", " — collapsible panel under the AAVSO VSX checkbox."
                   " Available filters:\n", "i1")
        for _vf, _vd in [
            ("Var Type",         "Variable star type — select from 74 standard VSX type "
                                 "codes (e.g. RRAB, DCEP, EA, EP, EP+BY) or type any "
                                 "custom value. Sent server-side to the VSX API so only "
                                 "matching objects are returned."),
            ("Period range",     "Period in days — min and/or max. Applied client-side."),
            ("Max Mag range",    "Maximum (brightest) magnitude — min and/or max. Applied client-side."),
            ("Amplitude ≥",      "Minimum variability amplitude in magnitudes, computed as "
                                 "MinMag − MaxMag. Objects with no min/max mag data are not "
                                 "excluded. Applied client-side."),
        ]:
            txt.insert("end", "  • ", "i2"); txt.insert("end", _vf, ("i2", "bold"))
            txt.insert("end", f" — {_vd}\n", "i2")
        txt.insert("end", "  When any VSX filter is set and RA/Dec is left blank, VSX runs a"
                   " catalog-wide filter-only scan. Other catalogs are skipped in this mode.\n", "i1")
        txt.insert("end", "\n")

        txt.insert("end", "• ", "i1"); txt.insert("end", "WDS Filters", ("i1", "bold"))
        txt.insert("end", " — collapsible panel under the WDS checkbox."
                   " Available filters:\n", "i1")
        for _wf, _wd in [
            ("RA (h)",           "Right Ascension range in decimal hours (e.g. 14 to 20)."),
            ("Dec (°)",          "Declination range in decimal degrees (e.g. 0 to 90)."),
            ('Sep (")',          "Most-recent separation range in arcseconds."),
            ("Mag primary",      "Primary component magnitude range."),
            ("Mag secondary",    "Secondary component magnitude range."),
            ("PA (°)",           "Most-recent position angle range in degrees."),
            ("N obs ≥",          "Minimum number of observations on record."),
            ("Last obs year",    "Range of years for the most recent observation."),
        ]:
            txt.insert("end", "  • ", "i2"); txt.insert("end", _wf, ("i2", "bold"))
            txt.insert("end", f" — {_wd}\n", "i2")
        txt.insert("end", "  When RA or Dec range filters are set, WDS runs as a sky-area"
                   " scan (no center point required). Enter RA/Dec in the main coordinate"
                   " fields for a standard cone search, or leave them blank to scan the"
                   " specified sky region. Other catalogs are skipped in sky-area scan"
                   " mode.\n", "i1")
        txt.insert("end", "\n")

        # Section 4 — Results & Detail
        _h2("4.  RESULTS & DETAIL", "sec_results")
        txt.insert("end", "Each database result appears in its own tab."
                   " Click any row to show full details in the Detail panel below the results.\n")
        txt.insert("end", "\n")
        txt.insert("end", "SIMBAD extended data (spectral type, parallax, proper motion, radial"
                   " velocity, photometry, stellar parameters, identifiers, and references) is"
                   " fetched in the background as soon as SIMBAD results arrive. Clicking a row"
                   " shows the detail immediately if ready, or displays a loading indicator if"
                   " still fetching. Subsequent clicks reuse the cached data. Use the SIMBAD ⚙"
                   " button to toggle which measurement sections are shown.\n")
        txt.insert("end", "\n")
        txt.insert("end", "Tab status dots: while a search runs, each catalog tab shows a"
                   " coloured dot — amber = still searching, green = results found,"
                   " grey = no results (or catalog not available), red = the search"
                   " failed. No dot means the catalog was not searched. Group tabs"
                   " (Variable Stars, Photometry, Spectroscopy, Exoplanets) show the most"
                   " urgent state of their catalogs and how many are still running, e.g."
                   " 'Photometry · 3 running'.\n")
        txt.insert("end", "\n")
        txt.insert("end", "Results tables size each column to fit its heading and its longest"
                   " value. If a row is wider than the window, use the horizontal"
                   " scrollbar under the table.\n")
        txt.insert("end", "\n")
        txt.insert("end", "Catalog values are shown exactly as each catalog provides them —"
                   " the app never rounds them. Some catalogs store numbers in a binary"
                   " format, so a value can appear with many digits (e.g."
                   " 0.5683499999999999); that is the value as sent. Values the app"
                   " calculates itself are rounded for display: the distance from the"
                   " search position (Dist), the sexagesimal RA/Dec, Gaia position angles,"
                   " orbit predictions and the animation readouts.\n")
        txt.insert("end", "\n")
        txt.insert("end", "RA and Dec are shown in both sexagesimal and decimal degrees"
                   " (in parentheses) throughout the Detail panel. The decimal degrees are"
                   " the catalog's own value, unrounded.\n")
        txt.insert("end", "\n")
        txt.insert("end", "When a query returns exactly one result it is auto-selected and its"
                   " detail is shown immediately (if that tab is active).\n")
        txt.insert("end", "\n")
        txt.insert("end", "Switching tabs updates the Detail panel to the selected row of"
                   " the newly active tab.\n")
        txt.insert("end", "\n")

        # Section 5 — Exporting
        _h2("5.  EXPORTING", "sec_export")
        txt.insert("end", "• ", "i1"); txt.insert("end", "Export Excel", ("i1", "bold"))
        txt.insert("end", " — saves the active tab's results to an .xlsx file.\n", "i1")
        txt.insert("end", "• ", "i1"); txt.insert("end", "Export CSV", ("i1", "bold"))
        txt.insert("end", " — saves the active tab's results to a .csv file.\n", "i1")
        txt.insert("end", "Both exports include all result columns for the active tab.\n")
        txt.insert("end", "Exports keep catalog values exactly: Excel cells show the same"
                   " decimals the catalog gave (trailing zeros included), and values with"
                   " more than 15 significant digits (which Excel would round) are written"
                   " as text.\n")
        txt.insert("end", "\n")
        txt.insert("end", "• ", "i1"); txt.insert("end", "Export Batch", ("i1", "bold"))
        txt.insert("end", " — available during a batch session (see section 6)."
                   " Saves all accumulated results to a styled multi-sheet Excel file."
                   " Each catalog gets its own colour-coded sheet with a frozen header row,"
                   " center-aligned cells, and auto-fit columns. SIMBAD sheets are grouped"
                   " first: main SIMBAD results followed by six measurement sheets (SpT,"
                   " Plx, Dist, PM, RV, Rot) — always present, showing \"no data\" when"
                   " empty — plus Photometry, Stell Params, Identifiers, and References"
                   " when data is available. All bibcodes are hyperlinked to NASA ADS."
                   " The Orb6 sheet includes a clickable Plot URL column.\n", "i1")
        txt.insert("end", "\n")

        # Section 6 — Batch Import
        _h2("6.  BATCH IMPORT", "sec_batch")
        txt.insert("end", "Import a CSV or Excel file to query a list of targets one by one.\n")
        txt.insert("end", "\n")
        txt.insert("end", "HOW TO USE\n", "bold")
        txt.insert("end", "1. Click \"Import Batch…\" in the left panel.\n", "i1")
        txt.insert("end", "2. Select a .csv or .xlsx file.\n", "i1")
        txt.insert("end", "3. In the Column Setup dialog:\n", "i1")
        txt.insert("end", "   • Name mode — choose the column that contains star names"
                   " or WDS designations.\n", "i2")
        txt.insert("end", "   • Coord mode — choose the columns for RA and Dec, and set"
                   " a search radius (arcmin).\n", "i2")
        txt.insert("end", "   • Auto-Run — check this box to query every row automatically"
                   " without interaction. The app steps through all targets in sequence"
                   " (1-second pause between each), then prompts to export when finished."
                   " A Cancel Auto-Run button appears in the batch bar during the run.\n", "i2")
        txt.insert("end", "4. Click \"Load Batch\". The first target is queried automatically.\n", "i1")
        txt.insert("end", "5. Use Prev / Next to move between targets. Results for each"
                   " target are stored as you navigate.\n", "i1")
        txt.insert("end", "6. Click \"Export Batch Results\" to save all accumulated results to a"
                   " multi-sheet Excel file (one sheet per database). The file is named"
                   " after the original input file with _SOQyT_Query_by_Name/Coord and a"
                   " date/time stamp appended by default.\n", "i1")
        txt.insert("end", "7. Click \"Close Batch\" to exit batch mode and clear results.\n", "i1")
        txt.insert("end", "\n")
        txt.insert("end", "NOTES\n", "bold")
        txt.insert("end", "• The header bar shows \"Auto-running: N / M\" during Auto-Run,"
                   " or \"N / M: target\" during manual navigation.\n", "i1")
        txt.insert("end", "• ", "i1"); txt.insert("end", "Coord mode runs faster than Name mode.", ("i1", "bold"))
        txt.insert("end", " Name mode must first resolve each name to coordinates via SIMBAD"
                   " before the other catalog queries can fire, and it pre-fetches SIMBAD"
                   " extended data (up to ~10 additional queries per star) in the background."
                   " Coord mode skips name resolution and fires all queries in parallel"
                   " immediately.\n", "i1")
        txt.insert("end", "• ", "i1"); txt.insert("end", "Server cooldown pauses", ("i1", "bold"))
        txt.insert("end", f" are inserted automatically during Auto-Run every"
                   f" {_COOLDOWN_EVERY} targets. A {_COOLDOWN_SECS}-second countdown"
                   f" is shown in the status bar (\"Server cooldown — resuming in Ns\")."
                   f" This prevents catalog server rate-limit errors during large batch"
                   f" runs.\n", "i1")
        txt.insert("end", "• Navigating away before a query finishes discards in-flight results"
                   " for that target.\n", "i1")
        txt.insert("end", "• Starting a manual search while in batch mode asks for confirmation"
                   " before clearing batch results.\n", "i1")
        txt.insert("end", "• Only results that have been loaded (by visiting the target or"
                   " running Auto-Run) are included in the batch export.\n", "i1")
        txt.insert("end", "\n")

        txt.config(state="disabled")

        tk.Button(win, text="Close", command=win.destroy,
                  bg=PANEL, fg=FG, relief="flat",
                  font=("Segoe UI", 14), cursor="hand2", padx=12, pady=4
                  ).pack(pady=(0, 8))

    def _render_simbad_detail(self, result_row):
        """Render SIMBAD detail from cached data dict, applying current year filter."""
        if result_row is None:
            return
        if self._active_tab_key() != 'simbad':
            return  # data already cached in result_row; renders on next SIMBAD tab selection
        data = result_row.get('_extended_detail')
        if not isinstance(data, dict):
            return

        try:
            yr_from = int(self._ref_year_from_var.get())
        except (ValueError, AttributeError):
            yr_from = None
        try:
            yr_to = int(self._ref_year_to_var.get())
        except (ValueError, AttributeError):
            yr_to = None

        d = lambda v: v if v else '—'
        meas = self._simbad_meas_vars   # shorthand
        segs = []

        # Basic fields from main query
        segs.append((
            f"Name: {d(result_row.get('Name'))}    "
            f"RA: {_ra_with_deg(d(result_row.get('RA_hms')))}    "
            f"Dec: {_dec_with_deg(d(result_row.get('Dec_dms')))}    "
            f"Type: {d(result_row.get('OType_label'))}    "
            f"Var Sub-type: {d(result_row.get('VarType'))}\n",
            None
        ))
        segs.append((
            f"Period: {d(result_row.get('Period'))} d    "
            f"Max Mag: {d(result_row.get('MaxMag'))}    "
            f"Min Mag: {d(result_row.get('MinMag'))}    "
            f"Band: {d(result_row.get('MagBand'))}    "
            f"Dist: {d(result_row.get('Dist_arcsec'))}\"    "
            f"Var refs: {d(result_row.get('N_refs'))}\n",
            None
        ))

        def _bib_seg(bc, prefix='  '):
            """Append an inline bibcode link at end of a measurement line."""
            if bc:
                segs.append((f'{prefix}', None))
                segs.append((bc, 'link'))

        # Spectral Type
        sptype_rows = data.get('sptype_rows', [])
        if sptype_rows and meas['spt'].get():
            segs.append(('\n', None))
            segs.append(('Spectral Type:\n', None))
            for sp, bc in sptype_rows:
                segs.append((f'  {sp}', None))
                _bib_seg(bc, '  ')
                segs.append(('\n', None))

        # Parallax
        plx_rows = data.get('plx_rows', [])
        if plx_rows and meas['plx'].get():
            segs.append(('\n', None))
            segs.append(('Parallax:\n', None))
            for plx, err, dist, bc in plx_rows:
                line = f'  {_raw(plx)}'
                line += f' ± {_raw(err)}' if err is not None else ''
                line += ' mas'
                if dist is not None:
                    line += f'  (≈ {dist:.0f} pc)'
                segs.append((line, None))
                _bib_seg(bc, '  ')
                segs.append(('\n', None))

        # Proper Motion
        pm_rows = data.get('pm_rows', [])
        if pm_rows and meas['pm'].get():
            segs.append(('\n', None))
            segs.append(('Proper Motion:\n', None))
            for pmra, pmde, era, ede, bc in pm_rows:
                line = f'  RA: {_raw(pmra)}'
                line += f' ± {_raw(era)}' if era is not None else ''
                line += f'   Dec: {_raw(pmde)}'
                line += f' ± {_raw(ede)}' if ede is not None else ''
                line += '  mas/yr'
                segs.append((line, None))
                _bib_seg(bc, '  ')
                segs.append(('\n', None))

        # Radial Velocity
        rv_rows = data.get('rv_rows', [])
        if rv_rows and meas['rv'].get():
            segs.append(('\n', None))
            segs.append(('Radial Velocity:\n', None))
            for vel, vtype, err, bc in rv_rows:
                line = f'  {_raw(vel)}'
                line += f' ± {_raw(err)}' if err is not None else ''
                line += ' km/s'
                if vtype:
                    line += f'  ({vtype})'
                segs.append((line, None))
                _bib_seg(bc, '  ')
                segs.append(('\n', None))

        # Photometry (individual flux measurements with bibcodes)
        flux_rows = data.get('flux_rows', [])
        if flux_rows and meas['flux'].get():
            segs.append(('\n', None))
            segs.append(('Photometry:\n', None))
            for band, val, err, bc in flux_rows:
                line = f'  {band}={_raw(val)}'
                line += f' ± {_raw(err)}' if err is not None else ''
                segs.append((line, None))
                _bib_seg(bc, '  ')
                segs.append(('\n', None))

        # Rotation (mesRot)
        rot_rows = data.get('rot_rows', [])
        if rot_rows and meas['rot'].get():
            segs.append(('\n', None))
            segs.append(('Rotation:\n', None))
            for vsini, err, bc in rot_rows:
                line = f'  v sin i = {_raw(vsini)}'
                line += f' ± {_raw(err)}' if err is not None else ''
                line += ' km/s'
                segs.append((line, None))
                _bib_seg(bc, '  ')
                segs.append(('\n', None))

        # Distance (mesDistance)
        dist_rows = data.get('dist_rows', [])
        if dist_rows and meas['dist'].get():
            segs.append(('\n', None))
            segs.append(('Distance:\n', None))
            for dist, err, unit, bc in dist_rows:
                line = f'  {_raw(dist)}'
                line += f' ± {_raw(err)}' if err is not None else ''
                line += f' {unit}'
                segs.append((line, None))
                _bib_seg(bc, '  ')
                segs.append(('\n', None))

        # Stellar parameters (mesFe_H)
        fe_h_rows = data.get('fe_h_rows', [])
        if fe_h_rows and meas['fe_h'].get():
            segs.append(('\n', None))
            segs.append(('Stellar Parameters:\n', None))
            for teff, log_g, fe_h, bibcode in fe_h_rows:
                parts = []
                if teff  is not None: parts.append(f"Teff={_raw(teff)} K")
                if log_g is not None: parts.append(f"log g={_raw(log_g)}")
                if fe_h  is not None: parts.append(f"[Fe/H]={_raw(fe_h)}")
                segs.append(('  ' + '   '.join(parts), None))
                _bib_seg(bibcode, '  ')
                segs.append(('\n', None))

        if data.get('nbref') is not None:
            segs.append(('\n', None))
            segs.append((f"Total refs in SIMBAD: {data['nbref']}\n", None))

        # Identifiers — fixed-width columns (3 per row, width = longest name)
        identifiers = data.get('identifiers', [])
        if identifiers:
            segs.append(('\n', None))
            segs.append(('Other Names:\n', None))
            col_w = max(len(n) for n in identifiers)
            for i in range(0, len(identifiers), 3):
                chunk = identifiers[i:i+3]
                row_str = '  ' + '   '.join(n.ljust(col_w) for n in chunk).rstrip() + '\n'
                segs.append((row_str, None))

        # References (year-filtered)
        refs      = data.get('refs', [])
        nbref     = data.get('nbref')
        ref_titles = data.get('ref_titles', {})
        if refs:
            if yr_from is not None or yr_to is not None:
                filtered = []
                for bib in refs:
                    try:
                        year = int(bib[:4])
                        if yr_from is not None and year < yr_from: continue
                        if yr_to   is not None and year > yr_to:   continue
                        filtered.append(bib)
                    except (ValueError, IndexError):
                        filtered.append(bib)
                yr_parts = []
                if yr_from is not None: yr_parts.append(f"from {yr_from}")
                if yr_to   is not None: yr_parts.append(f"to {yr_to}")
                count_str = f"{len(filtered)} of {len(refs)} collected"
                if nbref is not None: count_str += f" / {nbref} total in SIMBAD"
                hdr = f"References ({', '.join(yr_parts)})  [{count_str}]:\n"
            else:
                filtered = refs
                count_str = f"{len(refs)} collected"
                if nbref is not None: count_str += f" / {nbref} total in SIMBAD"
                hdr = f"References  [{count_str}]:\n"
            segs.append(('\n', None))
            segs.append((hdr, None))
            for bib in filtered:
                wrapped = self._wrap_ref_title(ref_titles.get(bib, ''))
                segs.append(((bib, wrapped), 'ref_entry'))

        self._set_detail_rich(segs)

    def _make_link_tag(self, txt, bib):
        """Configure and return a unique hyperlink tag for a bibcode."""
        link_tag = f"_lnk_{bib}"
        url = f"https://ui.adsabs.harvard.edu/abs/{urllib.parse.quote(bib)}"
        txt.tag_configure(link_tag, foreground=ACC, underline=True)
        txt.tag_bind(link_tag, '<Button-1>', lambda e, u=url: webbrowser.open(u))
        txt.tag_bind(link_tag, '<Enter>',    lambda e: txt.config(cursor='hand2'))
        txt.tag_bind(link_tag, '<Leave>',    lambda e: txt.config(cursor='arrow'))
        return link_tag

    def _wrap_ref_title(self, title, prefix_chars=24):
        """Word-wrap a ref title so continuation lines align under the title start."""
        if not title:
            return ''
        txt = self._detail_text
        w = txt.winfo_width()
        if w < 100:
            w = 800
        if not hasattr(self, '_ref_char_w'):
            f = tkfont.Font(font=txt.cget('font'))
            self._ref_char_w = max(1, f.measure('M'))
        # Subtract ~20px for widget internal padding + scrollbar
        chars_per_line = max(40, (w - 20) // self._ref_char_w)
        avail = max(15, chars_per_line - prefix_chars)
        words = title.split()
        if not words:
            return ''
        lines, current, current_len = [], [], 0
        for word in words:
            wl = len(word)
            if not current:
                current.append(word)
                current_len = wl
            elif current_len + 1 + wl <= avail:
                current.append(word)
                current_len += 1 + wl
            else:
                lines.append(' '.join(current))
                current = [word]
                current_len = wl
        if current:
            lines.append(' '.join(current))
        return ('\n' + ' ' * prefix_chars).join(lines)

    def _set_detail_rich(self, segments):
        """Insert (text, tag) segments into the detail panel.
        tag='link'      → clickable ADS bibcode link
        tag='ref_entry' → text=(bib, pre-wrapped-title) tuple
        """
        txt = self._detail_text
        txt.config(state='normal')
        txt.delete('1.0', 'end')
        for text, tag in segments:
            if tag == 'ref_entry':
                bib, title = text
                link_tag = self._make_link_tag(txt, bib)
                txt.insert('end', '  ')
                txt.insert('end', bib, link_tag)
                if title:
                    txt.insert('end', f'   {title}')
                txt.insert('end', '\n')
            elif tag == 'link':
                link_tag = self._make_link_tag(txt, text)
                txt.insert('end', text, link_tag)
            else:
                txt.insert('end', text)
        txt.config(state='disabled')

    def _auto_size_pane(self):
        """Shrink the results pane to fit the active tab's row count; detail fills the rest."""
        if not hasattr(self, '_right_pane'):
            return
        try:
            key = self._active_tab_key()
        except Exception:
            key = None
        n = len(self._results.get(key, [])) if key else 0
        _vizier_sub = {k for k, _, _ in self.VIZIER_SUBTABS}
        if key == 'nea':
            OVERHEAD = 220   # NEA has an extra note label (~90px)
        elif key in _vizier_sub:
            OVERHEAD = 168   # VizieR sub-tabs carry both main and sub-notebook tab bars
        else:
            OVERHEAD = 128
        ROW_H    = TREE_ROW_H    # matches the Treeview style's rowheight
        target   = OVERHEAD + n * ROW_H
        win_h = self.winfo_height()
        if win_h < 50:
            win_h = 900
        target = max(80, min(target, int(win_h * 0.65)))
        self._right_pane.sash_place(0, 0, target)

    def _on_ref_year_filter_change(self, *args):
        if self._year_filter_job:
            self.after_cancel(self._year_filter_job)
        self._year_filter_job = self.after(400, self._apply_year_filter_rerender)

    def _apply_year_filter_rerender(self):
        self._year_filter_job = None
        row = self._active_simbad_row
        if row is not None and isinstance(row.get('_extended_detail'), dict):
            self._render_simbad_detail(row)

    # ──────────────────────────────────────────────────────────
    # Status bar
    # ──────────────────────────────────────────────────────────

    def _set_status(self, msg):
        self._status_var.set(msg)


# ──────────────────────────────────────────────────────────────
# Entry point
# ──────────────────────────────────────────────────────────────

if __name__ == '__main__':
    app = StarQueryApp()
    app.mainloop()
