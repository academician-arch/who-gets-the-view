# -*- coding: utf-8 -*-
r"""
Who Gets the View? Daylight, nature views and quietness across room functions in residential interiors
=======================================================================================================
Analysis pipeline for the article submitted to the International Journal of Arts, Architecture & Design (JAARD).
Version 2 (revision): hierarchical models, window orientation from plan geometry and extended robustness checks.

What the script does
  1. Downloads Swiss Dwellings v3.0.0 from Zenodo (about 932 MB, CC BY 4.0), verifies its MD5 checksum and
     extracts geometries.csv and simulations.csv. An interrupted download resumes on the next run; previously
     extracted files are reused.
  2. Maps room types to four habitable functions, keeps apartments with at least one living room and one
     bedroom/study, draws one apartment per building and then a random sample (default 1,000, seed 42).
  3. Derives window orientation, balcony doors, window area and building configuration from the plan geometry.
  4. Runs the analyses:
     RQ1  linear mixed models with random intercepts for sites and apartments, variance partitioning across
          site, apartment and room levels, pairwise contrasts (Holm); Kruskal-Wallis and Dunn as descriptive tests
     RQ2  Wilcoxon signed-rank tests within apartments, rank-biserial correlation, probability of superiority,
          site-cluster bootstrap CIs and equivalence tests against smallest effects of practical interest
     RQ3  mixed models (main), OLS with apartment- or site-clustered errors, fractional logit for greenery share,
          median regression, alternative measures of openness and depth, diagnostics and VIF
     RQ4  Spearman and partial Spearman correlations with site-cluster bootstrap CIs, independence tests for
          median and tertile splits, mixed-model comparisons across quadrants
     Robustness: second random sample, all eligible buildings, one apartment per site, single-floor apartments,
          room-label variants, alternative view statistics and daily-mean daylight
  5. Saves the article figures as 300 dpi PNG and vector PDF, plus supplementary figures and a floor-plan atlas.
  6. Writes all result tables to a formatted Excel workbook and to CSV files, and saves the room-level
     analysis sample and the sampled apartment identifiers.
  7. Puts every output in JAARD_outputs_<date_time>/ and in a ZIP archive of the same name.

Usage
  python jaard_analysis.py                  (run from the folder that contains this script)
  python jaard_analysis.py --quick          (fast check on a small sample before the full run)
  python jaard_analysis.py --help           (list all options)

  Required packages are listed in requirements.txt (pip install -r requirements.txt).
  Use --install to let the script install missing packages with pip.

Notes
  * The statistical models are implemented with NumPy and SciPy. When statsmodels is installed, the mixed model
    and the cluster-robust OLS are cross-checked against it and the comparison is written to the log.
  * The analysis runs on the CPU; no GPU is used. A first run takes about 30 to 60 minutes on a desktop PC, most of
    it spent downloading the data and reading the plan geometry; later runs reuse the downloaded data.
  * The extracted data need several GB of disk space; keep at least 5 GB free.
  * The room-type mapping is printed to the log and saved to the Room_type_mapping sheet. Adjust
    ROOM_TYPE_OVERRIDES below if a dataset version uses different labels.
"""
import os, sys, re, time, json, math, zipfile, shutil, hashlib, warnings, datetime, platform, subprocess
import argparse, traceback, importlib

for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:  # noqa: BLE001
        pass

if sys.version_info < (3, 9):
    sys.exit("This script requires Python 3.9 or later.")

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

# ============================== SETTINGS ==============================
DATA_URL   = "https://zenodo.org/records/7788422/files/swiss-dwellings-v3.0.0.zip?download=1"
DATA_MD5   = "3b7915ecd5bf8e492a3e78c598b74123"   # MD5 published on the Zenodo record
SCRIPT_VERSION = "2.0.2"   # 1.x = submitted analysis; 2.x = revision
ZIP_NAME   = "swiss-dwellings-v3.0.0.zip"

N_APARTMENTS = 1000     # apartments in the main sample (one per building); 0 = all eligible buildings
SEED_MAIN    = 42       # main sample
SEED_SENS    = 2026     # sensitivity sample
N_BOOT       = 2000     # bootstrap resamples (sites are resampled)
N_BOOT_QR    = 200      # bootstrap resamples for median regression (0 = coefficients only)
N_ATLAS      = 24       # apartments drawn in the floor-plan atlas
FIG_DPI      = 300
FIG_FORMATS  = ["png", "pdf"]   # add "tiff" if required

# Smallest effect sizes of practical interest (SESOI) for equivalence tests of the paired median difference
# (living room minus bedroom/study). Adjust and justify in the text; outcomes without a value are not tested.
SESOI = {"noise_night": 3.0, "noise_day": 3.0,                 # dB(A)
         "green_share": 0.05, "green_grey_ratio": 0.05,        # share
         "sun_winter_noon": 0.10, "sun_equinox_noon": 0.10, "sun_summer_noon": 0.10}   # klx (100 lux)

# Room functions (labels used in tables and figures)
ROOM_ORDER  = ["living", "bedroom", "kitchen", "dining"]
ROOM_LABELS = {"living": "Living room", "bedroom": "Bedroom/study", "kitchen": "Kitchen", "dining": "Dining"}
ROOM_SHORT  = {"living": "Living", "bedroom": "Bed/study", "kitchen": "Kitchen", "dining": "Dining"}
ROOM_ABBR   = {"living": "LR", "bedroom": "BR", "kitchen": "K", "dining": "D"}
# Manual mapping of raw dataset labels, e.g. {"KITCHEN_DINING": "dining", "STUDIO": None}
ROOM_TYPE_OVERRIDES = {}
# Area labels treated as private outdoor space when classifying what lies behind a window or door
OUTDOOR_WORDS = ("BALCONY", "LOGGIA", "WINTERGARTEN", "WINTER_GARDEN", "TERRACE", "GARDEN", "PATIO", "OUTDOOR",
                 "ROOF", "ARCADE", "VERANDA")
# ======================================================================

ap = argparse.ArgumentParser(description="Who Gets the View? analysis pipeline (Swiss Dwellings v3.0.0)")
ap.add_argument("--workdir", default=SCRIPT_DIR, help="working folder for data and outputs (default: script folder)")
ap.add_argument("--zip", default=None, help="path to a manually downloaded swiss-dwellings-v3.0.0.zip")
ap.add_argument("--n", type=int, default=N_APARTMENTS, help="apartments in the main sample (0 = all eligible buildings)")
ap.add_argument("--seed", type=int, default=SEED_MAIN, help="seed of the main sample")
ap.add_argument("--seed2", type=int, default=SEED_SENS, help="seed of the sensitivity sample")
ap.add_argument("--boot", type=int, default=N_BOOT, help="number of bootstrap resamples")
ap.add_argument("--boot-qr", type=int, default=N_BOOT_QR, help="bootstrap resamples for median regression (0 = none)")
ap.add_argument("--atlas", type=int, default=N_ATLAS, help="number of apartments in the floor-plan atlas")
ap.add_argument("--quick", action="store_true",
                help="fast check: 200 apartments, 200 bootstrap resamples, 30 for median regression, 6 atlas plans")
ap.add_argument("--skip-geometry", action="store_true", help="do not derive window orientation from plan geometry")
ap.add_argument("--no-crosscheck", action="store_true", help="do not cross-check models against statsmodels")
ap.add_argument("--no-md5", action="store_true", help="skip the MD5 check of the zip file")
ap.add_argument("--no-open", action="store_true", help="do not open the output folder when finished (Windows)")
ap.add_argument("--install", action="store_true", help="install missing or outdated packages with pip")
ap.add_argument("--csv-semicolon", action="store_true",
                help="write CSV files with ';' as separator and ',' as decimal mark (for European Excel)")
ARGS = ap.parse_args()

N_APARTMENTS, SEED_MAIN, SEED_SENS = ARGS.n, ARGS.seed, ARGS.seed2
N_BOOT, N_BOOT_QR, N_ATLAS = ARGS.boot, ARGS.boot_qr, ARGS.atlas
if ARGS.quick:
    N_APARTMENTS, N_BOOT, N_BOOT_QR, N_ATLAS = min(N_APARTMENTS or 200, 200), min(N_BOOT, 200), min(N_BOOT_QR, 30), min(N_ATLAS, 6)
VERIFY_MD5 = not ARGS.no_md5
CSV_KW = (dict(sep=";", decimal=",", encoding="utf-8-sig") if ARGS.csv_semicolon
          else dict(sep=",", decimal=".", encoding="utf-8"))

WORK_DIR = os.path.abspath(ARGS.workdir)
ZIP_PATH = os.path.abspath(ARGS.zip) if ARGS.zip else os.path.join(WORK_DIR, ZIP_NAME)
RAW_DIR  = os.path.join(WORK_DIR, "swiss_dwellings_raw")
STAMP    = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
OUT_DIR  = os.path.join(WORK_DIR, f"JAARD_outputs_{STAMP}" + ("_quick" if ARGS.quick else ""))
FIG_DIR  = os.path.join(OUT_DIR, "figures")
PLAN_DIR = os.path.join(FIG_DIR, "floorplans")
TAB_DIR  = os.path.join(OUT_DIR, "tables")
CSV_DIR  = os.path.join(TAB_DIR, "csv")
DATA_DIR = os.path.join(OUT_DIR, "data")
LOG_DIR  = os.path.join(OUT_DIR, "logs")
for _d in [WORK_DIR, RAW_DIR, FIG_DIR, PLAN_DIR, TAB_DIR, CSV_DIR, DATA_DIR, LOG_DIR]:
    os.makedirs(_d, exist_ok=True)

LOG = []
LOG_PATH = os.path.join(LOG_DIR, "run_log.txt")

def log(*args):
    msg = " ".join(str(a) for a in args)
    print(msg, flush=True)
    LOG.append(msg)
    with open(LOG_PATH, "a", encoding="utf-8") as f:
        f.write(msg + "\n")

T0 = time.time()

def step(title):
    log("")
    log("=" * 78)
    log(f"{title}   [elapsed: {(time.time() - T0) / 60:.1f} min]")
    log("=" * 78)

def _excepthook(etype, value, tb):
    text = "".join(traceback.format_exception(etype, value, tb))
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write("\nERROR:\n" + text)
    except Exception:  # noqa: BLE001
        pass
    if issubclass(etype, KeyboardInterrupt):
        print("\nStopped by user. An interrupted download resumes when the script is run again.")
        return
    sys.__stderr__.write(text)
    print("\n" + "!" * 78)
    print("The run stopped with an error.")
    print(f"Details: {LOG_PATH}")
    print("!" * 78)

sys.excepthook = _excepthook

WARNINGS = []

def warn(msg):
    WARNINGS.append(msg)
    log("WARNING:", msg)

def guarded(label):
    """Decorator: run an optional analysis block; on failure log the error and continue."""
    def deco(fn):
        def run(*a, **k):
            try:
                return fn(*a, **k)
            except Exception as e:  # noqa: BLE001
                warn(f"{label} failed ({type(e).__name__}: {e}); the run continues without it.")
                with open(LOG_PATH, "a", encoding="utf-8") as f:
                    f.write(traceback.format_exc() + "\n")
                return None
        return run
    return deco

log(f"Start: {datetime.datetime.now():%Y-%m-%d %H:%M} | Python {platform.python_version()} | {platform.platform()}")
log(f"Working folder: {WORK_DIR}")
log(f"Output folder:  {OUT_DIR}")
log(f"Settings: n={N_APARTMENTS or 'all'}, seed={SEED_MAIN}, seed2={SEED_SENS}, bootstrap={N_BOOT}, "
    f"bootstrap (median regression)={N_BOOT_QR}, atlas={N_ATLAS}, quick={ARGS.quick}")

# =============================================================================
# 1. Packages
# =============================================================================
step("1. Packages")
from importlib import metadata as _md

REQUIRED = [("numpy", "1.23"), ("pandas", "2.0"), ("scipy", "1.9"), ("matplotlib", "3.6"),
            ("openpyxl", "3.0"), ("requests", "2.25")]

def _vtuple(v):
    return tuple(int(x) for x in re.findall(r"\d+", v)[:3])

_need = []
for _dist, _min in REQUIRED:
    try:
        _v = _md.version(_dist)
    except _md.PackageNotFoundError:
        _v = None
    if _v is None or _vtuple(_v) < _vtuple(_min):
        _need.append(f"{_dist}>={_min}")
FULL_SET = [f"{d}>={m}" for d, m in REQUIRED]
if _need and any(n.startswith("numpy") for n in _need):
    _need = FULL_SET   # upgrade everything together when numpy changes (avoids binary incompatibilities)
if _need:
    if not ARGS.install:
        sys.exit("Missing or outdated packages: " + " ".join(_need) + "\nInstall them with:\n  "
                 f'"{sys.executable}" -m pip install -r requirements.txt\n'
                 "or run the script again with --install.")
    log("Installing/upgrading:", " ".join(_need))
    subprocess.run([sys.executable, "-m", "pip", "install", "--upgrade", *_need], check=True)
    importlib.invalidate_caches()
    try:
        import site
        _us = site.getusersitepackages()
        if os.path.isdir(_us) and _us not in sys.path:
            sys.path.append(_us)
    except Exception:  # noqa: BLE001
        pass

try:
    import numpy as np
    import pandas as pd
    from scipy import stats
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager
    from matplotlib.patches import FancyBboxPatch, PathPatch, Rectangle, FancyArrowPatch
    from matplotlib.path import Path as MPath
    from matplotlib.colors import LinearSegmentedColormap, Normalize, to_rgb
    from matplotlib.backends.backend_pdf import PdfPages
    from matplotlib.ticker import FuncFormatter
except Exception as _e:  # noqa: BLE001  (e.g. numpy 1.x/2.x binary incompatibility)
    if not ARGS.install:
        raise
    log(f"Packages could not be imported ({type(_e).__name__}: {_e}). Upgrading all of them together...")
    subprocess.run([sys.executable, "-m", "pip", "install", "--upgrade", *FULL_SET], check=True)
    sys.exit("Packages upgraded. Please run the script again with the same command.")

warnings.filterwarnings("ignore", category=FutureWarning)
warnings.filterwarnings("ignore", category=RuntimeWarning)
pd.set_option("display.width", 160)
pd.set_option("display.max_columns", 30)

def _dist_version(name):
    try:
        return _md.version(name)
    except _md.PackageNotFoundError:
        return "n/a"

VERSIONS = {
    "python": platform.python_version(), "numpy": np.__version__, "pandas": pd.__version__,
    "scipy": __import__("scipy").__version__, "matplotlib": matplotlib.__version__,
    "openpyxl": _dist_version("openpyxl"), "statsmodels (cross-check only)": _dist_version("statsmodels"),
}
log("Versions:", VERSIONS)

# =============================================================================
# 2. Download, verify and extract the data
# =============================================================================
step("2. Data")

def md5sum(path, block=16 * 1024 * 1024):
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(block), b""):
            h.update(chunk)
    return h.hexdigest()

def download(url, dest, retries=6):
    import requests
    tmp = dest + ".part"
    for attempt in range(1, retries + 1):
        try:
            have = os.path.getsize(tmp) if os.path.exists(tmp) else 0
            headers = {"Range": f"bytes={have}-"} if have else {}
            with requests.get(url, stream=True, timeout=60, headers=headers) as r:
                if r.status_code == 416:          # .part file already complete
                    os.replace(tmp, dest)
                    return
                r.raise_for_status()
                if have and r.status_code != 206:  # server does not support resuming; start again
                    have = 0
                total = int(r.headers.get("content-length", 0)) + have
                if have:
                    log(f"   Resuming: {have / 1e6:,.0f} MB already downloaded")
                done, t_start, last = have, time.time(), 0.0
                with open(tmp, "ab" if have else "wb") as f:
                    for chunk in r.iter_content(chunk_size=4 * 1024 * 1024):
                        if not chunk:
                            continue
                        f.write(chunk)
                        done += len(chunk)
                        now = time.time()
                        if now - last >= 1.0:
                            speed = (done - have) / max(now - t_start, 1e-6)
                            eta = (total - done) / speed / 60 if speed > 0 and total else 0
                            print(f"\r   {done / 1e6:,.0f} / {total / 1e6:,.0f} MB   {speed / 1e6:.1f} MB/s   "
                                  f"about {eta:.1f} min left     ", end="", flush=True)
                            last = now
                print()
            if total and os.path.getsize(tmp) < total:
                raise IOError(f"incomplete download ({os.path.getsize(tmp):,} / {total:,} bytes)")
            os.replace(tmp, dest)
            log(f"   Download complete: {os.path.getsize(dest) / 1e6:,.0f} MB")
            return
        except KeyboardInterrupt:
            print()
            raise
        except Exception as e:  # noqa: BLE001
            print()
            log(f"   Download attempt {attempt}/{retries} interrupted: {e}")
            time.sleep(min(30, 5 * attempt))
    raise RuntimeError("The data could not be downloaded. Download the zip file from "
                       f"https://zenodo.org/records/7788422 with a browser, put it in {WORK_DIR} and run the script again.")

def find_csv(prefix):
    for name in sorted(os.listdir(RAW_DIR)):
        low = name.lower()
        if low.startswith(prefix) and low.endswith(".csv"):
            return os.path.join(RAW_DIR, name)
    return None

def extract_member(zf, prefix):
    cands = [m for m in zf.namelist()
             if os.path.basename(m).lower().startswith(prefix) and os.path.basename(m).lower().endswith(".csv")]
    if not cands:
        raise FileNotFoundError(f"'{prefix}*.csv' not found in the zip file. Contents: {zf.namelist()[:30]}")
    member = sorted(cands, key=len)[0]
    info = zf.getinfo(member)
    target = os.path.join(RAW_DIR, os.path.basename(member))
    if os.path.exists(target) and os.path.getsize(target) == info.file_size:
        return target
    log(f"Extracting: {member} ({info.file_size / 1e6:,.0f} MB)")
    with zf.open(member) as src, open(target + ".tmp", "wb") as dst:
        shutil.copyfileobj(src, dst, 16 * 1024 * 1024)
    os.replace(target + ".tmp", target)
    return target

GEO_PATH, SIM_PATH = find_csv("geometries"), find_csv("simulations")
if GEO_PATH and SIM_PATH and not os.path.exists(ZIP_PATH):
    ZIP_MD5 = "not checked (previously extracted CSV files reused)"
    log("Using previously extracted CSV files (zip file not needed).")
else:
    if not os.path.exists(ZIP_PATH):
        log(f"Downloading Swiss Dwellings v3.0.0 (about 932 MB) to {ZIP_PATH}")
        download(DATA_URL, ZIP_PATH)
    else:
        log("Zip file found:", ZIP_PATH)
    if VERIFY_MD5:
        log("Verifying MD5...")
        ZIP_MD5 = md5sum(ZIP_PATH)
        log("MD5:", ZIP_MD5, "| expected:", DATA_MD5)
        if ZIP_MD5 != DATA_MD5:
            bad = ZIP_PATH + ".corrupt"
            os.replace(ZIP_PATH, bad)
            raise RuntimeError(f"MD5 mismatch; the download may be corrupt (moved to {bad}). "
                               "Run the script again to download the data again.")
    else:
        ZIP_MD5 = "not checked (--no-md5)"
    with zipfile.ZipFile(ZIP_PATH) as zf:
        log("Zip contents:", [m for m in zf.namelist() if not m.endswith("/")][:20])
        GEO_PATH = extract_member(zf, "geometries")
        SIM_PATH = extract_member(zf, "simulations")
log("geometries:", GEO_PATH, f"({os.path.getsize(GEO_PATH) / 1e6:,.0f} MB)")
log("simulations:", SIM_PATH, f"({os.path.getsize(SIM_PATH) / 1e6:,.0f} MB)")

# =============================================================================
# 3. Load the data
# =============================================================================
step("3. Load the data")
# geometries.csv is read in chunks and only area (room) rows are kept here; window and door geometry is read in
# step 6b. Only the required columns are read from simulations.csv. Requested and found columns are written to the
# Column_map sheet, and the full list of simulation columns to the Dataset_columns sheet.
ID_COLS = ["area_id", "unit_id", "apartment_id", "floor_id", "building_id", "site_id", "plan_id"]

def to_int_id(s):
    return pd.to_numeric(s, errors="coerce").astype("Int64")

geo_header = pd.read_csv(GEO_PATH, nrows=0).columns.tolist()
log("geometries.csv columns:", geo_header)
for req in ["area_id", "entity_type", "entity_subtype"]:
    if req not in geo_header:
        raise KeyError(f"Column '{req}' not found in geometries.csv.")
GEO_USE = [c for c in ID_COLS + ["unit_usage", "entity_type", "entity_subtype", "elevation", "height"] if c in geo_header]

parts, N_GEO_ROWS = [], 0
GEO_TYPES = {}
for ch in pd.read_csv(GEO_PATH, usecols=GEO_USE, chunksize=500_000, low_memory=False, dtype={"apartment_id": str}):
    N_GEO_ROWS += len(ch)
    et = ch["entity_type"].astype(str).str.lower()
    for (t, s), n in ch.assign(_t=et, _s=ch["entity_subtype"].astype(str).str.upper()).groupby(["_t", "_s"]).size().items():
        GEO_TYPES[(t, s)] = GEO_TYPES.get((t, s), 0) + int(n)
    parts.append(ch[et.eq("area")])
areas = pd.concat(parts, ignore_index=True)
del parts
for c in ["area_id", "unit_id", "floor_id", "building_id", "site_id", "plan_id"]:
    if c in areas:
        areas[c] = to_int_id(areas[c])
areas["apartment_id"] = areas["apartment_id"].astype("string") if "apartment_id" in areas else pd.NA
areas["entity_subtype"] = areas["entity_subtype"].astype("string").str.strip().str.upper()
if "unit_usage" in areas:
    areas["unit_usage"] = areas["unit_usage"].astype("string").str.upper()
areas["elevation"] = pd.to_numeric(areas["elevation"], errors="coerce") if "elevation" in areas else np.nan
GEO_ENTITY_TYPES = (pd.DataFrame([{"entity_type": t, "entity_subtype": s, "n_rows": n} for (t, s), n in GEO_TYPES.items()])
                    .sort_values(["entity_type", "n_rows"], ascending=[True, False]))
log(f"geometries.csv: {N_GEO_ROWS:,} rows, {len(areas):,} area rows")
log("Opening subtypes:", GEO_ENTITY_TYPES[GEO_ENTITY_TYPES.entity_type == "opening"][["entity_subtype", "n_rows"]]
    .to_dict("records"))

sim_header = pd.read_csv(SIM_PATH, nrows=0).columns.tolist()
log(f"simulations.csv: {len(sim_header)} columns")

def _col_group(c):
    m = re.match(r"^(layout|view|sun|noise|connectivity)_", c)
    return m.group(1) if m else "identifier/other"

DATASET_COLUMNS = pd.DataFrame({"column": sim_header, "group": [_col_group(c) for c in sim_header]})

def resolve(name):
    for cand in [name, name + "_median", name + "_mean"]:
        if cand in sim_header:
            return cand
    return None

WANT = {
    "area_id": "area_id", "unit_id": "unit_id", "apartment_id": "apartment_id", "floor_id": "floor_id",
    "building_id": "building_id", "site_id": "site_id",
    "layout_area_type": "layout_area_type",
    "area": "layout_area", "perimeter": "layout_perimeter", "compactness": "layout_compactness",
    "n_windows": "layout_number_of_windows", "window_perimeter": "layout_window_perimeter",
    "private_outdoor": "layout_connects_to_private_outdoor",
    "green": "view_greenery_median", "sky": "view_sky_median", "buildings": "view_buildings_median",
    "water": "view_water_median",
    "sun_winter_noon": "sun_201812211200_median", "sun_equinox_noon": "sun_201803211200_median",
    "sun_summer_noon": "sun_201806211200_median",
    "noise_night": "noise_traffic_night", "noise_day": "noise_traffic_day",
    "closeness": "connectivity_closeness_centrality_median",
    "betweenness": "connectivity_betweenness_centrality_median",
    "dist_entrance": "connectivity_entrance_door_distance_median",
}
REQUIRED = ["area_id", "green", "sky", "buildings", "area", "perimeter", "window_perimeter"]
colmap_rows, rename = [], {}
for internal, src in WANT.items():
    found = resolve(src)
    colmap_rows.append({"variable": internal, "requested_column": src, "found_column": found or "NOT FOUND"})
    if found:
        rename[found] = internal

# Daylight time steps available for each simulated date (used for daily means and the time profile)
SUN_DATES = {"20181221": "winter", "20180321": "equinox", "20180621": "summer"}
SUN_COLS = {}
for c in sim_header:
    m = re.fullmatch(r"sun_(2018\d{4})(\d{4})_median", c)
    if m and m.group(1) in SUN_DATES:
        SUN_COLS.setdefault(m.group(1), []).append(c)
SUN_COLS = {k: sorted(v) for k, v in SUN_COLS.items()}
EQ_COLS = SUN_COLS.get("20180321", [])
for date, cols in SUN_COLS.items():
    for c in cols:
        colmap_rows.append({"variable": f"daylight time step ({SUN_DATES[date]})", "requested_column": c, "found_column": c})
log("Daylight time steps:", {SUN_DATES[k]: [c[12:16] for c in v] for k, v in SUN_COLS.items()})

# Alternative view statistics (room percentile or maximum instead of the room median)
VIEW_ALT = {}
for short, cat in [("green", "greenery"), ("sky", "sky"), ("buildings", "buildings")]:
    for stat in ["p80", "max", "mean"]:
        if f"view_{cat}_{stat}" in sim_header:
            VIEW_ALT[f"view_{cat}_{stat}"] = f"{short}_{stat}"
# Visible streets and rail as proxies for road proximity, and further noise indicators
ROAD_VIEW = [c for c in sim_header if re.fullmatch(r"view_[a-z0-9_]*(street|highway|road|motorway)[a-z0-9_]*_median", c)]
RAIL_VIEW = [c for c in sim_header if re.fullmatch(r"view_[a-z0-9_]*(rail|tram)[a-z0-9_]*_median", c)]
NOISE_EXTRA = [c for c in sim_header if c.startswith("noise_") and c not in ("noise_traffic_night", "noise_traffic_day")
               and not c.endswith(("_min", "_max", "_std", "_p20", "_p80", "_mean"))]
for lst, lab in [(list(VIEW_ALT), "alternative view statistic"), (ROAD_VIEW, "road view (proximity proxy)"),
                 (RAIL_VIEW, "rail view"), (NOISE_EXTRA, "further noise indicator")]:
    for c in lst:
        colmap_rows.append({"variable": lab, "requested_column": c, "found_column": c})
log("Alternative view statistics:", list(VIEW_ALT.values()) or "none")
log("Road view columns:", ROAD_VIEW or "none", "| rail view:", RAIL_VIEW or "none", "| further noise:", NOISE_EXTRA or "none")

COLMAP = pd.DataFrame(colmap_rows)
missing_req = [r["variable"] for r in colmap_rows if r["variable"] in REQUIRED and r["found_column"] == "NOT FOUND"]
if missing_req:
    raise KeyError(f"Required columns not found in simulations.csv: {missing_req}")
log("Optional columns not found:", [r["variable"] for r in colmap_rows if r["found_column"] == "NOT FOUND"])

_usecols = list(dict.fromkeys(list(rename.keys()) + [c for v in SUN_COLS.values() for c in v] + list(VIEW_ALT)
                              + ROAD_VIEW + RAIL_VIEW + NOISE_EXTRA))
sim = pd.read_csv(SIM_PATH, usecols=_usecols, low_memory=False, dtype={"apartment_id": str})
SUN_ALL = [c for v in SUN_COLS.values() for c in v]
_ren = {**rename, **VIEW_ALT}
for src, dst in _ren.items():
    if src != dst:
        sim[dst] = sim[src]
sim = sim.drop(columns=[src for src, dst in _ren.items() if src != dst and src not in SUN_ALL])
for c in ["area_id", "unit_id", "floor_id", "building_id", "site_id"]:
    if c in sim:
        sim[c] = to_int_id(sim[c])
if "apartment_id" in sim:
    sim["apartment_id"] = sim["apartment_id"].astype("string")
if "layout_area_type" in sim:
    sim["layout_area_type"] = sim["layout_area_type"].astype("string").str.strip().str.upper()
if "private_outdoor" in sim:
    sim["private_outdoor"] = sim["private_outdoor"].map(
        lambda v: 1.0 if str(v).strip().lower() in ("true", "1", "1.0") else
        (0.0 if str(v).strip().lower() in ("false", "0", "0.0") else np.nan))
NUM_COLS = [c for c in sim.columns if c not in ID_COLS + ["layout_area_type", "apartment_id", "private_outdoor"]]
for c in NUM_COLS:
    sim[c] = pd.to_numeric(sim[c], errors="coerce").astype("float32")
if ROAD_VIEW:
    sim["visible_roads"] = sim[ROAD_VIEW].sum(axis=1, min_count=1)
log(f"simulations.csv: {len(sim):,} area rows loaded, {sim.shape[1]} columns kept")

# Merge on area_id (identifiers missing from simulations.csv are taken from geometries.csv)
geo_take = ["area_id", "entity_subtype", "elevation"] + [c for c in ["unit_usage"] if c in areas]
geo_take += [c for c in ["apartment_id", "site_id", "building_id", "floor_id"] if c not in sim and c in areas]
df = sim.merge(areas[geo_take].drop_duplicates("area_id"), on="area_id", how="inner")
log(f"Merged area rows: {len(df):,}")

# Dataset-wide counts (Figure 1)
_apt = areas.dropna(subset=["apartment_id"]).drop_duplicates(["site_id", "apartment_id"])
COUNTS = {
    "dataset_area_rows": int(len(areas)),
    "dataset_apartments": int(len(_apt)),
    "dataset_buildings": int(areas["building_id"].nunique()),
    "dataset_sites": int(areas["site_id"].nunique()),
    "simulated_areas": int(len(sim)),
}
log("Dataset:", COUNTS)

# Building configuration from all areas in the dataset (used as predictors in RQ3)
BUILDING_FLOORS = areas.groupby("building_id")["floor_id"].nunique()
BUILDING_TOP = areas.groupby("building_id")["elevation"].max()
SITE_BUILDINGS = areas.groupby("site_id")["building_id"].nunique()

# =============================================================================
# 4. Room functions, eligible apartments and sampling
# =============================================================================
step("4. Room functions, eligible apartments and sampling")
def map_room(label):
    if label is None or pd.isna(label):
        return None
    L = str(label).strip().upper()
    if L in ROOM_TYPE_OVERRIDES:
        return ROOM_TYPE_OVERRIDES[L]
    if "LIVING" in L:
        return "living"
    if L in {"ROOM", "BEDROOM"} or L.startswith("BEDROOM"):
        return "bedroom"
    if "KITCHEN" in L:
        return "kitchen"
    if L == "DINING" or L.startswith("DINING"):
        return "dining"
    return None

if "unit_usage" in df:
    res = df[df["unit_usage"].eq("RESIDENTIAL")].copy()
else:
    warn("no unit_usage column; all units treated as residential.")
    res = df.copy()
res["room"] = res["entity_subtype"].map(map_room)
if "layout_area_type" in res:
    alt = res["layout_area_type"].map(map_room)
    res["room"] = res["room"].where(res["room"].notna(), alt)

# Raw label to room function table
src_lab = res["entity_subtype"].fillna("<NA>")
MAPPING = (res.assign(raw_label=src_lab, mapped=res["room"].map(ROOM_LABELS).fillna("excluded"))
              .groupby(["raw_label", "mapped"], dropna=False).size().reset_index(name="n_areas")
              .sort_values("n_areas", ascending=False))
log("\nRoom label mapping (first 25):\n" + MAPPING.head(25).to_string(index=False))

COUNTS["residential_areas"] = int(len(res))
hab = res[res["room"].isin(ROOM_ORDER)].copy()
hab = hab[hab["apartment_id"].notna() & hab["building_id"].notna() & hab["site_id"].notna()].copy()
# Apartment identifiers are unique only within a site, so a composite key is used
hab["apt_key"] = (hab["site_id"].astype("string") + "_" + hab["building_id"].astype("string") + "_"
                  + hab["apartment_id"].astype("string"))
COUNTS["habitable_rooms"] = int(len(hab))
COUNTS["habitable_apartments"] = int(hab["apt_key"].nunique())

has = hab.groupby("apt_key")["room"].agg(lambda s: {"living", "bedroom"} <= set(s))
elig = hab[hab["apt_key"].isin(has[has].index)].copy()
COUNTS["eligible_apartments"] = int(elig["apt_key"].nunique())
COUNTS["eligible_buildings"] = int(elig["building_id"].nunique())
COUNTS["eligible_sites"] = int(elig["site_id"].nunique())
COUNTS["excluded_apartments"] = int(COUNTS["habitable_apartments"] - COUNTS["eligible_apartments"])
log("\nCounts:", COUNTS)
if COUNTS["eligible_apartments"] == 0:
    raise RuntimeError("No apartment with both a living room and a bedroom/study was found. Check the room label "
                       "table above, fill ROOM_TYPE_OVERRIDES (e.g. {'BEDROOM_1': 'bedroom'}) and run again.")

def add_derived(d):
    d = d.copy()
    denom = d["green"] + d["buildings"]
    d["green_share"] = np.where(denom > 0, d["green"] / denom, np.nan)
    d["green_grey_ratio"] = d["green"] / (d["buildings"] + 1e-3)
    d["win_ratio"] = np.where(d["perimeter"] > 0, d["window_perimeter"] / d["perimeter"], np.nan)
    for date, season in SUN_DATES.items():
        cols = SUN_COLS.get(date, [])
        if len(cols) >= 2:
            d[f"sun_{season}_mean"] = d[cols].mean(axis=1)
    if "green_p80" in d and "buildings_p80" in d:
        den = d["green_p80"] + d["buildings_p80"]
        d["green_share_p80"] = np.where(den > 0, d["green_p80"] / den, np.nan)
    if "green_max" in d and "buildings_max" in d:
        den = d["green_max"] + d["buildings_max"]
        d["green_share_max"] = np.where(den > 0, d["green_max"] / den, np.nan)
    d["site_key"] = d["site_id"].astype("string")
    return d

def draw_sample(eligible, n, seed, all_buildings=False):
    apts = eligible.drop_duplicates("apt_key")[["apt_key", "building_id"]]
    one = apts.groupby("building_id", group_keys=False).sample(n=1, random_state=seed)
    if not all_buildings and n and n < len(one):
        one = one.sample(n=n, random_state=seed)
    out = eligible[eligible["apt_key"].isin(set(one["apt_key"]))].copy()
    return add_derived(out)

def draw_one_per_site(eligible, seed):
    apts = eligible.drop_duplicates("apt_key")[["apt_key", "site_id"]]
    one = apts.groupby("site_id", group_keys=False).sample(n=1, random_state=seed)
    return add_derived(eligible[eligible["apt_key"].isin(set(one["apt_key"]))].copy())

S      = draw_sample(elig, N_APARTMENTS, SEED_MAIN)
S_SENS = draw_sample(elig, N_APARTMENTS, SEED_SENS)
S_ALL  = draw_sample(elig, N_APARTMENTS, SEED_MAIN, all_buildings=True)
S_SITE = draw_one_per_site(elig, SEED_MAIN)
COUNTS["one_per_building_apartments"] = int(S_ALL["apt_key"].nunique())
COUNTS["one_per_site_apartments"] = int(S_SITE["apt_key"].nunique())
COUNTS["sample_apartments"] = int(S["apt_key"].nunique())
COUNTS["sample_rooms"] = int(len(S))
COUNTS["sample_buildings"] = int(S["building_id"].nunique())
COUNTS["sample_sites"] = int(S["site_id"].nunique())
if N_APARTMENTS and COUNTS["sample_apartments"] < N_APARTMENTS:
    log(f"NOTE: only {COUNTS['eligible_buildings']:,} eligible buildings, so the sample has "
        f"{COUNTS['sample_apartments']:,} apartments.")
log(f"Main sample: {COUNTS['sample_apartments']:,} apartments, {COUNTS['sample_rooms']:,} rooms, "
    f"{COUNTS['sample_buildings']:,} buildings, {COUNTS['sample_sites']:,} sites")
log(S["room"].map(ROOM_LABELS).value_counts().to_string())
_aps = S.drop_duplicates("apt_key").groupby("site_id").size()
SITE_CLUSTERING = pd.DataFrame([{"apartments_per_site": k, "n_sites": int(v)}
                                for k, v in _aps.value_counts().sort_index().items()])
log("Sampled apartments per site:", SITE_CLUSTERING.to_dict("records"))

# =============================================================================
# 5. Variables
# =============================================================================
step("5. Variables")
MAIN_OUTCOMES = [
    ("green", "Visible greenery", "sr"),
    ("sky", "Visible sky", "sr"),
    ("green_share", "Greenery share of green + built view", "share (0 to 1)"),
    ("sun_winter_noon", "Daylight, 21 December 12:00", "klx"),
    ("sun_equinox_noon", "Daylight, 21 March 12:00", "klx"),
    ("noise_night", "Night-time road traffic noise", "dB(A)"),
]
SUPP_OUTCOMES = [
    ("water", "Visible water", "sr"),
    ("buildings", "Visible buildings", "sr"),
    ("green_grey_ratio", "Green-to-grey ratio", "ratio"),
    ("sun_summer_noon", "Daylight, 21 June 12:00", "klx"),
    ("sun_winter_mean", "Daylight, 21 December (mean of time steps)", "klx"),
    ("sun_equinox_mean", "Daylight, 21 March (mean of time steps)", "klx"),
    ("sun_summer_mean", "Daylight, 21 June (mean of time steps)", "klx"),
    ("noise_day", "Daytime road traffic noise", "dB(A)"),
] + [(c, c.replace("noise_", "Noise, ").replace("_", " "), "dB(A)") for c in NOISE_EXTRA]
MAIN_OUTCOMES = [o for o in MAIN_OUTCOMES if o[0] in S.columns and S[o[0]].notna().any()]
SUPP_OUTCOMES = [o for o in SUPP_OUTCOMES if o[0] in S.columns and S[o[0]].notna().any()]
OUT_LABEL = {v: l for v, l, _ in MAIN_OUTCOMES + SUPP_OUTCOMES}
OUT_UNIT = {v: u for v, _, u in MAIN_OUTCOMES + SUPP_OUTCOMES}
TRANSFORM = {v: ("log1p" if (u in ("sr", "klx")) else "none") for v, _, u in MAIN_OUTCOMES + SUPP_OUTCOMES}
log("Main outcomes:", [o[0] for o in MAIN_OUTCOMES])
log("Supplementary outcomes:", [o[0] for o in SUPP_OUTCOMES])

# Base predictors (submitted analysis) and the extended set added in the revision (derived in step 6b)
PREDICTORS = [
    ("win_ratio", "Window-to-perimeter ratio", "ratio", "layout_window_perimeter / layout_perimeter"),
    ("area", "Room area", "m²", "layout_area"),
    ("compactness", "Compactness (Polsby-Popper)", "0 to 1", "layout_compactness"),
    ("elevation", "Floor elevation", "m", "geometries.csv: elevation"),
    ("closeness", "Closeness centrality in plan", "index", "connectivity_closeness_centrality_median"),
    ("private_outdoor", "Access to private outdoor space", "0/1", "layout_connects_to_private_outdoor"),
]
PREDICTORS = [p for p in PREDICTORS if p[0] in S.columns and S[p[0]].notna().any()]
EXT_CANDIDATES = [
    ("southness", "Window orientation: southness", "-1 to 1", "plan geometry: length-weighted mean of -cos(azimuth)"),
    ("eastness", "Window orientation: eastness", "-1 to 1", "plan geometry: length-weighted mean of sin(azimuth)"),
    ("multi_aspect", "Windows facing two or more directions", "0/1", "plan geometry: window azimuths in two or more quadrants"),
    ("building_floors", "Floors in the building", "count", "geometries.csv: distinct floors per building"),
    ("top_floor", "Apartment on the top floor", "0/1", "geometries.csv: apartment elevation equals building maximum"),
    ("site_buildings_log", "Buildings on the site (log)", "log count", "geometries.csv: buildings per site"),
    ("visible_roads", "Visible roads (proximity proxy)", "sr", " + ".join(ROAD_VIEW) if ROAD_VIEW else "n/a"),
]
BINARY = {"private_outdoor", "multi_aspect", "top_floor"}

# =============================================================================
# 6. Statistical helpers
# =============================================================================
step("6. Statistical helpers")
RNG = np.random.default_rng(SEED_MAIN)

# =============================================================================
# Statistical engine (NumPy/SciPy): mixed models, cluster-robust regression, diagnostics, cluster bootstrap
# =============================================================================
from scipy import optimize as _opt, sparse as _sp

Z975 = 1.959963984540054


def _group_sum(M, idx, n_groups):
    """Sum the rows of M (n x p or n) by integer group index."""
    if M.ndim == 1:
        return np.bincount(idx, weights=M, minlength=n_groups)
    out = np.zeros((n_groups, M.shape[1]))
    np.add.at(out, idx, M)
    return out


class NestedLMM:
    """Linear mixed model with random intercepts for sites and for apartments nested in sites, fitted by REML.

    y = X b + u_site + u_apartment + e, with u_site ~ N(0, s2_site), u_apartment ~ N(0, s2_apt), e ~ N(0, s2_res).
    The marginal covariance of each site is handled in closed form (Woodbury identities), so the fit is exact
    and fast for thousands of observations.
    """

    def __init__(self, y, X, site, apt, names=None):
        self.y = np.asarray(y, float)
        self.X = np.asarray(X, float)
        self.n, self.p = self.X.shape
        self.names = list(names) if names is not None else [f"x{j}" for j in range(self.p)]
        apt_codes, self.a_idx = np.unique(np.asarray(apt).astype(str), return_inverse=True)
        site_arr = np.asarray(site).astype(str)
        s_codes, s_idx_row = np.unique(site_arr, return_inverse=True)
        self.A, self.S = len(apt_codes), len(s_codes)
        self.s_idx = s_idx_row
        first = np.zeros(self.A, dtype=int)
        first[self.a_idx[::-1]] = np.arange(self.n)[::-1]
        self.s_of_a = s_idx_row[first]
        self.m = np.bincount(self.a_idx, minlength=self.A).astype(float)
        self.SX = _group_sum(self.X, self.a_idx, self.A)
        self.Sy = _group_sum(self.y, self.a_idx, self.A)
        self.XtX = self.X.T @ self.X
        self.Xty = self.X.T @ self.y
        self.yty = float(self.y @ self.y)

    def _parts(self, se2, sa2, ss2):
        w = 1.0 / (se2 + self.m * sa2)
        c = sa2 * w
        XVX = (self.XtX - (self.SX.T * c) @ self.SX) / se2
        XVy = (self.Xty - (self.SX.T * c) @ self.Sy) / se2
        yVy = (self.yty - float((c * self.Sy ** 2).sum())) / se2
        GX = _group_sum(self.SX * w[:, None], self.s_of_a, self.S)
        Gy = np.bincount(self.s_of_a, weights=self.Sy * w, minlength=self.S)
        h = np.bincount(self.s_of_a, weights=self.m * w, minlength=self.S)
        k = ss2 / (1.0 + ss2 * h)
        XVX = XVX - (GX.T * k) @ GX
        XVy = XVy - (GX.T * k) @ Gy
        yVy = yVy - float((k * Gy ** 2).sum())
        logdet = float(((self.m - 1) * np.log(se2) + np.log(se2 + self.m * sa2)).sum() + np.log1p(ss2 * h).sum())
        return XVX, XVy, yVy, logdet, w, c, k

    def _neg_reml(self, theta):
        se2, sa2, ss2 = np.exp(theta)
        XVX, XVy, yVy, logdet, *_ = self._parts(se2, sa2, ss2)
        sign, ldx = np.linalg.slogdet(XVX)
        if sign <= 0:
            return 1e300
        beta = np.linalg.solve(XVX, XVy)
        return 0.5 * (logdet + ldx + (yVy - XVy @ beta))

    def fit(self):
        b0 = np.linalg.lstsq(self.X, self.y, rcond=None)[0]
        v = float(np.var(self.y - self.X @ b0)) or 1.0
        lo, hi = np.log(v * 1e-9), np.log(v * 50)
        best = None
        for start in ([v / 3, v / 3, v / 3], [v * 0.8, v * 0.1, v * 0.1], [v * 0.4, v * 0.5, v * 0.1]):
            th0 = np.clip(np.log(start), lo, hi)
            r = _opt.minimize(self._neg_reml, th0, method="L-BFGS-B", bounds=[(lo, hi)] * 3)
            if best is None or r.fun < best.fun:
                best = r
        se2, sa2, ss2 = np.exp(best.x)
        # variances that sit at the lower bound are zero
        se2, sa2, ss2 = [0.0 if t <= lo + 1e-6 else val for t, val in zip(best.x, (se2, sa2, ss2))]
        se2 = max(se2, v * 1e-9)
        XVX, XVy, yVy, logdet, w, c, k = self._parts(se2, max(sa2, 1e-300), max(ss2, 1e-300))
        cov = np.linalg.inv(XVX)
        beta = cov @ XVy
        self.converged = bool(best.success)
        self.s2_res, self.s2_apt, self.s2_site = se2, sa2, ss2
        self.beta, self.cov = beta, cov
        self.se = np.sqrt(np.diag(cov))
        self.reml_ll = -float(best.fun) - 0.5 * (self.n - self.p) * np.log(2 * np.pi)
        # BLUPs and conditional residuals
        r = self.y - self.X @ beta
        Ra = np.bincount(self.a_idx, weights=r, minlength=self.A)
        Gs = np.bincount(self.s_of_a, weights=Ra * w, minlength=self.S)
        vinv_r = (r - c[self.a_idx] * Ra[self.a_idx]) / se2 - k[self.s_idx] * w[self.a_idx] * Gs[self.s_idx]
        self.u_site = ss2 * np.bincount(self.s_idx, weights=vinv_r, minlength=self.S)
        self.u_apt = sa2 * np.bincount(self.a_idx, weights=vinv_r, minlength=self.A)
        self.resid_marginal = r
        self.fitted_cond = self.X @ beta + self.u_site[self.s_idx] + self.u_apt[self.a_idx]
        self.resid_cond = self.y - self.fitted_cond
        fx = self.X[:, 1:] @ beta[1:] if self.p > 1 else np.zeros(self.n)
        self.var_fixed = float(np.var(fx))
        tot = self.var_fixed + ss2 + sa2 + se2
        self.r2_marginal = self.var_fixed / tot
        self.r2_conditional = (self.var_fixed + ss2 + sa2) / tot
        return self

    def table(self):
        z = self.beta / self.se
        return pd.DataFrame({"term": self.names, "coef": self.beta, "se": self.se, "z": z,
                             "p": 2 * stats.norm.sf(np.abs(z)), "ci_low": self.beta - Z975 * self.se,
                             "ci_high": self.beta + Z975 * self.se})

    def wald(self, idx):
        idx = list(idx)
        b = self.beta[idx]
        C = self.cov[np.ix_(idx, idx)]
        W = float(b @ np.linalg.solve(C, b))
        return W, len(idx), float(stats.chi2.sf(W, len(idx)))

    def contrast(self, cvec):
        cvec = np.asarray(cvec, float)
        est = float(cvec @ self.beta)
        se = float(np.sqrt(cvec @ self.cov @ cvec))
        z = est / se if se > 0 else np.nan
        return est, se, z, float(2 * stats.norm.sf(abs(z)))


def ols_cluster(y, X, groups, names=None):
    """OLS with CR1 cluster-robust covariance (same small-sample correction as statsmodels cov_type='cluster')."""
    y = np.asarray(y, float)
    X = np.asarray(X, float)
    n, k = X.shape
    XtX_inv = np.linalg.inv(X.T @ X)
    beta = XtX_inv @ (X.T @ y)
    resid = y - X @ beta
    g_codes, g_idx = np.unique(np.asarray(groups).astype(str), return_inverse=True)
    G = len(g_codes)
    U = _group_sum(X * resid[:, None], g_idx, G)
    cov = XtX_inv @ (U.T @ U) @ XtX_inv * (G / (G - 1)) * ((n - 1) / (n - k))
    se = np.sqrt(np.diag(cov))
    z = beta / se
    ssr = float(resid @ resid)
    tss = float(((y - y.mean()) ** 2).sum())
    r2 = 1 - ssr / tss if tss > 0 else np.nan
    tab = pd.DataFrame({"term": names or [f"x{j}" for j in range(k)], "coef": beta, "se": se, "z": z,
                        "p": 2 * stats.norm.sf(np.abs(z)), "ci_low": beta - Z975 * se, "ci_high": beta + Z975 * se})
    return {"table": tab, "beta": beta, "cov": cov, "resid": resid, "fitted": X @ beta, "r2": r2,
            "r2_adj": 1 - (1 - r2) * (n - 1) / (n - k), "n": n, "k": k, "G": G, "XtX_inv": XtX_inv}


def ols_diagnostics(fit, X):
    """Residual distribution, Koenker-Breusch-Pagan heteroscedasticity test and Cook's distance."""
    e = fit["resid"]
    n, k = fit["n"], fit["k"]
    jb = stats.jarque_bera(e)
    e2 = e ** 2
    g = np.linalg.lstsq(X, e2, rcond=None)[0]
    r2_aux = 1 - ((e2 - X @ g) ** 2).sum() / ((e2 - e2.mean()) ** 2).sum()
    lm = n * r2_aux
    h = np.einsum("ij,jk,ik->i", X, fit["XtX_inv"], X)
    s2 = float(e @ e) / (n - k)
    cook = e2 * h / (k * s2 * (1 - h) ** 2)
    return {"resid_skew": float(stats.skew(e)), "resid_excess_kurtosis": float(stats.kurtosis(e)),
            "jarque_bera_p": float(jb.pvalue), "breusch_pagan_LM": float(lm),
            "breusch_pagan_p": float(stats.chi2.sf(lm, k - 1)), "cooks_d_max": float(np.max(cook)),
            "n_cooks_d_gt_4_over_n": int((cook > 4 / n).sum())}


def frac_logit_cluster(y, X, groups, names=None, max_iter=100):
    """Fractional logit (quasi-binomial GLM with logit link) with CR1 cluster-robust covariance."""
    y = np.asarray(y, float)
    X = np.asarray(X, float)
    n, k = X.shape
    beta = np.zeros(k)
    beta[0] = np.log((y.mean() + 1e-6) / (1 - y.mean() + 1e-6))
    for _ in range(max_iter):
        eta = X @ beta
        mu = 1 / (1 + np.exp(-eta))
        W = np.clip(mu * (1 - mu), 1e-10, None)
        zt = eta + (y - mu) / W
        new = np.linalg.solve((X.T * W) @ X, (X.T * W) @ zt)
        if np.max(np.abs(new - beta)) < 1e-10:
            beta = new
            break
        beta = new
    mu = 1 / (1 + np.exp(-(X @ beta)))
    W = mu * (1 - mu)
    bread = np.linalg.inv((X.T * W) @ X)
    g_codes, g_idx = np.unique(np.asarray(groups).astype(str), return_inverse=True)
    G = len(g_codes)
    U = _group_sum(X * (y - mu)[:, None], g_idx, G)
    cov = bread @ (U.T @ U) @ bread * (G / (G - 1)) * ((n - 1) / (n - k))
    se = np.sqrt(np.diag(cov))
    z = beta / se
    ame = beta * float(W.mean())
    return pd.DataFrame({"term": names or [f"x{j}" for j in range(k)], "coef": beta, "se": se, "z": z,
                         "p": 2 * stats.norm.sf(np.abs(z)), "ci_low": beta - Z975 * se, "ci_high": beta + Z975 * se,
                         "avg_marginal_effect": ame})


def median_regression(y, X, tau=0.5):
    """Quantile (median) regression solved through the dual linear programme (HiGHS); the coefficients are the
    dual values of the equality constraints. Falls back to the primal formulation if needed."""
    y = np.asarray(y, float)
    X = np.asarray(X, float)
    n, k = X.shape
    res = _opt.linprog(-y, A_eq=X.T, b_eq=(1 - tau) * X.sum(0), bounds=[(0, 1)] * n, method="highs")
    if res.status == 0 and getattr(res, "eqlin", None) is not None:
        return -np.asarray(res.eqlin.marginals, float)
    c = np.concatenate([np.zeros(k), tau * np.ones(n), (1 - tau) * np.ones(n)])
    A = _sp.hstack([_sp.csr_matrix(X), _sp.identity(n, format="csr"), -_sp.identity(n, format="csr")], format="csr")
    res = _opt.linprog(c, A_eq=A, b_eq=y, bounds=[(None, None)] * k + [(0, None)] * (2 * n), method="highs")
    if res.status != 0:
        raise RuntimeError(f"median regression did not converge: {res.message}")
    return res.x[:k]


class ClusterBoot:
    """Draws bootstrap samples of clusters (sites) and returns row indices."""

    def __init__(self, clusters, rng):
        codes, idx = np.unique(np.asarray(clusters).astype(str), return_inverse=True)
        order = np.argsort(idx, kind="stable")
        bounds = np.cumsum(np.bincount(idx, minlength=len(codes)))
        self.rows = np.split(order, bounds[:-1])
        self.G = len(codes)
        self.rng = rng

    def draw(self):
        pick = self.rng.integers(0, self.G, size=self.G)
        return np.concatenate([self.rows[g] for g in pick])


def partial_spearman(x, y, covs):
    """Spearman correlation of x and y after removing the rank-linear effect of covariates."""
    rx, ry = stats.rankdata(x), stats.rankdata(y)
    Z = np.column_stack([np.ones(len(rx))] + [stats.rankdata(c) for c in covs])
    ex = rx - Z @ np.linalg.lstsq(Z, rx, rcond=None)[0]
    ey = ry - Z @ np.linalg.lstsq(Z, ry, rcond=None)[0]
    return float(np.corrcoef(ex, ey)[0, 1])

def holm(p):
    p = np.asarray(p, dtype=float)
    out = np.full(p.shape, np.nan)
    ok = ~np.isnan(p)
    pv = p[ok]
    m = len(pv)
    if m == 0:
        return out
    order = np.argsort(pv)
    adj = np.empty(m)
    running = 0.0
    for k, idx in enumerate(order):
        running = max(running, min(1.0, (m - k) * pv[idx]))
        adj[idx] = running
    out[ok] = adj
    return out

def magnitude_r(r):
    a = abs(r)
    return "negligible" if a < 0.1 else "small" if a < 0.3 else "medium" if a < 0.5 else "large"

def magnitude_eta(e):
    return "negligible" if e < 0.01 else "small" if e < 0.06 else "medium" if e < 0.14 else "large"

def fmt_p(p):
    if p is None or (isinstance(p, float) and np.isnan(p)):
        return "p = n/a"
    return "p < 0.001" if p < 0.001 else f"p = {p:.3f}"

def num(x, d=2):
    return "n/a" if x is None or (isinstance(x, float) and np.isnan(x)) else f"{x:.{d}f}"

def tr(var, y):
    return np.log1p(y) if TRANSFORM.get(var) == "log1p" else y

def describe_by_room(d, var):
    rows = []
    for r in ROOM_ORDER:
        v = d.loc[d["room"] == r, var].dropna()
        if len(v) == 0:
            continue
        rows.append({"outcome": var, "label": OUT_LABEL.get(var, var), "unit": OUT_UNIT.get(var, ""),
                     "room_type": ROOM_LABELS[r], "n": len(v), "median": v.median(),
                     "q1": v.quantile(.25), "q3": v.quantile(.75), "mean": v.mean(), "sd": v.std(),
                     "min": v.min(), "max": v.max(), "share_zero": float((v == 0).mean())})
    return rows

def kruskal(d, var):
    groups = [(r, d.loc[d["room"] == r, var].dropna().values) for r in ROOM_ORDER]
    groups = [(r, g) for r, g in groups if len(g) >= 2]
    if len(groups) < 2:
        return None
    H, p = stats.kruskal(*[g for _, g in groups])
    n, k = sum(len(g) for _, g in groups), len(groups)
    eta2 = max(0.0, (H - k + 1) / (n - k))
    allv = np.concatenate([g for _, g in groups])
    return {"outcome": var, "label": OUT_LABEL.get(var, var), "H": H, "df": k - 1, "p": p, "n": n,
            "k_groups": k, "eta2_H": eta2, "epsilon2": H / (n - 1), "magnitude": magnitude_eta(eta2),
            "share_tied_values": float(1 - len(np.unique(allv)) / len(allv))}

def dunn(d, var):
    x = d[["room", var]].dropna()
    x = x[x["room"].isin(ROOM_ORDER)]
    if x["room"].nunique() < 2:
        return []
    x = x.assign(r=stats.rankdata(x[var]))
    N = len(x)
    _, t = np.unique(x[var].values, return_counts=True)
    s2 = N * (N + 1) / 12.0 - (t ** 3 - t).sum() / (12.0 * (N - 1))
    g = x.groupby("room")["r"].agg(["mean", "count"])
    levels = [r for r in ROOM_ORDER if r in g.index]
    rows = []
    for i in range(len(levels)):
        for j in range(i + 1, len(levels)):
            a, b = levels[i], levels[j]
            z = (g.loc[a, "mean"] - g.loc[b, "mean"]) / np.sqrt(s2 * (1 / g.loc[a, "count"] + 1 / g.loc[b, "count"]))
            rows.append({"outcome": var, "label": OUT_LABEL.get(var, var), "group_1": ROOM_LABELS[a],
                         "group_2": ROOM_LABELS[b], "mean_rank_1": g.loc[a, "mean"], "mean_rank_2": g.loc[b, "mean"],
                         "z": z, "p_raw": 2 * stats.norm.sf(abs(z))})
    adj = holm([r["p_raw"] for r in rows])
    for r, a in zip(rows, adj):
        r["p_holm"] = a
    return rows

def rank_biserial_paired(diff):
    diff = diff[diff != 0]
    if len(diff) == 0:
        return np.nan
    ranks = stats.rankdata(np.abs(diff))
    wp, wm = ranks[diff > 0].sum(), ranks[diff < 0].sum()
    return (wp - wm) / (wp + wm)

def paired_table(d, cols=None):
    sub = d[d["room"].isin(["living", "bedroom"])]
    cols = cols or [o[0] for o in MAIN_OUTCOMES + SUPP_OUTCOMES]
    cols = [c for c in cols if c in sub.columns]
    return sub.groupby(["apt_key", "room"])[cols].median()

def site_of(keys):
    return np.array([str(k).split("_")[0] for k in keys])

def paired_test(pt, var, n_boot=N_BOOT, rng=RNG, with_ci=True, label=None, unit=None):
    """Living room versus bedroom/study within apartments. CIs resample sites (cluster bootstrap); the equivalence
    test (two one-sided tests) checks whether the 90% CI of the median difference lies within +/- SESOI."""
    w = pt[var].unstack("room").dropna(subset=["living", "bedroom"]) if var in pt else None
    if w is None or len(w) < 5:
        return None
    lr, br = w["living"].values.astype(float), w["bedroom"].values.astype(float)
    diff = lr - br
    try:
        res = stats.wilcoxon(lr, br, zero_method="wilcox", alternative="two-sided")
        W, p = float(res.statistic), float(res.pvalue)
    except ValueError:
        W, p = np.nan, np.nan
    med_br = float(np.median(br))
    out = {"outcome": var, "label": label or OUT_LABEL.get(var, var), "unit": unit or OUT_UNIT.get(var, ""),
           "n_pairs": len(w), "n_sites": len(set(site_of(w.index))), "n_nonzero_pairs": int((diff != 0).sum()),
           "median_living": float(np.median(lr)), "median_bedroom": med_br, "median_diff": float(np.median(diff)),
           "mean_living": float(np.mean(lr)), "mean_bedroom": float(np.mean(br)),
           "median_diff_pct_of_bedroom_median": float(np.median(diff) / med_br * 100) if med_br else np.nan,
           "share_living_higher": float(np.mean(diff > 0)), "share_equal": float(np.mean(diff == 0)),
           "share_bedroom_higher": float(np.mean(diff < 0)),
           "prob_superiority_living": float(np.mean(diff > 0) + 0.5 * np.mean(diff == 0)), "W": W, "p": p,
           "r_rank_biserial": rank_biserial_paired(diff)}
    out["magnitude"] = magnitude_r(out["r_rank_biserial"]) if not np.isnan(out["r_rank_biserial"]) else ""
    if with_ci:
        cb = ClusterBoot(site_of(w.index), rng)
        meds, rbs = np.empty(n_boot), np.empty(n_boot)
        for b in range(n_boot):
            bd = diff[cb.draw()]
            meds[b], rbs[b] = np.median(bd), rank_biserial_paired(bd)
        out.update({"median_diff_ci_low": np.nanpercentile(meds, 2.5), "median_diff_ci_high": np.nanpercentile(meds, 97.5),
                    "r_ci_low": np.nanpercentile(rbs, 2.5), "r_ci_high": np.nanpercentile(rbs, 97.5),
                    "median_diff_ci90_low": np.nanpercentile(meds, 5), "median_diff_ci90_high": np.nanpercentile(meds, 95)})
        bound = SESOI.get(var)
        if bound is not None:
            out.update({"sesoi": bound,
                        "equivalent_within_sesoi": bool(out["median_diff_ci90_low"] > -bound and out["median_diff_ci90_high"] < bound)})
    return out

def cluster_boot_spearman(d, x, y, cluster="site_key", n_boot=N_BOOT, rng=RNG, covs=None):
    cols = [x, y, cluster] + (covs or [])
    z = d[cols].dropna()
    if len(z) < 10:
        return None
    xv, yv = z[x].values.astype(float), z[y].values.astype(float)
    cv = [z[c].values.astype(float) for c in (covs or [])]
    est = partial_spearman(xv, yv, cv) if covs else stats.spearmanr(xv, yv)[0]
    p = stats.spearmanr(xv, yv)[1] if not covs else np.nan
    if covs:   # t test of the partial rank correlation
        dfree = len(z) - 2 - len(covs)
        tval = est * np.sqrt(dfree / max(1e-12, 1 - est ** 2))
        p = float(2 * stats.t.sf(abs(tval), dfree))
    cb = ClusterBoot(z[cluster].values, rng)
    boots = []
    for _ in range(n_boot):
        ii = cb.draw()
        if np.ptp(xv[ii]) == 0 or np.ptp(yv[ii]) == 0:
            continue
        boots.append(partial_spearman(xv[ii], yv[ii], [c[ii] for c in cv]) if covs else stats.spearmanr(xv[ii], yv[ii])[0])
    return {"x": x, "y": y, "x_label": OUT_LABEL.get(x, x), "y_label": OUT_LABEL.get(y, y),
            "controls": ", ".join(covs) if covs else "none", "n_rooms": len(z), "n_sites": int(z[cluster].nunique()),
            "rho": est, "p": p, "ci_low": np.nanpercentile(boots, 2.5), "ci_high": np.nanpercentile(boots, 97.5)}

def vif_table(X):
    rows = []
    cols = list(X.columns)
    A = X.values.astype(float)
    for j, c in enumerate(cols):
        y = A[:, j]
        others = np.delete(A, j, axis=1)
        Z = np.column_stack([np.ones(len(y)), others])
        beta, *_ = np.linalg.lstsq(Z, y, rcond=None)
        resid = y - Z @ beta
        r2 = 1 - resid.var() / y.var() if y.var() > 0 else np.nan
        rows.append({"term": c, "VIF": 1 / (1 - r2) if r2 < 1 else np.inf})
    return rows

def room_dummies(d, levels=("living", "kitchen", "dining")):
    X = pd.DataFrame(index=d.index)
    for r in levels:
        if (d["room"] == r).sum() >= 2:
            X[f"room_{r}"] = (d["room"] == r).astype(float)
    return X

def design(d, preds, with_room=True):
    """Room-function dummies (reference: bedroom/study), standardised continuous predictors, raw binary ones."""
    X = room_dummies(d) if with_room else pd.DataFrame(index=d.index)
    for v in preds:
        if v in BINARY:
            X[v] = d[v].astype(float)
        else:
            sd = d[v].std()
            X[f"z_{v}"] = (d[v] - d[v].mean()) / sd if sd > 0 else np.nan
    X = X.loc[:, X.notna().all() & (X.std() > 0)]
    return _drop_collinear(X)

_COLLINEAR_SEEN = set()

def _drop_collinear(X):
    """Drop columns that are exact linear combinations of the intercept and earlier columns (rank check)."""
    if X.shape[1] == 0:
        return X
    A = np.column_stack([np.ones(len(X)), X.values.astype(float)])
    keep = [0]
    for j in range(1, A.shape[1]):
        if np.linalg.matrix_rank(A[:, keep + [j]]) == len(keep) + 1:
            keep.append(j)
        else:
            name = X.columns[j - 1]
            if name not in _COLLINEAR_SEEN:
                _COLLINEAR_SEEN.add(name)
                warn(f"predictor {name} is collinear with earlier terms in at least one model and was dropped there.")
    return X.iloc[:, [k - 1 for k in keep[1:]]]

def fit_lmm(d, yvals, X, names):
    Xc = np.column_stack([np.ones(len(d)), X]) if X is not None and X.shape[1] else np.ones((len(d), 1))
    return NestedLMM(yvals, Xc, d["site_key"].values, d["apt_key"].values, ["const"] + list(names)).fit()

def variance_shares(null):
    tot = null.s2_site + null.s2_apt + null.s2_res
    return {"var_site": null.s2_site, "var_apartment": null.s2_apt, "var_room": null.s2_res, "var_total": tot,
            "share_site": null.s2_site / tot, "share_apartment": null.s2_apt / tot, "share_room": null.s2_res / tot}

def lmm_room_function(d, var, rank=False):
    """Null and room-function mixed models for one outcome; returns summary, contrasts and the fitted models."""
    d = d.dropna(subset=[var]).copy()
    y = tr(var, d[var].values.astype(float))
    if rank:
        y = stats.rankdata(y) / len(y)
    null = fit_lmm(d, y, None, [])
    Xr = room_dummies(d)
    full = fit_lmm(d, y, Xr.values, list(Xr.columns))
    idx = list(range(1, full.p))
    W, dfw, pw = full.wald(idx) if idx else (np.nan, 0, np.nan)
    out = {"outcome": var, "label": OUT_LABEL.get(var, var), "scale": "rank" if rank else TRANSFORM.get(var, "none"),
           "n_rooms": len(d), "n_apartments": d["apt_key"].nunique(), "n_sites": d["site_key"].nunique(),
           **variance_shares(null), "wald_chi2": W, "df": dfw, "p": pw,
           "r2_marginal_function": full.r2_marginal, "r2_conditional": full.r2_conditional,
           "within_apartment_variance_explained_by_function": max(0.0, 1 - full.s2_res / null.s2_res) if null.s2_res > 0 else np.nan,
           "converged": bool(null.converged and full.converged)}
    totf = full.var_fixed + full.s2_site + full.s2_apt + full.s2_res
    out.update({"full_share_function": full.var_fixed / totf, "full_share_site": full.s2_site / totf,
                "full_share_apartment": full.s2_apt / totf, "full_share_room_residual": full.s2_res / totf})
    levels = ["bedroom"] + [c.replace("room_", "") for c in Xr.columns]
    pos = {lv: (None if lv == "bedroom" else 1 + list(Xr.columns).index(f"room_{lv}")) for lv in levels}
    order = [lv for lv in ROOM_ORDER if lv in levels]
    cons = []
    for i in range(len(order)):
        for j in range(i + 1, len(order)):
            a, b = order[i], order[j]
            c = np.zeros(full.p)
            if pos[a] is not None:
                c[pos[a]] += 1
            if pos[b] is not None:
                c[pos[b]] -= 1
            est, se, z, p = full.contrast(c)
            cons.append({"outcome": var, "label": OUT_LABEL.get(var, var), "scale": out["scale"], "group_1": ROOM_LABELS[a],
                         "group_2": ROOM_LABELS[b], "estimate": est, "se": se, "z": z, "p": p,
                         "ci_low": est - Z975 * se, "ci_high": est + Z975 * se})
    for r, ph in zip(cons, holm([r["p"] for r in cons])):
        r["p_holm"] = ph
    return out, cons, null, full

def crosscheck_statsmodels(d, y, X, names, label):
    """Compare the NumPy mixed model and cluster-robust OLS with statsmodels when it is installed."""
    if ARGS.no_crosscheck:
        return None
    try:
        import statsmodels.api as sm
        import statsmodels.formula.api as smf
    except Exception:  # noqa: BLE001
        log("statsmodels is not installed; cross-check skipped.")
        return None
    rows = []
    try:
        Xc = np.column_stack([np.ones(len(d)), X])
        ours = NestedLMM(y, Xc, d["site_key"].values, d["apt_key"].values).fit()
        dd = pd.DataFrame(Xc[:, 1:], columns=[f"x{j}" for j in range(1, Xc.shape[1])])
        dd["y"], dd["site"], dd["apt"] = y, d["site_key"].astype(str).values, d["apt_key"].astype(str).values
        form = "y ~ " + (" + ".join(dd.columns[:Xc.shape[1] - 1]) if Xc.shape[1] > 1 else "1")
        m = smf.mixedlm(form, dd, groups="site", re_formula="1", vc_formula={"apt": "0 + C(apt)"}).fit(reml=True)
        rows += [{"check": f"{label}: site variance", "numpy": ours.s2_site, "statsmodels": float(m.cov_re.iloc[0, 0])},
                 {"check": f"{label}: apartment variance", "numpy": ours.s2_apt, "statsmodels": float(m.vcomp[0])},
                 {"check": f"{label}: residual variance", "numpy": ours.s2_res, "statsmodels": float(m.scale)}]
        for j, nm in enumerate(["const"] + list(names)):
            rows.append({"check": f"{label}: coefficient {nm}", "numpy": float(ours.beta[j]),
                         "statsmodels": float(np.asarray(m.fe_params)[j])})
    except Exception as e:  # noqa: BLE001
        log(f"statsmodels mixed-model cross-check failed: {type(e).__name__}: {e}")
    try:
        fo = ols_cluster(y, np.column_stack([np.ones(len(d)), X]), d["apt_key"].values)
        r = sm.OLS(y, np.column_stack([np.ones(len(d)), X])).fit(cov_type="cluster",
                                                                    cov_kwds={"groups": pd.factorize(d["apt_key"])[0]})
        for j in range(len(fo["beta"])):
            rows.append({"check": f"{label}: OLS cluster SE x{j}", "numpy": float(fo["table"]["se"].iloc[j]),
                         "statsmodels": float(np.asarray(r.bse)[j])})
    except Exception as e:  # noqa: BLE001
        log(f"statsmodels OLS cross-check failed: {type(e).__name__}: {e}")
    if rows:
        t = pd.DataFrame(rows)
        t["abs_diff"] = (t["numpy"] - t["statsmodels"]).abs()
        t["rel_diff"] = t["abs_diff"] / t["statsmodels"].abs().clip(lower=1e-12)
        log(f"Cross-check against statsmodels ({label}): max relative difference = {t['rel_diff'].max():.2e}")
        return t
    return None

# =============================================================================
# 6b. Plan geometry: window orientation, openings and building configuration
# =============================================================================
step("6b. Plan geometry: window orientation, openings and building configuration")
# Each window (and balcony door) polygon is matched to the room on one side of the wall; the other side is
# classified as exterior, a private outdoor area or another interior area. The outward normal of the window gives
# its azimuth (0 = north, 90 = east). The dataset documentation states that geometries are given in each site's local
# coordinate system in metres, with +y pointing north and +x east; the orientation is also validated against the
# simulated daylight at different times of day (morning sun from the east, afternoon sun from the west).
def _coords(txt):
    pts = []
    for pair in txt.strip().strip("()").split(","):
        nums = pair.split()
        if len(nums) >= 2:
            pts.append((float(nums[0]), float(nums[1])))
    return np.array(pts)

def parse_wkt(w):
    if not isinstance(w, str):
        return None, []
    s = w.strip()
    up = s.upper()
    if "EMPTY" in up:
        return None, []
    try:
        if up.startswith("MULTIPOLYGON"):
            body = s[s.index("(") + 1: s.rindex(")")]
            polys = re.split(r"\)\s*\)\s*,\s*\(\s*\(", body)
            return "polygon", [[_coords(r) for r in re.split(r"\)\s*,\s*\(", p.strip().strip("()"))] for p in polys]
        if up.startswith("POLYGON"):
            body = s[s.index("(") + 1: s.rindex(")")].strip().strip("()")
            return "polygon", [[_coords(r) for r in re.split(r"\)\s*,\s*\(", body)]]
        if "LINESTRING" in up:
            return "line", [_coords(r) for r in re.findall(r"\(([^()]+)\)", s)]
    except ValueError:
        return None, []
    return None, []

def _outer_ring(parts):
    rings = [rings[0] for rings in parts if len(rings) and len(rings[0]) >= 3]
    if not rings:
        return None
    return max(rings, key=lambda r: abs(0.5 * np.sum(r[:, 0] * np.roll(r[:, 1], -1) - np.roll(r[:, 0], -1) * r[:, 1])))

def _opening_frame(gtype, parts):
    """Centre, unit vector along the wall, unit normal, length along the wall and wall depth of an opening."""
    if gtype == "line":
        ln = max(parts, key=len) if parts else None
        if ln is None or len(ln) < 2:
            return None
        a, b = ln[0], ln[-1]
        L = float(np.hypot(*(b - a)))
        if L <= 0:
            return None
        u = (b - a) / L
        return (a + b) / 2, u, np.array([-u[1], u[0]]), L, 0.2
    ring = _outer_ring(parts)
    if ring is None:
        return None
    pts = ring[:-1] if np.allclose(ring[0], ring[-1]) else ring
    c = pts.mean(0)
    evals, evecs = np.linalg.eigh(np.cov((pts - c).T))
    u, n = evecs[:, 1], evecs[:, 0]
    return c, u, n, float(np.ptp((pts - c) @ u)), float(np.ptp((pts - c) @ n))

ORIENT_ROOMS, OPENING_TYPES, GEOM = pd.DataFrame(), pd.DataFrame(), pd.DataFrame()
GEOM_CHECK, COORD_NOTE = {}, "plan geometry not used"
_samples = {"main": S, "sens": S_SENS, "all": S_ALL, "site": S_SITE}
ROOMSET = set(pd.concat([d["area_id"] for d in _samples.values()]).dropna().astype(int))
FLOORS_NEEDED = set(pd.concat([d["floor_id"] for d in _samples.values()]).dropna().astype(int))
FLOORS_MAIN = set(S["floor_id"].dropna().astype(int))

@guarded("Plan geometry")
def read_geometry():
    cols = [c for c in ["apartment_id", "site_id", "floor_id", "area_id", "entity_type", "entity_subtype", "geometry",
                        "height"] if c in geo_header]
    pg = []
    for ch in pd.read_csv(GEO_PATH, usecols=cols, chunksize=500_000, low_memory=False, dtype={"apartment_id": str}):
        fl = pd.to_numeric(ch["floor_id"], errors="coerce")
        et = ch["entity_type"].astype(str).str.lower()
        keep = (fl.isin(FLOORS_NEEDED) & et.isin(["area", "opening"])) | (fl.isin(FLOORS_MAIN) & et.eq("separator"))
        pg.append(ch[keep])
    G = pd.concat(pg, ignore_index=True)
    G["floor_id"] = to_int_id(G["floor_id"])
    G["site_id"] = to_int_id(G["site_id"])
    G["area_id"] = to_int_id(G["area_id"])
    G["entity_type"] = G["entity_type"].astype(str).str.lower()
    G["entity_subtype"] = G["entity_subtype"].astype("string").str.upper()
    parsed = G["geometry"].map(parse_wkt)
    G["gtype"] = parsed.map(lambda t: t[0])
    G["parts"] = parsed.map(lambda t: t[1])
    G = G[G["gtype"].notna()].drop(columns=["geometry"])
    if "height" in G:
        G["height"] = pd.to_numeric(G["height"], errors="coerce")
    return G

@guarded("Window orientation")
def window_orientation(G):
    recs = []
    for fl, F in G.groupby("floor_id", sort=False):
        A = F[(F["entity_type"] == "area") & (F["gtype"] == "polygon")]
        if A.empty:
            continue
        aids, subs, paths, boxes = [], [], [], []
        for _, a in A.iterrows():
            ring = _outer_ring(a["parts"])
            if ring is None:
                continue
            aids.append(int(a["area_id"]) if pd.notna(a["area_id"]) else -1)
            subs.append(str(a["entity_subtype"]))
            paths.append(MPath(ring))
            boxes.append(np.r_[ring.min(0), ring.max(0)])
        if not paths:
            continue
        boxes = np.array(boxes)

        def find(pt):
            cand = np.where((boxes[:, 0] <= pt[0]) & (boxes[:, 2] >= pt[0]) & (boxes[:, 1] <= pt[1]) & (boxes[:, 3] >= pt[1]))[0]
            for k in cand:
                if paths[k].contains_point(pt):
                    return k
            return None

        def kind(k):
            if k is None:
                return "exterior"
            return "outdoor area" if any(w in subs[k] for w in OUTDOOR_WORDS) else "interior"

        O = F[F["entity_type"] == "opening"]
        for _, o in O.iterrows():
            fr = _opening_frame(o["gtype"], o["parts"])
            if fr is None:
                continue
            c, u, n, L, t = fr
            hit = None
            for dd in (t / 2 + 0.15, t / 2 + 0.35, t / 2 + 0.6):
                k1, k2 = find(c + n * dd), find(c - n * dd)
                r1 = k1 is not None and aids[k1] in ROOMSET
                r2 = k2 is not None and aids[k2] in ROOMSET
                if r1 or r2:
                    hit = (k1, k2, r1, r2, dd)
                    break
            if hit is None:
                continue
            k1, k2, r1, r2, dd = hit
            if r1 and r2:
                room_k, other_k, outward = k1, k2, -n
            elif r1:
                room_k, other_k, outward = k1, k2, -n
            else:
                room_k, other_k, outward = k2, k1, n
            other = kind(other_k)
            if other == "exterior":   # look a little further for a balcony or loggia beyond the wall
                far = find(c + outward * (dd + 0.6))
                if far is not None:
                    other = kind(far)
            az = float(np.degrees(np.arctan2(outward[0], outward[1])) % 360)
            h = float(o["height"]) if "height" in o and pd.notna(o.get("height")) else np.nan
            recs.append({"floor_id": int(fl), "area_id": aids[room_k], "subtype": str(o["entity_subtype"]),
                         "length": L, "height": h, "azimuth": az, "other_side": other})
    return pd.DataFrame(recs)

def _aggregate_orientation(OP):
    is_win = OP["subtype"].str.contains("WINDOW", na=False)
    is_door = OP["subtype"].str.contains("DOOR", na=False) & ~OP["subtype"].str.contains("ENTRANCE", na=False)
    outside = OP["other_side"].isin(["exterior", "outdoor area"])
    W = OP[is_win & outside].copy()
    W["dir4"] = (((W["azimuth"] + 45) % 360) // 90).astype(int)
    W["dir8"] = (((W["azimuth"] + 22.5) % 360) // 45).astype(int)
    W["wx"] = W["length"] * (-np.cos(np.radians(W["azimuth"])))
    W["wy"] = W["length"] * np.sin(np.radians(W["azimuth"]))
    g = W.groupby("area_id")
    R = pd.DataFrame({"win_len_geom": g["length"].sum(), "southness": (g["wx"].sum() / g["length"].sum()).round(10),
                      "eastness": (g["wy"].sum() / g["length"].sum()).round(10)})
    asp = W.groupby(["area_id", "dir4"])["length"].sum()
    R["n_aspects"] = (asp >= 0.3).groupby(level=0).sum()
    R["multi_aspect"] = (R["n_aspects"] >= 2).astype(float)
    d8 = W.groupby(["area_id", "dir8"])["length"].sum().unstack(fill_value=0.0)
    for k in range(8):
        R[f"win_len_dir{k}"] = d8[k] if k in d8 else 0.0
    hmed = W["height"].median()
    if pd.notna(hmed) and 0.5 <= hmed <= 3.5:
        W["area_w"] = W["length"] * W["height"].clip(0.3, 4.0)
        R["win_area_geom"] = W.groupby("area_id")["area_w"].sum()
    D = OP[is_door & outside].groupby("area_id")["length"].sum()
    R["door_out_len"] = D
    R = R.reset_index()
    return R, float(hmed) if pd.notna(hmed) else np.nan

def add_geometry(d):
    d = d.copy()
    d["building_floors"] = d["building_id"].map(BUILDING_FLOORS).astype(float)
    apt_max = d.groupby("apt_key")["elevation"].transform("max")
    d["top_floor"] = (apt_max >= d["building_id"].map(BUILDING_TOP).astype(float) - 0.5).astype(float)
    d["site_buildings_log"] = np.log(d["site_id"].map(SITE_BUILDINGS).astype(float))
    if len(ORIENT_ROOMS):
        d = d.merge(ORIENT_ROOMS, on="area_id", how="left")
        fill0 = ["win_len_geom", "southness", "eastness", "n_aspects", "multi_aspect", "door_out_len"] + \
                [c for c in ORIENT_ROOMS.columns if c.startswith("win_len_dir")]
        for c in fill0:
            if c in d:
                d[c] = d[c].fillna(0.0)
        if "win_area_geom" in d:
            d["win_area_geom"] = d["win_area_geom"].fillna(0.0)
            d["win_floor_ratio"] = np.where(d["area"] > 0, d["win_area_geom"] / d["area"], np.nan)
        d["openness_incl_doors"] = np.where(d["perimeter"] > 0, (d["window_perimeter"] + d["door_out_len"]) / d["perimeter"], np.nan)
    return d

if not ARGS.skip_geometry and "geometry" in geo_header:
    log(f"Reading plan geometry for {len(FLOORS_NEEDED):,} floors (windows, doors and areas)...")
    GEOM = read_geometry()
    if GEOM is not None and len(GEOM):
        _A = GEOM[GEOM["entity_type"] == "area"]["parts"].head(2000)
        _pts = np.vstack([r for p in _A for rings in p for r in rings if len(r)])
        xr, yr = (_pts[:, 0].min(), _pts[:, 0].max()), (_pts[:, 1].min(), _pts[:, 1].max())
        lv95 = 2_450_000 <= xr[0] and xr[1] <= 2_850_000 and 1_050_000 <= yr[0] and yr[1] <= 1_310_000
        COORD_NOTE = ("Swiss LV95 (EPSG:2056) coordinates; +y is grid north (within about 1.5 degrees of true north)"
                      if lv95 else "site-local coordinates in metres with +y pointing north and +x east, as documented "
                                   "for the dataset")
        log(f"Coordinate check: x {xr[0]:,.0f} to {xr[1]:,.0f}, y {yr[0]:,.0f} to {yr[1]:,.0f} -> {COORD_NOTE}")
        OP = window_orientation(GEOM)
        if OP is not None and len(OP):
            ORIENT_ROOMS, _hmed = _aggregate_orientation(OP)
            OPENING_TYPES = OP.groupby(["subtype", "other_side"]).agg(n_openings=("length", "size"),
                                                                     total_length_m=("length", "sum")).reset_index()
            GEOM_CHECK["window_height_median_m"] = _hmed
            log("Openings matched to sampled rooms:\n" + OPENING_TYPES.to_string(index=False))
        else:
            warn("no openings could be matched to rooms; orientation variables are not available.")
    else:
        GEOM = pd.DataFrame()
else:
    log("Plan geometry skipped (--skip-geometry or no geometry column).")

S, S_SENS, S_ALL, S_SITE = (add_geometry(d) for d in (S, S_SENS, S_ALL, S_SITE))
if "win_len_geom" in S:
    _ok = S[["win_len_geom", "window_perimeter"]].dropna()
    GEOM_CHECK.update({
        "rooms_with_dataset_windows": int((S["window_perimeter"] > 0).sum()),
        "share_of_those_with_matched_window_geometry": float(((S["window_perimeter"] > 0) & (S["win_len_geom"] > 0)).sum()
                                                            / max(1, (S["window_perimeter"] > 0).sum())),
        "spearman_window_length_geometry_vs_dataset": float(stats.spearmanr(_ok["win_len_geom"], _ok["window_perimeter"])[0]),
        "coordinate_note": COORD_NOTE})
    log("Geometry check:", GEOM_CHECK)

# Validation of the window orientation with the simulated daylight: windows facing east should receive relatively
# more light in the morning than in the afternoon, and windows facing south more light at noon in winter. A rotation
# scan finds the rotation of the plan azimuths that agrees best with the daylight pattern (0 degrees = as documented).
ORIENT_VALID, ORIENT_SCAN = pd.DataFrame(), pd.DataFrame()

@guarded("Orientation validation")
def orientation_validation():
    eq = SUN_COLS.get("20180321", [])
    hh = {c: int(c[12:14]) for c in eq}
    am, pm = [c for c in eq if hh[c] <= 10], [c for c in eq if hh[c] >= 16]
    if not am or not pm or "eastness" not in S:
        return None
    d = S[(S["win_len_geom"] > 0)].copy()
    d["am_minus_pm"] = np.log1p(d[am].clip(lower=0)).mean(axis=1) - np.log1p(d[pm].clip(lower=0)).mean(axis=1)
    d = d.dropna(subset=["am_minus_pm", "southness", "eastness"])
    cosv = -d["southness"].values          # length-weighted mean of cos(azimuth)
    sinv = d["eastness"].values            # length-weighted mean of sin(azimuth)
    scan = []
    for th in range(0, 360, 5):
        t = np.radians(th)
        east_t = sinv * np.cos(t) + cosv * np.sin(t)       # eastness after rotating every azimuth by +th degrees
        scan.append({"rotation_deg": th, "spearman_rho_eastness_vs_am_minus_pm": stats.spearmanr(east_t, d["am_minus_pm"])[0]})
    scan = pd.DataFrame(scan)
    best = int(scan.loc[scan.iloc[:, 1].idxmax(), "rotation_deg"])
    best_signed = best - 360 if best > 180 else best
    rows = []
    r1 = cluster_boot_spearman(d, "eastness", "am_minus_pm")
    if r1:
        rows.append({"check": "Eastness vs morning minus afternoon daylight, 21 March", "expected": "positive",
                     "rho": r1["rho"], "ci_low": r1["ci_low"], "ci_high": r1["ci_high"], "n_rooms": r1["n_rooms"],
                     "note": f"morning steps {', '.join(c[12:16] for c in am)}; afternoon steps {', '.join(c[12:16] for c in pm)}; "
                             "log(1 + klx)"})
    if "sun_winter_noon" in d and "win_ratio" in d:
        r2 = cluster_boot_spearman(d, "southness", "sun_winter_noon", covs=["win_ratio"])
        if r2:
            rows.append({"check": "Southness vs daylight, 21 December 12:00 (partial, controlling window ratio)",
                         "expected": "positive", "rho": r2["rho"], "ci_low": r2["ci_low"], "ci_high": r2["ci_high"],
                         "n_rooms": r2["n_rooms"], "note": ""})
    rows.append({"check": "Rotation of plan azimuths that best matches the daylight pattern", "expected": "close to 0",
                 "rho": float(scan.iloc[:, 1].max()), "rotation_deg": best_signed,
                 "note": f"rho at 0 degrees = {scan.iloc[0, 1]:.3f}; at 180 degrees = "
                         f"{scan.loc[scan['rotation_deg'] == 180].iloc[0, 1]:.3f}"})
    if abs(best_signed) > 30:
        warn(f"the window azimuths agree best with the simulated daylight after a rotation of {best_signed} degrees; "
             "check the orientation variables (sheet Orientation_validation).")
    GEOM_CHECK["orientation_best_rotation_deg"] = best_signed
    return pd.DataFrame(rows), scan

if "southness" in S and SUN_COLS:
    _ov = orientation_validation()
    if _ov:
        ORIENT_VALID, ORIENT_SCAN = _ov
        log("Orientation validation:\n" + ORIENT_VALID.drop(columns=["note"]).round(3).to_string(index=False))

EXT_PREDICTORS = [p for p in EXT_CANDIDATES if p[0] in S.columns and S[p[0]].notna().any() and S[p[0]].std() > 0]
log("Extended predictors available:", [p[0] for p in EXT_PREDICTORS])
ALL_PRED_LABEL = {**{p[0]: p[1] for p in PREDICTORS}, **{p[0]: p[1] for p in EXT_PREDICTORS},
                  "dist_entrance": "Walking distance to entrance", "win_floor_ratio": "Window-to-floor area ratio",
                  "openness_incl_doors": "Window and balcony-door length / perimeter"}

VAR_DICT = pd.DataFrame(
    [{"variable": "room", "label": "Room function", "unit": "category", "role": "grouping",
      "source": "geometries.csv: entity_subtype (fallback: layout_area_type)"}]
    + [{"variable": v, "label": l, "unit": u, "role": "outcome (main)",
        "source": dict(COLMAP[["variable", "found_column"]].values).get(v, "derived")} for v, l, u in MAIN_OUTCOMES]
    + [{"variable": v, "label": l, "unit": u, "role": "outcome (supplementary)",
        "source": dict(COLMAP[["variable", "found_column"]].values).get(v, "derived")} for v, l, u in SUPP_OUTCOMES]
    + [{"variable": v, "label": l, "unit": u, "role": "predictor (base)", "source": s} for v, l, u, s in PREDICTORS]
    + [{"variable": v, "label": l, "unit": u, "role": "predictor (extended)", "source": s} for v, l, u, s in EXT_PREDICTORS]
    + [{"variable": "dist_entrance", "label": "Walking distance to entrance", "unit": "m", "role": "alternative depth measure",
        "source": "connectivity_entrance_door_distance_median"},
       {"variable": "win_floor_ratio", "label": "Window-to-floor area ratio", "unit": "ratio", "role": "alternative openness",
        "source": "plan geometry: window length x height / room area"},
       {"variable": "openness_incl_doors", "label": "Window and balcony-door length / perimeter", "unit": "ratio",
        "role": "alternative openness", "source": "(layout_window_perimeter + balcony-door length) / layout_perimeter"}]
)
VAR_DICT.loc[VAR_DICT.variable == "green_share", "source"] = "green / (green + buildings)"
VAR_DICT.loc[VAR_DICT.variable == "green_grey_ratio", "source"] = "green / (buildings + 0.001); after Das et al. (2025)"
for date, season in SUN_DATES.items():
    VAR_DICT.loc[VAR_DICT.variable == f"sun_{season}_mean", "source"] = "mean of " + ", ".join(SUN_COLS.get(date, []))

_mvars = [o[0] for o in MAIN_OUTCOMES + SUPP_OUTCOMES] + [p[0] for p in PREDICTORS + EXT_PREDICTORS]
MISSING = pd.DataFrame([{
    "variable": v, "label": OUT_LABEL.get(v, ALL_PRED_LABEL.get(v, v)),
    "n_rooms": int(len(S)), "n_missing": int(S[v].isna().sum()), "pct_missing": float(S[v].isna().mean() * 100)}
    for v in _mvars if v in S.columns])
log(MISSING.to_string(index=False))

# =============================================================================
# 7. Sample characteristics and representativeness
# =============================================================================
step("7. Sample characteristics and representativeness")
apt_level = S.groupby("apt_key").agg(n_rooms=("room", "size"), floors=("floor_id", "nunique"),
                                     elevation=("elevation", "median"), hab_area=("area", "sum"))
T1 = pd.DataFrame([
    {"characteristic": "Apartments", "value": COUNTS["sample_apartments"], "detail": "one apartment per building"},
    {"characteristic": "Buildings", "value": COUNTS["sample_buildings"], "detail": ""},
    {"characteristic": "Sites", "value": COUNTS["sample_sites"], "detail": ""},
    {"characteristic": "Habitable rooms", "value": COUNTS["sample_rooms"], "detail": "living, bedroom/study, kitchen, dining"},
] + [
    {"characteristic": f"  {ROOM_LABELS[r]}", "value": int((S["room"] == r).sum()), "detail": "rooms"} for r in ROOM_ORDER
] + [
    {"characteristic": "Habitable rooms per apartment", "value": apt_level["n_rooms"].median(),
     "detail": f"median (IQR {apt_level['n_rooms'].quantile(.25):.0f} to {apt_level['n_rooms'].quantile(.75):.0f})"},
    {"characteristic": "Habitable floor area per apartment (m²)", "value": round(apt_level["hab_area"].median(), 1),
     "detail": f"median (IQR {apt_level['hab_area'].quantile(.25):.1f} to {apt_level['hab_area'].quantile(.75):.1f})"},
    {"characteristic": "Floor elevation (m)", "value": round(apt_level["elevation"].median(), 1),
     "detail": f"median (IQR {apt_level['elevation'].quantile(.25):.1f} to {apt_level['elevation'].quantile(.75):.1f})"},
    {"characteristic": "Apartments spanning more than one floor", "value": int((apt_level["floors"] > 1).sum()), "detail": ""},
    {"characteristic": "Sites with more than one sampled apartment", "value": int((_aps > 1).sum()),
     "detail": f"maximum {int(_aps.max())} apartments per site"},
])
_agg = {"n_rooms": ("area_id", "size"), "area_median": ("area", "median"),
        "compactness_median": ("compactness", "median"), "windows_median": ("n_windows", "median"),
        "win_ratio_median": ("win_ratio", "median"), "elevation_median": ("elevation", "median"),
        "southness_median": ("southness", "median"), "multi_aspect_share": ("multi_aspect", "mean"),
        "private_outdoor_share": ("private_outdoor", "mean")}
_agg = {k: v for k, v in _agg.items() if v[0] in S.columns}
T1b = S.groupby("room").agg(**_agg).reindex(ROOM_ORDER).dropna(how="all").reset_index()
T1b["room"] = T1b["room"].map(ROOM_LABELS)
T1b = T1b.rename(columns={"room": "room_type"})
WORKFLOW = pd.DataFrame([{"step": k, "count": v} for k, v in COUNTS.items()])
log(T1.to_string(index=False)); log(T1b.to_string(index=False))

# Representativeness: main sample versus eligible apartments not sampled, and eligible versus excluded apartments
@guarded("Representativeness")
def representativeness():
    H = add_derived(hab)
    A = H.groupby("apt_key").agg(habitable_rooms=("room", "size"), habitable_area_m2=("area", "sum"),
                                 elevation_m=("elevation", "median"), floors=("floor_id", "nunique"),
                                 green_sr=("green", "median"), sky_sr=("sky", "median"),
                                 winter_daylight_klx=("sun_winter_noon", "median"), night_noise_dBA=("noise_night", "median"))
    elig_keys, main_keys = set(elig["apt_key"]), set(S["apt_key"])
    A["group"] = np.where(A.index.isin(main_keys), "Main sample",
                          np.where(A.index.isin(elig_keys), "Eligible, not sampled", "Excluded (no living room or no bedroom/study)"))
    rows = []
    for v in [c for c in A.columns if c != "group"]:
        stats_g = {}
        for g, sub in A.groupby("group"):
            x = sub[v].dropna()
            stats_g[g] = x
            rows.append({"variable": v, "group": g, "n_apartments": len(x), "median": x.median(), "q1": x.quantile(.25),
                         "q3": x.quantile(.75), "mean": x.mean(), "sd": x.std()})
        def smd(a, b):
            if a not in stats_g or b not in stats_g or len(stats_g[a]) < 2 or len(stats_g[b]) < 2:
                return np.nan
            xa, xb = stats_g[a], stats_g[b]
            sp = np.sqrt((xa.var() + xb.var()) / 2)
            return (xa.mean() - xb.mean()) / sp if sp > 0 else np.nan
        rows.append({"variable": v, "group": "SMD: main sample vs eligible not sampled",
                     "mean": smd("Main sample", "Eligible, not sampled")})
        elig_all = pd.concat([stats_g.get("Main sample", pd.Series(dtype=float)), stats_g.get("Eligible, not sampled", pd.Series(dtype=float))])
        exc = stats_g.get("Excluded (no living room or no bedroom/study)", pd.Series(dtype=float))
        if len(elig_all) > 1 and len(exc) > 1:
            sp = np.sqrt((elig_all.var() + exc.var()) / 2)
            rows.append({"variable": v, "group": "SMD: eligible vs excluded", "mean": (elig_all.mean() - exc.mean()) / sp if sp > 0 else np.nan})
    return pd.DataFrame(rows)

REPRESENT = representativeness()
if REPRESENT is None:
    REPRESENT = pd.DataFrame()
else:
    log(REPRESENT[REPRESENT["group"].str.startswith("SMD")].round(3).to_string(index=False))

# =============================================================================
# 8. RQ1: differences across room functions (mixed models, variance partition; Kruskal-Wallis as description)
# =============================================================================
step("8. RQ1: differences across room functions (mixed models and variance partition)")
DESC = pd.DataFrame([r for v, _, _ in MAIN_OUTCOMES for r in describe_by_room(S, v)])
DESC_SUPP = pd.DataFrame([r for v, _, _ in SUPP_OUTCOMES for r in describe_by_room(S, v)])
KW = pd.DataFrame([k for k in (kruskal(S, v) for v, _, _ in MAIN_OUTCOMES) if k])
KW["p_holm"] = holm(KW["p"])
KW_SUPP = pd.DataFrame([k for k in (kruskal(S, v) for v, _, _ in SUPP_OUTCOMES) if k])
if len(KW_SUPP):
    KW_SUPP["p_holm"] = holm(KW_SUPP["p"])
DUNN = pd.DataFrame([r for v, _, _ in MAIN_OUTCOMES for r in dunn(S, v)])
log("Kruskal-Wallis (descriptive; ignores clustering):\n" + KW.round(4).to_string(index=False))

# Mixed models: y = room function + (1 | site) + (1 | apartment); null model gives the variance partition
LMM_RQ1, LMM_RQ1_CONTRASTS, LMM_RQ1_RANK, VARPART = [], [], [], []
LMM_FITS = {}
for var, label, unit in MAIN_OUTCOMES + SUPP_OUTCOMES:
    try:
        res_, cons_, null_, full_ = lmm_room_function(S, var)
        res_["set"] = "main" if var in [o[0] for o in MAIN_OUTCOMES] else "supplementary"
        LMM_RQ1.append(res_)
        LMM_RQ1_CONTRASTS += [{**c, "set": res_["set"]} for c in cons_]
        LMM_FITS[var] = (null_, full_)
        rk, _, _, _ = lmm_room_function(S, var, rank=True)
        LMM_RQ1_RANK.append({"outcome": var, "label": label, "set": res_["set"], "wald_chi2_rank": rk["wald_chi2"],
                             "p_rank": rk["p"], "r2_marginal_function_rank": rk["r2_marginal_function"],
                             "share_site_rank": rk["share_site"], "share_apartment_rank": rk["share_apartment"]})
    except Exception as e:  # noqa: BLE001
        warn(f"mixed model for {var} failed ({type(e).__name__}: {e})")
LMM_RQ1 = pd.DataFrame(LMM_RQ1)
LMM_RQ1_CONTRASTS = pd.DataFrame(LMM_RQ1_CONTRASTS)
LMM_RQ1_RANK = pd.DataFrame(LMM_RQ1_RANK)
for t in (LMM_RQ1, LMM_RQ1_RANK):
    pcol = "p" if "p" in t else "p_rank"
    if len(t):
        t[pcol + "_holm"] = np.nan
        for s_ in ("main", "supplementary"):
            m_ = t["set"] == s_
            t.loc[m_, pcol + "_holm"] = holm(t.loc[m_, pcol])
if len(LMM_RQ1):
    VARPART = LMM_RQ1[["outcome", "label", "set", "scale", "share_site", "share_apartment", "share_room",
                       "full_share_site", "full_share_apartment", "full_share_function", "full_share_room_residual",
                       "r2_marginal_function", "within_apartment_variance_explained_by_function"]].copy()
    log("Variance partition (null model) and room-function effect:\n" +
        LMM_RQ1[["outcome", "share_site", "share_apartment", "share_room", "r2_marginal_function",
                 "within_apartment_variance_explained_by_function", "p_holm"]].round(3).to_string(index=False))
else:
    VARPART = pd.DataFrame()

# Optional cross-check of the NumPy implementation against statsmodels (first main outcome)
CROSSCHECK = None
if MAIN_OUTCOMES:
    _v = MAIN_OUTCOMES[0][0]
    _d = S.dropna(subset=[_v]).copy()
    _X = room_dummies(_d)
    CROSSCHECK = crosscheck_statsmodels(_d, tr(_v, _d[_v].values.astype(float)), _X.values, list(_X.columns), _v)

# =============================================================================
# 9. RQ2: living room versus bedroom/study within apartments (Wilcoxon, site-cluster bootstrap, equivalence)
# =============================================================================
step("9. RQ2: living room versus bedroom/study within apartments")
PT = paired_table(S)
PAIRED = pd.DataFrame([p for p in (paired_test(PT, v) for v, _, _ in MAIN_OUTCOMES + SUPP_OUTCOMES) if p])
PAIRED["set"] = np.where(PAIRED["outcome"].isin([o[0] for o in MAIN_OUTCOMES]), "main", "supplementary")
PAIRED["p_holm"] = holm(PAIRED["p"])          # one family: all paired outcomes (as in the submitted analysis)
log(PAIRED[["label", "n_pairs", "median_diff", "median_diff_ci_low", "median_diff_ci_high", "share_living_higher",
             "prob_superiority_living", "r_rank_biserial", "r_ci_low", "r_ci_high", "p_holm"]].round(3).to_string(index=False))
EQUIV = (PAIRED[PAIRED["sesoi"].notna()][["outcome", "label", "unit", "median_diff", "median_diff_ci90_low",
                                           "median_diff_ci90_high", "sesoi", "equivalent_within_sesoi"]].copy()
         if "sesoi" in PAIRED else pd.DataFrame())
if len(EQUIV):
    log("Equivalence tests (90% site-cluster bootstrap CI within +/- SESOI):\n" + EQUIV.round(3).to_string(index=False))

# Orientation of the two rooms (do living rooms face south more often than bedrooms/studies?)
ORIENT_PAIRED = pd.DataFrame()
if "southness" in S:
    _ptg = paired_table(S, ["southness", "eastness", "multi_aspect", "win_ratio", "private_outdoor"])
    _labs = {"southness": ("Window orientation: southness", "-1 to 1"), "eastness": ("Window orientation: eastness", "-1 to 1"),
             "multi_aspect": ("Windows facing two or more directions", "0/1"),
             "win_ratio": ("Window-to-perimeter ratio", "ratio"), "private_outdoor": ("Access to private outdoor space", "0/1")}
    ORIENT_PAIRED = pd.DataFrame([p for p in (paired_test(_ptg, v, label=_labs[v][0], unit=_labs[v][1]) for v in _labs) if p])
    ORIENT_PAIRED["p_holm"] = holm(ORIENT_PAIRED["p"])
    log("Attributes of living rooms versus bedrooms/studies:\n" +
        ORIENT_PAIRED[["label", "median_living", "median_bedroom", "mean_living", "mean_bedroom", "share_living_higher",
                       "r_rank_biserial", "p_holm"]]
        .round(3).to_string(index=False))

# =============================================================================
# 10. RQ3: layout predictors (mixed models, alternative specifications, diagnostics)
# =============================================================================
step("10. RQ3: layout predictors (mixed models, alternative specifications, diagnostics)")
BASE = [p[0] for p in PREDICTORS]
EXT = BASE + [p[0] for p in EXT_PREDICTORS]
TERM_LABEL = {"const": "Intercept", "room_living": "Living room (ref. bedroom/study)",
              "room_kitchen": "Kitchen (ref. bedroom/study)", "room_dining": "Dining room (ref. bedroom/study)"}
for _v, _l in ALL_PRED_LABEL.items():
    TERM_LABEL[f"z_{_v}"] = f"{_l} (z)"
    TERM_LABEL[_v] = _l

def _swap(lst, old, new):
    return [new if x == old else x for x in lst]

SPECS = [("A_OLS_apartment_cluster", "OLS, SE clustered by apartment (submitted specification)", BASE, "ols_apt"),
         ("B_OLS_site_cluster", "OLS, SE clustered by site", BASE, "ols_site"),
         ("C_LMM_base", "Mixed model (site, apartment), base predictors", BASE, "lmm"),
         ("D_LMM_extended", "Mixed model (site, apartment), extended predictors: main model", EXT, "lmm"),
         ("E_MedianReg_extended", "Median regression, extended predictors, site-cluster bootstrap SE", EXT, "qr"),
         ("F_FracLogit_extended", "Fractional logit, extended predictors, SE clustered by site", EXT, "fraclogit")]
if "dist_entrance" in S and S["dist_entrance"].notna().any() and "closeness" in EXT:
    SPECS.append(("G_LMM_entrance_distance", "Mixed model, extended; depth = walking distance to entrance",
                  _swap(EXT, "closeness", "dist_entrance"), "lmm"))
if "win_floor_ratio" in S and S["win_floor_ratio"].notna().any() and S["win_floor_ratio"].std() > 0:
    SPECS.append(("H_LMM_window_floor_ratio", "Mixed model, extended; openness = window-to-floor area ratio",
                  _swap(EXT, "win_ratio", "win_floor_ratio"), "lmm"))
if "openness_incl_doors" in S and S["openness_incl_doors"].notna().any():
    SPECS.append(("I_LMM_openness_incl_doors", "Mixed model, extended; openness includes balcony doors",
                  _swap(EXT, "win_ratio", "openness_incl_doors"), "lmm"))
MAIN_SPEC = "D_LMM_extended"

REG_ROWS, FIT_ROWS, DIAG_ROWS, VIF_ROWS = [], [], [], []
RESID_STORE = {}

def _rows(model, mlabel, var, tab, extra=None):
    out = []
    for _, r in tab.iterrows():
        out.append({"model": model, "model_label": mlabel, "outcome": var, "label": OUT_LABEL.get(var, var),
                    "transform": TRANSFORM.get(var, "none"), "term": r["term"], "term_label": TERM_LABEL.get(r["term"], r["term"]),
                    "coef": r["coef"], "se": r["se"], "z": r["z"], "p": r["p"], "ci_low": r["ci_low"], "ci_high": r["ci_high"],
                    **({"avg_marginal_effect": r["avg_marginal_effect"]} if "avg_marginal_effect" in r else {}), **(extra or {})})
    ph = holm([o["p"] for o in out if o["term"] != "const"])
    k = 0
    for o in out:
        if o["term"] != "const":
            o["p_holm_within_model"] = ph[k]
            k += 1
    return out

for var, label, unit in MAIN_OUTCOMES:
    for model, mlabel, preds, kind in SPECS:
        if kind == "fraclogit" and var != "green_share":
            continue
        preds = [p for p in preds if p in S.columns]
        d = S[[var, "room", "apt_key", "site_key"] + preds].dropna().copy()
        if len(d) < 30:
            continue
        y = tr(var, d[var].values.astype(float))
        X = design(d, preds)
        names = ["const"] + list(X.columns)
        Xc = np.column_stack([np.ones(len(d)), X.values])
        fit = {"model": model, "model_label": mlabel, "outcome": var, "label": label, "transform": TRANSFORM.get(var, "none"),
               "n_rooms": len(d), "n_apartments": d["apt_key"].nunique(), "n_sites": d["site_key"].nunique(),
               "n_predictors": X.shape[1]}
        try:
            if kind in ("ols_apt", "ols_site"):
                f = ols_cluster(y, Xc, d["apt_key" if kind == "ols_apt" else "site_key"].values, names)
                REG_ROWS += _rows(model, mlabel, var, f["table"])
                fit.update({"r2": f["r2"], "r2_adj": f["r2_adj"], "n_clusters": f["G"]})
                if kind == "ols_apt":
                    DIAG_ROWS.append({"model": model, "outcome": var, "label": label, **ols_diagnostics(f, Xc)})
            elif kind == "lmm":
                m = NestedLMM(y, Xc, d["site_key"].values, d["apt_key"].values, names).fit()
                REG_ROWS += _rows(model, mlabel, var, m.table())
                fit.update({"r2_marginal": m.r2_marginal, "r2_conditional": m.r2_conditional, "var_site": m.s2_site,
                            "var_apartment": m.s2_apt, "var_residual": m.s2_res, "reml_loglik": m.reml_ll,
                            "converged": m.converged})
                if model == MAIN_SPEC:
                    e = m.resid_cond
                    DIAG_ROWS.append({"model": model, "outcome": var, "label": label, "resid_skew": float(stats.skew(e)),
                                      "resid_excess_kurtosis": float(stats.kurtosis(e)),
                                      "jarque_bera_p": float(stats.jarque_bera(e).pvalue)})
                    RESID_STORE[var] = (m.fitted_cond, e)
            elif kind == "qr":
                beta = median_regression(y, Xc)
                se = np.full(len(beta), np.nan)
                if N_BOOT_QR > 0:
                    cb = ClusterBoot(d["site_key"].values, np.random.default_rng(SEED_MAIN))
                    bs = []
                    for _ in range(N_BOOT_QR):
                        ii = cb.draw()
                        try:
                            bs.append(median_regression(y[ii], Xc[ii]))
                        except Exception:  # noqa: BLE001
                            pass
                    se = np.std(np.array(bs), axis=0, ddof=1) if len(bs) > 5 else se
                z = beta / se
                tab = pd.DataFrame({"term": names, "coef": beta, "se": se, "z": z, "p": 2 * stats.norm.sf(np.abs(z)),
                                    "ci_low": beta - Z975 * se, "ci_high": beta + Z975 * se})
                REG_ROWS += _rows(model, mlabel, var, tab)
                fit.update({"bootstrap_resamples": N_BOOT_QR})
            elif kind == "fraclogit":
                tab = frac_logit_cluster(y, Xc, d["site_key"].values, names)
                REG_ROWS += _rows(model, mlabel, var, tab)
            FIT_ROWS.append(fit)
        except Exception as e:  # noqa: BLE001
            warn(f"RQ3 {model} for {var} failed ({type(e).__name__}: {e})")
    if var == MAIN_OUTCOMES[0][0]:
        for setname, preds in [("base", BASE), ("extended", EXT)]:
            d = S[[var, "room"] + [p for p in preds if p in S.columns]].dropna()
            VIF_ROWS += [{**r, "predictor_set": setname, "term_label": TERM_LABEL.get(r["term"], r["term"])}
                         for r in vif_table(design(d, [p for p in preds if p in S.columns]))]
REG = pd.DataFrame(REG_ROWS)
FIT = pd.DataFrame(FIT_ROWS)
DIAG = pd.DataFrame(DIAG_ROWS)
VIF = pd.DataFrame(VIF_ROWS)
REG_MAIN = REG[REG["model"] == MAIN_SPEC].copy() if len(REG) else pd.DataFrame()
FIT_MAIN = FIT[FIT["model"] == MAIN_SPEC].copy() if len(FIT) else pd.DataFrame()
log(FIT.round(3).to_string(index=False))
log("VIF:\n" + VIF.round(2).to_string(index=False))
if len(DIAG):
    log("Diagnostics:\n" + DIAG.round(3).to_string(index=False))

# Is closeness centrality a valid indicator of depth? Correlation with walking distance to the entrance
@guarded("Closeness validation")
def closeness_validation():
    rows = []
    for other in ["dist_entrance", "betweenness"]:
        if other in S and "closeness" in S and S[other].notna().any():
            r = cluster_boot_spearman(S, "closeness", other)
            if r:
                rows.append({**r, "x_label": "Closeness centrality", "y_label": {"dist_entrance": "Walking distance to entrance",
                                                                                 "betweenness": "Betweenness centrality"}[other]})
    t = pd.DataFrame(rows)
    by = S.groupby("room")[[c for c in ["closeness", "dist_entrance"] if c in S]].median().reindex(ROOM_ORDER).dropna(how="all")
    by.index = [ROOM_LABELS[r] for r in by.index]
    return t, by.reset_index().rename(columns={"index": "room_type"})

_cv = closeness_validation()
CLOSENESS_VALID, CLOSENESS_BY_ROOM = _cv if _cv else (pd.DataFrame(), pd.DataFrame())
if len(CLOSENESS_VALID):
    log("Closeness validation:\n" + CLOSENESS_VALID[["x_label", "y_label", "rho", "ci_low", "ci_high"]].round(3).to_string(index=False))

# =============================================================================
# 11. RQ4: quietness and view in bedrooms/studies
# =============================================================================
step("11. RQ4: quietness and view in bedrooms/studies")
BR = S[S["room"] == "bedroom"].copy()
SPEAR, SPEAR_PARTIAL, QUAD, QUAD_TESTS, INDEP = (pd.DataFrame() for _ in range(5))
BR_Q, NOISE_MED, GREEN_MED = None, np.nan, np.nan
RQ4_VARS = [v for v in ["green", "sky", "green_share", "sun_winter_noon", "sun_equinox_noon", "water"] if v in BR and BR[v].notna().any()]
PARTIAL_COVS = [c for c in ["win_ratio", "elevation", "southness"] if c in BR and BR[c].notna().any() and BR[c].std() > 0]

def _odds_ratio(quiet, green):
    a = np.sum(quiet & green); b = np.sum(quiet & ~green); c = np.sum(~quiet & green); d_ = np.sum(~quiet & ~green)
    return (a * d_) / (b * c) if b * c > 0 else np.nan

def _cramers_v(tab):
    chi2 = stats.chi2_contingency(tab, correction=False)[0]
    n = tab.sum()
    return np.sqrt(chi2 / (n * (min(tab.shape) - 1)))

if "noise_night" in BR and BR["noise_night"].notna().sum() > 10:
    SPEAR = pd.DataFrame([r for r in (cluster_boot_spearman(BR, "noise_night", v) for v in RQ4_VARS) if r])
    if len(SPEAR):
        SPEAR["p_holm"] = holm(SPEAR["p"])
    if PARTIAL_COVS:
        SPEAR_PARTIAL = pd.DataFrame([r for r in (cluster_boot_spearman(BR, "noise_night", v, covs=PARTIAL_COVS)
                                                  for v in RQ4_VARS) if r])
        if len(SPEAR_PARTIAL):
            SPEAR_PARTIAL["p_holm"] = holm(SPEAR_PARTIAL["p"])
    q = BR.dropna(subset=["noise_night", "green"]).copy()
    NOISE_MED, GREEN_MED = q["noise_night"].median(), q["green"].median()
    q["quiet"] = q["noise_night"] <= NOISE_MED
    q["greener"] = q["green"] > GREEN_MED
    q["quadrant"] = np.select([q.quiet & q.greener, q.quiet & ~q.greener, ~q.quiet & q.greener],
                              ["Quiet & green", "Quiet & grey", "Noisy & green"], "Noisy & grey")
    QORDER = ["Quiet & green", "Quiet & grey", "Noisy & green", "Noisy & grey"]
    QUAD = (q.groupby("quadrant").agg(n_rooms=("area_id", "size"), win_ratio_median=("win_ratio", "median"),
                                       elevation_median=("elevation", "median"), area_median=("area", "median"),
                                       green_median=("green", "median"), noise_night_median=("noise_night", "median"))
             .reindex(QORDER).reset_index())
    QUAD["share"] = QUAD["n_rooms"] / QUAD["n_rooms"].sum()
    pq, pg = q["quiet"].mean(), q["greener"].mean()
    QUAD["expected_share_if_independent"] = [pq * pg, pq * (1 - pg), (1 - pq) * pg, (1 - pq) * (1 - pg)]
    QUAD["noise_split_dBA"] = NOISE_MED
    QUAD["green_split_sr"] = GREEN_MED

    # Independence tests: 2 x 2 median split and 3 x 3 tertile split; CIs from the site-cluster bootstrap
    tab2 = pd.crosstab(q["quiet"], q["greener"]).values
    chi2_2, p2, _, _ = stats.chi2_contingency(tab2, correction=False)
    q["noise_t"] = pd.qcut(q["noise_night"].rank(method="first"), 3, labels=["quietest third", "middle third", "noisiest third"])
    q["green_t"] = pd.qcut(q["green"].rank(method="first"), 3, labels=["greyest third", "middle third", "greenest third"])
    tab3 = pd.crosstab(q["noise_t"], q["green_t"])
    chi2_3, p3, _, exp3 = stats.chi2_contingency(tab3.values, correction=False)
    stdres = (tab3.values - exp3) / np.sqrt(exp3)
    qv, gv, nt, gt = q["quiet"].values, q["greener"].values, q["noise_t"].astype(str).values, q["green_t"].astype(str).values
    cb = ClusterBoot(q["site_key"].values, np.random.default_rng(SEED_MAIN))
    ors, cvs, sh = [], [], []
    for _ in range(N_BOOT):
        ii = cb.draw()
        ors.append(_odds_ratio(qv[ii], gv[ii]))
        t3 = pd.crosstab(nt[ii], gt[ii]).values
        cvs.append(_cramers_v(t3) if t3.shape == (3, 3) else np.nan)
        sh.append(np.mean(qv[ii] & gv[ii]))
    INDEP = pd.DataFrame([
        {"test": "Median split (2 x 2): quiet & green", "statistic": "odds ratio", "estimate": _odds_ratio(qv, gv),
         "ci_low": np.nanpercentile(ors, 2.5), "ci_high": np.nanpercentile(ors, 97.5), "chi2": chi2_2, "df": 1,
         "p_chi2_naive": p2, "note": "OR > 1: quiet rooms are more often green; the chi-square p ignores clustering"},
        {"test": "Median split (2 x 2): share quiet & green", "statistic": "observed share", "estimate": float(np.mean(qv & gv)),
         "ci_low": np.nanpercentile(sh, 2.5), "ci_high": np.nanpercentile(sh, 97.5),
         "expected_if_independent": float(pq * pg)},
        {"test": "Tertile split (3 x 3)", "statistic": "Cramer's V", "estimate": _cramers_v(tab3.values),
         "ci_low": np.nanpercentile(cvs, 2.5), "ci_high": np.nanpercentile(cvs, 97.5), "chi2": chi2_3, "df": 4,
         "p_chi2_naive": p3,
         "note": f"standardised residual, quietest and greenest third: {stdres[0, 2]:.2f}; "
                 f"noisiest and greyest third: {stdres[2, 0]:.2f}"},
    ])
    TERTILES = tab3.reset_index().rename(columns={"noise_t": "noise tertile"})

    # Quadrant differences in window ratio, elevation and area: mixed model (site, apartment) and Kruskal-Wallis
    qt = []
    Xq = pd.get_dummies(q["quadrant"]).reindex(columns=QORDER[1:], fill_value=False).astype(float)
    for v in [c for c in ["win_ratio", "elevation", "area", "southness"] if c in q]:
        ok = q[v].notna()
        rowq = {"variable": v, "label": ALL_PRED_LABEL.get(v, v)}
        try:
            m = NestedLMM(q.loc[ok, v].values.astype(float), np.column_stack([np.ones(ok.sum()), Xq[ok].values]),
                          q.loc[ok, "site_key"].values, q.loc[ok, "apt_key"].values).fit()
            W, dfw, pw = m.wald([1, 2, 3])
            rowq.update({"wald_chi2_mixed": W, "df": dfw, "p_mixed": pw, "r2_marginal_quadrant": m.r2_marginal})
        except Exception as e:  # noqa: BLE001
            warn(f"quadrant mixed model for {v} failed ({e})")
        gs = [q.loc[q.quadrant == k, v].dropna() for k in QORDER]
        gs = [g for g in gs if len(g) >= 2]
        if len(gs) >= 2 and np.ptp(np.concatenate([g.values for g in gs])) > 0:
            H, p = stats.kruskal(*gs)
            n, k = sum(map(len, gs)), len(gs)
            rowq.update({"H_kruskal": H, "p_kruskal_naive": p, "eta2_H": max(0, (H - k + 1) / (n - k))})
        qt.append(rowq)
    QUAD_TESTS = pd.DataFrame(qt)
    if "p_mixed" in QUAD_TESTS:
        QUAD_TESTS["p_mixed_holm"] = holm(QUAD_TESTS["p_mixed"])
    BR_Q = q
    log(SPEAR.round(3).to_string(index=False))
    if len(SPEAR_PARTIAL):
        log("Partial Spearman (controls: " + ", ".join(PARTIAL_COVS) + "):\n" +
            SPEAR_PARTIAL[["y", "rho", "ci_low", "ci_high", "p_holm"]].round(3).to_string(index=False))
    log(QUAD.round(3).to_string(index=False))
    log(INDEP.round(3).to_string(index=False))
else:
    log("RQ4 skipped: no night-time noise data.")
    TERTILES = pd.DataFrame()

# =============================================================================
# 12. Robustness: samples, room labels, view statistic, daylight timing
# =============================================================================
step("12. Robustness: samples, room labels, view statistic and daylight timing")
def core_metrics(d, name, group, outcomes=None):
    pt = paired_table(d)
    rows = []
    for v in outcomes or [o[0] for o in MAIN_OUTCOMES]:
        if v not in d or d[v].notna().sum() < 30:
            continue
        k = kruskal(d, v)
        p = paired_test(pt, v, with_ci=False)
        try:
            r1, _, _, _ = lmm_room_function(d, v)
        except Exception:  # noqa: BLE001
            r1 = {}
        rows.append({"variant": name, "variant_group": group, "outcome": v, "label": OUT_LABEL.get(v, v),
                     "n_apartments": d["apt_key"].nunique(), "n_rooms": len(d),
                     "eta2_H": k["eta2_H"] if k else np.nan,
                     "r2_marginal_function": r1.get("r2_marginal_function", np.nan),
                     "share_site": r1.get("share_site", np.nan), "share_apartment": r1.get("share_apartment", np.nan),
                     "p_mixed_function": r1.get("p", np.nan),
                     "n_pairs": p["n_pairs"] if p else np.nan,
                     "r_rb_living_vs_bedroom": p["r_rank_biserial"] if p else np.nan,
                     "share_living_higher": p["share_living_higher"] if p else np.nan,
                     "median_diff": p["median_diff"] if p else np.nan})
    return rows

def _relabel_bed(d, keep):
    return d[(d["room"] != "bedroom") | d["entity_subtype"].isin(keep)].copy()

def _relabel_living(d, keep):
    return d[(d["room"] != "living") | d["entity_subtype"].isin(keep)].copy()

def _view_variant(d, stat):
    d = d.copy()
    ok = all(f"{c}_{stat}" in d for c in ("green", "sky", "buildings"))
    if not ok:
        return None
    for c in ("green", "sky", "buildings"):
        d[c] = d[f"{c}_{stat}"]
    den = d["green"] + d["buildings"]
    d["green_share"] = np.where(den > 0, d["green"] / den, np.nan)
    return d

def _daylight_variant(d):
    if "sun_winter_mean" not in d or "sun_equinox_mean" not in d:
        return None
    d = d.copy()
    d["sun_winter_noon"], d["sun_equinox_noon"] = d["sun_winter_mean"], d["sun_equinox_mean"]
    return d

_single = S.groupby("apt_key")["floor_id"].nunique()
VARIANTS = [
    (f"Main sample (seed {SEED_MAIN})", "sampling", S),
    (f"Second random sample (seed {SEED_SENS})", "sampling", S_SENS),
    ("All eligible buildings (one apartment each)", "sampling", S_ALL),
    ("One apartment per site", "sampling", S_SITE),
    ("Main sample, single-floor apartments only", "sampling", S[S["apt_key"].isin(_single[_single == 1].index)]),
    ("Bedrooms/studies labelled BEDROOM only", "room labels", _relabel_bed(S, ["BEDROOM"])),
    ("Bedrooms/studies labelled ROOM only", "room labels", _relabel_bed(S, ["ROOM"])),
    ("Living rooms labelled LIVING_ROOM only", "room labels", _relabel_living(S, ["LIVING_ROOM"])),
    ("Living rooms labelled LIVING_DINING only", "room labels", _relabel_living(S, ["LIVING_DINING"])),
    ("Without dining rooms", "room labels", S[S["room"] != "dining"]),
]
for stat in ("p80", "max"):
    vv = _view_variant(S, stat)
    if vv is not None:
        VARIANTS.append((f"View statistic: room {stat} instead of median", "measurement", vv))
_dv = _daylight_variant(S)
if _dv is not None:
    VARIANTS.append(("Daylight: mean of time steps instead of noon", "measurement", _dv))

SENS_ROWS = []
for name, group, d in VARIANTS:
    try:
        outs = None
        if group == "measurement" and name.startswith("View"):
            outs = ["green", "sky", "green_share"]
        elif group == "measurement" and name.startswith("Daylight"):
            outs = ["sun_winter_noon", "sun_equinox_noon"]
        SENS_ROWS += core_metrics(d, name, group, outs)
        log(f"  robustness variant done: {name} ({d['apt_key'].nunique():,} apartments)")
    except Exception as e:  # noqa: BLE001
        warn(f"robustness variant '{name}' failed ({type(e).__name__}: {e})")
SENS = pd.DataFrame(SENS_ROWS)
SENS_RRB = (SENS.pivot_table(index=["variant_group", "variant"], columns="outcome", values="r_rb_living_vs_bedroom", sort=False)
            .reset_index() if len(SENS) else pd.DataFrame())
log(SENS_RRB.round(3).to_string(index=False))

# Daylight at every simulated time step: paired effect size of living room versus bedroom/study
DAYLIGHT_TIME = pd.DataFrame()
if SUN_COLS:
    _pts = paired_table(S, [c for v in SUN_COLS.values() for c in v])
    rows = []
    for date, cols in SUN_COLS.items():
        for c in cols:
            if _pts[c].notna().sum() < 10:
                continue
            pr = paired_test(_pts, c, n_boot=max(200, N_BOOT // 4), label=f"Daylight {SUN_DATES[date]} {c[12:14]}:{c[14:16]}", unit="klx")
            if pr:
                rows.append({**pr, "date": date, "season": SUN_DATES[date], "time": f"{c[12:14]}:{c[14:16]}"})
    DAYLIGHT_TIME = pd.DataFrame(rows)
    if len(DAYLIGHT_TIME):
        log(DAYLIGHT_TIME[["season", "time", "median_living", "median_bedroom", "share_living_higher", "r_rank_biserial"]]
            .round(3).to_string(index=False))

TEST_FAMILIES = pd.DataFrame([
    ("RQ1", "Mixed-model Wald tests of room function", "6 main outcomes (supplementary outcomes form a separate family)", "Holm"),
    ("RQ1", "Pairwise contrasts between room functions", "up to 6 contrasts within each outcome", "Holm"),
    ("RQ1", "Kruskal-Wallis (descriptive) and Dunn", "6 main outcomes; Dunn within each outcome", "Holm"),
    ("RQ2", "Wilcoxon signed-rank tests", f"{len(PAIRED)} paired outcomes (main and supplementary together)", "Holm"),
    ("RQ2", "Room attributes (orientation, openness)", "5 attributes", "Holm"),
    ("RQ3", "Regression coefficients", "terms within each model and outcome", "Holm (column p_holm_within_model)"),
    ("RQ4", "Spearman and partial Spearman correlations", f"{len(RQ4_VARS)} correlations each", "Holm"),
    ("RQ4", "Quadrant comparisons", "window ratio, elevation, area, southness", "Holm"),
], columns=["question", "tests", "family", "correction"])

# =============================================================================
# 13. Figure style
# =============================================================================
step("13. Figure style")
INK, INK2, MUTED, GRID, AXIS = "#0b0b0b", "#52514e", "#898781", "#e1e0d9", "#c3c2b7"
ROOM_COLORS = {"living": "#2a78d6", "bedroom": "#eb6834", "kitchen": "#1baf7a", "dining": "#eda100"}
SEQ = LinearSegmentedColormap.from_list("seq_blue", ["#cde2fb", "#86b6ef", "#3987e5", "#1c5cab", "#0d366b"])
DIV = LinearSegmentedColormap.from_list("div", ["#e34948", "#f3a6a5", "#f0efec", "#86b6ef", "#2a78d6"])
_avail = {f.name for f in font_manager.fontManager.ttflist}
FONT = next((f for f in ["Arial", "Helvetica", "Liberation Sans", "DejaVu Sans"] if f in _avail), "DejaVu Sans")
plt.rcParams.update({
    "font.family": [FONT, "DejaVu Sans"], "font.size": 8, "axes.titlesize": 8.5, "axes.titleweight": "bold", "axes.labelsize": 8,
    "xtick.labelsize": 7, "ytick.labelsize": 7, "axes.edgecolor": AXIS, "axes.labelcolor": INK2,
    "xtick.color": INK2, "ytick.color": INK2, "text.color": INK, "axes.spines.top": False,
    "axes.spines.right": False, "axes.grid": False, "grid.color": GRID, "grid.linewidth": 0.6,
    "legend.frameon": False, "legend.fontsize": 7, "figure.facecolor": "white", "savefig.facecolor": "white",
    "axes.titlelocation": "left", "pdf.fonttype": 42, "axes.unicode_minus": False, "mathtext.default": "regular",
})
E3 = r"$\times\,10^{-3}$"   # "x 10⁻³" with superscript, used for view values
FIG_FILES, CAPTIONS = [], {}

def savefig(fig, name, caption=None):
    for ext in FIG_FORMATS:
        path = os.path.join(FIG_DIR, f"{name}.{ext}")
        fig.savefig(path, dpi=FIG_DPI, bbox_inches="tight")
        FIG_FILES.append(path)
    if caption:
        CAPTIONS[name] = caption
    plt.close(fig)

def ygrid(ax):
    ax.yaxis.grid(True, color=GRID, lw=0.6)
    ax.set_axisbelow(True)

LETTERS = "abcdefghijkl"

# =============================================================================
# 14. Figure 1: data workflow
# =============================================================================
step("14. Figure 1: data workflow")
def fit_text(ax, x, y, s, max_w, size, **kw):
    """Shrink the text until it fits the given width (data units), so long numbers stay inside the box."""
    t = ax.text(x, y, s, fontsize=size, **kw)
    r = ax.figure.canvas.get_renderer()
    limit = ax.transData.transform((x + max_w, y))[0] - ax.transData.transform((x, y))[0]
    while t.get_window_extent(renderer=r).width > limit and size > 5.0:
        size -= 0.2
        t.set_fontsize(size)
    return t

fig, ax = plt.subplots(figsize=(7.0, 5.3))
ax.set_xlim(0, 10); ax.set_ylim(0, 12); ax.axis("off")
# Band 1: provided by the dataset
ax.add_patch(FancyBboxPatch((0.05, 8.2), 6.3, 3.7, boxstyle="round,pad=0.02,rounding_size=0.12", fc="#f6f5f1", ec=AXIS, lw=0.8))
fit_text(ax, 0.25, 11.62, "PROVIDED BY THE DATASET (Standfest et al., 2022)", 5.9, 6.6, fontweight="bold",
         color=MUTED, va="center")
ds_steps = [
    ("Digitised plans: Swiss Dwellings v3.0.0 (Zenodo, CC BY 4.0)",
     f"{COUNTS['dataset_apartments']:,} apartments · {COUNTS['dataset_buildings']:,} buildings · "
     f"{COUNTS['dataset_sites']:,} sites · {COUNTS['dataset_area_rows']:,} areas with room labels and geometry"),
    ("Precomputed simulations, aggregated per room",
     "view: greenery, sky, buildings (sr) · daylight on three dates (klx) · traffic noise (dB(A)) · connectivity"),
]
band2_steps = [
    ("Residential habitable rooms", f"living, bedroom/study, kitchen, dining · {COUNTS['habitable_rooms']:,} rooms in "
                                    f"{COUNTS['habitable_apartments']:,} apartments"),
    ("Eligible apartments", f"≥ 1 living room and ≥ 1 bedroom/study · {COUNTS['eligible_apartments']:,} apartments in "
                            f"{COUNTS['eligible_buildings']:,} buildings ({COUNTS['excluded_apartments']:,} excluded)"),
    (f"Analysis sample: one apartment per building, random (seed {SEED_MAIN})",
     f"{COUNTS['sample_apartments']:,} apartments · {COUNTS['sample_rooms']:,} rooms · {COUNTS['sample_buildings']:,} "
     f"buildings · {COUNTS['sample_sites']:,} sites"),
    ("Derived by this study from the plan geometry",
     "window orientation, balcony doors, window area, building floors, top floor"),
]
x0, w, h = 0.25, 5.9, 1.25
for i, (title, sub) in enumerate(ds_steps):
    y = 10.05 - i * 1.55
    ax.add_patch(FancyBboxPatch((x0, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.12", fc="white", ec=AXIS, lw=0.8))
    fit_text(ax, x0 + 0.2, y + h * 0.66, title, w - 0.4, 7.4, fontweight="bold", color=INK, va="center")
    fit_text(ax, x0 + 0.2, y + h * 0.30, sub, w - 0.4, 6.6, color=INK2, va="center")
ax.add_patch(FancyBboxPatch((0.05, 0.15), 6.3, 7.6, boxstyle="round,pad=0.02,rounding_size=0.12", fc="#eef4fc", ec=AXIS, lw=0.8))
ax.text(0.25, 7.42, "THIS STUDY: SAMPLING AND DERIVED VARIABLES", fontsize=6.6, fontweight="bold", color="#1c5cab", va="center")
for i, (title, sub) in enumerate(band2_steps):
    y = 5.85 - i * 1.75
    ax.add_patch(FancyBboxPatch((x0, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.12",
                                fc="#d7e6fa" if i == 2 else "white", ec=AXIS, lw=0.8))
    fit_text(ax, x0 + 0.2, y + h * 0.66, title, w - 0.4, 7.4, fontweight="bold", color=INK, va="center")
    fit_text(ax, x0 + 0.2, y + h * 0.30, sub, w - 0.4, 6.6, color=INK2, va="center")
    if i < 2:
        ax.add_patch(FancyArrowPatch((x0 + w / 2, y), (x0 + w / 2, y - 0.5), arrowstyle="-|>", mutation_scale=8, color=MUTED, lw=1))
ax.add_patch(FancyArrowPatch((x0 + w - 0.7, 8.5), (x0 + w - 0.7, 7.1), arrowstyle="-|>", mutation_scale=8, color=MUTED, lw=1))
ax.add_patch(FancyBboxPatch((6.55, 0.15), 3.35, 11.75, boxstyle="round,pad=0.02,rounding_size=0.12", fc="white", ec=AXIS, lw=0.8))
ax.text(6.75, 11.55, "THIS STUDY: STATISTICAL ANALYSES", fontsize=6.6, fontweight="bold", color="#1c5cab", va="center")
analyses = [("RQ1", "Differences across room functions:\nmixed models (site, apartment),\nvariance partition"),
            ("RQ2", "Living room vs bedroom/study\nwithin apartments: Wilcoxon,\nsite-cluster bootstrap, equivalence"),
            ("RQ3", "Plan attributes and orientation:\nmixed models; OLS, median and\nfractional-logit checks"),
            ("RQ4", "Quietness and view in bedrooms:\n(partial) Spearman, independence\ntests"),
            ("Robustness", f"second seed ({SEED_SENS}); all buildings;\none per site; room labels;\nview statistic; daylight timing")]
for i, (k, t) in enumerate(analyses):
    yy = 10.85 - i * 2.12
    ax.text(6.75, yy, k, fontsize=7.4, fontweight="bold", color="#1c5cab", va="top")
    ax.text(6.75, yy - 0.42, t, fontsize=6.6, color=INK2, va="top", linespacing=1.3)
savefig(fig, "Fig1_workflow",
        "Fig. 1. Data workflow. The upper band shows what the Swiss Dwellings dataset provides (digitised plans and "
        "precomputed simulations); the lower band and the right panel show the sampling, the variables derived from "
        "the plan geometry and the statistical analyses carried out in this study.")

# =============================================================================
# 15. Figure 2: distributions by room function (RQ1)
# =============================================================================
step("15. Figure 2: distributions by room function (RQ1)")
nrow = math.ceil(len(MAIN_OUTCOMES) / 3)
fig, axes = plt.subplots(nrow, 3, figsize=(7.0, 2.55 * nrow))
axes = np.atleast_1d(axes).ravel()
lmm_map = LMM_RQ1.set_index("outcome") if len(LMM_RQ1) else pd.DataFrame()
for i, (ax, (var, label, unit)) in enumerate(zip(axes, MAIN_OUTCOMES)):
    data, ticks, cols = [], [], []
    k_ = 1e3 if unit == "sr" else 1.0          # view outcomes are shown in units of 10⁻³ sr
    for r in ROOM_ORDER:
        v = S.loc[S["room"] == r, var].dropna().values * k_
        if len(v):
            data.append(v); ticks.append(f"{ROOM_SHORT[r]}\nn={len(v):,}"); cols.append(ROOM_COLORS[r])
    bp = ax.boxplot(data, widths=0.5, patch_artist=True, showfliers=False,
                    medianprops=dict(color=INK, lw=1.3), whiskerprops=dict(color=INK2, lw=0.7),
                    capprops=dict(color=INK2, lw=0.7), boxprops=dict(lw=0))
    for patch, c in zip(bp["boxes"], cols):
        patch.set_facecolor(c); patch.set_alpha(0.9)
    ax.set_xticks(range(1, len(ticks) + 1)); ax.set_xticklabels(ticks, fontsize=6.5)
    ax.set_title(f"({LETTERS[i]}) {label}", fontsize=8)
    ax.set_ylabel(f"{E3} sr" if unit == "sr" else unit)
    ygrid(ax)
    wy = np.concatenate([w.get_ydata() for w in bp["whiskers"]])
    lo_, hi_ = np.nanmin(wy), np.nanmax(wy)
    rng_ = (hi_ - lo_) or 1.0
    ax.set_ylim(lo_ - 0.04 * rng_, hi_ + 0.24 * rng_)
    if var in lmm_map.index:
        e = lmm_map.loc[var]
        ax.text(0.98, 0.98, f"R²m = {e['r2_marginal_function']:.3f}\n{fmt_p(e['p_holm'])}", transform=ax.transAxes,
                ha="right", va="top", fontsize=6.5, color=INK2)
for ax in axes[len(MAIN_OUTCOMES):]:
    ax.axis("off")
fig.tight_layout(h_pad=1.6, w_pad=1.2)
_n_share = int(S["green_share"].notna().sum()) if "green_share" in S else len(S)
savefig(fig, "Fig2_room_function_distributions",
        f"Fig. 2. Distribution of the six main outcomes by room function (n = {len(S):,} rooms; {_n_share:,} for "
        "greenery share). Boxes show the interquartile range and median, whiskers extend to 1.5 × IQR, and outliers "
        "are not shown. Each panel reports the share of variance explained by room function (marginal R²) and the "
        "Holm-adjusted p value of its Wald test in a mixed model with random intercepts for sites and apartments; "
        "the medians are in Table 5 and the Kruskal-Wallis tests in Table S5.")

# =============================================================================
# 16. Figure 3: living room versus bedroom/study within apartments (RQ2)
# =============================================================================
step("16. Figure 3: living room versus bedroom/study within apartments (RQ2)")
pm = PAIRED[PAIRED["set"] == "main"].set_index("outcome").reindex([o[0] for o in MAIN_OUTCOMES]).dropna(subset=["n_pairs"])
fig, (a1, a2) = plt.subplots(1, 2, figsize=(7.0, 0.42 * len(pm) + 1.4), gridspec_kw={"width_ratios": [1, 1.15]})
ypos = np.arange(len(pm))[::-1]
a1.axvline(0, color=AXIS, lw=0.8)
for xv in (-0.1, 0.1):
    a1.axvline(xv, color=GRID, lw=0.8, ls="--")
a1.errorbar(pm["r_rank_biserial"], ypos, xerr=[pm["r_rank_biserial"] - pm["r_ci_low"], pm["r_ci_high"] - pm["r_rank_biserial"]],
            fmt="o", color="#2a78d6", ms=5, mec="white", mew=1, ecolor="#2a78d6", elinewidth=1.4, capsize=0)
a1.set_yticks(ypos); a1.set_yticklabels(pm["label"])
a1.set_xlabel("Rank-biserial r (living room minus bedroom/study)\n← bedroom/study higher     living room higher →")
lim = max(0.2, np.nanmax(np.abs(pm[["r_ci_low", "r_ci_high"]].values)) * 1.15)
a1.set_xlim(-lim, lim)
a1.xaxis.grid(True, color=GRID, lw=0.6); a1.set_axisbelow(True)
a1.set_title("(a) Paired effect size, 95% site-cluster CI", fontsize=8)
left = np.zeros(len(pm))
for col, lab, c in [("share_living_higher", "Living room higher", "#2a78d6"), ("share_equal", "Equal", "#c3c2b7"),
                    ("share_bedroom_higher", "Bedroom/study higher", "#eb6834")]:
    vals = pm[col].values * 100
    a2.barh(ypos, vals, left=left, height=0.55, color=c, edgecolor="white", linewidth=1.5, label=lab)
    for yy, l, v in zip(ypos, left, vals):
        if v >= 9:
            a2.text(l + v / 2, yy, f"{v:.0f}%", ha="center", va="center", fontsize=6.5,
                    color="white" if c != "#c3c2b7" else INK)
    left += vals
a2.axvline(50, color=INK2, lw=0.6, ls=":")
a2.set_yticks(ypos); a2.set_yticklabels([]); a2.tick_params(axis="y", length=0)
a2.set_xlim(0, 100); a2.set_xlabel("Share of apartments (%)")
a2.set_title("(b) Which room receives more?", fontsize=8)
a2.legend(loc="upper center", bbox_to_anchor=(0.45, -0.16), ncol=3, handlelength=1.2)
fig.tight_layout(w_pad=1.0)
_np_all = int(pm["n_pairs"].max())
_np_share = int(pm.loc["green_share", "n_pairs"]) if "green_share" in pm.index else _np_all
savefig(fig, "Fig3_living_vs_bedroom_paired",
        f"Fig. 3. Within-apartment comparison of the living room and the bedroom/study (n = {_np_all:,} apartments; "
        f"{_np_share:,} for greenery share). (a) Matched-pairs rank-biserial correlation with 95% CI from a bootstrap "
        "that resamples sites; positive values indicate higher values in the living room, and dashed lines mark "
        "|r| = 0.10, the conventional lower bound of a small effect. (b) Share of apartments in which the living room "
        "or the bedroom/study scored higher.")

# =============================================================================
# 17. Figure 5: regression coefficients of the main model (RQ3)
# =============================================================================
step("17. Figure 5: regression coefficients (RQ3)")
if len(REG_MAIN):
    terms = [t for t in REG_MAIN["term"].unique() if t != "const"]
    nrow = math.ceil(len(FIT_MAIN) / 3)
    fig, axes = plt.subplots(nrow, 3, figsize=(7.0, min(9.2, 0.21 * len(terms) * nrow + 1.2 * nrow)), sharey=True)
    axes = np.atleast_1d(axes).ravel()
    yy = np.arange(len(terms))[::-1]
    for i, (ax, (_, f)) in enumerate(zip(axes, FIT_MAIN.iterrows())):
        r = REG_MAIN[(REG_MAIN["outcome"] == f["outcome"])].set_index("term").reindex(terms).copy()
        k_ = 1e3 if OUT_UNIT.get(f["outcome"]) == "sr" else 1.0     # view coefficients shown in units of 10⁻³ sr
        r[["coef", "ci_low", "ci_high"]] = r[["coef", "ci_low", "ci_high"]] * k_
        ax.axvline(0, color=AXIS, lw=0.8)
        sig = (r["p_holm_within_model"] < 0.05).fillna(False)
        ax.errorbar(r["coef"], yy, xerr=[r["coef"] - r["ci_low"], r["ci_high"] - r["coef"]], fmt="none",
                    ecolor="#2a78d6", elinewidth=1.3)
        ax.scatter(r["coef"][sig], yy[sig.values], s=20, color="#2a78d6", edgecolor="#2a78d6", linewidth=0.8, zorder=3)
        ax.scatter(r["coef"][~sig], yy[~sig.values], s=20, color="white", edgecolor="#2a78d6", linewidth=1, zorder=3)
        trn = "log(1 + y)" if f["transform"] == "log1p" else "untransformed"
        if k_ != 1.0:
            trn += f", {E3}"
        ax.set_title(f"({LETTERS[i]}) {f['label']}", fontsize=7.3, pad=11)
        ax.text(0, 1.005, f"{trn} · R²m = {f['r2_marginal']:.2f} · R²c = {f['r2_conditional']:.2f}", transform=ax.transAxes,
                fontsize=6.0, color=INK2, ha="left", va="bottom")
        ax.xaxis.grid(True, color=GRID, lw=0.6); ax.set_axisbelow(True)
        ax.set_yticks(yy); ax.set_yticklabels([TERM_LABEL.get(t, t) for t in terms], fontsize=6.2)
    for ax in axes[len(FIT_MAIN):]:
        ax.axis("off")
    fig.supxlabel("Coefficient with 95% CI (mixed model with random intercepts for sites and apartments); "
                  "filled = Holm-adjusted p < 0.05",
                  fontsize=7.2, color=INK2)
    fig.tight_layout(w_pad=0.8, h_pad=1.2)
    _f = FIT_MAIN.set_index("outcome")
    _main = _f.iloc[0]
    _gs = (f"; {int(_f.loc['green_share', 'n_rooms']):,} rooms for greenery share") if "green_share" in _f.index else ""
    savefig(fig, "Fig5_regression_coefficients",
            "Fig. 5. Coefficients of the room-level mixed models with random intercepts for sites and apartments "
            f"(n = {int(_main['n_rooms']):,} rooms in {int(_main['n_apartments']):,} apartments and {int(_main['n_sites']):,} "
            f"sites{_gs}), with 95% CIs. Filled markers denote p < 0.05 after Holm adjustment across the terms of "
            "each model. View and daylight outcomes are modelled as "
            "log(1 + y); continuous predictors are standardised. R²m and R²c are the marginal and conditional R².")

# =============================================================================
# 18. Figure 6: quietness and greenery in bedrooms/studies (RQ4)
# =============================================================================
step("18. Figure 6: quietness and greenery in bedrooms/studies (RQ4)")
if BR_Q is not None and len(BR_Q):
    fig, ax = plt.subplots(figsize=(4.6, 4.0))
    ycap = BR_Q["green"].quantile(0.99)
    ax.scatter(BR_Q["noise_night"], BR_Q["green"].clip(upper=ycap) * 1e3, s=9, color="#2a78d6", alpha=0.45, linewidth=0)
    ax.axvline(NOISE_MED, color=MUTED, lw=0.9); ax.axhline(GREEN_MED * 1e3, color=MUTED, lw=0.9)
    qs = QUAD.set_index("quadrant")
    pos = {"Quiet & green": (0.02, 0.97, "left", "top"), "Noisy & green": (0.98, 0.97, "right", "top"),
           "Quiet & grey": (0.02, 0.03, "left", "bottom"), "Noisy & grey": (0.98, 0.03, "right", "bottom")}
    for k, (xx, yy_, ha, va) in pos.items():
        if k in qs.index and not np.isnan(qs.loc[k, "share"]):
            ax.text(xx, yy_, f"{k}\n{qs.loc[k, 'share']*100:.1f}% observed\n{qs.loc[k, 'expected_share_if_independent']*100:.1f}% if independent",
                    transform=ax.transAxes, ha=ha, va=va, fontsize=6.5, color=INK,
                    bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=GRID, lw=0.6))
    ax.set_xlabel("Night-time road traffic noise at the window, dB(A)")
    ax.set_ylabel(f"Visible greenery ({E3} sr)" + ("\ncapped at the 99th percentile" if BR_Q["green"].max() > ycap else ""))
    rho = SPEAR.set_index("y").loc["green"] if len(SPEAR) and "green" in SPEAR["y"].values else None
    sub = f"Spearman ρ = {rho['rho']:.2f} [{rho['ci_low']:.2f}, {rho['ci_high']:.2f}]" if rho is not None else ""
    ax.set_title(f"Bedrooms/studies (n = {len(BR_Q):,})  {sub}", fontsize=8)
    ygrid(ax)
    _or = INDEP.iloc[0] if len(INDEP) else None
    _ortxt = (f" The odds ratio of the quiet-and-green combination was {_or['estimate']:.2f} (95% CI {_or['ci_low']:.2f} "
              f"to {_or['ci_high']:.2f}).") if _or is not None else ""
    savefig(fig, "Fig6_bedroom_quiet_view_quadrants",
            f"Fig. 6. Night-time road traffic noise and visible greenery in bedrooms/studies (n = {len(BR_Q):,}). "
            f"Lines mark the sample medians ({NOISE_MED:.1f} dB(A) and {GREEN_MED * 1e3:.2f} × 10⁻³ sr); because the "
            "splits are medians, each quadrant would hold about a quarter of the rooms if noise and greenery were "
            f"independent, and the labels give the observed and the expected shares.{_ortxt} Greenery is capped at the "
            "99th percentile for display.")

# =============================================================================
# 19. Supplementary figures: correlations, variance partition, diagnostics, daylight timing, orientation
# =============================================================================
step("19. Supplementary figures")
cvars = [v for v, _, _ in MAIN_OUTCOMES] + [p[0] for p in PREDICTORS + EXT_PREDICTORS if p[0] not in BINARY]
cvars = [c for c in cvars if c in S]
C = S[cvars].corr(method="spearman")
lab = {**OUT_LABEL, **ALL_PRED_LABEL}
fig, ax = plt.subplots(figsize=(6.8, 6.0))
im = ax.imshow(C.values, cmap=DIV, vmin=-1, vmax=1)
ax.set_xticks(range(len(cvars))); ax.set_xticklabels([lab.get(v, v) for v in cvars], rotation=45, ha="right", fontsize=6.2)
ax.set_yticks(range(len(cvars))); ax.set_yticklabels([lab.get(v, v) for v in cvars], fontsize=6.2)
for i in range(len(cvars)):
    for j in range(len(cvars)):
        val = C.values[i, j]
        if not np.isnan(val):
            ax.text(j, i, f"{val:.2f}", ha="center", va="center", fontsize=5.2, color="white" if abs(val) > 0.6 else INK)
for s_ in ax.spines.values():
    s_.set_visible(False)
cb = fig.colorbar(im, ax=ax, fraction=0.04, pad=0.02); cb.set_label("Spearman ρ"); cb.outline.set_visible(False)
ax.set_title("Spearman correlations among room-level variables", fontsize=8)
savefig(fig, "FigS1_spearman_correlations", "Fig. S1. Spearman correlations among room-level outcomes and predictors "
        "(main sample).")
CORR = C.reset_index().rename(columns={"index": "variable"})

# Figure 7: variance partition (where does the variation in exposure lie?)
if len(VARPART):
    vp = VARPART[VARPART["set"] == "main"].set_index("outcome").reindex([o[0] for o in MAIN_OUTCOMES]).dropna(how="all")
    fig, ax = plt.subplots(figsize=(7.0, 0.42 * len(vp) + 1.3))
    yy = np.arange(len(vp))[::-1]
    left = np.zeros(len(vp))
    for col, lab_, c in [("full_share_site", "Site", "#86b6ef"), ("full_share_apartment", "Apartment (building)", "#3987e5"),
                         ("full_share_function", "Room function", "#eb6834"), ("full_share_room_residual", "Room, other", "#e1e0d9")]:
        vals = vp[col].values * 100
        ax.barh(yy, vals, left=left, height=0.58, color=c, edgecolor="white", linewidth=1.2, label=lab_)
        for y_, l_, v_ in zip(yy, left, vals):
            if v_ >= 6:
                ax.text(l_ + v_ / 2, y_, f"{v_:.0f}%", ha="center", va="center", fontsize=6.5,
                        color="white" if c in ("#3987e5", "#eb6834") else INK)
        left += vals
    ax.set_yticks(yy); ax.set_yticklabels(vp["label"], fontsize=7)
    ax.set_xlim(0, 100); ax.set_xlabel("Share of variance (%)")
    ax.legend(loc="upper center", bbox_to_anchor=(0.45, -0.22), ncol=4, handlelength=1.2)
    ax.set_title("Variance partition of room-level exposure", fontsize=8)
    fig.tight_layout()
    savefig(fig, "Fig7_variance_partition",
            "Fig. 7. Partition of the variance of each main outcome in a mixed model with room function as fixed effect "
            "and random intercepts for sites and apartments: shares attributable to sites, apartments (one per building), "
            "room function and remaining room-level variation. View and daylight outcomes are on the log(1 + y) scale.")

# Figure S2: diagnostics of the main mixed models
if RESID_STORE:
    ks = [o[0] for o in MAIN_OUTCOMES if o[0] in RESID_STORE]
    fig, axes = plt.subplots(4, 3, figsize=(7.0, 8.4))
    for i, v in enumerate(ks[:6]):
        fv, e = RESID_STORE[v]
        a = axes[(i // 3), i % 3]
        a.scatter(fv, e, s=3, alpha=0.35, color="#2a78d6", linewidth=0)
        a.axhline(0, color=INK2, lw=0.7)
        a.set_title(f"({LETTERS[i]}) {OUT_LABEL[v]}", fontsize=6.8)
        a.set_xlabel("Fitted", fontsize=6.5); a.set_ylabel("Residual", fontsize=6.5)
        b = axes[2 + (i // 3), i % 3]
        osm, osr = stats.probplot(e, dist="norm", fit=False)
        b.scatter(osm, np.sort(e), s=3, alpha=0.35, color="#eb6834", linewidth=0)
        lim_ = [osm.min(), osm.max()]
        b.plot(lim_, np.array(lim_) * np.std(e) + np.mean(e), color=INK2, lw=0.7)
        b.set_title(f"({LETTERS[i + 6]}) {OUT_LABEL[v]}: normal Q-Q", fontsize=6.8)
        b.set_xlabel("Theoretical quantile", fontsize=6.5); b.set_ylabel("Residual", fontsize=6.5)
    for a in axes.ravel()[len(ks) * 2:]:
        pass
    fig.tight_layout(h_pad=1.0)
    savefig(fig, "FigS2_model_diagnostics", "Fig. S2. Conditional residuals of the main mixed models against fitted values "
            "(top) and normal Q-Q plots (bottom).")

# Figure S3: living room versus bedroom/study at each daylight time step
if len(DAYLIGHT_TIME):
    fig, ax = plt.subplots(figsize=(5.6, 3.4))
    for season, c in [("winter", "#1c5cab"), ("equinox", "#1baf7a"), ("summer", "#eb6834")]:
        dd = DAYLIGHT_TIME[DAYLIGHT_TIME["season"] == season]
        if len(dd):
            x = [int(t[:2]) + int(t[3:]) / 60 for t in dd["time"]]
            ax.plot(x, dd["r_rank_biserial"], marker="o", color=c, lw=1.4, ms=4, label=season.capitalize())
            ax.fill_between(x, dd["r_ci_low"], dd["r_ci_high"], color=c, alpha=0.15, linewidth=0)
    ax.axhline(0, color=INK2, lw=0.7)
    _tt = sorted({int(t[:2]) + int(t[3:]) / 60 for t in DAYLIGHT_TIME["time"]})
    ax.set_xticks(_tt); ax.set_xticklabels([f"{int(t):02d}:{int(round((t % 1) * 60)):02d}" for t in _tt])
    ax.set_xlabel("Time of day"); ax.set_ylabel("Rank-biserial r (living room minus bedroom/study)")
    ax.legend(); ygrid(ax)
    ax.set_title("Daylight advantage of the living room by date and time", fontsize=8)
    savefig(fig, "FigS3_daylight_by_time", "Fig. S3. Matched-pairs rank-biserial correlation of daylight (living room "
            "minus bedroom/study) at each simulated time step on 21 December, 21 March and 21 June, with 95% "
            "site-cluster bootstrap CIs.")

# Figure S4: orientation of windows by room function
if "win_len_dir0" in S:
    dirs = ["N", "NE", "E", "SE", "S", "SW", "W", "NW"]
    fig, axes = plt.subplots(1, 2, figsize=(6.4, 3.4), subplot_kw={"projection": "polar"})
    _shares = {}
    for r in ["living", "bedroom"]:
        tot = S.loc[S["room"] == r, [f"win_len_dir{k}" for k in range(8)]].sum()
        _shares[r] = (tot / tot.sum() * 100).values if tot.sum() > 0 else np.zeros(8)
    _rmax = max(5.0, float(np.ceil(max(v.max() for v in _shares.values()) / 5) * 5))
    for a, r in zip(axes, ["living", "bedroom"]):
        share = _shares[r]
        a.set_axisbelow(True)
        a.set_ylim(0, _rmax)
        theta = np.radians(np.arange(8) * 45)
        a.bar(theta, share, width=np.radians(40), color=ROOM_COLORS[r], alpha=0.85, edgecolor="white")
        a.set_theta_zero_location("N"); a.set_theta_direction(-1)
        a.set_xticks(theta); a.set_xticklabels(dirs, fontsize=7)
        _rt = np.arange(10 if _rmax >= 15 else 5, _rmax + 0.1, 5)
        a.set_yticks(_rt); a.set_yticklabels([f"{v:g}%" for v in _rt])
        a.set_rlabel_position(22.5)
        a.tick_params(axis="y", labelsize=5.5, labelcolor=INK2)
        a.set_title(f"{ROOM_LABELS[r]} (% of window length)", fontsize=7.5, pad=12)
    fig.tight_layout()
    savefig(fig, "FigS4_window_orientation", "Fig. S4. Distribution of window length by orientation in living rooms "
            "and bedrooms/studies (main sample). Each window is assigned the direction its outer face points to, "
            f"derived from the plan geometry; {COORD_NOTE}.")

# =============================================================================
# 20. Floor plans: exemplar apartments (Figure 4) and plan atlas
# =============================================================================
step("20. Floor plans: exemplar apartments (Figure 4) and plan atlas")
# Plans are drawn from the WKT geometries in geometries.csv (already read in section 6b). Rooms are shaded by
# visible greenery; non-habitable areas are grey, walls dark and windows light blue.
def _signed_area(r):
    x, y = r[:, 0], r[:, 1]
    return 0.5 * np.sum(x * np.roll(y, -1) - np.roll(x, -1) * y)

def poly_path(polys):
    verts, codes = [], []
    for rings in polys:
        for k, r in enumerate(rings):
            if len(r) < 3:
                continue
            ccw = _signed_area(r) > 0
            if (k == 0 and not ccw) or (k > 0 and ccw):
                r = r[::-1]
            verts.extend(r.tolist() + [r[0].tolist()])
            codes.extend([MPath.MOVETO] + [MPath.LINETO] * (len(r) - 1) + [MPath.CLOSEPOLY])
    return MPath(verts, codes) if verts else None

def label_point(polys):
    ring = max((rings[0] for rings in polys if len(rings) and len(rings[0]) >= 3), key=lambda r: abs(_signed_area(r)))
    path = MPath(ring)
    x, y, a = ring[:, 0], ring[:, 1], _signed_area(ring)
    cx = np.sum((x + np.roll(x, -1)) * (x * np.roll(y, -1) - np.roll(x, -1) * y)) / (6 * a) if a else x.mean()
    cy = np.sum((y + np.roll(y, -1)) * (x * np.roll(y, -1) - np.roll(x, -1) * y)) / (6 * a) if a else y.mean()
    if path.contains_point((cx, cy)):
        return cx, cy
    gx, gy = np.meshgrid(np.linspace(x.min(), x.max(), 25), np.linspace(y.min(), y.max(), 25))
    pts = np.column_stack([gx.ravel(), gy.ravel()])
    inside = pts[path.contains_points(pts)]
    if len(inside) == 0:
        return x.mean(), y.mean()
    k = np.argmin((inside[:, 0] - cx) ** 2 + (inside[:, 1] - cy) ** 2)
    return inside[k]

# Apartments to draw: single-storey, so that living room and bedroom/study are on the same floor
apt_floors = S.groupby("apt_key")["floor_id"].nunique()
single = apt_floors[apt_floors == 1].index
gd = PT["green"].unstack("room").dropna(subset=["living", "bedroom"]) if "green" in PT else pd.DataFrame()
gd = gd[gd.index.isin(single)].copy()
gd["diff"] = gd["living"] - gd["bedroom"]
gd = gd.sort_values("diff")
EXEMPLARS = []
if len(gd) >= 4:
    for q in [0.95, 0.65, 0.35, 0.05]:
        key = gd.index[int(round(q * (len(gd) - 1)))]
        if key not in [e[0] for e in EXEMPLARS]:
            EXEMPLARS.append((key, q, gd.loc[key, "diff"]))
rng_atlas = np.random.default_rng(SEED_MAIN)
atlas_pool = [k for k in single if k not in [e[0] for e in EXEMPLARS]]
ATLAS = list(rng_atlas.choice(atlas_pool, size=min(N_ATLAS, len(atlas_pool)), replace=False)) if atlas_pool else []
PLAN_KEYS = [e[0] for e in EXEMPLARS] + ATLAS
plan_meta = S[S["apt_key"].isin(PLAN_KEYS)].groupby("apt_key").agg(
    site_id=("site_id", "first"), building_id=("building_id", "first"), apartment_id=("apartment_id", "first"),
    floor_id=("floor_id", "first"))
need_floors = set(plan_meta["floor_id"].dropna().astype(int))
log(f"Floor plans: {len(PLAN_KEYS)} apartments on {len(need_floors)} floors.")

if len(GEOM) and "parts" in GEOM:
    PLAN_GEO = GEOM[GEOM["floor_id"].isin(need_floors)].copy()
elif "geometry" in geo_header and need_floors:
    log("Reading the plan geometry of these floors from geometries.csv...")
    geo_cols2 = [c for c in ["apartment_id", "site_id", "floor_id", "area_id", "entity_type", "entity_subtype", "geometry"]
                 if c in geo_header]
    pg = []
    for ch in pd.read_csv(GEO_PATH, usecols=geo_cols2, chunksize=500_000, low_memory=False, dtype={"apartment_id": str}):
        fl = pd.to_numeric(ch["floor_id"], errors="coerce")
        et = ch["entity_type"].astype(str).str.lower()
        pg.append(ch[fl.isin(need_floors) & et.isin(["area", "separator", "opening"])])
    PLAN_GEO = pd.concat(pg, ignore_index=True) if pg else pd.DataFrame(columns=geo_cols2)
    if len(PLAN_GEO):
        PLAN_GEO["floor_id"] = to_int_id(PLAN_GEO["floor_id"])
        PLAN_GEO["site_id"] = to_int_id(PLAN_GEO["site_id"])
        PLAN_GEO["area_id"] = to_int_id(PLAN_GEO["area_id"])
        PLAN_GEO["entity_type"] = PLAN_GEO["entity_type"].astype(str).str.lower()
        PLAN_GEO["entity_subtype"] = PLAN_GEO["entity_subtype"].astype("string").str.upper()
        parsed = PLAN_GEO["geometry"].map(parse_wkt)
        PLAN_GEO["gtype"] = parsed.map(lambda t: t[0])
        PLAN_GEO["parts"] = parsed.map(lambda t: t[1])
        PLAN_GEO = PLAN_GEO[PLAN_GEO["gtype"].notna()]
else:
    PLAN_GEO = pd.DataFrame()
log(f"Plan geometry: {len(PLAN_GEO):,} elements")

GREEN_BY_AREA = S.set_index("area_id")["green"]
ROOM_BY_AREA = S.set_index("area_id")["room"]
VMAX = float(np.nanpercentile(S["green"], 95)) or 1.0
NORM = Normalize(vmin=0, vmax=VMAX)

def short_key(key):
    m = plan_meta.loc[key]
    return f"Building {m['building_id']} · apt {str(m['apartment_id'])[:6]}"

def bbox_of(parts):
    pts = np.vstack([r for rings in parts for r in rings if len(r)]) if parts else np.empty((0, 2))
    return pts.min(0), pts.max(0)

def ordinal(n):
    n = int(round(n))
    suffix = "th" if 10 <= n % 100 <= 20 else {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
    return f"{n}{suffix}"

def greenery_colorbar(fig, axes_list, **kw):
    cb = fig.colorbar(plt.cm.ScalarMappable(norm=NORM, cmap=SEQ), ax=axes_list, orientation="horizontal",
                      extend="max", **kw)
    cb.ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v * 1e3:g}"))
    cb.ax.tick_params(labelsize=7)
    cb.outline.set_visible(False)
    return cb

def draw_apartment(ax, key, title=None, show_values=True):
    m = plan_meta.loc[key]
    G = PLAN_GEO[PLAN_GEO["floor_id"] == m["floor_id"]]
    A = G[(G["entity_type"] == "area") & (G["apartment_id"].astype("string") == str(m["apartment_id"]))
          & (G["gtype"] == "polygon")]
    if A.empty:
        ax.text(0.5, 0.5, "geometry not available", ha="center", va="center", transform=ax.transAxes, color=MUTED)
        ax.axis("off"); return False
    mins, maxs = [], []
    for parts in A["parts"]:
        lo, hi = bbox_of(parts); mins.append(lo); maxs.append(hi)
    core_lo, core_hi = np.min(mins, 0) - 0.3, np.max(maxs, 0) + 0.3   # the apartment itself
    lo = np.min(mins, 0) - np.array([0.4, 1.3])   # space below for the scale bar
    hi = np.max(maxs, 0) + np.array([1.4, 0.4])   # space on the right for the north arrow
    clip = Rectangle(core_lo, *(core_hi - core_lo), transform=ax.transData)
    for _, a in A.iterrows():
        aid = a["area_id"]
        room = ROOM_BY_AREA.get(aid) if pd.notna(aid) else None
        val = GREEN_BY_AREA.get(aid) if pd.notna(aid) else None
        if room is not None and val is not None and not pd.isna(val):
            fc = SEQ(NORM(val))
        else:
            fc = "#f0efec"
        p = poly_path(a["parts"])
        if p is not None:
            ax.add_patch(PathPatch(p, fc=fc, ec="white", lw=0.4, zorder=1))
        if room is not None:
            cx, cy = label_point(a["parts"])
            lum = np.dot(to_rgb(fc), [0.299, 0.587, 0.114]) if not isinstance(fc, str) else 0.9
            has_val = val is not None and not pd.isna(val)
            txt = ROOM_ABBR[room] + ((f"\n{val * 1e3:.1f}" if has_val else "\nn/a") if show_values else "")
            ax.text(cx, cy, txt, ha="center", va="center", fontsize=6, color="white" if lum < 0.55 else INK, zorder=5)
    for et, fc, z in [("separator", "#3d3d3a", 3), ("opening", "#9ec5f4", 4)]:
        E = G[(G["entity_type"] == et)]
        for _, e in E.iterrows():
            if et == "opening" and "WINDOW" not in str(e["entity_subtype"]):
                continue
            if e["gtype"] == "polygon":
                l2, h2 = bbox_of(e["parts"])
                if (h2 < core_lo).any() or (l2 > core_hi).any():
                    continue
                p = poly_path(e["parts"])
                if p is not None:
                    patch = ax.add_patch(PathPatch(p, fc=fc, ec="none", zorder=z))
                    patch.set_clip_path(clip)
            elif e["gtype"] == "line":
                for ln in e["parts"]:
                    if len(ln) and ((ln.max(0) >= core_lo).all() and (ln.min(0) <= core_hi).all()):
                        line, = ax.plot(ln[:, 0], ln[:, 1], color=fc, lw=1.2, zorder=z)
                        line.set_clip_path(clip)
    ax.set_xlim(lo[0], hi[0]); ax.set_ylim(lo[1], hi[1]); ax.set_aspect("equal"); ax.axis("off")
    span = hi[0] - lo[0]
    sb = 2.0 if span > 6 else 1.0
    ax.plot([lo[0] + 0.4, lo[0] + 0.4 + sb], [lo[1] + 0.35] * 2, color=INK, lw=1.5, solid_capstyle="butt", zorder=6)
    ax.text(lo[0] + 0.4 + sb + 0.25, lo[1] + 0.35, f"{sb:.0f} m", ha="left", va="center", fontsize=5.8, color=INK, zorder=6)
    ax.annotate("", xy=(hi[0] - 0.55, hi[1] - 0.4), xytext=(hi[0] - 0.55, hi[1] - 1.5),
                arrowprops=dict(arrowstyle="-|>", color=INK, lw=0.8), zorder=6)
    ax.text(hi[0] - 0.55, hi[1] - 1.75, "N", ha="center", va="top", fontsize=6.5, color=INK, zorder=6)
    if title:
        ax.set_title(title, fontsize=7.5, linespacing=1.35)
    return True

if EXEMPLARS and len(PLAN_GEO):
    fig, axes = plt.subplots(2, 2, figsize=(7.0, 6.6), layout="constrained")
    for i, (ax, (key, q, dv)) in enumerate(zip(axes.ravel(), EXEMPLARS)):
        draw_apartment(ax, key, title=f"({LETTERS[i]}) {ordinal(q * 100)} percentile\n"
                                      f"Δ greenery, LR minus BR = {dv * 1e3:+.2f} {E3} sr")
    for ax in axes.ravel()[len(EXEMPLARS):]:
        ax.axis("off")
    cb = greenery_colorbar(fig, axes.ravel().tolist(), fraction=0.04, pad=0.02, shrink=0.6)
    cb.set_label(f"Visible greenery, room median ({E3} sr); grey = non-habitable or not in sample", fontsize=7.5)
    savefig(fig, "Fig4_example_floor_plans",
            "Fig. 4. Exemplar apartments at the 95th (a), 65th (b), 35th (c) and 5th (d) percentiles of the "
            "within-apartment difference in visible greenery between the living room and the bedroom/study. Each room "
            "is shaded and labelled by its median visible greenery (× 10⁻³ sr); where an apartment has several "
            "bedrooms/studies, the difference refers to their median. Grey areas are non-habitable or not in the "
            "sample. LR = living room; BR = bedroom/study; K = kitchen. Arrows indicate north.")
    EXEMPLAR_TABLE = pd.DataFrame([{"panel": f"({LETTERS[i]})", "apt_key": k, "percentile_of_difference": q,
                                    "green_diff_living_minus_bedroom_sr": dv,
                                    **plan_meta.loc[k][["site_id", "building_id", "apartment_id", "floor_id"]].to_dict()}
                                   for i, (k, q, dv) in enumerate(EXEMPLARS)])
    # Room attributes of the exemplars (helps the reader relate the plans to the predictors of RQ3)
    _attr = [c for c in ["area", "win_ratio", "southness", "multi_aspect", "private_outdoor", "elevation", "green"] if c in S]
    EXEMPLAR_ROOMS = (S[S["apt_key"].isin([e[0] for e in EXEMPLARS]) & S["room"].isin(["living", "bedroom"])]
                      [["apt_key", "area_id", "room"] + _attr].copy())
    EXEMPLAR_ROOMS["room"] = EXEMPLAR_ROOMS["room"].map(ROOM_LABELS)
else:
    EXEMPLAR_TABLE, EXEMPLAR_ROOMS = pd.DataFrame(), pd.DataFrame()

# Plan atlas: 12 apartments per page, plus a separate 300 dpi image for every apartment drawn
ATLAS_ROWS = []
if ATLAS and len(PLAN_GEO):
    pdf_path = os.path.join(PLAN_DIR, "Plan_atlas_sample.pdf")
    with PdfPages(pdf_path) as pdf:
        for page, start in enumerate(range(0, len(ATLAS), 12), start=1):
            keys = ATLAS[start:start + 12]
            fig, axes = plt.subplots(4, 3, figsize=(7.0, 9.4), layout="constrained")
            for ax, key in zip(axes.ravel(), keys):
                draw_apartment(ax, key, title=short_key(key), show_values=False)
                ax.title.set_fontsize(6.5)
            for ax in axes.ravel()[len(keys):]:
                ax.axis("off")
            fig.suptitle(f"Sample floor-plan atlas: rooms shaded by visible greenery (page {page})", fontsize=8.5,
                         fontweight="bold", x=0.02, ha="left")
            cb = greenery_colorbar(fig, axes.ravel().tolist(), fraction=0.025, pad=0.01, shrink=0.5)
            cb.set_label(f"Visible greenery, room median ({E3} sr); grey = non-habitable or not in sample", fontsize=7)
            pdf.savefig(fig, dpi=FIG_DPI)
            fig.savefig(os.path.join(PLAN_DIR, f"Plan_atlas_page{page}.png"), dpi=FIG_DPI, bbox_inches="tight")
            plt.close(fig)
    for key in PLAN_KEYS:
        fig, ax = plt.subplots(figsize=(3.4, 3.4))
        ok = draw_apartment(ax, key, title=short_key(key) + f"\nvalues: visible greenery ({E3} sr)")
        fn = re.sub(r"[^A-Za-z0-9_-]+", "_", key)[:80]
        fig.savefig(os.path.join(PLAN_DIR, f"plan_{fn}.png"), dpi=FIG_DPI, bbox_inches="tight")
        plt.close(fig)
        ATLAS_ROWS.append({"apt_key": key, "role": "exemplar" if key in [e[0] for e in EXEMPLARS] else "atlas",
                           "drawn": ok, "file": f"figures/floorplans/plan_{fn}.png"})
PLAN_INDEX = pd.DataFrame(ATLAS_ROWS)
log(f"Floor-plan images: {len(ATLAS_ROWS)} files plus atlas")

# =============================================================================
# 21. Results summary (plain text)
# =============================================================================
step("21. Results summary")
def med_iqr(d, var, room):
    v = d.loc[d["room"] == room, var].dropna()
    return f"{v.median():.3g} [{v.quantile(.25):.3g}, {v.quantile(.75):.3g}]" if len(v) else "n/a"

def lc(s):
    return s[:1].lower() + s[1:] if s else s

def pct(x):
    return "n/a" if x is None or pd.isna(x) else f"{x * 100:.1f}%"

lines = [f"RESULTS SUMMARY (generated {datetime.datetime.now():%Y-%m-%d %H:%M})",
         f"Sample: {COUNTS['sample_apartments']:,} apartments (one per building), {COUNTS['sample_rooms']:,} habitable rooms, "
         f"{COUNTS['sample_buildings']:,} buildings, {COUNTS['sample_sites']:,} sites; drawn from {COUNTS['eligible_apartments']:,} "
         f"eligible apartments in {COUNTS['eligible_buildings']:,} buildings.",
         f"Window orientation: {COORD_NOTE}.", ""]

lines.append("RQ1: Differences across room functions (mixed model with random intercepts for sites and apartments)")
_lm = LMM_RQ1.set_index("outcome") if len(LMM_RQ1) else pd.DataFrame()
for _, k in KW.iterrows():
    v = k["outcome"]
    meds = "; ".join(f"{ROOM_LABELS[r].lower()} {med_iqr(S, v, r)}" for r in ROOM_ORDER if (S['room'] == r).any())
    if v in _lm.index:
        e = _lm.loc[v]
        verb = "differed" if e["p_holm"] < 0.05 else "did not differ"
        lines.append(f"- {k['label']} {verb} across room functions: Wald chi2({int(e['df'])}) = {e['wald_chi2']:.1f}, "
                     f"{fmt_p(e['p_holm'])} (Holm); room function explained {pct(e['r2_marginal_function'])} of the variance "
                     f"(marginal R2) and {pct(e['within_apartment_variance_explained_by_function'])} of the within-apartment "
                     f"variance. Variance shares of the null model: site {pct(e['share_site'])}, apartment "
                     f"{pct(e['share_apartment'])}, room {pct(e['share_room'])}. Kruskal-Wallis (descriptive): "
                     f"H({int(k['df'])}) = {k['H']:.1f}, eta2H = {num(k['eta2_H'], 3)}. Median [Q1, Q3] "
                     f"({OUT_UNIT[v]}): {meds}.")
    else:
        lines.append(f"- {k['label']}: Kruskal-Wallis H({int(k['df'])}) = {k['H']:.1f}, {fmt_p(k['p_holm'])} (Holm), "
                     f"eta2H = {num(k['eta2_H'], 3)}. Median [Q1, Q3] ({OUT_UNIT[v]}): {meds}.")

lines += ["", "RQ2: Living rooms versus bedrooms/studies within the same apartment (CIs: bootstrap resampling sites)"]
for _, p in PAIRED[PAIRED["set"] == "main"].iterrows():
    direction = "higher" if p["median_diff"] > 0 else "lower" if p["median_diff"] < 0 else "similar"
    verb = "were louder than" if p["outcome"].startswith("noise") else "scored higher than"
    eq = ""
    if pd.notna(p.get("sesoi", np.nan)):
        eq = (f" Equivalence (90% CI within +/- {p['sesoi']:g} {p['unit']}): "
              f"{'yes' if p['equivalent_within_sesoi'] else 'no'}.")
    lines.append(f"- {p['label']}: living rooms {verb} bedrooms/studies in {pct(p['share_living_higher'])} of "
                 f"{int(p['n_pairs']):,} apartments (lower in {pct(p['share_bedroom_higher'])}, equal in {pct(p['share_equal'])}). "
                 f"Median paired difference = {p['median_diff']:.3g} {p['unit']} [95% CI {p['median_diff_ci_low']:.3g}, "
                 f"{p['median_diff_ci_high']:.3g}] ({direction}); Wilcoxon {fmt_p(p['p_holm'])} (Holm); "
                 f"rank-biserial r = {num(p['r_rank_biserial'])} [{num(p['r_ci_low'])}, {num(p['r_ci_high'])}], "
                 f"{p['magnitude']}.{eq}")
if len(ORIENT_PAIRED):
    for _, p in ORIENT_PAIRED.iterrows():
        if p["unit"] == "0/1":
            comp = f"share of living rooms {pct(p['mean_living'])} vs bedrooms/studies {pct(p['mean_bedroom'])}"
        else:
            comp = f"median living room {p['median_living']:.3g} vs bedroom/study {p['median_bedroom']:.3g}"
        lines.append(f"- {p['label']}: {comp}; r = {num(p['r_rank_biserial'])} [{num(p['r_ci_low'])}, "
                     f"{num(p['r_ci_high'])}], {fmt_p(p['p_holm'])} (Holm).")

if len(ORIENT_VALID):
    lines += ["", "Window orientation check against simulated daylight:"]
    for _, o in ORIENT_VALID.iterrows():
        extra = f", best rotation {int(o['rotation_deg'])} degrees" if pd.notna(o.get("rotation_deg", np.nan)) else ""
        ci = f" [{num(o['ci_low'])}, {num(o['ci_high'])}]" if pd.notna(o.get("ci_low", np.nan)) else ""
        lines.append(f"- {o['check']}: rho = {num(o['rho'])}{ci}{extra}.")

lines += ["", f"RQ3: Plan attributes ({MAIN_SPEC}: mixed model, extended predictors; continuous predictors standardised)"]
for _, f in FIT_MAIN.iterrows():
    r = REG_MAIN[(REG_MAIN["outcome"] == f["outcome"]) & (REG_MAIN["term"] != "const")
                 & (REG_MAIN["p_holm_within_model"] < 0.05)]
    effects = "; ".join(f"{t['term_label']} b = {t['coef']:.3g} [{t['ci_low']:.3g}, {t['ci_high']:.3g}]" for _, t in r.iterrows())
    lines.append(f"- {f['label']} ({f['transform']}): marginal R2 = {num(f['r2_marginal'])}, conditional R2 = "
                 f"{num(f['r2_conditional'])}, n = {int(f['n_rooms']):,} rooms in {int(f['n_apartments']):,} apartments and "
                 f"{int(f['n_sites']):,} sites. Terms with Holm-adjusted p < 0.05: {effects or 'none'}.")
_a = FIT[FIT["model"] == "A_OLS_apartment_cluster"]
if len(_a):
    lines.append("- Submitted specification (OLS, SE clustered by apartment) for comparison: R2 = " +
                 ", ".join(f"{lc(x['label'])} {num(x['r2'])}" for _, x in _a.iterrows()) + ".")
if len(CLOSENESS_VALID):
    for _, c in CLOSENESS_VALID.iterrows():
        lines.append(f"- Closeness centrality vs {lc(c['y_label'])}: rho = {num(c['rho'])} [{num(c['ci_low'])}, {num(c['ci_high'])}].")

lines += ["", "RQ4: Quietness and view in bedrooms/studies"]
for _, s_ in SPEAR.iterrows():
    lines.append(f"- Night-time traffic noise vs {lc(s_['y_label'])}: rho = {num(s_['rho'])} "
                 f"[{num(s_['ci_low'])}, {num(s_['ci_high'])}], {fmt_p(s_['p_holm'])} (Holm), n = {s_['n_rooms']:,} rooms.")
for _, s_ in SPEAR_PARTIAL.iterrows():
    lines.append(f"- Partial (controls: {s_['controls']}) vs {lc(s_['y_label'])}: rho = {num(s_['rho'])} "
                 f"[{num(s_['ci_low'])}, {num(s_['ci_high'])}], {fmt_p(s_['p_holm'])} (Holm).")
if len(QUAD):
    lines.append(f"- Quadrants (median splits at {NOISE_MED:.1f} dB(A) and {GREEN_MED:.5f} sr): " +
                 "; ".join(f"{q_['quadrant']} {pct(q_['share'])} (expected {pct(q_['expected_share_if_independent'])})"
                           for _, q_ in QUAD.iterrows()) + ".")
for _, t in INDEP.iterrows():
    lines.append(f"- {t['test']}: {t['statistic']} = {t['estimate']:.3f} [95% CI {t['ci_low']:.3f}, {t['ci_high']:.3f}].")

lines += ["", "Robustness (rank-biserial r, living room minus bedroom/study):"]
if len(SENS):
    for v in [o[0] for o in MAIN_OUTCOMES]:
        z = SENS[SENS["outcome"] == v]["r_rb_living_vs_bedroom"].dropna()
        if len(z):
            lines.append(f"- {OUT_LABEL[v]}: {len(z)} variants, r from {z.min():.2f} to {z.max():.2f}.")
if WARNINGS:
    lines += ["", "Warnings:"] + [f"- {w}" for w in WARNINGS]
SUMMARY = "\n".join(lines)
log(SUMMARY)
with open(os.path.join(OUT_DIR, "results_summary.txt"), "w", encoding="utf-8") as f:
    f.write(SUMMARY)
FIG_ORDER = ["Fig1_workflow", "Fig2_room_function_distributions", "Fig3_living_vs_bedroom_paired",
             "Fig4_example_floor_plans", "Fig5_regression_coefficients", "Fig6_bedroom_quiet_view_quadrants",
             "Fig7_variance_partition", "FigS1_spearman_correlations", "FigS2_model_diagnostics",
             "FigS3_daylight_by_time", "FigS4_window_orientation"]
with open(os.path.join(FIG_DIR, "figure_captions.txt"), "w", encoding="utf-8") as f:
    f.write("\n\n".join(f"{k}\n{CAPTIONS[k]}" for k in FIG_ORDER if k in CAPTIONS))

# =============================================================================
# 22. Excel workbook and CSV files
# =============================================================================
step("22. Excel workbook and CSV files")
README = pd.DataFrame([
    ("README", "Description of the sheets in this workbook."),
    ("Workflow_counts", "Counts at each step from the full dataset to the analysis sample (Figure 1)."),
    ("Sample_characteristics", "Characteristics of the analysis sample (Table 4, Panel A)."),
    ("Sample_room_types", "Rooms and median area, compactness, windows, window ratio, elevation, orientation and outdoor "
                          "access by room function (Table 4, Panel B)."),
    ("Site_clustering", "Number of sites by number of sampled apartments per site."),
    ("Representativeness", "Sampled, eligible-but-not-sampled and excluded apartments compared: medians, IQR and "
                           "standardised mean differences (SMD)."),
    ("Variables", "Variable dictionary: name, label, unit, role and source column."),
    ("Column_map", "Columns requested from and found in simulations.csv."),
    ("Dataset_columns", "All columns of simulations.csv, grouped (view, sun, noise, layout, connectivity)."),
    ("Geometry_entity_types", "Entity types and subtypes in geometries.csv with row counts."),
    ("Room_type_mapping", "Mapping of raw room labels to room functions."),
    ("Missingness", "Missing values per variable in the analysis sample."),
    ("Opening_types", "Openings matched to sampled rooms by subtype and by what lies on the other side of the wall."),
    ("Geometry_check", "Checks of the geometry-derived window variables against the dataset (coordinates, matching)."),
    ("Orientation_validation", "Window orientation checked against the simulated daylight: eastness versus morning minus "
                               "afternoon light, southness versus winter noon light, and the best-fitting rotation."),
    ("Orientation_rotation_scan", "Spearman correlation of rotated eastness with morning minus afternoon daylight for "
                                  "rotations of 0 to 355 degrees (0 = coordinates as documented)."),
    ("RQ1_Descriptives", "Descriptive statistics of the main outcomes by room function (Table 5)."),
    ("RQ1_KruskalWallis", "Kruskal-Wallis tests (descriptive; ignore clustering) with eta-squared (H); Holm-adjusted p."),
    ("RQ1_Dunn", "Dunn pairwise comparisons, Holm-adjusted within each outcome (descriptive)."),
    ("RQ1_MixedModel", "Mixed models (random intercepts for sites and apartments): Wald test of room function, "
                       "marginal and conditional R2, variance shares; Holm-adjusted within main and supplementary sets."),
    ("RQ1_Contrasts", "Pairwise contrasts between room functions from the mixed models, Holm-adjusted within outcome."),
    ("RQ1_MixedModel_rank", "The same mixed models on rank-transformed outcomes (robustness to non-normality)."),
    ("Variance_partition", "Variance shares of sites, apartments and rooms (null model) and of room function in the "
                           "full model (Figure 7)."),
    ("Statsmodels_crosscheck", "NumPy mixed model and cluster-robust OLS compared with statsmodels, when installed."),
    ("RQ2_Paired", "Living room versus bedroom/study within apartments: Wilcoxon, rank-biserial r, probability of "
                   "superiority, 95% CIs from a bootstrap that resamples sites; Holm across all paired outcomes (Table 6)."),
    ("RQ2_Equivalence", "Equivalence tests: 90% site-cluster CI of the median difference within +/- the smallest effect "
                        "size of interest (SESOI)."),
    ("RQ2_Room_attributes", "Orientation, multi-aspect windows, window ratio and outdoor access of living rooms versus "
                            "bedrooms/studies."),
    ("RQ3_Models", "Coefficients of all specifications: A = submitted OLS (apartment clusters), B = OLS (site clusters), "
                   "C = mixed model with base predictors, D = mixed model with extended predictors (main model, Table 7), "
                   "E = median regression, F = fractional logit (greenery share), G to I = alternative depth and "
                   "openness measures."),
    ("RQ3_Model_fit", "Fit of every specification: R2 (OLS), marginal and conditional R2 and variance components "
                      "(mixed models)."),
    ("RQ3_Diagnostics", "Residual diagnostics: skewness, kurtosis, Jarque-Bera, Breusch-Pagan and Cook's distance."),
    ("RQ3_VIF", "Variance inflation factors of the base and extended predictor sets."),
    ("Closeness_validation", "Closeness centrality compared with walking distance to the entrance and betweenness."),
    ("Closeness_by_room", "Median closeness and distance to the entrance by room function."),
    ("RQ4_Spearman", "Spearman correlations of night-time noise with view and daylight in bedrooms/studies, with 95% "
                     "site-cluster bootstrap CIs."),
    ("RQ4_Partial_Spearman", "Partial Spearman correlations controlling for window ratio, elevation and southness."),
    ("RQ4_Independence", "Is quiet-and-green more or less frequent than expected? Odds ratio (median split), observed "
                         "versus expected share and Cramer's V (tertiles), with site-cluster bootstrap CIs."),
    ("RQ4_Tertiles", "Cross-tabulation of noise tertiles by greenery tertiles."),
    ("RQ4_Quadrants", "Quiet/noisy by green/grey quadrants of bedrooms/studies: observed and expected shares, medians."),
    ("RQ4_Quadrant_tests", "Window ratio, elevation, area and southness across quadrants: mixed-model Wald tests (Holm) "
                           "and Kruskal-Wallis (descriptive)."),
    ("Sensitivity", "Core results in every robustness variant (samples, room labels, view statistic, daylight timing)."),
    ("Sensitivity_rrb", "Rank-biserial r (living room minus bedroom/study) by variant and outcome."),
    ("Daylight_by_time", "Living room versus bedroom/study at every simulated daylight time step (Figure S3)."),
    ("Test_families", "Families of tests and the multiplicity correction applied to each."),
    ("Supp_Descriptives", "Descriptive statistics of the supplementary outcomes by room function."),
    ("Supp_KruskalWallis", "Kruskal-Wallis tests of the supplementary outcomes."),
    ("Spearman_matrix", "Values shown in Figure S1."),
    ("Exemplar_apartments", "Identifiers of the exemplar apartments in Figure 4."),
    ("Exemplar_rooms", "Living rooms and bedrooms/studies of the exemplar apartments with their attributes."),
    ("Plan_index", "List of the floor-plan images drawn."),
    ("Warnings", "Warnings raised during the run (empty if none)."),
    ("Run_info", "Run information: date, package versions, settings and MD5 checksum."),
    ("NOTE", "Values are stored as numbers. View outcomes are in steradians (sr), daylight in kilolux (klx) and "
             "noise in dB(A). Mixed-model coefficients of view and daylight are on the log(1 + y) scale. The same "
             "tables are saved as CSV files in tables/csv."),
], columns=["sheet", "description"])
RUN_INFO = pd.DataFrame([{"key": k, "value": str(v)} for k, v in {
    "run_date": f"{datetime.datetime.now():%Y-%m-%d %H:%M}", "script_version": SCRIPT_VERSION,
    "data_doi": "10.5281/zenodo.7788422", "data_md5": ZIP_MD5, "md5_expected": DATA_MD5,
    "n_apartments_target": N_APARTMENTS, "seed_main": SEED_MAIN, "seed_sensitivity": SEED_SENS, "n_boot": N_BOOT,
    "n_boot_median_regression": N_BOOT_QR, "bootstrap_unit": "site", "sesoi": SESOI, "quick_run": ARGS.quick,
    "geometry_used": bool(len(ORIENT_ROOMS)), "coordinate_note": COORD_NOTE, "fig_dpi": FIG_DPI,
    "room_type_overrides": ROOM_TYPE_OVERRIDES, **VERSIONS}.items()])
GEOM_CHECK_T = pd.DataFrame([{"check": k, "value": v} for k, v in GEOM_CHECK.items()])
WARN_T = pd.DataFrame({"warning": WARNINGS}) if WARNINGS else pd.DataFrame({"warning": ["none"]})

SHEETS = [("README", README), ("Workflow_counts", WORKFLOW), ("Sample_characteristics", T1), ("Sample_room_types", T1b),
          ("Site_clustering", SITE_CLUSTERING), ("Representativeness", REPRESENT), ("Variables", VAR_DICT),
          ("Column_map", COLMAP), ("Dataset_columns", DATASET_COLUMNS), ("Geometry_entity_types", GEO_ENTITY_TYPES),
          ("Room_type_mapping", MAPPING), ("Missingness", MISSING), ("Opening_types", OPENING_TYPES),
          ("Geometry_check", GEOM_CHECK_T), ("Orientation_validation", ORIENT_VALID),
          ("Orientation_rotation_scan", ORIENT_SCAN),
          ("RQ1_Descriptives", DESC), ("RQ1_KruskalWallis", KW), ("RQ1_Dunn", DUNN), ("RQ1_MixedModel", LMM_RQ1),
          ("RQ1_Contrasts", LMM_RQ1_CONTRASTS), ("RQ1_MixedModel_rank", LMM_RQ1_RANK), ("Variance_partition", VARPART),
          ("Statsmodels_crosscheck", CROSSCHECK if CROSSCHECK is not None else
           pd.DataFrame({"note": ["not run: statsmodels is not installed, --no-crosscheck was used or the check failed "
                                  "(see the log)"]})),
          ("RQ2_Paired", PAIRED), ("RQ2_Equivalence", EQUIV), ("RQ2_Room_attributes", ORIENT_PAIRED),
          ("RQ3_Models", REG), ("RQ3_Model_fit", FIT), ("RQ3_Diagnostics", DIAG), ("RQ3_VIF", VIF),
          ("Closeness_validation", CLOSENESS_VALID), ("Closeness_by_room", CLOSENESS_BY_ROOM),
          ("RQ4_Spearman", SPEAR), ("RQ4_Partial_Spearman", SPEAR_PARTIAL), ("RQ4_Independence", INDEP),
          ("RQ4_Tertiles", TERTILES), ("RQ4_Quadrants", QUAD), ("RQ4_Quadrant_tests", QUAD_TESTS),
          ("Sensitivity", SENS), ("Sensitivity_rrb", SENS_RRB), ("Daylight_by_time", DAYLIGHT_TIME),
          ("Test_families", TEST_FAMILIES), ("Supp_Descriptives", DESC_SUPP), ("Supp_KruskalWallis", KW_SUPP),
          ("Spearman_matrix", CORR), ("Exemplar_apartments", EXEMPLAR_TABLE), ("Exemplar_rooms", EXEMPLAR_ROOMS),
          ("Plan_index", PLAN_INDEX), ("Warnings", WARN_T), ("Run_info", RUN_INFO)]

XLSX = os.path.join(TAB_DIR, "JAARD_results.xlsx")
with pd.ExcelWriter(XLSX, engine="openpyxl") as xw:
    for name, d in SHEETS:
        d = d.copy() if isinstance(d, pd.DataFrame) else pd.DataFrame()
        if d.empty:
            d = pd.DataFrame({"note": ["no data for this analysis"]})
        d.columns = [str(c) for c in d.columns]
        for c in d.columns:
            if isinstance(d[c].dtype, pd.api.extensions.ExtensionDtype) and not pd.api.types.is_numeric_dtype(d[c]):
                d[c] = d[c].astype(object)
            elif str(d[c].dtype) in ("Int64", "Float64", "Float32", "boolean"):
                d[c] = d[c].astype(float)
            elif d[c].dtype == object:
                d[c] = d[c].map(lambda v: str(v) if isinstance(v, (dict, list, tuple, set)) else v)
        d.to_excel(xw, sheet_name=name[:31], index=False)
        d.to_csv(os.path.join(CSV_DIR, f"{name}.csv"), index=False, float_format="%.8g", **CSV_KW)

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
wb = load_workbook(XLSX)
HFILL = PatternFill("solid", fgColor="1F4E5F")
for ws in wb.worksheets:
    ws.freeze_panes = "A2"
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF"); cell.fill = HFILL
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for j, col in enumerate(ws.iter_cols(min_row=1, max_row=ws.max_row), start=1):
        header = str(col[0].value or "")
        is_p = header == "p" or header.startswith("p_")
        width = len(header)
        for cell in col[1:]:
            v = cell.value
            if isinstance(v, float):
                if is_p:
                    cell.number_format = "0.00E+00" if (v != 0 and abs(v) < 0.001) else "0.0000"
                elif v.is_integer() and abs(v) >= 1:
                    cell.number_format = "#,##0"
                elif v != 0 and abs(v) < 0.001:
                    cell.number_format = "0.000E+00"
                else:
                    cell.number_format = "#,##0.000"
                width = max(width, 10)
            elif isinstance(v, bool):
                width = max(width, 6)
            elif isinstance(v, int):
                cell.number_format = "#,##0"
                width = max(width, len(f"{v:,}"))
            elif v is not None:
                width = max(width, min(len(str(v)), 60))
        ws.column_dimensions[get_column_letter(j)].width = min(max(width + 2, 9), 62)
    ws.row_dimensions[1].height = 30
wb.save(XLSX)
log(f"Excel: {XLSX} ({len(SHEETS)} sheets) | CSV: {CSV_DIR}")

# Room-level analysis sample and sampled apartment identifiers
keep = (["apt_key", "site_key", "site_id", "building_id", "floor_id", "apartment_id", "area_id", "entity_subtype", "room"]
        + [v for v, *_ in MAIN_OUTCOMES + SUPP_OUTCOMES] + [p[0] for p in PREDICTORS + EXT_PREDICTORS]
        + ["perimeter", "window_perimeter", "dist_entrance", "betweenness", "win_len_geom", "n_aspects", "door_out_len",
           "win_area_geom", "win_floor_ratio", "openness_incl_doors"]
        + [f"win_len_dir{k}" for k in range(8)] + SUN_ALL)
keep = list(dict.fromkeys(c for c in keep if c in S.columns))
S[keep].to_csv(os.path.join(DATA_DIR, "analysis_sample_rooms.csv"), index=False, float_format="%.8g", **CSV_KW)
S.drop_duplicates("apt_key")[["apt_key", "site_id", "building_id", "apartment_id"]].to_csv(
    os.path.join(DATA_DIR, "sample_apartment_ids.csv"), index=False, **CSV_KW)

# =============================================================================
# 23. README and ZIP
# =============================================================================
step("23. README and ZIP")
_sep = "';' separator and ',' decimal mark" if ARGS.csv_semicolon else "',' separator and '.' decimal mark"
with open(os.path.join(OUT_DIR, "README.txt"), "w", encoding="utf-8") as f:
    f.write(
        "Who Gets the View? Analysis outputs\n"
        "===================================\n"
        "figures/               Article figures (300 dpi PNG and vector PDF) and figure_captions.txt\n"
        "                       Fig1 to Fig7 follow the figure numbers of the revised article; FigS1 to FigS4 are\n"
        "                       supplementary (correlations, model diagnostics, daylight by time, window orientation).\n"
        "figures/floorplans/    Exemplar and atlas floor plans (300 dpi PNG) and Plan_atlas_sample.pdf\n"
        "tables/                JAARD_results.xlsx (all result tables; see its README sheet)\n"
        f"tables/csv/            The same tables as CSV files ({_sep}, UTF-8)\n"
        "data/                  Room-level analysis sample and sampled apartment identifiers\n"
        "results_summary.txt    Key results in plain text\n"
        "logs/run_log.txt       Run log\n\n"
        f"Run: {datetime.datetime.now():%Y-%m-%d %H:%M} · script {SCRIPT_VERSION} · n = {N_APARTMENTS} · "
        f"seed = {SEED_MAIN} · seed2 = {SEED_SENS} · bootstrap = {N_BOOT} (sites resampled)"
        + (" · QUICK TEST RUN: do not report these numbers" if ARGS.quick else "") + "\n"
        "Data: Standfest, M., et al. (2022). Swiss Dwellings (Version 3.0.0) [Data set]. Zenodo. "
        "https://doi.org/10.5281/zenodo.7788422 (CC BY 4.0)\n")
    if WARNINGS:
        f.write("\nWarnings during the run:\n" + "\n".join(f"- {w}" for w in WARNINGS) + "\n")

n_files = sum(len(fs) for _, _, fs in os.walk(OUT_DIR))
log(f"Total time: {(time.time() - T0) / 60:.1f} min | {n_files} files")
ZIP_OUT = shutil.make_archive(OUT_DIR, "zip", OUT_DIR)
log("")
log("DONE." + (f" {len(WARNINGS)} warning(s); see the Warnings sheet." if WARNINGS else ""))
log(f"  Output folder : {OUT_DIR}")
log(f"  ZIP           : {ZIP_OUT} ({os.path.getsize(ZIP_OUT) / 1e6:.1f} MB)")
log(f"  Excel         : {XLSX}")
log(f"  Figures       : {FIG_DIR}")
if not ARGS.no_open and hasattr(os, "startfile"):
    try:
        os.startfile(OUT_DIR)
    except OSError:
        pass
