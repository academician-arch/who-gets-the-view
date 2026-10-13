# -*- coding: utf-8 -*-
r"""
Who Gets the View? Daylight, nature views and quietness across room functions in residential interiors
=======================================================================================================
Analysis pipeline for the article submitted to the International Journal of Arts, Architecture & Design (JAARD).

What the script does
  1. Downloads Swiss Dwellings v3.0.0 from Zenodo (about 932 MB, CC BY 4.0), verifies its MD5 checksum and
     extracts geometries.csv and simulations.csv. An interrupted download resumes on the next run; previously
     extracted files are reused.
  2. Maps room types to four habitable functions, keeps apartments with at least one living room and one
     bedroom/study, draws one apartment per building and then a random sample (default 1,000, seed 42).
  3. Runs all analyses: RQ1 Kruskal-Wallis and Dunn (Holm), RQ2 Wilcoxon signed-rank within apartments with
     rank-biserial correlation and bootstrap CIs, RQ3 cluster-robust OLS with VIF, RQ4 Spearman with cluster
     bootstrap CIs and median-split quadrants, and a sensitivity analysis (second seed, all eligible buildings).
  4. Saves the article figures (Figures 1 to 6 and S1) as 300 dpi PNG and vector PDF, plus a floor-plan atlas.
  5. Writes all result tables to a formatted Excel workbook and to CSV files, and saves the room-level
     analysis sample and the sampled apartment identifiers.
  6. Puts every output in JAARD_outputs_<date_time>/ and in a ZIP archive of the same name.

Usage
  python jaard_analysis.py                  (run from the folder that contains this script)
  python jaard_analysis.py --help           (list all options)

  Required packages are listed in requirements.txt (pip install -r requirements.txt).
  Use --install to let the script install missing packages with pip.

Notes
  * The analysis runs on the CPU; no GPU is used. A first run takes about 30 minutes on a desktop PC,
    most of it spent downloading the data; later runs reuse the data and take a few minutes.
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
ZIP_NAME   = "swiss-dwellings-v3.0.0.zip"

N_APARTMENTS = 1000     # apartments in the analysis sample (at most one per building)
SEED_MAIN    = 42       # main sample
SEED_SENS    = 2026     # sensitivity sample
N_BOOT       = 2000     # bootstrap resamples
N_ATLAS      = 24       # apartments drawn in the floor-plan atlas
FIG_DPI      = 300
FIG_FORMATS  = ["png", "pdf"]   # add "tiff" if required

# Room functions (labels used in tables and figures)
ROOM_ORDER  = ["living", "bedroom", "kitchen", "dining"]
ROOM_LABELS = {"living": "Living room", "bedroom": "Bedroom/study", "kitchen": "Kitchen", "dining": "Dining"}
ROOM_SHORT  = {"living": "Living", "bedroom": "Bed/study", "kitchen": "Kitchen", "dining": "Dining"}
ROOM_ABBR   = {"living": "LR", "bedroom": "BR", "kitchen": "K", "dining": "D"}
# Manual mapping of raw dataset labels, e.g. {"KITCHEN_DINING": "dining", "STUDIO": None}
ROOM_TYPE_OVERRIDES = {}
# ======================================================================

ap = argparse.ArgumentParser(description="Who Gets the View? analysis pipeline (Swiss Dwellings v3.0.0)")
ap.add_argument("--workdir", default=SCRIPT_DIR, help="working folder for data and outputs (default: script folder)")
ap.add_argument("--zip", default=None, help="path to a manually downloaded swiss-dwellings-v3.0.0.zip")
ap.add_argument("--n", type=int, default=N_APARTMENTS, help="number of apartments in the sample")
ap.add_argument("--seed", type=int, default=SEED_MAIN, help="seed of the main sample")
ap.add_argument("--seed2", type=int, default=SEED_SENS, help="seed of the sensitivity sample")
ap.add_argument("--boot", type=int, default=N_BOOT, help="number of bootstrap resamples")
ap.add_argument("--atlas", type=int, default=N_ATLAS, help="number of apartments in the floor-plan atlas")
ap.add_argument("--no-md5", action="store_true", help="skip the MD5 check of the zip file")
ap.add_argument("--no-open", action="store_true", help="do not open the output folder when finished (Windows)")
ap.add_argument("--install", action="store_true", help="install missing or outdated packages with pip")
ap.add_argument("--csv-semicolon", action="store_true",
                help="write CSV files with ';' as separator and ',' as decimal mark (for European Excel)")
ARGS = ap.parse_args()

N_APARTMENTS, SEED_MAIN, SEED_SENS = ARGS.n, ARGS.seed, ARGS.seed2
N_BOOT, N_ATLAS = ARGS.boot, ARGS.atlas
VERIFY_MD5 = not ARGS.no_md5
CSV_KW = (dict(sep=";", decimal=",", encoding="utf-8-sig") if ARGS.csv_semicolon
          else dict(sep=",", decimal=".", encoding="utf-8"))

WORK_DIR = os.path.abspath(ARGS.workdir)
ZIP_PATH = os.path.abspath(ARGS.zip) if ARGS.zip else os.path.join(WORK_DIR, ZIP_NAME)
RAW_DIR  = os.path.join(WORK_DIR, "swiss_dwellings_raw")
STAMP    = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
OUT_DIR  = os.path.join(WORK_DIR, f"JAARD_outputs_{STAMP}")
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

log(f"Start: {datetime.datetime.now():%Y-%m-%d %H:%M} | Python {platform.python_version()} | {platform.platform()}")
log(f"Working folder: {WORK_DIR}")
log(f"Output folder:  {OUT_DIR}")
log(f"Settings: n={N_APARTMENTS}, seed={SEED_MAIN}, seed2={SEED_SENS}, bootstrap={N_BOOT}, atlas={N_ATLAS}")

# =============================================================================
# 1. Packages
# =============================================================================
step("1. Packages")
from importlib import metadata as _md

REQUIRED = [("numpy", "1.23"), ("pandas", "2.0"), ("scipy", "1.9"), ("matplotlib", "3.6"),
            ("statsmodels", "0.13"), ("openpyxl", "3.0"), ("requests", "2.25")]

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
    import statsmodels.api as sm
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
    "scipy": __import__("scipy").__version__, "statsmodels": __import__("statsmodels").__version__,
    "matplotlib": matplotlib.__version__, "openpyxl": _dist_version("openpyxl"),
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
# geometries.csv is read in chunks and only area (room) rows are kept. Only the required columns are read
# from simulations.csv. Requested and found columns are written to the Column_map sheet.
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
for ch in pd.read_csv(GEO_PATH, usecols=GEO_USE, chunksize=500_000, low_memory=False, dtype={"apartment_id": str}):
    N_GEO_ROWS += len(ch)
    parts.append(ch[ch["entity_type"].astype(str).str.lower().eq("area")])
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
log(f"geometries.csv: {N_GEO_ROWS:,} rows, {len(areas):,} area rows")

sim_header = pd.read_csv(SIM_PATH, nrows=0).columns.tolist()
log(f"simulations.csv: {len(sim_header)} columns")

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
    "sun_winter_noon": "sun_201812211200_median", "sun_summer_noon": "sun_201806211200_median",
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
EQ_COLS = sorted(c for c in sim_header if re.fullmatch(r"sun_20180321\d{4}_median", c))
for c in EQ_COLS:
    colmap_rows.append({"variable": "sun_equinox_mean (input)", "requested_column": c, "found_column": c})
COLMAP = pd.DataFrame(colmap_rows)
missing_req = [r["variable"] for r in colmap_rows if r["variable"] in REQUIRED and r["found_column"] == "NOT FOUND"]
if missing_req:
    raise KeyError(f"Required columns not found in simulations.csv: {missing_req}")
log("Optional columns not found:", [r["variable"] for r in colmap_rows if r["found_column"] == "NOT FOUND"])

sim = pd.read_csv(SIM_PATH, usecols=list(rename.keys()) + EQ_COLS, low_memory=False,
                  dtype={"apartment_id": str}).rename(columns=rename)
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
log(f"simulations.csv: {len(sim):,} area rows loaded")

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
}
log("Dataset:", COUNTS)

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
    log("WARNING: no unit_usage column; all units treated as residential.")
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
    if EQ_COLS:
        d["sun_equinox_mean"] = d[EQ_COLS].mean(axis=1)
    return d

def draw_sample(eligible, n, seed, all_buildings=False):
    apts = eligible.drop_duplicates("apt_key")[["apt_key", "building_id"]]
    one = apts.groupby("building_id", group_keys=False).sample(n=1, random_state=seed)
    if not all_buildings and n < len(one):
        one = one.sample(n=n, random_state=seed)
    out = eligible[eligible["apt_key"].isin(set(one["apt_key"]))].copy()
    return add_derived(out)

S      = draw_sample(elig, N_APARTMENTS, SEED_MAIN)
S_SENS = draw_sample(elig, N_APARTMENTS, SEED_SENS)
S_ALL  = draw_sample(elig, N_APARTMENTS, SEED_MAIN, all_buildings=True)
COUNTS["one_per_building_apartments"] = int(S_ALL["apt_key"].nunique())
COUNTS["sample_apartments"] = int(S["apt_key"].nunique())
COUNTS["sample_rooms"] = int(len(S))
COUNTS["sample_buildings"] = int(S["building_id"].nunique())
COUNTS["sample_sites"] = int(S["site_id"].nunique())
if COUNTS["sample_apartments"] < N_APARTMENTS:
    log(f"NOTE: only {COUNTS['eligible_buildings']:,} eligible buildings, so the sample has "
        f"{COUNTS['sample_apartments']:,} apartments.")
log(f"Main sample: {COUNTS['sample_apartments']:,} apartments, {COUNTS['sample_rooms']:,} rooms, "
    f"{COUNTS['sample_buildings']:,} buildings")
log(S["room"].map(ROOM_LABELS).value_counts().to_string())

# =============================================================================
# 5. Variables and missing data
# =============================================================================
step("5. Variables and missing data")
MAIN_OUTCOMES = [
    ("green", "Visible greenery", "sr"),
    ("sky", "Visible sky", "sr"),
    ("green_share", "Greenery share of green + built view", "share (0 to 1)"),
    ("sun_winter_noon", "Daylight, 21 December 12:00", "klx"),
    ("sun_equinox_mean", "Daylight, 21 March (daily mean)", "klx"),
    ("noise_night", "Night-time road traffic noise", "dB(A)"),
]
SUPP_OUTCOMES = [
    ("water", "Visible water", "sr"),
    ("buildings", "Visible buildings", "sr"),
    ("green_grey_ratio", "Green-to-grey ratio", "ratio"),
    ("sun_summer_noon", "Daylight, 21 June 12:00", "klx"),
    ("noise_day", "Daytime road traffic noise", "dB(A)"),
]
MAIN_OUTCOMES = [o for o in MAIN_OUTCOMES if o[0] in S.columns and S[o[0]].notna().any()]
SUPP_OUTCOMES = [o for o in SUPP_OUTCOMES if o[0] in S.columns and S[o[0]].notna().any()]
OUT_LABEL = {v: l for v, l, _ in MAIN_OUTCOMES + SUPP_OUTCOMES}
OUT_UNIT = {v: u for v, _, u in MAIN_OUTCOMES + SUPP_OUTCOMES}
log("Main outcomes:", [o[0] for o in MAIN_OUTCOMES])

PREDICTORS = [
    ("win_ratio", "Window-to-perimeter ratio", "ratio", "layout_window_perimeter / layout_perimeter"),
    ("area", "Room area", "m²", "layout_area"),
    ("compactness", "Compactness (Polsby-Popper)", "0 to 1", "layout_compactness"),
    ("elevation", "Floor elevation", "m", "geometries.csv: elevation"),
    ("closeness", "Closeness centrality in plan", "index", "connectivity_closeness_centrality_median"),
    ("private_outdoor", "Access to private outdoor space", "0/1", "layout_connects_to_private_outdoor"),
]
PREDICTORS = [p for p in PREDICTORS if p[0] in S.columns and S[p[0]].notna().any()]

VAR_DICT = pd.DataFrame(
    [{"variable": "room", "label": "Room function", "unit": "category", "role": "grouping",
      "source": "geometries.csv: entity_subtype (fallback: layout_area_type)"}]
    + [{"variable": v, "label": l, "unit": u, "role": "outcome (main)",
        "source": dict(COLMAP[["variable", "found_column"]].values).get(v, "derived")} for v, l, u in MAIN_OUTCOMES]
    + [{"variable": v, "label": l, "unit": u, "role": "outcome (supplementary)",
        "source": dict(COLMAP[["variable", "found_column"]].values).get(v, "derived")} for v, l, u in SUPP_OUTCOMES]
    + [{"variable": v, "label": l, "unit": u, "role": "predictor", "source": s} for v, l, u, s in PREDICTORS]
)
VAR_DICT.loc[VAR_DICT.variable == "green_share", "source"] = "green / (green + buildings)"
VAR_DICT.loc[VAR_DICT.variable == "green_grey_ratio", "source"] = "green / (buildings + 0.001); after Das et al. (2025)"
VAR_DICT.loc[VAR_DICT.variable == "sun_equinox_mean", "source"] = "mean of " + ", ".join(EQ_COLS)

MISSING = pd.DataFrame([{
    "variable": v, "label": OUT_LABEL.get(v, dict((p[0], p[1]) for p in PREDICTORS).get(v, v)),
    "n_rooms": int(len(S)), "n_missing": int(S[v].isna().sum()), "pct_missing": float(S[v].isna().mean() * 100)}
    for v in [o[0] for o in MAIN_OUTCOMES + SUPP_OUTCOMES] + [p[0] for p in PREDICTORS]])
log(MISSING.to_string(index=False))

# =============================================================================
# 6. Statistical helpers
# =============================================================================
step("6. Statistical helpers")
RNG = np.random.default_rng(SEED_MAIN)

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
    if p is None or np.isnan(p):
        return "p = n/a"
    return "p < .001" if p < 0.001 else f"p = {p:.3f}".replace("0.", ".")

def apa(x, d=2):
    """Number without a leading zero (APA style for values that cannot exceed 1)."""
    return f"{x:.{d}f}".replace("-0.", "-.").replace("0.", ".", 1) if abs(x) < 1 else f"{x:.{d}f}"

def describe_by_room(d, var):
    rows = []
    for r in ROOM_ORDER:
        v = d.loc[d["room"] == r, var].dropna()
        if len(v) == 0:
            continue
        rows.append({"outcome": var, "label": OUT_LABEL.get(var, var), "unit": OUT_UNIT.get(var, ""),
                     "room_type": ROOM_LABELS[r], "n": len(v), "median": v.median(),
                     "q1": v.quantile(.25), "q3": v.quantile(.75), "mean": v.mean(), "sd": v.std(),
                     "min": v.min(), "max": v.max()})
    return rows

def kruskal(d, var):
    groups = [(r, d.loc[d["room"] == r, var].dropna().values) for r in ROOM_ORDER]
    groups = [(r, g) for r, g in groups if len(g) >= 2]
    if len(groups) < 2:
        return None
    H, p = stats.kruskal(*[g for _, g in groups])
    n, k = sum(len(g) for _, g in groups), len(groups)
    eta2 = max(0.0, (H - k + 1) / (n - k))
    return {"outcome": var, "label": OUT_LABEL.get(var, var), "H": H, "df": k - 1, "p": p, "n": n,
            "k_groups": k, "eta2_H": eta2, "epsilon2": H / (n - 1), "magnitude": magnitude_eta(eta2)}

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

def paired_table(d):
    sub = d[d["room"].isin(["living", "bedroom"])]
    return sub.groupby(["apt_key", "room"])[[o[0] for o in MAIN_OUTCOMES + SUPP_OUTCOMES]].median()

def paired_test(pt, var, n_boot=N_BOOT, rng=RNG, with_ci=True):
    w = pt[var].unstack("room").dropna(subset=["living", "bedroom"]) if var in pt else None
    if w is None or len(w) < 5:
        return None
    lr, br = w["living"].values, w["bedroom"].values
    diff = lr - br
    try:
        res = stats.wilcoxon(lr, br, zero_method="wilcox", alternative="two-sided")
        W, p = float(res.statistic), float(res.pvalue)
    except ValueError:
        W, p = np.nan, np.nan
    out = {"outcome": var, "label": OUT_LABEL.get(var, var), "unit": OUT_UNIT.get(var, ""), "n_pairs": len(w),
           "median_living": np.median(lr), "median_bedroom": np.median(br), "median_diff": np.median(diff),
           "share_living_higher": float(np.mean(diff > 0)), "share_equal": float(np.mean(diff == 0)),
           "share_bedroom_higher": float(np.mean(diff < 0)), "W": W, "p": p,
           "r_rank_biserial": rank_biserial_paired(diff)}
    out["magnitude"] = magnitude_r(out["r_rank_biserial"]) if not np.isnan(out["r_rank_biserial"]) else ""
    if with_ci:
        idx = rng.integers(0, len(diff), size=(n_boot, len(diff)))
        bd = diff[idx]
        meds = np.median(bd, axis=1)
        rbs = np.array([rank_biserial_paired(row) for row in bd])
        out.update({"median_diff_ci_low": np.nanpercentile(meds, 2.5), "median_diff_ci_high": np.nanpercentile(meds, 97.5),
                    "r_ci_low": np.nanpercentile(rbs, 2.5), "r_ci_high": np.nanpercentile(rbs, 97.5)})
    return out

def cluster_boot_spearman(d, x, y, cluster="apt_key", n_boot=N_BOOT, rng=RNG):
    z = d[[x, y, cluster]].dropna()
    if len(z) < 10:
        return None
    rho, p = stats.spearmanr(z[x], z[y])
    codes, uniq = pd.factorize(z[cluster])
    groups = [np.where(codes == k)[0] for k in range(len(uniq))]
    xv, yv = z[x].values, z[y].values
    boots = []
    for _ in range(n_boot):
        pick = rng.integers(0, len(groups), size=len(groups))
        ii = np.concatenate([groups[k] for k in pick])
        if np.ptp(xv[ii]) == 0 or np.ptp(yv[ii]) == 0:
            continue
        boots.append(stats.spearmanr(xv[ii], yv[ii])[0])
    return {"x": x, "y": y, "x_label": OUT_LABEL.get(x, x), "y_label": OUT_LABEL.get(y, y), "n_rooms": len(z),
            "n_apartments": len(uniq), "rho": rho, "p": p,
            "ci_low": np.nanpercentile(boots, 2.5), "ci_high": np.nanpercentile(boots, 97.5)}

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

# =============================================================================
# 7. Sample characteristics (Table 2 of the article)
# =============================================================================
step("7. Sample characteristics")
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
])
_agg = {"n_rooms": ("area_id", "size"), "area_median": ("area", "median"),
        "compactness_median": ("compactness", "median"), "windows_median": ("n_windows", "median"),
        "win_ratio_median": ("win_ratio", "median"), "elevation_median": ("elevation", "median")}
_agg = {k: v for k, v in _agg.items() if v[0] in S.columns}
T1b = S.groupby("room").agg(**_agg).reindex(ROOM_ORDER).dropna(how="all").reset_index()
T1b["room"] = T1b["room"].map(ROOM_LABELS)
T1b = T1b.rename(columns={"room": "room_type"})
WORKFLOW = pd.DataFrame([{"step": k, "count": v} for k, v in COUNTS.items()])
log(T1.to_string(index=False)); log(T1b.to_string(index=False))

# =============================================================================
# 8. RQ1: differences across room functions (Kruskal-Wallis, Dunn)
# =============================================================================
step("8. RQ1: differences across room functions (Kruskal-Wallis, Dunn)")
DESC = pd.DataFrame([r for v, _, _ in MAIN_OUTCOMES for r in describe_by_room(S, v)])
DESC_SUPP = pd.DataFrame([r for v, _, _ in SUPP_OUTCOMES for r in describe_by_room(S, v)])
KW = pd.DataFrame([k for k in (kruskal(S, v) for v, _, _ in MAIN_OUTCOMES) if k])
KW["p_holm"] = holm(KW["p"])
KW_SUPP = pd.DataFrame([k for k in (kruskal(S, v) for v, _, _ in SUPP_OUTCOMES) if k])
if len(KW_SUPP):
    KW_SUPP["p_holm"] = holm(KW_SUPP["p"])
DUNN = pd.DataFrame([r for v, _, _ in MAIN_OUTCOMES for r in dunn(S, v)])
log(KW.round(4).to_string(index=False))

# =============================================================================
# 9. RQ2: living room versus bedroom/study within apartments (Wilcoxon)
# =============================================================================
step("9. RQ2: living room versus bedroom/study within apartments (Wilcoxon)")
PT = paired_table(S)
PAIRED = pd.DataFrame([p for p in (paired_test(PT, v) for v, _, _ in MAIN_OUTCOMES + SUPP_OUTCOMES) if p])
PAIRED["p_holm"] = holm(PAIRED["p"])
PAIRED["set"] = np.where(PAIRED["outcome"].isin([o[0] for o in MAIN_OUTCOMES]), "main", "supplementary")
log(PAIRED[["label", "n_pairs", "median_diff", "share_living_higher", "r_rank_biserial", "p_holm"]].round(3).to_string(index=False))

# =============================================================================
# 10. RQ3: layout predictors (OLS with standard errors clustered by apartment)
# =============================================================================
step("10. RQ3: layout predictors (cluster-robust OLS)")
TRANSFORM = {"green": "log1p", "sky": "log1p", "sun_winter_noon": "log1p", "sun_equinox_mean": "log1p",
             "green_share": "none", "noise_night": "none"}
TERM_LABEL = {"room_living": "Living room (ref. bedroom/study)", "room_kitchen": "Kitchen (ref. bedroom/study)",
              "room_dining": "Dining (ref. bedroom/study)"}
TERM_LABEL.update({f"z_{p[0]}": f"{p[1]} (z)" for p in PREDICTORS if p[0] != "private_outdoor"})
TERM_LABEL["private_outdoor"] = "Access to private outdoor space"

def build_design(d):
    X = pd.DataFrame(index=d.index)
    for r in ["living", "kitchen", "dining"]:
        if (d["room"] == r).any():
            X[f"room_{r}"] = (d["room"] == r).astype(float)
    for v, *_ in PREDICTORS:
        if v == "private_outdoor":
            X["private_outdoor"] = d[v].astype(float)
        else:
            sd = d[v].std()
            X[f"z_{v}"] = (d[v] - d[v].mean()) / sd if sd > 0 else np.nan
    X = X.loc[:, X.notna().any() & (X.std() > 0)]
    return X

REG_ROWS, FIT_ROWS, VIF_ROWS = [], [], []
for var, label, unit in MAIN_OUTCOMES:
    cols = [var, "room", "apt_key"] + [p[0] for p in PREDICTORS]
    d = S[cols].dropna().copy()
    if len(d) < 30:
        log(f"RQ3: too few observations for {var}; skipped.")
        continue
    y = np.log1p(d[var]) if TRANSFORM.get(var) == "log1p" else d[var]
    X = build_design(d)
    model = sm.OLS(y.astype(float), sm.add_constant(X, has_constant="add")).fit(
        cov_type="cluster", cov_kwds={"groups": pd.factorize(d["apt_key"])[0]})
    ci = model.conf_int()
    for term in model.params.index:
        REG_ROWS.append({"outcome": var, "label": label, "transform": TRANSFORM.get(var, "none"), "term": term,
                         "term_label": TERM_LABEL.get(term, "Intercept" if term == "const" else term),
                         "coef": model.params[term], "se_cluster": model.bse[term], "z": model.tvalues[term],
                         "p": model.pvalues[term], "ci_low": ci.loc[term, 0], "ci_high": ci.loc[term, 1]})
    FIT_ROWS.append({"outcome": var, "label": label, "transform": TRANSFORM.get(var, "none"), "n_rooms": int(model.nobs),
                     "n_apartments": int(d["apt_key"].nunique()), "r2": model.rsquared, "r2_adj": model.rsquared_adj})
    if var == MAIN_OUTCOMES[0][0]:
        VIF_ROWS = [{**r, "term_label": TERM_LABEL.get(r["term"], r["term"])} for r in vif_table(X)]
REG = pd.DataFrame(REG_ROWS)
FIT = pd.DataFrame(FIT_ROWS)
VIF = pd.DataFrame(VIF_ROWS)
log(FIT.round(3).to_string(index=False))
log(VIF.round(2).to_string(index=False))

# =============================================================================
# 11. RQ4: quietness and view in bedrooms/studies
# =============================================================================
step("11. RQ4: quietness and view in bedrooms/studies")
BR = S[S["room"] == "bedroom"].copy()
SPEAR, QUAD, QUAD_TESTS = pd.DataFrame(), pd.DataFrame(), pd.DataFrame()
if "noise_night" in BR and BR["noise_night"].notna().sum() > 10:
    sp_rows = [cluster_boot_spearman(BR, "noise_night", v) for v in ["green", "sky", "green_share", "sun_winter_noon", "water"]
               if v in BR and BR[v].notna().any()]
    SPEAR = pd.DataFrame([r for r in sp_rows if r])
    if len(SPEAR):
        SPEAR["p_holm"] = holm(SPEAR["p"])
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
    QUAD["noise_split_dBA"] = NOISE_MED
    QUAD["green_split_sr"] = GREEN_MED
    qt = []
    for v in ["win_ratio", "elevation", "area"]:
        gs = [q.loc[q.quadrant == k, v].dropna() for k in QORDER]
        gs = [g for g in gs if len(g) >= 2]
        if len(gs) >= 2 and np.ptp(np.concatenate([g.values for g in gs])) > 0:
            H, p = stats.kruskal(*gs)
            n, k = sum(map(len, gs)), len(gs)
            qt.append({"variable": v, "H": H, "df": k - 1, "p": p, "eta2_H": max(0, (H - k + 1) / (n - k))})
    QUAD_TESTS = pd.DataFrame(qt)
    BR_Q = q
    log(SPEAR.round(3).to_string(index=False)); log(QUAD.round(3).to_string(index=False))
else:
    log("RQ4 skipped: no night-time noise data.")
    BR_Q = None

# =============================================================================
# 12. Sensitivity analysis (second seed and all eligible buildings)
# =============================================================================
step("12. Sensitivity analysis (second seed and all eligible buildings)")
def core_metrics(d, name):
    pt = paired_table(d)
    row = {"sample": name, "n_apartments": d["apt_key"].nunique(), "n_rooms": len(d)}
    for v, _, _ in MAIN_OUTCOMES:
        k = kruskal(d, v)
        p = paired_test(pt, v, with_ci=False)
        row[f"{v}__eta2_H"] = k["eta2_H"] if k else np.nan
        row[f"{v}__r_rb_living_vs_bedroom"] = p["r_rank_biserial"] if p else np.nan
        row[f"{v}__share_living_higher"] = p["share_living_higher"] if p else np.nan
    return row

SENS = pd.DataFrame([core_metrics(S, f"Main (seed {SEED_MAIN})"), core_metrics(S_SENS, f"Second sample (seed {SEED_SENS})"),
                     core_metrics(S_ALL, "All eligible buildings")])
SENS_LONG = SENS.melt(id_vars=["sample", "n_apartments", "n_rooms"], var_name="metric", value_name="value")
SENS_LONG[["outcome", "statistic"]] = SENS_LONG["metric"].str.split("__", expand=True)
SENS_TABLE = SENS_LONG.pivot_table(index=["outcome", "statistic"], columns="sample", values="value").reset_index()
SENS_TABLE.insert(1, "label", SENS_TABLE["outcome"].map(OUT_LABEL))
log(SENS_TABLE.round(3).to_string(index=False))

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
E3 = r"$\times\,10^{-3}$"   # "x 10^-3" with superscript, used for view values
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

fig, ax = plt.subplots(figsize=(7.0, 4.4))
ax.set_xlim(0, 10); ax.set_ylim(0, 10); ax.axis("off")
steps = [
    ("Swiss Dwellings v3.0.0 (Zenodo, CC BY 4.0)",
     f"{COUNTS['dataset_apartments']:,} apartments · {COUNTS['dataset_buildings']:,} buildings · "
     f"{COUNTS['dataset_sites']:,} sites · {COUNTS['dataset_area_rows']:,} areas"),
    ("Residential habitable rooms",
     f"living, bedroom/study, kitchen, dining · {COUNTS['habitable_rooms']:,} rooms in "
     f"{COUNTS['habitable_apartments']:,} apartments"),
    ("Eligible apartments",
     f"≥ 1 living room and ≥ 1 bedroom/study · {COUNTS['eligible_apartments']:,} apartments in "
     f"{COUNTS['eligible_buildings']:,} buildings"),
    ("One apartment per building (random draw)",
     f"{COUNTS['one_per_building_apartments']:,} apartments"),
    (f"Analysis sample (random, seed {SEED_MAIN})",
     f"{COUNTS['sample_apartments']:,} apartments · {COUNTS['sample_rooms']:,} rooms · {COUNTS['sample_buildings']:,} buildings"),
]
x0, w, h, gap_ = 0.2, 6.0, 1.45, 0.55
ytop = 9.7
for i, (title, sub) in enumerate(steps):
    y = ytop - i * (h + gap_) - h
    ax.add_patch(FancyBboxPatch((x0, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.15",
                                fc="#eef4fc" if i < len(steps) - 1 else "#d7e6fa", ec=AXIS, lw=0.8))
    fit_text(ax, x0 + 0.25, y + h * 0.66, title, w - 0.45, 7.8, fontweight="bold", color=INK, va="center")
    fit_text(ax, x0 + 0.25, y + h * 0.30, sub, w - 0.45, 7.0, color=INK2, va="center")
    if i < len(steps) - 1:
        ax.add_patch(FancyArrowPatch((x0 + w / 2, y), (x0 + w / 2, y - gap_), arrowstyle="-|>", mutation_scale=9,
                                     color=MUTED, lw=1))
ax.add_patch(FancyBboxPatch((6.55, 0.3), 3.3, 9.4, boxstyle="round,pad=0.02,rounding_size=0.15", fc="white", ec=AXIS, lw=0.8))
ax.text(6.8, 9.25, "Analyses (Python)", fontsize=8.2, fontweight="bold", color=INK, va="center")
analyses = [("RQ1", "Differences across room functions\nKruskal-Wallis, Dunn (Holm)"),
            ("RQ2", "Living room vs bedroom/study\nwithin apartments · Wilcoxon"),
            ("RQ3", "Layout predictors\ncluster-robust OLS"),
            ("RQ4", "Quietness and view in\nbedrooms · Spearman, quadrants"),
            ("Robustness", f"second seed ({SEED_SENS});\nall eligible buildings")]
for i, (k, t) in enumerate(analyses):
    yy = 8.45 - i * 1.66
    ax.text(6.8, yy, k, fontsize=7.6, fontweight="bold", color="#1c5cab", va="top")
    ax.text(6.8, yy - 0.42, t, fontsize=7, color=INK2, va="top", linespacing=1.3)
savefig(fig, "Fig1_workflow",
        "Figure 1. Data workflow from the Swiss Dwellings dataset to the analysis sample and the analyses addressing "
        "the four research questions.")

# =============================================================================
# 15. Figure 2: distributions by room function (RQ1)
# =============================================================================
step("15. Figure 2: distributions by room function (RQ1)")
nrow = math.ceil(len(MAIN_OUTCOMES) / 3)
fig, axes = plt.subplots(nrow, 3, figsize=(7.0, 2.55 * nrow))
axes = np.atleast_1d(axes).ravel()
kw_map = KW.set_index("outcome")
for i, (ax, (var, label, unit)) in enumerate(zip(axes, MAIN_OUTCOMES)):
    data, ticks, cols = [], [], []
    for r in ROOM_ORDER:
        v = S.loc[S["room"] == r, var].dropna().values
        if len(v):
            data.append(v); ticks.append(f"{ROOM_SHORT[r]}\nn={len(v):,}"); cols.append(ROOM_COLORS[r])
    bp = ax.boxplot(data, widths=0.5, patch_artist=True, showfliers=False,
                    medianprops=dict(color=INK, lw=1.3), whiskerprops=dict(color=INK2, lw=0.7),
                    capprops=dict(color=INK2, lw=0.7), boxprops=dict(lw=0))
    for patch, c in zip(bp["boxes"], cols):
        patch.set_facecolor(c); patch.set_alpha(0.9)
    ax.set_xticks(range(1, len(ticks) + 1)); ax.set_xticklabels(ticks, fontsize=6.5)
    ax.set_title(f"({LETTERS[i]}) {label}", fontsize=8)
    ax.set_ylabel(unit)
    ygrid(ax)
    wy = np.concatenate([w.get_ydata() for w in bp["whiskers"]])
    lo_, hi_ = np.nanmin(wy), np.nanmax(wy)
    rng_ = (hi_ - lo_) or 1.0
    ax.set_ylim(lo_ - 0.04 * rng_, hi_ + 0.24 * rng_)
    if var in kw_map.index:
        e = kw_map.loc[var]
        ax.text(0.98, 0.98, f"η²H = {apa(e['eta2_H'])}\n{fmt_p(e['p_holm'])}", transform=ax.transAxes,
                ha="right", va="top", fontsize=6.5, color=INK2)
for ax in axes[len(MAIN_OUTCOMES):]:
    ax.axis("off")
fig.tight_layout(h_pad=1.6, w_pad=1.2)
_n_share = int(S["green_share"].notna().sum()) if "green_share" in S else len(S)
savefig(fig, "Fig2_room_function_distributions",
        f"Figure 2. Distribution of the six main outcomes by room function (n = {len(S):,} rooms; {_n_share:,} for "
        "greenery share). Boxes show the interquartile range and median, whiskers extend to 1.5 × IQR, and outliers "
        "are not shown. Each panel reports η²H and the Holm-adjusted p value of the Kruskal-Wallis test.")

# =============================================================================
# 16. Figure 3: living room versus bedroom/study within apartments (RQ2)
# =============================================================================
step("16. Figure 3: living room versus bedroom/study within apartments (RQ2)")
pm = PAIRED[PAIRED["set"] == "main"].set_index("outcome").reindex([o[0] for o in MAIN_OUTCOMES]).dropna(subset=["n_pairs"])
fig, (a1, a2) = plt.subplots(1, 2, figsize=(7.0, 0.42 * len(pm) + 1.4), gridspec_kw={"width_ratios": [1, 1.15]})
ypos = np.arange(len(pm))[::-1]
a1.axvline(0, color=AXIS, lw=0.8)
a1.errorbar(pm["r_rank_biserial"], ypos, xerr=[pm["r_rank_biserial"] - pm["r_ci_low"], pm["r_ci_high"] - pm["r_rank_biserial"]],
            fmt="o", color="#2a78d6", ms=5, mec="white", mew=1, ecolor="#2a78d6", elinewidth=1.4, capsize=0)
a1.set_yticks(ypos); a1.set_yticklabels(pm["label"])
a1.set_xlabel("Rank-biserial r (living room minus bedroom/study)\n← bedroom/study higher     living room higher →")
lim = max(0.2, np.nanmax(np.abs(pm[["r_ci_low", "r_ci_high"]].values)) * 1.15)
a1.set_xlim(-lim, lim)
a1.xaxis.grid(True, color=GRID, lw=0.6); a1.set_axisbelow(True)
a1.set_title("(a) Paired effect size, 95% bootstrap CI", fontsize=8)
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
a2.set_yticks(ypos); a2.set_yticklabels([])
a2.set_xlim(0, 100); a2.set_xlabel("Share of apartments (%)")
a2.set_title("(b) Which room receives more?", fontsize=8)
a2.legend(loc="upper center", bbox_to_anchor=(0.45, -0.16), ncol=3, handlelength=1.2)
fig.tight_layout(w_pad=1.0)
_np_all = int(pm["n_pairs"].max())
_np_share = int(pm.loc["green_share", "n_pairs"]) if "green_share" in pm.index else _np_all
savefig(fig, "Fig3_living_vs_bedroom_paired",
        f"Figure 3. Within-apartment comparison of the living room and the bedroom/study (n = {_np_all:,} apartments; "
        f"{_np_share:,} for greenery share). (a) Matched-pairs rank-biserial correlation with 95% percentile bootstrap CI; "
        "positive values indicate higher values in the living room. (b) Share of apartments in which the living room "
        "or the bedroom/study scored higher.")

# =============================================================================
# 17. Figure 5: regression coefficients (RQ3)
# =============================================================================
step("17. Figure 5: regression coefficients (RQ3)")
if len(REG):
    terms = [t for t in REG["term"].unique() if t != "const"]
    nrow = math.ceil(len(FIT) / 3)
    fig, axes = plt.subplots(nrow, 3, figsize=(7.0, 0.32 * len(terms) * nrow + 1.2 * nrow), sharey=True)
    axes = np.atleast_1d(axes).ravel()
    yy = np.arange(len(terms))[::-1]
    for i, (ax, (_, f)) in enumerate(zip(axes, FIT.iterrows())):
        r = REG[(REG["outcome"] == f["outcome"])].set_index("term").reindex(terms)
        ax.axvline(0, color=AXIS, lw=0.8)
        sig = r["p"] < 0.05
        ax.errorbar(r["coef"], yy, xerr=[r["coef"] - r["ci_low"], r["ci_high"] - r["coef"]], fmt="none",
                    ecolor="#2a78d6", elinewidth=1.3)
        ax.scatter(r["coef"][sig], yy[sig.values], s=22, color="#2a78d6", edgecolor="white", linewidth=0.8, zorder=3)
        ax.scatter(r["coef"][~sig], yy[~sig.values], s=22, color="white", edgecolor="#2a78d6", linewidth=1, zorder=3)
        tr = "log(1 + y)" if f["transform"] == "log1p" else "untransformed"
        ax.set_title(f"({LETTERS[i]}) {f['label']}", fontsize=7.3, pad=11)
        ax.text(0, 1.005, f"{tr} · R² = {apa(f['r2'])}", transform=ax.transAxes, fontsize=6.3, color=INK2,
                ha="left", va="bottom")
        ax.xaxis.grid(True, color=GRID, lw=0.6); ax.set_axisbelow(True)
        ax.set_yticks(yy); ax.set_yticklabels([TERM_LABEL.get(t, t) for t in terms], fontsize=6.5)
    for ax in axes[len(FIT):]:
        ax.axis("off")
    fig.supxlabel("Coefficient with 95% CI (cluster-robust by apartment); filled = p < .05", fontsize=7.5, color=INK2)
    fig.tight_layout(w_pad=0.8, h_pad=1.2)
    _f = FIT.set_index("outcome")
    _main = _f.iloc[0]
    _gs = (f"; {int(_f.loc['green_share', 'n_rooms']):,} rooms in {int(_f.loc['green_share', 'n_apartments']):,} "
           "apartments for greenery share") if "green_share" in _f.index else ""
    savefig(fig, "Fig5_regression_coefficients",
            "Figure 5. Coefficients of the room-level regression models with 95% CIs based on standard errors clustered "
            f"by apartment (n = {int(_main['n_rooms']):,} rooms in {int(_main['n_apartments']):,} apartments{_gs}). "
            "Filled markers denote p < .05. View and daylight outcomes are modelled as log(1 + y); continuous "
            "predictors are standardised.")

# =============================================================================
# 18. Figure 6: quietness and greenery quadrants in bedrooms/studies (RQ4)
# =============================================================================
step("18. Figure 6: quietness and greenery quadrants in bedrooms/studies (RQ4)")
if BR_Q is not None and len(BR_Q):
    fig, ax = plt.subplots(figsize=(4.6, 4.0))
    ycap = BR_Q["green"].quantile(0.99)
    ax.scatter(BR_Q["noise_night"], BR_Q["green"].clip(upper=ycap), s=9, color="#2a78d6", alpha=0.45, linewidth=0)
    ax.axvline(NOISE_MED, color=MUTED, lw=0.9); ax.axhline(GREEN_MED, color=MUTED, lw=0.9)
    qs = QUAD.set_index("quadrant")["share"]
    pos = {"Quiet & green": (0.02, 0.97, "left", "top"), "Noisy & green": (0.98, 0.97, "right", "top"),
           "Quiet & grey": (0.02, 0.03, "left", "bottom"), "Noisy & grey": (0.98, 0.03, "right", "bottom")}
    for k, (xx, yy_, ha, va) in pos.items():
        if k in qs and not np.isnan(qs[k]):
            ax.text(xx, yy_, f"{k}\n{qs[k]*100:.0f}% of rooms", transform=ax.transAxes, ha=ha, va=va, fontsize=7,
                    color=INK, bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=GRID, lw=0.6))
    ax.set_xlabel("Night-time road traffic noise, dB(A)")
    ax.set_ylabel("Visible greenery, sr" + (" (capped at 99th percentile)" if BR_Q["green"].max() > ycap else ""))
    rho = SPEAR.set_index("y").loc["green"] if len(SPEAR) and "green" in SPEAR["y"].values else None
    sub = f"Spearman ρ = {apa(rho['rho'])} [{apa(rho['ci_low'])}, {apa(rho['ci_high'])}]" if rho is not None else ""
    ax.set_title(f"Bedrooms/studies (n = {len(BR_Q):,})  {sub}", fontsize=8)
    ygrid(ax)
    savefig(fig, "Fig6_bedroom_quiet_view_quadrants",
            f"Figure 6. Night-time road traffic noise and visible greenery in bedrooms/studies (n = {len(BR_Q):,}). "
            f"Lines mark the medians ({NOISE_MED:.1f} dB(A) and {GREEN_MED * 1e3:.2f} × 10^-3 sr) that define the four "
            "quadrants; greenery is capped at the 99th percentile for display.")

# =============================================================================
# 19. Figure S1: Spearman correlation matrix
# =============================================================================
step("19. Figure S1: Spearman correlation matrix")
cvars = [v for v, _, _ in MAIN_OUTCOMES] + [p[0] for p in PREDICTORS if p[0] != "private_outdoor"]
C = S[cvars].corr(method="spearman")
lab = {**OUT_LABEL, **{p[0]: p[1] for p in PREDICTORS}}
fig, ax = plt.subplots(figsize=(6.2, 5.4))
im = ax.imshow(C.values, cmap=DIV, vmin=-1, vmax=1)
ax.set_xticks(range(len(cvars))); ax.set_xticklabels([lab[v] for v in cvars], rotation=45, ha="right", fontsize=6.5)
ax.set_yticks(range(len(cvars))); ax.set_yticklabels([lab[v] for v in cvars], fontsize=6.5)
for i in range(len(cvars)):
    for j in range(len(cvars)):
        val = C.values[i, j]
        if not np.isnan(val):
            ax.text(j, i, f"{val:.2f}", ha="center", va="center", fontsize=5.6, color="white" if abs(val) > 0.6 else INK)
for s in ax.spines.values():
    s.set_visible(False)
cb = fig.colorbar(im, ax=ax, fraction=0.04, pad=0.02); cb.set_label("Spearman ρ"); cb.outline.set_visible(False)
ax.set_title("Spearman correlations among room-level variables", fontsize=8)
savefig(fig, "FigS1_spearman_correlations", "Figure S1. Spearman correlations among room-level outcome and layout variables.")
CORR = C.reset_index().rename(columns={"index": "variable"})

# =============================================================================
# 20. Floor plans: exemplar apartments (Figure 4) and plan atlas
# =============================================================================
step("20. Floor plans: exemplar apartments (Figure 4) and plan atlas")
# Plans are drawn from the WKT geometries in geometries.csv. Rooms are shaded by visible greenery;
# non-habitable areas are grey, walls dark and windows light blue.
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
log(f"Floor plans: {len(PLAN_KEYS)} apartments on {len(need_floors)} floors. Reading geometries.csv a second time...")

geo_cols2 = [c for c in ["apartment_id", "site_id", "floor_id", "area_id", "entity_type", "entity_subtype", "geometry"] if c in geo_header]
pg = []
if "geometry" in geo_header and need_floors:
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
            "Figure 4. Exemplar apartments at the 95th (a), 65th (b), 35th (c) and 5th (d) percentiles of the "
            "within-apartment difference in visible greenery between the living room and the bedroom/study. Each room "
            "is shaded and labelled by its median visible greenery (× 10^-3 sr); where an apartment has several "
            "bedrooms/studies, the difference refers to their median. Grey areas are non-habitable or not in the "
            "sample. LR = living room; BR = bedroom/study; K = kitchen. Arrows indicate north.")
    EXEMPLAR_TABLE = pd.DataFrame([{"panel": f"({LETTERS[i]})", "apt_key": k, "percentile_of_difference": q,
                                    "green_diff_living_minus_bedroom_sr": dv,
                                    **plan_meta.loc[k][["site_id", "building_id", "apartment_id", "floor_id"]].to_dict()}
                                   for i, (k, q, dv) in enumerate(EXEMPLARS)])
else:
    EXEMPLAR_TABLE = pd.DataFrame()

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
    return f"{v.median():.2f} [{v.quantile(.25):.2f}, {v.quantile(.75):.2f}]" if len(v) else "n/a"

lines = [f"RESULTS SUMMARY (generated {datetime.datetime.now():%Y-%m-%d %H:%M})",
         f"Sample: {COUNTS['sample_apartments']:,} apartments (one per building), {COUNTS['sample_rooms']:,} habitable rooms, "
         f"{COUNTS['sample_buildings']:,} buildings, {COUNTS['sample_sites']:,} sites; drawn from {COUNTS['eligible_apartments']:,} "
         f"eligible apartments in {COUNTS['eligible_buildings']:,} buildings.", "", "RQ1: Differences across room functions"]
def lc(s):
    return s[:1].lower() + s[1:] if s else s

for _, k in KW.iterrows():
    meds = "; ".join(f"{ROOM_LABELS[r].lower()} {med_iqr(S, k['outcome'], r)}" for r in ROOM_ORDER if (S['room'] == r).any())
    verb = "differed significantly" if k["p_holm"] < 0.05 else "did not differ significantly"
    lines.append(f"- {k['label']} {verb} across room functions (H({int(k['df'])}) = {k['H']:.1f}, {fmt_p(k['p_holm'])} "
                 f"Holm-adjusted, η²H = {apa(k['eta2_H'], 3)}, {k['magnitude']}). Median [Q1, Q3] ({OUT_UNIT[k['outcome']]}): {meds}.")
lines += ["", "RQ2: Living rooms versus bedrooms/studies within the same apartment"]
for _, p in PAIRED[PAIRED["set"] == "main"].iterrows():
    direction = "higher" if p["median_diff"] > 0 else "lower" if p["median_diff"] < 0 else "similar"
    verb = "were louder than" if p["outcome"].startswith("noise") else "scored higher than"
    lines.append(f"- {p['label']}: living rooms {verb} bedrooms/studies in {p['share_living_higher']*100:.1f}% of "
                 f"{int(p['n_pairs']):,} apartments (lower in {p['share_bedroom_higher']*100:.1f}%, equal in {p['share_equal']*100:.1f}%). "
                 f"Median paired difference = {p['median_diff']:.3f} {p['unit']} [95% CI {p['median_diff_ci_low']:.3f}, "
                 f"{p['median_diff_ci_high']:.3f}] ({direction}); Wilcoxon {fmt_p(p['p_holm'])} (Holm), "
                 f"rank-biserial r = {apa(p['r_rank_biserial'])} [{apa(p['r_ci_low'])}, {apa(p['r_ci_high'])}], {p['magnitude']}.")
lines += ["", "RQ3: Layout predictors (cluster-robust OLS; continuous predictors standardised)"]
for _, f in FIT.iterrows():
    r = REG[(REG["outcome"] == f["outcome"]) & (REG["term"] != "const") & (REG["p"] < 0.05)]
    effects = "; ".join(f"{t['term_label']} b = {t['coef']:.3f} [{t['ci_low']:.3f}, {t['ci_high']:.3f}]" for _, t in r.iterrows())
    lines.append(f"- {f['label']} ({f['transform']}): R² = {apa(f['r2'])}, n = {f['n_rooms']:,} rooms in {f['n_apartments']:,} "
                 f"apartments. Predictors with p < .05: {effects or 'none'}.")
lines += ["", "RQ4: Quietness and view in bedrooms/studies"]
for _, s_ in SPEAR.iterrows():
    lines.append(f"- Night-time traffic noise vs {lc(s_['y_label'])}: ρ = {apa(s_['rho'])} "
                 f"[{apa(s_['ci_low'])}, {apa(s_['ci_high'])}], {fmt_p(s_['p_holm'])} (Holm), n = {s_['n_rooms']:,} rooms.")
if len(QUAD):
    lines.append("- Quadrants (median splits at " f"{NOISE_MED:.1f} dB(A) and {GREEN_MED:.5f} sr): " +
                 "; ".join(f"{q_['quadrant']} {q_['share']*100:.1f}%" for _, q_ in QUAD.iterrows()) + ".")
lines += ["", "Robustness: see the 'Sensitivity' sheet for effect sizes in a second random sample "
          f"(seed {SEED_SENS}) and in one apartment from every eligible building."]
SUMMARY = "\n".join(lines)
log(SUMMARY)
with open(os.path.join(OUT_DIR, "results_summary.txt"), "w", encoding="utf-8") as f:
    f.write(SUMMARY)
with open(os.path.join(FIG_DIR, "figure_captions.txt"), "w", encoding="utf-8") as f:
    order = ["Fig1_workflow", "Fig2_room_function_distributions", "Fig3_living_vs_bedroom_paired",
             "Fig4_example_floor_plans", "Fig5_regression_coefficients", "Fig6_bedroom_quiet_view_quadrants",
             "FigS1_spearman_correlations"]
    f.write("\n\n".join(f"{k}\n{CAPTIONS[k]}" for k in order if k in CAPTIONS))

# =============================================================================
# 22. Excel workbook and CSV files
# =============================================================================
step("22. Excel workbook and CSV files")
README = pd.DataFrame([
    ("README", "Description of the sheets in this workbook."),
    ("Workflow_counts", "Counts at each step from the full dataset to the analysis sample (Figure 1)."),
    ("Sample_characteristics", "Characteristics of the analysis sample (Table 2, Panel A)."),
    ("Sample_room_types", "Number of rooms and median area, compactness, windows, window-to-perimeter ratio and "
                          "elevation by room function (Table 2, Panel B)."),
    ("Variables", "Variable dictionary: name, label, unit, role and source column."),
    ("Column_map", "Columns requested from and found in simulations.csv."),
    ("Room_type_mapping", "Mapping of raw room labels to room functions."),
    ("Missingness", "Missing values per variable in the analysis sample."),
    ("RQ1_Descriptives", "Descriptive statistics of the main outcomes by room function (Table 3)."),
    ("RQ1_KruskalWallis", "Kruskal-Wallis tests with eta-squared (H) and epsilon-squared; Holm-adjusted p values (Table 3)."),
    ("RQ1_Dunn", "Dunn pairwise comparisons, Holm-adjusted within each outcome."),
    ("RQ2_Paired", "Living room versus bedroom/study within apartments: Wilcoxon signed-rank test, matched-pairs "
                   "rank-biserial correlation, 95% bootstrap CIs and shares of apartments (Table 4)."),
    ("RQ3_Regression", "OLS coefficients with standard errors clustered by apartment (Table 5)."),
    ("RQ3_Model_fit", "Model fit: R-squared, number of rooms and apartments (Table 5)."),
    ("RQ3_VIF", "Variance inflation factors of the predictors."),
    ("RQ4_Spearman", "Spearman correlations of night-time noise with view and daylight in bedrooms/studies, with "
                     "95% cluster bootstrap CIs."),
    ("RQ4_Quadrants", "Quiet/noisy by green/grey quadrants of bedrooms/studies: shares and medians."),
    ("RQ4_Quadrant_tests", "Kruskal-Wallis tests of window ratio, elevation and area across quadrants."),
    ("Sensitivity", "Effect sizes in the main sample, a second random sample and all eligible buildings."),
    ("Supp_Descriptives", "Descriptive statistics of the supplementary outcomes by room function."),
    ("Supp_KruskalWallis", "Kruskal-Wallis tests of the supplementary outcomes."),
    ("Spearman_matrix", "Values shown in Figure S1."),
    ("Exemplar_apartments", "Identifiers of the exemplar apartments in Figure 4."),
    ("Plan_index", "List of the floor-plan images drawn."),
    ("Run_info", "Run information: date, package versions, settings and MD5 checksum."),
    ("NOTE", "Values are stored as numbers. View outcomes are in steradians (sr), daylight in kilolux (klx) and "
             "noise in dB(A). The same tables are saved as CSV files in tables/csv."),
], columns=["sheet", "description"])
RUN_INFO = pd.DataFrame([{"key": k, "value": str(v)} for k, v in {
    "run_date": f"{datetime.datetime.now():%Y-%m-%d %H:%M}", "data_doi": "10.5281/zenodo.7788422",
    "data_md5": ZIP_MD5, "md5_expected": DATA_MD5, "n_apartments_target": N_APARTMENTS, "seed_main": SEED_MAIN,
    "seed_sensitivity": SEED_SENS, "n_boot": N_BOOT, "fig_dpi": FIG_DPI, "room_type_overrides": ROOM_TYPE_OVERRIDES,
    **VERSIONS}.items()])

SHEETS = [("README", README), ("Workflow_counts", WORKFLOW), ("Sample_characteristics", T1), ("Sample_room_types", T1b),
          ("Variables", VAR_DICT), ("Column_map", COLMAP), ("Room_type_mapping", MAPPING), ("Missingness", MISSING),
          ("RQ1_Descriptives", DESC), ("RQ1_KruskalWallis", KW), ("RQ1_Dunn", DUNN), ("RQ2_Paired", PAIRED),
          ("RQ3_Regression", REG), ("RQ3_Model_fit", FIT), ("RQ3_VIF", VIF), ("RQ4_Spearman", SPEAR),
          ("RQ4_Quadrants", QUAD), ("RQ4_Quadrant_tests", QUAD_TESTS), ("Sensitivity", SENS_TABLE),
          ("Supp_Descriptives", DESC_SUPP), ("Supp_KruskalWallis", KW_SUPP), ("Spearman_matrix", CORR),
          ("Exemplar_apartments", EXEMPLAR_TABLE), ("Plan_index", PLAN_INDEX), ("Run_info", RUN_INFO)]

XLSX = os.path.join(TAB_DIR, "JAARD_results.xlsx")
with pd.ExcelWriter(XLSX, engine="openpyxl") as xw:
    for name, d in SHEETS:
        d = d.copy() if isinstance(d, pd.DataFrame) else pd.DataFrame()
        if d.empty:
            d = pd.DataFrame({"note": ["no data for this analysis"]})
        for c in d.columns:
            if isinstance(d[c].dtype, pd.api.extensions.ExtensionDtype) and not pd.api.types.is_numeric_dtype(d[c]):
                d[c] = d[c].astype(object)
            elif str(d[c].dtype) in ("Int64", "Float64", "Float32"):
                d[c] = d[c].astype(float)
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
                else:
                    cell.number_format = "#,##0.000"
                width = max(width, 10)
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
keep = (["apt_key", "site_id", "building_id", "floor_id", "apartment_id", "area_id", "entity_subtype", "room"]
        + [v for v, *_ in MAIN_OUTCOMES + SUPP_OUTCOMES] + [p[0] for p in PREDICTORS] + ["perimeter", "window_perimeter"])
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
        "                       Fig1 to Fig6 and FigS1 follow the figure numbers of the article.\n"
        "figures/floorplans/    Exemplar and atlas floor plans (300 dpi PNG) and Plan_atlas_sample.pdf\n"
        "tables/                JAARD_results.xlsx (all result tables; see its README sheet)\n"
        f"tables/csv/            The same tables as CSV files ({_sep}, UTF-8)\n"
        "data/                  Room-level analysis sample and sampled apartment identifiers\n"
        "results_summary.txt    Key results in plain text\n"
        "logs/run_log.txt       Run log\n\n"
        f"Run: {datetime.datetime.now():%Y-%m-%d %H:%M} · n = {N_APARTMENTS} · seed = {SEED_MAIN} · "
        f"seed2 = {SEED_SENS} · bootstrap = {N_BOOT}\n"
        "Data: Standfest, M., et al. (2022). Swiss Dwellings (Version 3.0.0) [Data set]. Zenodo. "
        "https://doi.org/10.5281/zenodo.7788422 (CC BY 4.0)\n")

n_files = sum(len(fs) for _, _, fs in os.walk(OUT_DIR))
log(f"Total time: {(time.time() - T0) / 60:.1f} min | {n_files} files")
ZIP_OUT = shutil.make_archive(OUT_DIR, "zip", OUT_DIR)
log("")
log("DONE.")
log(f"  Output folder : {OUT_DIR}")
log(f"  ZIP           : {ZIP_OUT} ({os.path.getsize(ZIP_OUT) / 1e6:.1f} MB)")
log(f"  Excel         : {XLSX}")
log(f"  Figures       : {FIG_DIR}")
if not ARGS.no_open and hasattr(os, "startfile"):
    try:
        os.startfile(OUT_DIR)
    except OSError:
        pass
