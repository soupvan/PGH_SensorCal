import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import Workbook, load_workbook
from openpyxl.chart import ScatterChart, Series, Reference
from openpyxl.chart.marker import Marker
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.trendline import Trendline
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# =============================================================================
# edit these
# =============================================================================

# 1. Choose your parameter target dynamically
print("What are you calibrating? Options: RH, CH4, CO2")
TARGET = input("Enter target: ").strip().upper()

# 2. Input file paths via terminal (You can drag & drop files directly here)
print("\n--- Provide File Paths ---")
sensor_input = input("Drag & drop or paste SENSOR file path: ").strip().strip('"\'')
licor_input  = input("Drag & drop or paste LI-COR file path: ").strip().strip('"\'')

# 3. Choose your chart label
label_input  = input("Enter an Excel label for this run (e.g., 'Sept 17 Run'): ").strip()
if not label_input:
    label_input = "Calibration Run"

# 4. Choose your timeline alignment method
print("\nChoose alignment mode:")
print("  end    (Recommended if sensor and LI-COR were stopped at the same time)")
print("  signal (Auto-detect tracing match)")
print("  start  (Line up the very first rows)")
align_choice = input("Select alignment [1-3, default is end]: ").strip()

align_mode_map = {"1": "end", "2": "signal", "3": "start"}
chosen_align = align_mode_map.get(align_choice, "end")

# Dynamically builds the single-run configuration for the rest of your script
RUNS = [
    {
        "sensor": sensor_input,
        "licor": licor_input,
        "label": label_input,
        "align": chosen_align
    }
]

# name of the sensor, like "Sensor E"
SENSOR_NAME = "sensor E"
SHEET_NAME = SENSOR_NAME

# Creates a folder named after your label inside the current workspace directory
# Clean up any bad file path characters inline (spaces turn to underscores)
clean_folder_name = re.sub(r"[^A-Za-z0-9_.-]+", "_", str(label_input))
OUTPUT_DIR = Path(clean_folder_name)

OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# Sets the destination path for the Excel file inside the new folder
OUTPUT_FILE = str(OUTPUT_DIR / f"calibration_{TARGET}_simple.xlsx")

# start of every chart title in Excel, None = "Calibration Curve" (the run label gets added after it)
CHART_TITLE = None

# True = draw the fit line + equation on each Excel chart (polynomial of FIT_ORDER).
# False = markers only, like the reference workbook
ADD_TRENDLINE = False

# clock matching. "signal" slides the traces to find the best fit, "start" lines up the first rows,
# "end" lines up the last rows (use it when the sensor and LI-COR were stopped together)
ALIGN_MODE = chosen_align

# "signal" mode: the match score has to reach this or the run is skipped (set offset_s or "align" instead)
ALIGN_MIN_PEAK = 0.5
# if the 2nd best match is closer than this to the best, print an ambiguity warning
ALIGN_MIN_GAP = 0.1
# how much of the match score is the level (the rest is how fast it rises/falls)
LEVEL_WEIGHT = 0.8
# median filter (seconds) applied before matching so single glitch readings can't win
MATCH_MEDIAN_S = 31

# force a shift in seconds 
MANUAL_OFFSET_S = None

# only look for plateaus inside windo like ("2026-10-01 12:00:00", "2026-10-01 14:00:00")
TIME_WINDOW = None

# how long the LI-COR has to hold steady to count as a plateau
FLAT_WINDOW_S = 30

# how much it can wander in that time and still be flat:
#   allowed = max(FLAT_TOL_ABS, FLAT_TOL_FRAC * value)
# None = use the preset for your TARGET
FLAT_TOL_ABS = None
FLAT_TOL_FRAC = None

# seconds to skip at the start of each plateau while the step settles
SETTLE_S = 30

# only use the last this-many seconds of each plateau
AVERAGE_S = 60

# raw rows written to Excel per plateau (evenly spaced through the plateau, sensor and
# LI-COR picked at the same moment)
SAMPLES_PER_PLATEAU = 3

# plateaus shorter than this (after settling) get dropped
MIN_PLATEAU_S = 30

# single spikes inside a plateau get ignored before averaging. this is how many
# MADs away from the median counts as a spike
SPIKE_MADS = 4

# the K33 reads 0.00 while it warms up. after it starts reading, this many extra
# seconds get thrown out too
WARMUP_EXTRA_S = 60

# LI-COR DIAG codes to throw out, like [36]. empty list = keep everything
DROP_DIAG_CODES = [36]

# column to split each run into bins by. "" = no binning: every run (label) is its own
# block in Excel. "auto" = use the preset
BIN_COL = ""

# 2 = quadratic, 1 = straight line
FIT_ORDER = 2

# column names, None = use the preset (like SENSOR_COL = "CH4smV")
SENSOR_COL = None
LICOR_COL = None


# =============================================================================
# presets 
# =============================================================================
# field_axis is which axis the field range (below) is measured on
# dead_std: a sensor channel that moves less than this (std, sensor units) over the file counts as dead
# licor_max: LI-COR readings above this (in ppm) are glitches and get thrown out
PRESETS = {
    "RH": dict(sensor_col="K33_RH", licor_col="H2O", units="%RH", licor_units="ppm H2O",
               rail_min=0.0, rail_max=98.0, bin_col="", bin_edges=[],
               flat_tol_abs=30.0, flat_tol_frac=0.01, sensor_drift_tol=2.0,
               field_axis="sensor", dead_std=0.5, licor_max=80000.0),
    "CH4": dict(sensor_col="CH4smV", licor_col="CH4", units="mV", licor_units="ppm CH4",
                rail_min=None, rail_max=5000.0, bin_col="K33_CO2",
                bin_edges=[750, 1500, 2500, 3500],
                flat_tol_abs=0.02, flat_tol_frac=0.01, sensor_drift_tol=15.0,
                field_axis="licor", dead_std=5.0, licor_max=1000.0),
    "CO2": dict(sensor_col="K33_CO2", licor_col="CO2", units="ppm", licor_units="ppm CO2",
                rail_min=None, rail_max=None, bin_col="", bin_edges=[],
                flat_tol_abs=3.0, flat_tol_frac=0.01, sensor_drift_tol=30.0,
                field_axis="sensor", dead_std=5.0, licor_max=20000.0),
}

# range the calibration should cover for the field. keys are SENSOR_NAME,
# "default" covers any sensor not listed
FIELD_RANGES = {
    "RH":  {"Sensor E": (33.62, 78.15), "Sensor G": (36.55, 67.95), "default": (33.62, 78.15)},
    "CH4": {"default": (2.0, 400.0)},
    "CO2": {},
}

if TARGET not in PRESETS:
    sys.exit(f"TARGET {TARGET!r} isn't set up. use one of {list(PRESETS)} or add it to PRESETS.")
if FIT_ORDER not in (1, 2):
    sys.exit("FIT_ORDER must be 1 (line) or 2 (quadratic).")
if len(SHEET_NAME) > 22:
    sys.exit("SHEET_NAME is too long for an Excel tab, keep it under 22 characters.")

_P = PRESETS[TARGET]
SENSOR_COL = SENSOR_COL or _P["sensor_col"]
LICOR_COL = LICOR_COL or _P["licor_col"]
UNITS = _P["units"]
LICOR_UNITS = _P["licor_units"]
RAIL_MIN, RAIL_MAX = _P["rail_min"], _P["rail_max"]
BIN_COL = _P["bin_col"] if BIN_COL == "auto" else BIN_COL
BIN_EDGES = _P["bin_edges"]
if BIN_COL and not BIN_EDGES:
    sys.exit(f"BIN_COL is {BIN_COL!r} but {TARGET!r} has no bin_edges in PRESETS. "
             f"add some like [750, 1500, 2500, 3500] or set BIN_COL = ''.")
FLAT_TOL_ABS = _P["flat_tol_abs"] if FLAT_TOL_ABS is None else FLAT_TOL_ABS
FLAT_TOL_FRAC = _P["flat_tol_frac"] if FLAT_TOL_FRAC is None else FLAT_TOL_FRAC
SENSOR_DRIFT_TOL = _P["sensor_drift_tol"]
DEAD_STD = _P["dead_std"]
LICOR_MAX = _P["licor_max"]
FIELD_AXIS = _P["field_axis"]
LICOR_LABEL = "LI-COR"

TIME_FMT = "%Y-%m-%d %H:%M:%S"


# =============================================================================
# helper functions
# =============================================================================

def safe_name(text):
    return re.sub(r"[^A-Za-z0-9_.-]+", "_", str(text))


def ask_yes(prompt):
    # y/N question, counts as no if nobody's there to answer
    try:
        return input(prompt).strip().lower() == "y"
    except EOFError:
        return False


def bin_label(value):
    # number -> '<750', '750-1500', '>=3500', 'unknown', or 'all' if not binning
    if not BIN_COL:
        return "all"
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return "unknown"
    e = BIN_EDGES
    if value < e[0]:
        return f"<{e[0]:g}"
    for i in range(len(e) - 1):
        if value < e[i + 1]:
            return f"{e[i]:g}-{e[i + 1]:g}"
    return f">={e[-1]:g}"


def bin_sort_key(label):
    try:
        if label == "all":
            return (0, 0.0)
        if label == "unknown":
            return (3, 0.0)
        if label.startswith("<"):
            return (0, float(label[1:]))
        if label.startswith(">="):
            return (2, float(label[2:]))
        return (1, float(label.split("-")[0]))
    except ValueError:
        return (4, 0.0)


def on_rail(v, tol_frac=0.001):
    # True if the reading is sitting on the sensor's min or max
    if v is None or np.isnan(v):
        return False
    scale = max(abs(RAIL_MIN or 0.0), abs(RAIL_MAX or 0.0), 1.0)
    tol = scale * tol_frac
    return (RAIL_MIN is not None and v <= RAIL_MIN + tol) or (RAIL_MAX is not None and v >= RAIL_MAX - tol)


def field_range():
    d = FIELD_RANGES.get(TARGET, {})
    return d.get(SENSOR_NAME, d.get("default"))


def eq_text(a2, a1, a0):
    def sign(v):
        return "-" if v < 0 else "+"
    if FIT_ORDER == 1:
        return f"{LICOR_LABEL} = {a1:.6g} * sensor {sign(a0)} {abs(a0):.6g}"
    return (f"{LICOR_LABEL} = {a2:.6g} * sensor^2 {sign(a1)} {abs(a1):.6g} * sensor "
            f"{sign(a0)} {abs(a0):.6g}")


def spike_keep(v, floor):
    # True for readings to keep, False for single spikes (way off the median).
    # floor = smallest distance that can count as a spike, so normal drift survives
    v = np.asarray(v, float)
    if len(v) < 5:
        return np.ones(len(v), bool)
    med = np.median(v)
    mad = 1.4826 * np.median(np.abs(v - med))
    limit = max(SPIKE_MADS * mad, floor)
    return np.abs(v - med) <= limit


def clip_spikes(v, floor):
    v = np.asarray(v, float)
    return v[spike_keep(v, floor)]


# =============================================================================
# loading the files
# =============================================================================

def blank_warmup(df):
    # the K33 reads 0.00 while it warms up (RH stays 0 for around 2 min), and the
    # CO2 channel can sit at 10000. blank all of that plus a bit of extra time
    k33 = [c for c in df.columns if c.startswith("K33_")]
    if not k33:
        return df
    for c in k33:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    gas = [c for c in k33 if "temp" not in c.lower()]   # temp can really be 0
    if not gas:
        return df

    warm = (df[gas] == 0).any(axis=1)
    if "K33_CO2" in df.columns:
        warm = warm | (df["K33_CO2"] == 10000)
    good = np.flatnonzero(~warm.to_numpy())
    if len(good) == 0:
        df[k33] = np.nan
        print("warm-up: the K33 never left 0, so no usable sensor data in this file")
        return df

    first = int(good[0])
    if first > 0:
        cutoff = df["datetime"].iloc[first] + pd.Timedelta(seconds=WARMUP_EXTRA_S)
        mask = df["datetime"] < cutoff
        df.loc[mask, k33] = np.nan
        print(f"warm-up: blanked the first {int(mask.sum())} rows ({first} still at 0, plus {WARMUP_EXTRA_S}s extra)")

    # stray zeros later in the file
    n0 = 0
    for c in gas:
        z = df[c] == 0
        n0 += int(z.sum())
        df.loc[z, c] = np.nan
    if n0:
        print(f"warm-up: blanked {n0} stray 0 reading(s) later in the file")
    return df


def load_sensor(path):
    ext = Path(path).suffix.lower()
    if ext in (".xlsx", ".xls"):
        try:
            df = pd.read_excel(path, sheet_name=0)
        except ImportError as e:
            sys.exit(f"can't open {path}: {e} (old .xls files need: pip install xlrd)")
    else:
        df = pd.read_csv(path, skipinitialspace=True)
    df.columns = [str(c).strip() for c in df.columns]
    if "datetime" not in df.columns:
        raise ValueError(f"no 'datetime' column in {path}. columns: {list(df.columns)}")
    # some dates come in as strings with a leading space
    dt = df["datetime"].apply(lambda v: v.strip() if isinstance(v, str) else v)
    df["datetime"] = pd.to_datetime(dt, errors="coerce")
    df = df.dropna(subset=["datetime"]).sort_values("datetime").reset_index(drop=True)
    return blank_warmup(df)


def _date_str(v):
    return v.strftime("%Y-%m-%d") if hasattr(v, "strftime") else str(v).strip()


def _time_str(v):
    return v.strftime("%H:%M:%S") if hasattr(v, "strftime") else str(v).strip()


def load_licor(path):
    ext = Path(path).suffix.lower()
    if ext in (".xlsx", ".xls"):
        try:
            raw = pd.read_excel(path, sheet_name=0, header=None)
        except ImportError as e:
            sys.exit(f"can't open {path}: {e} (old .xls files need: pip install xlrd)")
        first = raw.iloc[:, 0].astype(str)
        hits = first[first == "DATAH"].index
        if len(hits) == 0:
            raise ValueError(f"no DATAH header row in {path}. is this a LI-7810 export?")
        h = hits[0]
        header = [str(c).strip() for c in raw.iloc[h]]
        unit_row = [str(c).strip() for c in raw.iloc[h + 1]] if h + 1 < len(raw) else []
        df = raw.iloc[h + 1:].copy()
        df.columns = header
    else:
        with open(path, "r", errors="replace") as fh:
            lines = fh.read().splitlines()
        try:
            h = next(i for i, l in enumerate(lines) if l.startswith("DATAH"))
        except StopIteration:
            raise ValueError(f"no DATAH header row in {path}. is this a LI-7810 export?")
        # can be tab or comma separated even if it's named .csv
        sep = "\t" if "\t" in lines[h] else ","
        header = [c.strip() for c in lines[h].split(sep)]
        unit_row = [c.strip() for c in lines[h + 1].split(sep)] if h + 1 < len(lines) else []
        df = pd.read_csv(path, sep=sep, skiprows=h, header=0, engine="python",
                         on_bad_lines="skip", encoding_errors="replace")

    df.columns = [str(c).strip() for c in df.columns]
    df = df[df.iloc[:, 0].astype(str) == "DATA"].copy()
    if df.empty:
        raise ValueError(f"no DATA rows in {path}.")
    for needed in ("DATE", "TIME"):
        if needed not in df.columns:
            raise ValueError(f"no '{needed}' column in {path}. columns: {list(df.columns)}")

    # CH4 comes in ppb, H2O and CO2 in ppm. check each column's unit
    units = {k: v for k, v in zip(header, unit_row)}
    gas = [c for c in ("H2O", "CO2", "CH4") if c in df.columns]
    for c in gas:
        df[c] = pd.to_numeric(df[c], errors="coerce")
        u = units.get(c, "").lower()
        if u in ("ppb", "nmol/mol", "nmol mol-1", "nmol_mol"):
            print(f"LI-COR {c} is in ppb, dividing by 1000 for ppm")
            df[c] = df[c] / 1000.0
        elif u and u not in ("ppm", "umol/mol", "umol mol-1", "umol_mol"):
            print(f"LI-COR {c} units are {u!r}, not ppm or ppb. left alone, check it")

    # gas can't be negative, so a negative in the column we calibrate against is a glitch row.
    # the other gases are left alone (a negative CO2 doesn't make the CH4 reading bad)
    for c in gas:
        if c != LICOR_COL and (df[c] < 0).any():
            print(f"note: {int((df[c] < 0).sum())} negative {c} reading(s) kept ({c} isn't the calibration column)")
    if LICOR_COL in df.columns:
        bad = (df[LICOR_COL] < 0) | (df[LICOR_COL] > LICOR_MAX)
        if bad.any():
            print(f"dropped {int(bad.sum())} LI-COR row(s) with {LICOR_COL} below 0 or above {LICOR_MAX:g} (glitches)")
            df = df[~bad]

    if "DIAG" in df.columns:
        df["DIAG"] = pd.to_numeric(df["DIAG"], errors="coerce")
        print(f"LI-COR DIAG codes: {df['DIAG'].value_counts().to_dict()}")
        if DROP_DIAG_CODES:
            n0 = len(df)
            df = df[~df["DIAG"].isin(DROP_DIAG_CODES)]
            print(f"dropped {n0 - len(df)} row(s) with DIAG in {DROP_DIAG_CODES}")

    df["datetime"] = pd.to_datetime(df["DATE"].map(_date_str) + " " + df["TIME"].map(_time_str), errors="coerce")
    return df.dropna(subset=["datetime"]).sort_values("datetime").reset_index(drop=True)


# =============================================================================
# lining up time
# =============================================================================

def resample_1s(series):
    # 1 second grid, small gaps filled (sensor logs every 2 s, LI-COR every 1 s)
    s = series.dropna()
    s = s[~s.index.duplicated(keep="first")]
    return s.resample("1s").mean().interpolate(limit_area="inside").ffill().bfill()


def ncc_slide(x, t):
    # slides short signal t along long signal x, gives normalized correlation at each spot
    N, L = len(x), len(t)
    x = x - x.mean()
    t = t - t.mean()
    M = 1 << int(np.ceil(np.log2(N + L)))
    num = np.fft.irfft(np.fft.rfft(x, M) * np.conj(np.fft.rfft(t, M)), M)[: N - L + 1]
    c1 = np.concatenate([[0.0], np.cumsum(x)])
    c2 = np.concatenate([[0.0], np.cumsum(x * x)])
    win_sum = c1[L:] - c1[:-L]
    win_sq = c2[L:] - c2[:-L]
    var = win_sq - win_sum ** 2 / L
    # flat windows can't be matched, skip them instead of dividing by ~0
    floor = 1e-6 * L * np.var(x) + 1e-12
    ok = var > floor
    ncc = np.full(N - L + 1, -np.inf)
    ncc[ok] = num[ok] / (np.sqrt(var[ok]) * np.sqrt(np.sum(t * t)))
    return ncc


def _shape_features(x):
    # match on shape: the smoothed level and how fast it's rising/falling.
    # using slope too means a saturated sensor can't win just by having a similar level
    x = pd.Series(x).rolling(MATCH_MEDIAN_S, center=True, min_periods=1).median()   # kills glitches
    sm = x.rolling(15, center=True, min_periods=1).mean().to_numpy()
    slope = np.gradient(pd.Series(sm).rolling(5, center=True, min_periods=1).mean().to_numpy())
    return sm, slope


def _shape_score(long_x, short_x):
    ll, ls = _shape_features(long_x)
    sl, ss = _shape_features(short_x)
    a = ncc_slide(ll, sl)
    b = ncc_slide(ls, ss)
    score = np.where(np.isfinite(a) & np.isfinite(b), LEVEL_WEIGHT * a + (1 - LEVEL_WEIGHT) * b, -np.inf)
    return score, a, b


def estimate_offset_by_signal(sdf, ldf):
    # seconds to ADD to the sensor clock so it matches the LI-COR clock.
    # the shorter trace gets slid along the longer one, best match wins
    s = resample_1s(sdf.set_index("datetime")[SENSOR_COL])
    l = resample_1s(ldf.set_index("datetime")[LICOR_COL])
    xs, xl = s.to_numpy(float), l.to_numpy(float)
    if np.std(xs) < 1e-9 or np.std(xl) < 1e-9:
        raise ValueError("one of the traces is flat, nothing to match. "
                         "set MANUAL_OFFSET_S or 'offset_s' in RUNS")
    if len(xl) <= len(xs):
        score, lev, slp = _shape_score(xs, xl)
        k = int(np.argmax(score))
        offset = (l.index[0] - (s.index[0] + pd.Timedelta(seconds=k))).total_seconds()
        where = f"LI-COR starts {k} s into the sensor trace"
    else:
        score, lev, slp = _shape_score(xl, xs)
        k = int(np.argmax(score))
        offset = ((l.index[0] + pd.Timedelta(seconds=k)) - s.index[0]).total_seconds()
        where = f"sensor starts {k} s into the LI-COR trace"
    if not np.isfinite(score[k]):
        raise ValueError("not enough movement in the traces to match. "
                         "set MANUAL_OFFSET_S or 'offset_s' in RUNS")
    peak = float(score[k])
    # best match somewhere else. if it's close to the peak the answer isn't clear
    masked = score.copy()
    half = max(5, min(120, len(score) // 4))
    masked[max(0, k - half): k + half + 1] = -np.inf
    runner_up = float(np.max(masked)) if np.isfinite(masked).any() else float("nan")
    return offset, peak, runner_up, where


def alignment_r(sdf, ldf, offset_s):
    # pearson r between the shifted sensor and the LI-COR (nan if barely any overlap)
    st = (sdf["datetime"] + pd.Timedelta(seconds=offset_s)).to_numpy("datetime64[ns]").astype("int64") / 1e9
    sv = sdf[SENSOR_COL].to_numpy(float)
    good = np.isfinite(sv)
    st, sv = st[good], sv[good]
    if len(st) < 2:
        return float("nan")
    lt = ldf["datetime"].to_numpy("datetime64[ns]").astype("int64") / 1e9
    lv = ldf[LICOR_COL].to_numpy(float)
    m = np.isfinite(lv) & (lt >= st.min()) & (lt <= st.max())
    if m.sum() < 10:
        return float("nan")
    sv_i = np.interp(lt[m], st, sv)
    if np.std(sv_i) < 1e-12 or np.std(lv[m]) < 1e-12:
        return float("nan")
    return float(np.corrcoef(sv_i, lv[m])[0, 1])


def align_clocks(sdf, ldf, manual_offset, mode=None):
    start_off = (ldf["datetime"].iloc[0] - sdf["datetime"].iloc[0]).total_seconds()
    end_off = (ldf["datetime"].iloc[-1] - sdf["datetime"].iloc[-1]).total_seconds()
    mode = "manual" if manual_offset is not None else (mode or ALIGN_MODE)
    if mode == "manual":
        offset = float(manual_offset)
        print(f"using a manual shift of {offset:+.0f} s")
    elif mode == "start":
        offset = start_off
        print(f"matching first rows, shift {offset:+.0f} s")
    elif mode == "end":
        offset = end_off
        print(f"matching last rows, shift {offset:+.0f} s")
    else:
        try:
            offset, peak, runner_up, where = estimate_offset_by_signal(sdf, ldf)
        except ValueError as e:
            sys.exit(f"couldn't auto-align: {e}")
        print(f"aligned: {where}, shift {offset:+.0f} s")
        print(f"match score {peak:.3f}, next best {runner_up:.3f}")
        if peak < ALIGN_MIN_PEAK:
            sys.exit(f"auto-align match is too weak (score {peak:.3f}, needs {ALIGN_MIN_PEAK}). set 'offset_s' "
                     f"in RUNS, or \"align\": \"end\" / \"start\" if both were started/stopped together "
                     f"(end-matching would shift {end_off:+.0f} s, start-matching {start_off:+.0f} s)")
        if not (peak - runner_up >= ALIGN_MIN_GAP):
            print("heads up: the best and 2nd best match are close, so the shift may be off by a few minutes.")
            print("check the top plot, or set the shift by hand")
    r_chosen = alignment_r(sdf, ldf, offset)
    r_start = alignment_r(sdf, ldf, start_off)
    r_end = alignment_r(sdf, ldf, end_off)
    print(f"r after shift {r_chosen:.3f} (start-matching would give {r_start:.3f}, end-matching {r_end:.3f})")
    return offset


# =============================================================================
# plateaus
# =============================================================================

def find_plateaus(ldf, time_window):
    # finds flat stretches in the LI-COR trace (it's smoother than the sensor).
    # gives back a list of (avg_start, avg_end)
    l = resample_1s(ldf.set_index("datetime")[LICOR_COL])
    if time_window:
        l = l.loc[time_window[0]:time_window[1]]
    roll = l.rolling(FLAT_WINDOW_S, center=True)
    rng = roll.max() - roll.min()
    tol = np.maximum(FLAT_TOL_ABS, FLAT_TOL_FRAC * roll.median().abs())
    flat = (rng <= tol).to_numpy()   # edges are NaN, which counts as not flat

    plateaus, i, n = [], 0, len(flat)
    while i < n:
        if not flat[i]:
            i += 1
            continue
        j = i
        while j + 1 < n and flat[j + 1]:
            j += 1
        t1 = l.index[j]
        t0 = l.index[i] + pd.Timedelta(seconds=SETTLE_S)        # skip the settling
        t0 = max(t0, t1 - pd.Timedelta(seconds=AVERAGE_S))      # keep only the last AVERAGE_S
        if (t1 - t0).total_seconds() >= MIN_PLATEAU_S:
            plateaus.append((t0, t1))
        i = j + 1
    return plateaus


def build_points(sdf, ldf, plateaus, label):
    # one averaged (sensor, LI-COR) point per plateau
    rows = []
    for t0, t1 in plateaus:
        when = f"plateau at {t0:%H:%M:%S}"
        sm = (sdf["datetime"] >= t0) & (sdf["datetime"] <= t1)
        lm = (ldf["datetime"] >= t0) & (ldf["datetime"] <= t1)
        s_win = sdf.loc[sm].dropna(subset=[SENSOR_COL])
        l_win = ldf.loc[lm].dropna(subset=[LICOR_COL])
        s_raw = s_win[SENSOR_COL].to_numpy(float)
        l_raw = l_win[LICOR_COL].to_numpy(float)
        if len(s_raw) < 3 or len(l_raw) < 3:
            print(f"skipped {when}: not enough rows (sensor {len(s_raw)}, LI-COR {len(l_raw)}). "
                  f"sensor warm-up or the file doesn't reach here")
            continue

        # sensor stuck on its rail isn't a real reading
        if (RAIL_MIN is not None or RAIL_MAX is not None) and np.mean([on_rail(v) for v in s_raw]) >= 0.5:
            print(f"skipped {when}: sensor is stuck on its rail (min {RAIL_MIN}, max {RAIL_MAX})")
            continue

        l_floor = max(FLAT_TOL_ABS, FLAT_TOL_FRAC * abs(float(np.median(l_raw))))
        s_ok = spike_keep(s_raw, SENSOR_DRIFT_TOL)
        l_ok = spike_keep(l_raw, l_floor)
        s, l = s_raw[s_ok], l_raw[l_ok]
        if len(s) < 3 or len(l) < 3:
            print(f"skipped {when}: too noisy after removing spikes")
            continue

        bin_val = None
        if BIN_COL and BIN_COL in sdf.columns:
            bin_val = float(pd.to_numeric(sdf.loc[sm, BIN_COL], errors="coerce").mean())
            if bin_val < 10 or bin_val > 9990:
                print(f"{when}: {BIN_COL} is {bin_val:.0f}, that's K33 warm-up so the bin is probably wrong")

        # raw rows for Excel: SAMPLES_PER_PLATEAU moments spread through the window, nearest
        # good (non-spike) reading from each instrument at each moment
        s_ns = s_win["datetime"].to_numpy("datetime64[ns]").astype("int64")[s_ok]
        l_ns = l_win["datetime"].to_numpy("datetime64[ns]").astype("int64")[l_ok]
        a_ns, b_ns = pd.Timestamp(t0).as_unit("ns").value, pd.Timestamp(t1).as_unit("ns").value
        samples = []
        for k in range(SAMPLES_PER_PLATEAU):
            T = a_ns + (b_ns - a_ns) * (2 * k + 1) / (2 * SAMPLES_PER_PLATEAU)
            samples.append((float(s[np.argmin(np.abs(s_ns - T))]), float(l[np.argmin(np.abs(l_ns - T))])))

        # drift = last third of the window minus first third
        third = max(1, len(s) // 3)
        drift = float(s[-third:].mean() - s[:third].mean())
        rows.append(dict(run=label, plateau=len(rows) + 1, sensor=float(s.mean()), licor=float(l.mean()),
                         bin=bin_label(bin_val), sensor_sd=float(s.std(ddof=1)), drift=drift, n_rows=len(s),
                         start=t0.strftime(TIME_FMT), end=t1.strftime(TIME_FMT),
                         samples=samples))
    return pd.DataFrame(rows)


def parse_numbers(text, valid):
    # '1 3', '1,3' or '2-5' -> set of ints. raises ValueError if anything isn't a valid plateau number
    out = set()
    for part in re.split(r"[,\s]+", text.strip()):
        if not part:
            continue
        if re.fullmatch(r"\d+-\d+", part):
            lo, hi = (int(x) for x in part.split("-"))
            out.update(range(min(lo, hi), max(lo, hi) + 1))
        elif part.isdigit():
            out.add(int(part))
        else:
            raise ValueError(part)
    bad = sorted(out - set(valid))
    if bad:
        raise ValueError(f"no plateau {bad}")
    return out


def pick_plateaus(pts, run):
    # returns the set of plateau numbers to drop. uses "drop"/"keep" from RUNS if given,
    # otherwise asks in the terminal
    valid = [int(p) for p in pts["plateau"]]
    try:
        if run.get("drop") is not None:
            drop = parse_numbers(" ".join(str(x) for x in run["drop"]), valid)
            print(f"dropping plateau(s) {sorted(drop)} (from RUNS)")
            return drop
        if run.get("keep") is not None:
            keep = parse_numbers(" ".join(str(x) for x in run["keep"]), valid)
            drop = set(valid) - keep
            print(f"keeping plateau(s) {sorted(keep)} (from RUNS)")
            return drop
    except ValueError as e:
        sys.exit(f"bad 'drop'/'keep' in RUNS: {e}. plateau numbers here are {valid}")

    print("look at the check plot, then pick which plateaus to drop.")
    print("  enter the numbers to drop, like: 1 3   (or a range like 2-4)")
    print("  or 'keep 2-7' to keep only those. just press enter to keep them all")
    while True:
        try:
            text = input("drop> ")
        except EOFError:
            print("no way to ask here, keeping everything")
            return set()
        text = text.strip().lower()
        try:
            if text.startswith("keep"):
                nums = parse_numbers(text[4:], valid)
                if not nums:
                    print("keep needs plateau numbers, like: keep 2-7")
                    continue
                return set(valid) - nums
            if text.startswith("drop"):
                text = text[4:]
            return parse_numbers(text, valid)
        except ValueError as e:
            print(f"couldn't read that ({e}). plateau numbers are {valid}")


# =============================================================================
# fitting
# =============================================================================

def fit_curve(x, y):
    c = np.polyfit(x, y, FIT_ORDER)
    a2, a1, a0 = ([0.0] * (3 - len(c)) + list(c))   # a line just gets a2 = 0
    pred = np.polyval(c, x)
    ss_res = np.sum((y - pred) ** 2)
    ss_tot = np.sum((y - y.mean()) ** 2)
    r2 = 1 - ss_res / ss_tot if ss_tot > 0 else float("nan")
    rmse = float(np.sqrt(ss_res / len(y)))
    return a2, a1, a0, r2, rmse


def field_range_check(pooled):
    fr = field_range()
    if not fr:
        return
    lo, hi = fr
    col = "licor" if FIELD_AXIS == "licor" else "sensor"
    units = LICOR_UNITS if FIELD_AXIS == "licor" else UNITS
    omin, omax = pooled[col].min(), pooled[col].max()
    cover = max(0.0, min(omax, hi) - max(omin, lo)) / (hi - lo) if hi > lo else 1.0
    print(f"field range: calibrated {omin:.2f} to {omax:.2f} {units}, need {lo:.2f} to {hi:.2f}, "
          f"{cover * 100:.0f}% covered")
    if omin > lo:
        print(f"  missing the low end: {lo:.2f} to {min(omin, hi):.2f} {units}")
    if omax < hi:
        print(f"  missing the high end: {max(omax, lo):.2f} to {hi:.2f} {units}")
    if cover < 0.6:
        print(f"  heads up: don't trust the curve outside {omin:.2f} to {omax:.2f} {units}. add runs at other levels")


# =============================================================================
# plots
# =============================================================================

def save_check_picture(sdf, ldf, pts, drop, offset, label, final):
    # every detected plateau is numbered. green = kept, red = dropped
    fig, ax = plt.subplots(2, 1, figsize=(12, 9))
    ax[0].plot(ldf["datetime"], ldf[LICOR_COL], color="tab:blue", lw=1, label=f"LI-COR {LICOR_COL} (left)")
    ax[0].set_ylabel(f"LI-COR {LICOR_COL} ({LICOR_UNITS})")
    ax2 = ax[0].twinx()
    m = (sdf["datetime"] >= ldf["datetime"].min() - pd.Timedelta(minutes=2)) & \
        (sdf["datetime"] <= ldf["datetime"].max() + pd.Timedelta(minutes=2))
    ax2.plot(sdf.loc[m, "datetime"], sdf.loc[m, SENSOR_COL], color="tab:orange", lw=1,
             label=f"sensor {SENSOR_COL} shifted {offset:+.0f} s (right)")
    ax2.set_ylabel(f"sensor {SENSOR_COL} ({UNITS})")
    for r in pts.itertuples():
        t0, t1 = pd.Timestamp(r.start), pd.Timestamp(r.end)
        dropped = int(r.plateau) in drop
        ax[0].axvspan(t0, t1, color="red" if dropped else "green", alpha=0.3)
        ax[0].annotate(str(int(r.plateau)), xy=(t0 + (t1 - t0) / 2, 1.0), xycoords=("data", "axes fraction"),
                       ha="center", va="bottom", fontsize=9, color="red" if dropped else "black")
    h1, l1 = ax[0].get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax[0].legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8)
    ax[0].set_title(f"{label}: plateaus " + ("(green kept, red dropped)" if final else "(pick which to drop in the terminal)"))
    fig.autofmt_xdate()

    kept = pts[~pts["plateau"].astype(int).isin(drop)]
    gone = pts[pts["plateau"].astype(int).isin(drop)]
    ax[1].scatter(kept["sensor"], kept["licor"], color="tab:green", s=100, label="kept") #save
    if len(gone):
        ax[1].scatter(gone["sensor"], gone["licor"], color="red", marker="x", s=100, label="dropped")
    for r in pts.itertuples():
        ax[1].annotate(str(int(r.plateau)), (r.sensor, r.licor), textcoords="offset points",
                       xytext=(4, 4), fontsize=9)
    ax[1].legend(fontsize=8)
    ax[1].set_xlabel(f"sensor {SENSOR_COL} ({UNITS})")
    ax[1].set_ylabel(f"LI-COR {LICOR_COL} ({LICOR_UNITS})")
    ax[1].set_title("plateau points from this run")
    fig.tight_layout()
    png_path = OUTPUT_DIR / f"check_{safe_name(label)}.png"
    fig.savefig(png_path, dpi=130)
    plt.close(fig)
    return str(png_path)



# =============================================================================
# excel
# =============================================================================
# one tab per sensor. every run (label) is a block of 3 columns side by side:
#   Plateau | Sensor (mV) | Li-cor (ppm)    (blank column)    next run ...
# with a markers-only scatter chart under each block. a hidden "_meta" tab remembers
# which label sits in which block, so rerunning a label replaces just that block.

FONT = "Arial"
HEAD_FILL = PatternFill("solid", start_color="1F3864")
_side = Side(style="thin", color="BFBFBF")
BORDER = Border(left=_side, right=_side, top=_side, bottom=_side)

META_SHEET = "_meta"
BLOCK_STRIDE = 4                 # 3 data columns + 1 blank
COL_W_DATA, COL_W_GAP = 15, 4    # column widths (Excel units)
CHART_W_CM, CHART_H_CM = 9.4, 10.5   # width fits under one block


def style_header(cells):
    for c in cells:
        c.font = Font(name=FONT, bold=True, color="FFFFFF")
        c.fill = HEAD_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER


def read_blocks(wb):
    # blocks already on this sensor's tab, as [(label, [(plateau, sensor, licor), ...]), ...]
    blocks = []
    if META_SHEET not in wb.sheetnames or SHEET_NAME not in wb.sheetnames:
        return blocks
    ws = wb[SHEET_NAME]
    for sheet, label, col, n, *_ in wb[META_SHEET].iter_rows(min_row=2, values_only=True):
        if sheet != SHEET_NAME or label is None:
            continue
        rows = []
        for r in range(2, 2 + int(n)):
            p, s, l = (ws.cell(row=r, column=int(col) + k).value for k in range(3))
            if s is None or l is None:
                continue
            rows.append((int(p), float(s), float(l)))
        blocks.append((str(label), rows))
    return blocks


def write_meta(wb, blocks):
    other = []
    if META_SHEET in wb.sheetnames:
        other = [list(r) for r in wb[META_SHEET].iter_rows(min_row=2, values_only=True)
                 if r[0] not in (None, SHEET_NAME)]
        wb.remove(wb[META_SHEET])
    ms = wb.create_sheet(META_SHEET)
    ms.append(["Sheet", "Label", "First column", "Rows"])
    for r in other:
        ms.append(r)
    for i, (label, rows) in enumerate(blocks):
        ms.append([SHEET_NAME, label, 1 + BLOCK_STRIDE * i, len(rows)])
    ms.sheet_state = "hidden"


def write_blocks(wb, blocks):
    idx = len(wb.sheetnames)
    if SHEET_NAME in wb.sheetnames:
        idx = wb.sheetnames.index(SHEET_NAME)
        del wb[SHEET_NAME]
    ws = wb.create_sheet(SHEET_NAME, idx)

    lunit = LICOR_UNITS.split()[0]               # "ppm CH4" -> "ppm"
    chart_row = max(len(rows) for _, rows in blocks) + 3   # under the longest block
    for i, (label, rows) in enumerate(blocks):
        c0 = 1 + BLOCK_STRIDE * i
        heads = [ws.cell(row=1, column=c0 + k, value=h)
                 for k, h in enumerate(["Plateau", f"Sensor ({UNITS})", f"Li-cor ({lunit})"])]
        style_header(heads)
        for k in range(3):
            ws.column_dimensions[get_column_letter(c0 + k)].width = COL_W_DATA
        ws.column_dimensions[get_column_letter(c0 + 3)].width = COL_W_GAP

        for r, (p, sv, lv) in enumerate(rows, start=2):
            for k, (v, fmt) in enumerate(((p, "0"), (sv, "0.00"), (lv, "0.000"))):
                c = ws.cell(row=r, column=c0 + k, value=v)
                c.font = Font(name=FONT)
                c.number_format = fmt
                if k == 0:
                    c.alignment = Alignment(horizontal="center")

        n = len(rows)
        chart = ScatterChart()
        chart.title = f"{CHART_TITLE or 'Calibration Curve'} {label}"
        chart.style = 2
        chart.x_axis.title = f"{TARGET} Sensor ({UNITS})"
        chart.y_axis.title = f"Li-cor {LICOR_COL} ({lunit})"
        chart.height, chart.width = CHART_H_CM, CHART_W_CM
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        chart.legend = None
        chart.x_axis.number_format = "General"
        chart.y_axis.number_format = "General"
        series = Series(Reference(ws, min_col=c0 + 2, min_row=2, max_row=1 + n),
                        Reference(ws, min_col=c0 + 1, min_row=2, max_row=1 + n),
                        title=str(label))
        series.marker = Marker(symbol="circle", size=7)
        series.marker.graphicalProperties = GraphicalProperties(solidFill="1F3864")
        series.marker.graphicalProperties.line.solidFill = "1F3864"
        series.graphicalProperties.line.noFill = True
        if ADD_TRENDLINE:
            if FIT_ORDER >= 2:
                series.trendline = Trendline(trendlineType="poly", order=2, dispEq=True, dispRSqr=True)
            else:
                series.trendline = Trendline(trendlineType="linear", dispEq=True, dispRSqr=True)
        chart.series.append(series)
        ws.add_chart(chart, f"{get_column_letter(c0)}{chart_row}")


def update_workbook(pts):
    path = Path(OUTPUT_FILE)
    wb = load_workbook(path) if path.exists() else Workbook()
    if "Sheet" in wb.sheetnames and len(wb.sheetnames) == 1 and wb["Sheet"].max_row == 1:
        wb.remove(wb["Sheet"])

    old = read_blocks(wb)
    if SHEET_NAME in wb.sheetnames and not old:
        if any(c.value is not None for row in wb[SHEET_NAME].iter_rows() for c in row):
            sys.exit(f"tab '{SHEET_NAME}' in {path} wasn't made by this script version. "
                     f"use a new OUTPUT_FILE name")

    # this session's runs, one block per label
    new = {}
    for label in dict.fromkeys(pts["run"]):
        g = pts[pts["run"] == label]
        new[label] = [(int(p), round(sv, 4), round(lv, 4))
                      for p, smp in zip(g["plateau"], g["samples"]) for sv, lv in smp]

    replaced = [lab for lab, _ in old if lab in new]
    if replaced:
        print(f"replacing the block(s) already on '{SHEET_NAME}' for: {replaced}")
    blocks = [(lab, new.get(lab, rows)) for lab, rows in old]       # same spot if it was there
    have = {lab for lab, _ in blocks}
    blocks += [(lab, rows) for lab, rows in new.items() if lab not in have]

    write_blocks(wb, blocks)
    write_meta(wb, blocks)
    try:
        wb.save(path)
    except PermissionError:
        sys.exit(f"can't write {path}. close it in Excel and run again")

    n_new = sum(len(r) for r in new.values())
    print(f"saved {n_new} new row(s) to '{SHEET_NAME}' in {path} ({len(blocks)} block(s) now)")

    # console fit per block (not written to the workbook)
    need = max(3, FIT_ORDER + 1)
    for label, rows in blocks:
        x = np.array([r[1] for r in rows], float)
        y = np.array([r[2] for r in rows], float)
        if len(rows) < need or len(set(x)) < need:
            print(f"  {label}: {len(rows)} point(s), needs {need} different ones for a fit. skipped")
            continue
        if len(rows) < 5:
            print(f"  {label}: only {len(rows)} points, so the fit will look better than it is. try for 5+")
        a2, a1, a0, r2, rmse = fit_curve(x, y)
        print(f"  {label}: {eq_text(a2, a1, a0)}  (R2 {r2:.4f}, RMSE {rmse:.3g} {LICOR_UNITS}, n={len(rows)})")

    pooled = pd.DataFrame([(r[1], r[2]) for _, rows in blocks for r in rows], columns=["sensor", "licor"])
    field_range_check(pooled)


# =============================================================================
# running it
# =============================================================================

def process_run(run, n, total):
    sensor_path, licor_path = run["sensor"], run["licor"]
    label = run.get("label") or Path(sensor_path).stem
    manual_offset = run["offset_s"] if run.get("offset_s") is not None else MANUAL_OFFSET_S
    time_window = run.get("time_window") or TIME_WINDOW

    print("=" * 70)
    print(f"run {n} of {total}: {label}")
    print(f"loading sensor file: {sensor_path}")
    sdf = load_sensor(sensor_path)
    if SENSOR_COL not in sdf.columns:
        sys.exit(f"'{SENSOR_COL}' isn't in the sensor file. columns: {list(sdf.columns)}")
    for c in {SENSOR_COL, BIN_COL} - {""}:
        if c in sdf.columns:
            sdf[c] = pd.to_numeric(sdf[c], errors="coerce")
    if BIN_COL and BIN_COL not in sdf.columns:
        print(f"heads up: no '{BIN_COL}' column in the sensor file, everything goes in the 'unknown' bin")

    # dead channel check: barely moves, or sits on its rail the whole file
    vals = sdf[SENSOR_COL].dropna()
    flat = vals.nunique() <= 1 or (len(vals) > 1 and vals.std() < DEAD_STD)
    stuck = len(vals) > 0 and np.mean([on_rail(v) for v in vals]) >= 0.9
    if flat or stuck:
        print("=" * 70)
        print(f"heads up: '{SENSOR_COL}' looks dead in this file")
        if flat:
            print(f"  barely moves ({vals.nunique()} unique value(s), std {vals.std():.3f})")
        if stuck:
            print(f"  almost every reading is on the rail (min {RAIL_MIN}, max {RAIL_MAX})")
        print("  could be disconnected or saturated. check the other columns (like VbatmV)")
        print("=" * 70)
        if not ask_yes("use this run anyway? [y/N] "):
            sys.exit(f"'{SENSOR_COL}' looks dead in this file, skipped")

    print(f"loading LI-COR file: {licor_path}")
    ldf = load_licor(licor_path)
    if LICOR_COL not in ldf.columns:
        sys.exit(f"'{LICOR_COL}' not in the LI-COR file. columns: {list(ldf.columns)}")

    offset = align_clocks(sdf, ldf, manual_offset, run.get("align"))
    sdf["datetime"] = sdf["datetime"] + pd.Timedelta(seconds=offset)
    if not (sdf["datetime"].min() <= ldf["datetime"].max() and ldf["datetime"].min() <= sdf["datetime"].max()):
        sys.exit("the files don't overlap even after aligning. are they from the same session?")

    plateaus = find_plateaus(ldf, time_window)
    print(f"found {len(plateaus)} plateau(s) in the LI-COR trace")
    pts = build_points(sdf, ldf, plateaus, label)
    if pts.empty:
        sys.exit("no usable plateaus. try a bigger FLAT_TOL_ABS/FLAT_TOL_FRAC, a smaller "
                 "FLAT_WINDOW_S, or check the alignment")

    show = pts[["plateau", "sensor", "licor", "bin", "sensor_sd", "drift", "n_rows", "start", "end"]]
    print(show.to_string(index=False, float_format=lambda v: f"{v:.3f}"))
    moving = pts[pts["drift"].abs() > SENSOR_DRIFT_TOL]
    if len(moving):
        print(f"heads up: sensor was still moving in plateau(s) {moving['plateau'].tolist()} "
              f"(over {SENSOR_DRIFT_TOL:g} {UNITS}). a bigger SETTLE_S might help")

    # plot first so there's something to look at, then ask
    png = save_check_picture(sdf, ldf, pts, set(), offset, label, final=False)
    print(f"saved {png}")
    drop = pick_plateaus(pts, run)
    kept = pts[~pts["plateau"].astype(int).isin(drop)].reset_index(drop=True)
    if kept.empty:
        sys.exit("you dropped every plateau, nothing left for this run")
    save_check_picture(sdf, ldf, pts, drop, offset, label, final=True)
    print(f"keeping {len(kept)} of {len(pts)} plateau(s), plot updated")
    if drop:
        print(f"next time you can skip the question with \"drop\": {sorted(drop)} in this run's RUNS entry")
    return kept


def main():
    if not RUNS:
        sys.exit("RUNS is empty. add at least one {'sensor': ..., 'licor': ...} entry")
    labels = []
    for n, run in enumerate(RUNS, start=1):
        if "sensor" not in run or "licor" not in run:
            sys.exit(f"RUNS entry {n} needs both a 'sensor' and a 'licor' file")
        labels.append(run.get("label") or Path(run["sensor"]).stem)
    dupes = sorted({x for x in labels if labels.count(x) > 1})
    if dupes:
        sys.exit(f"these run labels repeat: {dupes}. give each run its own 'label' in RUNS")

    print(f"TARGET {TARGET}: sensor '{SENSOR_COL}' ({UNITS}) vs LI-COR '{LICOR_COL}' ({LICOR_UNITS}), "
          f"binning by {BIN_COL or 'nothing'}")
    print(f"{len(RUNS)} run(s) going into '{SHEET_NAME}' in {OUTPUT_FILE}")

    all_pts, skipped = [], []
    for n, run in enumerate(RUNS, start=1):
        try:
            all_pts.append(process_run(run, n, len(RUNS)))
        except (SystemExit, ValueError, FileNotFoundError, KeyError) as e:
            msg = e.code if isinstance(e, SystemExit) else e
            print(f"skipped run {n} ({labels[n - 1]}): {msg}")
            skipped.append(labels[n - 1])

    print("=" * 70)
    if not all_pts:
        sys.exit("none of the runs worked, nothing written")
    update_workbook(pd.concat(all_pts, ignore_index=True))
    print(f"done, {len(all_pts)} of {len(RUNS)} run(s) added")
    if skipped:
        print(f"skipped: {skipped}. fix those and run again, the good ones won't get doubled up")


if __name__ == "__main__":
    main()