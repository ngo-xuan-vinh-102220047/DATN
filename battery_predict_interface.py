"""Battery prediction interface (shrink100 from claude)

Loads `extra_trees_selected_features_shrink100.joblib` (preferred) or falls back to
`extra_trees_selected_features.joblib` / `extra_trees.joblib` or trains a small ExtraTrees model from
`battery_cycle_level_features.csv`. Provides CLI mode and a minimal Tkinter
GUI that runs prediction in a background thread (with pythoncom init).

NEW in this version - Time-based estimates
-----------------------------------------
Converts the raw cycle prediction into three human-readable outputs:
    1. Remaining days + end date
    2. Estimated month/year when the battery reaches a low-health threshold
    3. 5-year SOH projection table

The conversion key is `cycles_per_day`: how many full charge-discharge cycles the
user performs per day on average. Typical values:
        0.3  - light user (charge every 3 days)
        0.5  - moderate  (charge every 2 days)     <- default
        1.0  - daily charger
        1.5  - heavy / always plugged in + drain

Usage (CLI):
    python battery_predict_interface_eng.py --cli --samples 8 --interval 1.5
    python battery_predict_interface_eng.py --cli --cpd 0.7
"""
import argparse
import math
import os
import sys
import threading
import time
from collections import defaultdict
from datetime import date, timedelta          # ← for time estimates

# Thư mục chứa file .py hiện tại (dùng abspath để tránh vấn đề relative path khi gọi từ thư mục khác)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Tất cả file liên quan đặt cùng thư mục với file .py
MODEL_FILE   = "extra_trees_selected_features_shrink50.joblib"
FALLBACK_CSV = os.path.join(BASE_DIR, "battery_cycle_level_features.csv")

# 18 features order (as used in the project)
FEATURE_ORDER = [
    'SOH',
    'charge_discharge_capacity_peak_mAh',
    'Discharge_CapacitymAh_max',
    'Discharge_CapacitymAh_mean',
    'Discharge_CapacitymAh_min',
    'Discharge_CapacitymAh_std',
    'Discharge_EnergymWh_max',
    'Discharge_EnergymWh_mean',
    'Discharge_EnergymWh_min',
    'Discharge_EnergymWh_std',
    'CurrentmA_max',
    'CurrentmA_mean',
    'CurrentmA_min',
    'CurrentmA_std',
    'VoltageV_max',
    'VoltageV_mean',
    'VoltageV_min',
    'VoltageV_std',
]

# ─── Default cycles-per-day assumption ───────────────────────────────────────
CYCLES_PER_DAY_DEFAULT = 0.5    # moderate laptop user: one full cycle every 2 days

# ─── SOH thresholds ───────────────────────────────────────────────────────────
# SOH_TRAINING_EOL: the SOH level the model was trained to predict until.
# The model's RUL output = "cycles remaining until battery SOH hits this value."
# This calibrates deg_per_cycle and MUST NOT be changed by the user at runtime.
SOH_TRAINING_EOL       = 80.0   # industry-standard training EOL (80 % SOH)

# Laptop profile -> low-health threshold mapping.
LAPTOP_PROFILE_THRESHOLDS = {
    'Gaming': 70.0,
    'Office': 50.0,
    'PC Alternate': 40.0,
}
DEFAULT_LAPTOP_PROFILE = 'Office'


def resolve_profile_threshold(profile_name):
    return LAPTOP_PROFILE_THRESHOLDS.get(profile_name, LAPTOP_PROFILE_THRESHOLDS[DEFAULT_LAPTOP_PROFILE])

# ─── Optional dependency guards ──────────────────────────────────────────────
try:
    import joblib
except Exception:
    joblib = None

try:
    import pandas as pd
except Exception:
    pd = None

try:
    import sklearn                                   # needed at unpickle time
    _SKLEARN_VERSION = getattr(sklearn, '__version__', 'unknown')
except Exception:
    sklearn = None
    _SKLEARN_VERSION = None

try:
    import wmi
except Exception:
    wmi = None

try:
    import pythoncom
except Exception:
    pythoncom = None

# ═══════════════════════════════════════════════════════════════════════════════
# Resource loading and helper functions
# ═══════════════════════════════════════════════════════════════════════════════

def resource_path(relative_path):
    """Trả về đường dẫn tuyệt đối đến file resource.
    - Khi chạy từ exe (PyInstaller): tìm trong sys._MEIPASS (temp folder của exe)
    - Khi chạy script thông thường : tìm cùng thư mục với file .py (BASE_DIR)
      KHÔNG dùng os.path.abspath('.') vì đó là thư mục terminal đang mở,
      có thể khác thư mục chứa .py khi gọi từ nơi khác.
    """
    try:
        base_path = sys._MEIPASS          # frozen exe
    except AttributeError:
        base_path = BASE_DIR              # plain script — cùng thư mục với file .py
    return os.path.join(base_path, relative_path)

MODEL_PATH = resource_path(MODEL_FILE)

# ═══════════════════════════════════════════════════════════════════════════════
# Original helper functions (unchanged)
# ═══════════════════════════════════════════════════════════════════════════════

def parse_battery_report(path):
    out = {}
    if not path or not os.path.exists(path):
        return out
    txt = open(path, 'r', encoding='utf-8', errors='ignore').read()
    import re
    m = re.search(r"Design capacity.*?(\d+[\.,]?\d*)\s*mWh", txt, re.I | re.S)
    if m:
        out['design_mWh'] = float(m.group(1).replace(',', '.'))
    m = re.search(r"Full charge capacity.*?(\d+[\.,]?\d*)\s*mWh", txt, re.I | re.S)
    if m:
        out['full_mWh'] = float(m.group(1).replace(',', '.'))
    m = re.search(r"Cycle count.*?(\d+)", txt, re.I)
    if m:
        out['cycle_count'] = int(m.group(1))
    return out



# WMI raw property → (normalized bucket key, unit-conversion multiplier)
# Keys must match the *base* names used in FEATURE_ORDER (without the _max/_mean/… suffix)
# so that build_input_vector's resolve() can find them.
_WMI_FIELD_MAP = [
    # BatteryStatus (root\wmi)
    ('Voltage',            'VoltageV',                           1.0 / 1000.0),  # mV → V
    ('Current',            'CurrentmA',                          None),           # mA; abs() applied below
    ('RemainingCapacity',  'Discharge_CapacitymAh',              1.0),            # mWh (model trained on this scale)
    # DischargeRate (mW instantaneous power) is intentionally NOT mapped to
    # Discharge_EnergymWh (mWh per cycle): the units and semantics are incompatible.
    # When plugged in, DischargeRate = 0 and the fallback CSV provides correct values.
    # When unplugged, live mW readings (~30,000) are misread by the model as cycle
    # energy → wildly wrong RUL.  Always use CSV fallback for this feature group.
    # BatteryFullChargedCapacity / Win32_Battery
    ('FullChargedCapacity','charge_discharge_capacity_peak_mAh', 1.0),            # mWh
    ('FullChargeCapacity', 'charge_discharge_capacity_peak_mAh', 1.0),            # mWh (Win32_Battery spelling)
]


def _apply_wmi_field_map(src_obj, dest_dict, overwrite=True):
    """Copy & convert properties from a WMI row into dest_dict using _WMI_FIELD_MAP."""
    for wmi_prop, norm_key, scale in _WMI_FIELD_MAP:
        if not overwrite and norm_key in dest_dict:
            continue
        try:
            val = getattr(src_obj, wmi_prop, None)
            if val is None:
                continue
            fval = float(val)
            if scale is not None:
                fval *= scale
            else:
                fval = abs(fval)   # CurrentmA: abs so discharge reads positive
            dest_dict[norm_key] = fval
        except Exception:
            pass


def collect_wmi_samples(n=8, interval=1.0):
    """Collect WMI battery readings and store them with *normalized* keys so that
    build_input_vector's resolve() can look them up directly.

    Source priority per sample:
      1. BatteryStatus      (root\\wmi)  – real-time V / mA / remaining capacity
      2. MonitoringBattery  (root\\wmi)  – legacy fallback
      3. BatteryFullChargedCapacity (root\\wmi) – full / peak capacity
      4. Win32_Battery      (root\\cimv2) – fallback for peak capacity
    """
    samples = []
    if wmi is None:
        return samples
    try:
        c_wmi  = wmi.WMI(namespace="root\\wmi")
        c_cim2 = wmi.WMI(namespace="root\\cimv2")
    except Exception:
        return []

    for _ in range(n):
        d = {}

        # ── 1. BatteryStatus (most reliable real-time source) ──────────────────
        try:
            rows = c_wmi.BatteryStatus()
            if rows:
                _apply_wmi_field_map(rows[0], d, overwrite=True)
                # Detect charging state: charging current ≠ discharge current.
                # If the charger is plugged in, WMI Current reflects charge current
                # (typically 2000+ mA), which the model has never seen as a discharge
                # feature. Zero it out so build_input_vector falls back to CSV data.
                try:
                    is_charging = bool(getattr(rows[0], 'Charging', False)) or \
                                  bool(getattr(rows[0], 'PowerOnline', False))
                    d['_is_charging'] = is_charging
                    if is_charging and 'CurrentmA' in d:
                        d['CurrentmA'] = 0.0
                except Exception:
                    pass
        except Exception:
            pass

        # ── 2. MonitoringBattery fallback (if BatteryStatus gave nothing) ──────
        if not any(k in d for k in ('VoltageV', 'CurrentmA', 'Discharge_CapacitymAh')):
            try:
                if hasattr(c_wmi, 'MonitoringBattery'):
                    rows = c_wmi.MonitoringBattery()
                    if rows:
                        _apply_wmi_field_map(rows[0], d, overwrite=False)
            except Exception:
                pass

        # ── 3. BatteryFullChargedCapacity → peak capacity ─────────────────────
        if 'charge_discharge_capacity_peak_mAh' not in d:
            try:
                rows = c_wmi.BatteryFullChargedCapacity()
                if rows:
                    _apply_wmi_field_map(rows[0], d, overwrite=False)
            except Exception:
                pass

        # ── 4. Win32_Battery fallback for peak capacity ────────────────────────
        if 'charge_discharge_capacity_peak_mAh' not in d:
            try:
                rows = c_cim2.Win32_Battery()
                if rows:
                    _apply_wmi_field_map(rows[0], d, overwrite=False)
            except Exception:
                pass

        if d:
            samples.append(d)
        time.sleep(interval)

    return samples


def read_fallback_csv():
    import csv
    if not os.path.exists(FALLBACK_CSV):
        return None
    with open(FALLBACK_CSV, newline='', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        for row in reader:
            return row
    return None


def compute_stat(vals, stat):
    vals = [v for v in vals if v is not None]
    if not vals:
        return 0.0
    if stat == 'mean':
        return float(sum(vals) / len(vals))
    if stat == 'max':
        return float(max(vals))
    if stat == 'min':
        return float(min(vals))
    if stat == 'std':
        m = sum(vals) / len(vals)
        return float(math.sqrt(sum((x - m) ** 2 for x in vals) / len(vals)))
    return float(vals[0])


def build_input_vector(report, samples, fallback_row):
    live_buckets = defaultdict(list)
    fb_buckets = defaultdict(list)

    for s in (samples or []):
        if not isinstance(s, dict):
            continue
        for k, v in s.items():
            try:
                if v is None:
                    continue
                live_buckets[k].append(float(v))
            except Exception:
                continue

    if fallback_row:
        for k, v in fallback_row.items():
            try:
                fb_buckets[k].append(float(v))
            except Exception:
                pass

    def resolve(name):
        if name in live_buckets:
            return live_buckets[name]
        # Alias map: feature base name → possible raw WMI property name (backward compat).
        # This covers the case where old-style raw WMI names were stored in buckets
        # (e.g. if another code path populated them without normalization).
        _ALIASES = {
            'VoltageV':              'Voltage',
            'CurrentmA':             'Current',
            'Discharge_CapacitymAh': 'RemainingCapacity',
            'Discharge_EnergymWh':   'DischargeRate',
        }
        alt = _ALIASES.get(name)
        if alt and alt in live_buckets:
            return live_buckets[alt]
        return []

    def fallback_vals(feature_name):
        return fb_buckets.get(feature_name, [])

    def has_signal(vals):
        vals = [v for v in vals if v is not None]
        if not vals:
            return False
        try:
            return any(abs(float(v)) > 1e-9 for v in vals)
        except Exception:
            return False

    vec = []
    for feat in FEATURE_ORDER:
        if feat == 'SOH':
            soh = 0.0
            full   = report.get('full_mWh')
            design = report.get('design_mWh')
            if full and design:
                try:
                    soh = 100.0 * full / design
                except Exception:
                    soh = 0.0
            else:
                for k in ('SOH', 'StateOfHealth'):
                    if k in live_buckets and has_signal(live_buckets[k]):
                        soh = compute_stat(live_buckets[k], 'mean')
                        break
            if soh == 0.0 and has_signal(fallback_vals('SOH')):
                soh = compute_stat(fallback_vals('SOH'), 'mean')
            vec.append(float(soh))
            continue

        if feat == 'charge_discharge_capacity_peak_mAh':
            v = 0.0
            for k in ('charge_discharge_capacity_peak_mAh', 'peak_mAh'):
                if k in live_buckets and has_signal(live_buckets[k]):
                    v = compute_stat(live_buckets[k], 'max')
                    break
            if v == 0.0 and has_signal(fallback_vals(feat)):
                v = compute_stat(fallback_vals(feat), 'mean')
            vec.append(float(v))
            continue

        # If the full feature column exists in fallback data, use it as baseline
        # when live WMI values are absent/zero.
        fb_exact = fallback_vals(feat)

        if '_' in feat:
            base, stat = feat.rsplit('_', 1)
            vals = resolve(base) or []
            if has_signal(vals):
                vec.append(float(compute_stat(vals, stat)))
            elif has_signal(fb_exact):
                vec.append(float(compute_stat(fb_exact, 'mean')))
            else:
                vec.append(float(compute_stat(vals, stat)))
            continue

        vals = resolve(feat)
        if has_signal(vals):
            vec.append(float(compute_stat(vals, 'mean')))
        elif has_signal(fb_exact):
            vec.append(float(compute_stat(fb_exact, 'mean')))
        else:
            vec.append(float(compute_stat(vals, 'mean')))

    return vec


def load_prediction_model():
    """Nạp model theo thứ tự ưu tiên:
    1. MODEL_PATH  — file .joblib cùng thư mục (hoặc bundle trong exe)   ← ưu tiên
    2. Fallback    — train nhanh từ FALLBACK_CSV nếu thiếu .joblib        ← dự phòng
    """
    # ── Kiểm tra dependencies bắt buộc ───────────────────────────────────────
    if joblib is None:
        raise RuntimeError(
            'Thư viện joblib không khả dụng.\n'
            'Cài đặt: pip install joblib scikit-learn pandas'
        )
    if pd is None:
        raise RuntimeError(
            'Thư viện pandas không khả dụng.\n'
            'Cài đặt: pip install pandas'
        )
    if sklearn is None:
        raise RuntimeError(
            'Thư viện scikit-learn không khả dụng (cần để unpickle model).\n'
            'Cài đặt: pip install scikit-learn'
        )

    # ── Ưu tiên 1: file .joblib cùng thư mục / bundle trong exe ─────────────
    if os.path.exists(MODEL_PATH):
        import warnings
        try:
            with warnings.catch_warnings():
                # Bỏ qua cảnh báo version mismatch của sklearn — model vẫn chạy được
                warnings.filterwarnings('ignore')
                try:
                    from sklearn.exceptions import InconsistentVersionWarning
                    warnings.filterwarnings('ignore', category=InconsistentVersionWarning)
                except ImportError:
                    pass
                model = joblib.load(MODEL_PATH)
            return model, MODEL_PATH
        except ModuleNotFoundError as e:
            raise RuntimeError(
                f'Thiếu thư viện khi giải nén model: {e}\n'
                f'Model yêu cầu: scikit-learn (hiện tại: {_SKLEARN_VERSION})\n'
                f'Thử: pip install -U scikit-learn'
            )
        except Exception as e:
            raise RuntimeError(
                f'Không load được file model: {MODEL_PATH}\n'
                f'Lỗi: {e}\n'
                f'sklearn hiện tại: {_SKLEARN_VERSION}\n'
                f'Thử: pip install -U scikit-learn joblib'
            )

    # ── Ưu tiên 2 (dự phòng): train từ CSV nếu không tìm thấy .joblib ───────
    if not os.path.exists(FALLBACK_CSV):
        raise FileNotFoundError(
            f'Không tìm thấy model lẫn CSV dự phòng.\n'
            f'Cần có: {MODEL_PATH}\n'
            f'Hoặc:   {FALLBACK_CSV}'
        )
    from sklearn.ensemble import ExtraTreesRegressor
    df = pd.read_csv(FALLBACK_CSV)
    if 'RUL_cycle' not in df.columns:
        raise RuntimeError('Fallback CSV thiếu cột mục tiêu RUL_cycle')
    feature_cols = [c for c in FEATURE_ORDER if c in df.columns and c != 'RUL_cycle']
    if len(feature_cols) != len(FEATURE_ORDER):
        missing = [c for c in FEATURE_ORDER if c not in df.columns]
        raise RuntimeError(f'Fallback CSV thiếu cột feature: {missing}')
    X = df[feature_cols].apply(pd.to_numeric, errors='coerce')
    if X.isnull().any().any():
        raise RuntimeError('Fallback CSV chứa giá trị không phải số trong cột feature')
    y = df['RUL_cycle']
    model = ExtraTreesRegressor(n_estimators=100, random_state=42)
    model.fit(X, y)
    return model, 'fallback_trained'


def predict_from_environment(report_path='battery-report.html', samples=8, interval=1.5):
    if pd is None:
        raise RuntimeError('pandas không khả dụng. Cài: pip install pandas')

    report       = parse_battery_report(report_path)
    samples_list = collect_wmi_samples(samples, interval)
    fallback     = read_fallback_csv()
    vec          = build_input_vector(report, samples_list, fallback)
    model, src   = load_prediction_model()
    arr          = pd.DataFrame([vec], columns=FEATURE_ORDER)
    y            = model.predict(arr)
    report['_is_charging'] = any(s.get('_is_charging', False) for s in samples_list)
    return float(y[0]), vec, src, report


def gui_thread_worker(report_path, samples, interval, root_ref, callback, error_callback):
    """Run prediction in background thread, then schedule UI update on main thread via root.after().
    Calling Tkinter directly from a non-main thread is NOT safe on Windows and will crash the process.
    """
    if pythoncom is not None:
        pythoncom.CoInitialize()
    try:
        pred, vec, src, report = predict_from_environment(report_path, samples, interval)
        root_ref.after(0, callback, pred, vec, src, report)
    except Exception as exc:
        import traceback
        tb_str = traceback.format_exc()
        # Pass both the short message and the full traceback to the GUI error handler
        root_ref.after(0, error_callback, exc, tb_str)
    finally:
        if pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


# ═══════════════════════════════════════════════════════════════════════════════
# NEW: Time-estimate conversion
# ═══════════════════════════════════════════════════════════════════════════════

def compute_time_estimates(rul_cycles, soh_raw, cycles_per_day=CYCLES_PER_DAY_DEFAULT,
                           eol_soh_pct=resolve_profile_threshold(DEFAULT_LAPTOP_PROFILE)):
    """Convert a cycle-based RUL prediction into two distinct time-based outputs.

    Two separate concepts are kept strictly apart
    ---------------------------------------------
    1. Model EOL  (fixed anchor)
       The model was trained to predict RUL until SOH = SOH_TRAINING_EOL (80 %).
       "days_remaining" is simply  rul_cycles / cycles_per_day  and marks when
       the battery reaches the training end-of-life.  This is the denominator
       used to calibrate the degradation rate.

    2. User threshold  (configurable)
       "eol_soh_pct" is an arbitrary SOH level the user cares about (default 90 %).
       The code interpolates (or extrapolates) along the degradation curve to find
       exactly when that threshold is crossed.  This date is INDEPENDENT of
       "days_remaining" and will typically be earlier (if eol_soh_pct > 80 %).

    Degradation rate calibration
    ----------------------------
    deg_per_cycle  is anchored to  SOH_TRAINING_EOL (80 %),  NOT to eol_soh_pct.
    Changing eol_soh_pct therefore only affects the threshold calculation, not the
    rate — which is the physically correct behaviour.

    Returns
    -------
    dict or None (if inputs are invalid).
    Keys:
        soh_pct               float  – SOH normalised to 0-100 %
        deg_per_cycle         float  – SOH drop per cycle (% / cycle)

        days_remaining        float  – days until model EOL (SOH_TRAINING_EOL)
        eol_years, eol_months int    – human breakdown of days_remaining
        eol_date              date   – calendar date for model EOL

        threshold_days        float  – days until user's eol_soh_pct is reached
        threshold_years       int
        threshold_months      int
        threshold_date        date
        threshold_already_crossed bool – SOH already ≤ eol_soh_pct right now
        threshold_extrapolated    bool – eol_soh_pct < SOH_TRAINING_EOL (beyond model)

        projections   list[dict]  – [{'date': date, 'soh': float}, …] for +1…+5 yr
    """
    if rul_cycles <= 0 or cycles_per_day <= 0:
        return None

    today = date.today()

    # ── 1. Normalise SOH to percentage (0–100) ────────────────────────────────
    # WMI / sensor typically returns a 0–1 fraction; battery-report calculation
    # gives a percentage.  Values > 1.5 are treated as percentages already.
    if 0 < soh_raw <= 1.5:
        soh_pct = soh_raw * 100.0
    else:
        soh_pct = float(soh_raw)
    soh_pct = max(0.0, min(200.0, soh_pct))   # safety clamp

    # ── 2. Model EOL: days / date when RUL is exhausted ──────────────────────
    days_remaining = rul_cycles / cycles_per_day
    eol_years      = int(days_remaining // 365)
    eol_months     = int((days_remaining % 365) // 30)
    try:
        eol_date = today + timedelta(days=int(days_remaining))
    except OverflowError:
        eol_date = date(9999, 12, 31)

    # ── 3. Degradation rate anchored to SOH_TRAINING_EOL (80 %) ─────────────
    # This rate is NOT changed by eol_soh_pct – only the threshold section uses
    # eol_soh_pct.  Changing the user threshold must not alter deg_per_cycle.
    if soh_pct > SOH_TRAINING_EOL:
        deg_per_cycle = (soh_pct - SOH_TRAINING_EOL) / rul_cycles
    else:
        deg_per_cycle = 0.0   # battery at or past model's EOL already

    # ── 4. User threshold: when SOH hits eol_soh_pct ─────────────────────────
    threshold_already_crossed = False
    threshold_extrapolated    = False

    if soh_pct <= eol_soh_pct:
        # SOH is already at or below the chosen threshold
        threshold_already_crossed = True
        threshold_days   = 0.0
        threshold_years  = 0
        threshold_months = 0
        threshold_date   = today

    elif deg_per_cycle <= 0:
        # No usable degradation rate (battery already at model's EOL)
        # Fall back to eol_date as the best available estimate
        threshold_days   = days_remaining
        threshold_years  = eol_years
        threshold_months = eol_months
        threshold_date   = eol_date

    else:
        # KEY FIX: interpolate (or extrapolate) using deg_per_cycle
        # cycles_to_threshold = ΔS / (rate)
        # ΔS = soh_pct − eol_soh_pct   (positive when eol_soh_pct < soh_pct)
        cycles_to_threshold = (soh_pct - eol_soh_pct) / deg_per_cycle
        threshold_days      = cycles_to_threshold / cycles_per_day
        threshold_years     = int(threshold_days // 365)
        threshold_months    = int((threshold_days % 365) // 30)
        try:
            threshold_date = today + timedelta(days=int(threshold_days))
        except OverflowError:
            threshold_date = date(9999, 12, 31)

        # Flag if we are extrapolating beyond the model's trained domain
        if eol_soh_pct < SOH_TRAINING_EOL:
            threshold_extrapolated = True

    # ── 5. 5-year annual projections ──────────────────────────────────────────
    projections = []
    for y in range(1, 6):
        try:
            yr_date = date(today.year + y, today.month, today.day)
        except ValueError:
            yr_date = date(today.year + y, today.month, 28)
        cycles_elapsed = y * 365.25 * cycles_per_day
        proj_soh = max(0.0, soh_pct - cycles_elapsed * deg_per_cycle)
        projections.append({'date': yr_date, 'soh': proj_soh})

    return {
        'soh_pct'                 : soh_pct,
        'deg_per_cycle'           : deg_per_cycle,
        # — model EOL —
        'days_remaining'          : days_remaining,
        'eol_years'               : eol_years,
        'eol_months'              : eol_months,
        'eol_date'                : eol_date,
        # — user threshold —
        'threshold_days'          : threshold_days,
        'threshold_years'         : threshold_years,
        'threshold_months'        : threshold_months,
        'threshold_date'          : threshold_date,
        'threshold_already_crossed': threshold_already_crossed,
        'threshold_extrapolated'  : threshold_extrapolated,
        # — projections —
        'projections'             : projections,
    }


# ═══════════════════════════════════════════════════════════════════════════════
# CLI
# ═══════════════════════════════════════════════════════════════════════════════

def run_cli(args):
    pred, vec, src, report = predict_from_environment(args.report, args.samples, args.interval)
    print('Prediction (cycles):', pred)
    print('Model source:', src)
    if report.get('cycle_count') is not None:
        print('Cycle count:', report.get('cycle_count'))
    if report.get('_is_charging', False):
        print(
            '\n⚠️  CHARGER DETECTED: Prediction was made while the charger was plugged in.\n'
            '    Charging current ≠ discharge current — results may be inconsistent.\n'
            '    Unplug the charger and re-run for best accuracy.'
        )

    # ── Time estimates ────────────────────────────────────────────────────────
    soh_raw     = vec[FEATURE_ORDER.index('SOH')]
    cpd         = float(args.cpd)
    eol_soh_pct = resolve_profile_threshold(args.profile)
    est         = compute_time_estimates(pred, soh_raw, cpd, eol_soh_pct)
    if est:
        print(f"\n── Time estimate (cycles per day = {cpd}) ───────────────")
        print(f"  Current SOH         : {est['soh_pct']:.1f}%")
        print(f"  Degradation rate    : {est['deg_per_cycle']:.4f}%/cycle")
        print()
        print(f"  [Model end of life - SOH ~{SOH_TRAINING_EOL:.0f}%]")
        print(f"  Remaining days      : {est['days_remaining']:,.0f} days  "
              f"(≈ {est['eol_years']} years {est['eol_months']} months)")
        print(f"  End date            : {est['eol_date'].strftime('%d/%m/%Y')}")
        print()
        print(f"  [Early warning threshold - SOH ~{eol_soh_pct:.0f}%]")
        if est['threshold_already_crossed']:
            print(f"  ⚠️  SOH is already <= {eol_soh_pct:.0f}% - the threshold has passed")
        else:
            note = ' (outside model range)' if est['threshold_extrapolated'] else ''
            print(f"  Time remaining      : {est['threshold_days']:,.0f} days  "
                  f"(≈ {est['threshold_years']} years {est['threshold_months']} months){note}")
            print(f"  Estimated date      : {est['threshold_date'].strftime('%d/%m/%Y')}  "
                  f"(month {est['threshold_date'].strftime('%m/%Y')})")
        print("\n  5-year SOH projection:")
        for p in est['projections']:
            bar_len = int(p['soh'] / 5)
            bar     = '█' * bar_len + '░' * (20 - bar_len)
            flag    = '🟢' if p['soh'] >= 90 else ('🟡' if p['soh'] >= 80 else ('🟠' if p['soh'] >= 60 else '🔴'))
            print(f"    {p['date'].strftime('%d/%m/%Y')}  {bar}  {p['soh']:5.1f}%  {flag}")
    else:
        print("\n(Not enough data to estimate time)")


# ═══════════════════════════════════════════════════════════════════════════════
# GUI
# ═══════════════════════════════════════════════════════════════════════════════

def run_gui(args):
    try:
        import tkinter as tk
        from tkinter import ttk
        import tkinter.font as tkfont
    except Exception:
        print('Tkinter not available; run with --cli instead')
        return

    # Cache last prediction so the time tab can refresh without re-running the model
    last_state = {}    # keys: 'pred', 'soh_raw'

    # ── Root window ───────────────────────────────────────────────────────────
    root = tk.Tk()
    root.title('Battery Life Prediction')
    root.geometry('860x840')
    pad = 12
    container = ttk.Frame(root, padding=pad)
    container.pack(fill='both', expand=True)

    # ── Top card ──────────────────────────────────────────────────────────────
    top = ttk.Frame(container)
    top.pack(fill='x', pady=(0, 8))

    ttk.Label(
        top, text='Laptop battery life prediction results',
        font=('Segoe UI', 14, 'bold')
    ).pack(anchor='w')

    big_font = tkfont.Font(family='Segoe UI', size=36, weight='bold')
    pred_var = tk.StringVar(value='(idle)')
    tk.Label(top, textvariable=pred_var, font=big_font, fg='#0f766e').pack(anchor='w', pady=(6, 2))

    src_var = tk.StringVar(value='Model source: -')
    ttk.Label(top, textvariable=src_var, foreground='#475569').pack(anchor='w')

    badges_frame = ttk.Frame(top)
    badges_frame.pack(anchor='w', pady=(8, 0))
    cycle_badge = tk.Label(badges_frame, text='Cycle count: -',    bg='#e2e8f0', padx=8, pady=4)
    cycle_badge.pack(side='left', padx=(0, 8))
    peak_badge  = tk.Label(badges_frame, text='Peak capacity: -', bg='#e2e8f0', padx=8, pady=4)
    peak_badge.pack(side='left')

    # ── Warnings ──────────────────────────────────────────────────────────────
    warn_frame = ttk.Frame(container)
    warn_frame.pack(fill='x', pady=(4, 4))

    red_warning = tk.Frame(warn_frame, bg='#fee2e2', bd=1, relief='solid')
    red_lbl     = tk.Label(red_warning, text='', bg='#fee2e2', anchor='w', justify='left')
    red_lbl.pack(anchor='w', padx=8, pady=6)

    orange_warning = tk.Frame(warn_frame, bg='#ffedd5', bd=1, relief='solid')
    orange_lbl     = tk.Label(orange_warning, text='', bg='#ffedd5', anchor='w', justify='left')
    orange_lbl.pack(anchor='w', padx=8, pady=6)

    yellow_warning = tk.Frame(warn_frame, bg='#fef3c7', bd=1, relief='solid')
    yellow_lbl     = tk.Label(yellow_warning, text='', bg='#fef3c7', anchor='w', justify='left')
    yellow_lbl.pack(anchor='w', padx=8, pady=6)

    # ── Notebook (two tabs) ───────────────────────────────────────────────────
    nb = ttk.Notebook(container)
    nb.pack(fill='both', expand=True, pady=(4, 0))

    tab_time = ttk.Frame(nb, padding=10)
    nb.add(tab_time, text='⏱  Time estimate')

    tab_feat = ttk.Frame(nb, padding=8)
    nb.add(tab_feat, text='📊  Input features')

    # ══════════════════════════════════════════════════════════════════════════
    # Tab 1 – Time estimates
    # ══════════════════════════════════════════════════════════════════════════

    # Row 1 – Cycles-per-day
    cpd_row = ttk.Frame(tab_time)
    cpd_row.pack(fill='x', pady=(0, 4))
    ttk.Label(cpd_row, text='Cycles per day:', font=('Segoe UI', 10, 'bold')).pack(side='left')
    cpd_var = tk.DoubleVar(value=CYCLES_PER_DAY_DEFAULT)
    ttk.Spinbox(
        cpd_row, from_=0.1, to=3.0, increment=0.1,
        textvariable=cpd_var, width=6, format='%.1f',
    ).pack(side='left', padx=(6, 8))
    ttk.Label(
        cpd_row,
        text='0.3 = light  │  0.5 = moderate (default)  │  1.0 = daily  │  1.5 = heavy',
        foreground='#64748b', font=('Segoe UI', 8),
    ).pack(side='left')

    # Row 2 - Laptop type / usage profile
    eol_row = ttk.Frame(tab_time)
    eol_row.pack(fill='x', pady=(0, 4))
    ttk.Label(eol_row, text='Laptop type / usage:', font=('Segoe UI', 10, 'bold')).pack(side='left')
    laptop_profile_var = tk.StringVar(value=DEFAULT_LAPTOP_PROFILE)
    profile_combo = ttk.Combobox(
        eol_row,
        textvariable=laptop_profile_var,
        values=list(LAPTOP_PROFILE_THRESHOLDS.keys()),
        state='readonly',
        width=14,
    )
    profile_combo.pack(side='left', padx=(6, 8))
    ttk.Label(
        eol_row,
        text=(f'Low-health threshold is mapped from the selected profile.  '
              f'Model EOL stays fixed at {SOH_TRAINING_EOL:.0f}% for degradation-rate calibration.'),
        foreground='#64748b', font=('Segoe UI', 8),
    ).pack(side='left')

    ttk.Separator(tab_time, orient='horizontal').pack(fill='x', pady=(6, 10))

    # Section A – Model EOL
    rowA = ttk.Frame(tab_time)
    rowA.pack(fill='x', pady=(0, 6))
    ttk.Label(
        rowA,
        text=f'📅  Model end of life (SOH = {SOH_TRAINING_EOL:.0f}%):',
        font=('Segoe UI', 10, 'bold'),
    ).pack(anchor='w')
    eol_days_var = tk.StringVar(value='—  (not predicted yet)')
    ttk.Label(rowA, textvariable=eol_days_var, foreground='#0f766e',
              font=('Segoe UI', 11)).pack(anchor='w', padx=14, pady=(2, 0))

    # Section B – User threshold
    rowB = ttk.Frame(tab_time)
    rowB.pack(fill='x', pady=(0, 6))
    threshold_title_var = tk.StringVar(value=f'🔴  Time until SOH reaches {resolve_profile_threshold(DEFAULT_LAPTOP_PROFILE):.0f}%:')
    ttk.Label(rowB, textvariable=threshold_title_var,
              font=('Segoe UI', 10, 'bold')).pack(anchor='w')
    threshold_var = tk.StringVar(value='—  (not predicted yet)')
    ttk.Label(rowB, textvariable=threshold_var, foreground='#b45309',
              font=('Segoe UI', 11, 'bold')).pack(anchor='w', padx=14, pady=(2, 0))

    ttk.Separator(tab_time, orient='horizontal').pack(fill='x', pady=(6, 10))

    # 5-year projection table
    ttk.Label(
        tab_time, text='📈  5-year SOH forecast:',
        font=('Segoe UI', 10, 'bold')
    ).pack(anchor='w', pady=(0, 4))

    proj_cols = ('offset', 'yr_date', 'soh', 'status')
    proj_tree = ttk.Treeview(tab_time, columns=proj_cols, show='headings', height=5)
    proj_tree.heading('offset',  text='+Year')
    proj_tree.heading('yr_date', text='Date')
    proj_tree.heading('soh',     text='SOH (%)')
    proj_tree.heading('status',  text='Status')
    proj_tree.column('offset',  width=70,  anchor='center')
    proj_tree.column('yr_date', width=110, anchor='center')
    proj_tree.column('soh',     width=90,  anchor='center')
    proj_tree.column('status',  width=260, anchor='w')

    # Row colour tags
    proj_tree.tag_configure('good', foreground='#14532d')   # ≥ 90 %  dark green
    proj_tree.tag_configure('ok',   foreground='#713f12')   # 80–90 % amber
    proj_tree.tag_configure('warn', foreground='#9a3412')   # 60–80 % orange-red
    proj_tree.tag_configure('bad',  foreground='#ffffff', background='#dc2626')  # < 60 %
    proj_tree.pack(fill='x', pady=4)

    ttk.Label(
        tab_time,
        text=(
            f'ℹ️  The degradation rate is calibrated to the model EOL point (SOH = {SOH_TRAINING_EOL:.0f}%).\n'
            f'    The low-health profile only changes the TIME TARGET, not the degradation rate.\n'
            f'    Real battery life may be shorter if late-stage degradation accelerates.'
        ),
        foreground='#64748b', font=('Segoe UI', 8), justify='left',
    ).pack(anchor='w', pady=(8, 0))

    # ══════════════════════════════════════════════════════════════════════════
    # Tab 2 – Feature table (original content, moved to tab)
    # ══════════════════════════════════════════════════════════════════════════

    ttk.Label(
        tab_feat, text='Input features captured from the battery',
        font=('Segoe UI', 12, 'bold')
    ).pack(anchor='w')

    feat_cols = ('param', 'value')
    tree = ttk.Treeview(tab_feat, columns=feat_cols, show='headings', height=16)
    tree.heading('param', text='Feature')
    tree.heading('value', text='Value')
    tree.column('param', width=310, anchor='w')
    tree.column('value', width=180, anchor='w')
    vsb = ttk.Scrollbar(tab_feat, orient='vertical', command=tree.yview)
    tree.configure(yscrollcommand=vsb.set)
    tree.pack(side='left', fill='both', expand=True, padx=(0, 4), pady=8)
    vsb.pack(side='left', fill='y', pady=8)

    # ══════════════════════════════════════════════════════════════════════════
    # Shared helper: recompute & render time estimates
    # ══════════════════════════════════════════════════════════════════════════

    def refresh_time_display(*_):
        """Read last_state + cpd_var + profile selector -> repopulate Tab 1 widgets.
        Called after every prediction and whenever either control changes.
        *_ absorbs extra args passed by tkinter's trace mechanism.
        """
        pred    = last_state.get('pred')
        soh_raw = last_state.get('soh_raw')
        if pred is None or soh_raw is None:
            return

        try:
            cpd = float(cpd_var.get())
            if cpd <= 0:
                cpd = CYCLES_PER_DAY_DEFAULT
        except Exception:
            cpd = CYCLES_PER_DAY_DEFAULT

        profile_name = laptop_profile_var.get()
        eol_pct = resolve_profile_threshold(profile_name)

        # Update the section-B title to reflect the selected profile
        threshold_title_var.set(
            f'🔴  Time until SOH reaches {eol_pct:.0f}% ({profile_name}):'
        )

        est = compute_time_estimates(pred, soh_raw, cpd, eol_pct)

        if est is None:
            eol_days_var.set('Not enough data to calculate')
            threshold_var.set('—')
            for item in proj_tree.get_children():
                proj_tree.delete(item)
            return

        # ── Section A: Model EOL ──────────────────────────────────────────────
        eol_days_var.set(
            f"{est['days_remaining']:,.0f} days  "
            f"(≈ {est['eol_years']} years {est['eol_months']} months)  "
            f"—  until {est['eol_date'].strftime('%d/%m/%Y')}"
        )

        # ── Section B: User threshold ─────────────────────────────────────────
        if est['threshold_already_crossed']:
            threshold_var.set(
                f'⚠️  Current SOH is already <= {eol_pct:.0f}% - the threshold has passed'
            )
        else:
            extra_note = '  ⚠️ (outside the model range, less accurate)' \
                         if est['threshold_extrapolated'] else ''
            threshold_var.set(
                f"Expected: {est['threshold_date'].strftime('%m/%Y')}  "
                f"({est['threshold_years']} years {est['threshold_months']} months left)"
                f"{extra_note}"
            )

        # ── 5-year table ──────────────────────────────────────────────────────
        for item in proj_tree.get_children():
            proj_tree.delete(item)

        for i, p in enumerate(est['projections']):
            sv = p['soh']
            if sv >= 90:
                tag, emoji, label = 'good', '🟢', 'Good'
            elif sv >= 80:
                tag, emoji, label = 'ok',   '🟡', 'Normal'
            elif sv >= 60:
                tag, emoji, label = 'warn', '🟠', 'Degrading - monitor'
            else:
                tag, emoji, label = 'bad',  '🔴', 'Consider battery replacement'

            proj_tree.insert('', 'end', tags=(tag,), values=(
                f'+{i + 1}',
                p['date'].strftime('%d/%m/%Y'),
                f'{sv:.1f}%',
                f'{emoji}  {label}',
            ))

    # Auto-refresh whenever either control changes
    cpd_var.trace_add('write', refresh_time_display)
    laptop_profile_var.trace_add('write', refresh_time_display)

    # ══════════════════════════════════════════════════════════════════════════
    # on_result  (called from background thread via gui_thread_worker)
    # ══════════════════════════════════════════════════════════════════════════

    def on_result(pred, vec, src, report):
        # ── Top card ──────────────────────────────────────────────────────────
        pred_var.set(f'{pred:.2f} cycles')
        src_var.set(f'Model source: {os.path.basename(src)}')

        cycle = report.get('cycle_count')
        cycle_badge.config(
            text=f'Cycle count: {cycle:.0f}' if cycle is not None else 'Cycle count: -'
        )

        try:
            idx_peak = FEATURE_ORDER.index('charge_discharge_capacity_peak_mAh')
            peak_badge.config(text=f'Peak capacity: {vec[idx_peak]:.2f} mAh')
        except Exception:
            peak_badge.config(text='Peak capacity: -')

        # ── Warnings ──────────────────────────────────────────────────────────
        soh_raw = None
        try:
            soh_raw = vec[FEATURE_ORDER.index('SOH')]
        except Exception:
            pass

        # Derive display percentage for warning check
        if soh_raw is not None:
            soh_display = (soh_raw * 100) if (0 < soh_raw <= 1.5) else soh_raw
        else:
            soh_display = 0.0

        if soh_display > 100:
            red_lbl.config(
                text=(
                    '⚠️  WARNING: SOH > 100% - Full charge capacity > Design capacity.\n'
                    '    The battery report may be inaccurate or WMI may return a wrong scale.'
                )
            )
            red_warning.pack(fill='x', pady=(0, 6))
        else:
            red_warning.pack_forget()

        # if report.get('_is_charging', False):
        #     orange_lbl.config(
        #         # text=(
        #         #     '🔌  CHARGER DETECTED: The prediction was made while the charger was plugged in.\n'
        #         #     '    Charging current is NOT the same as discharge current — the model may give\n'
        #         #     '    inconsistent results. For best accuracy, unplug the charger and re-run.'
        #         # )
        #     )
        #     orange_warning.pack(fill='x', pady=(0, 6))
        # else:
        #     orange_warning.pack_forget()

        try:
            dmax = vec[FEATURE_ORDER.index('Discharge_CapacitymAh_max')]
            if dmax < 10_000:
                yellow_lbl.config(
                    text=(
                        f'ℹ️  NOTE: Discharge_CapacitymAh_max = {dmax:+.2f} '
                        f'(very small compared to training data ~25,000).\n'
                        f'    Increase --samples to 15-20 and --interval to 3-5 seconds for better accuracy.'
                    )
                )
                yellow_warning.pack(fill='x')
            else:
                yellow_warning.pack_forget()
        except Exception:
            yellow_warning.pack_forget()

        # ── Feature table (Tab 2) ─────────────────────────────────────────────
        for r in tree.get_children():
            tree.delete(r)
        for name, val in zip(FEATURE_ORDER, vec):
            tree.insert('', 'end', values=(name, f'{val:+.4f}'))

        # ── Store result and refresh time tab ─────────────────────────────────
        last_state['pred']    = pred
        last_state['soh_raw'] = soh_raw if soh_raw is not None else 0.0
        refresh_time_display()

    # ══════════════════════════════════════════════════════════════════════════
    # Predict button
    # ══════════════════════════════════════════════════════════════════════════

    def on_click():
        pred_var.set('Running...')
        red_warning.pack_forget()
        orange_warning.pack_forget()
        yellow_warning.pack_forget()

        def on_error(exc, tb=''):
            short = str(exc)
            pred_var.set('⚠️  Lỗi dự đoán')
            src_var.set(f'Model: {MODEL_PATH}')
            # Print full traceback to console for debugging
            print('\n[ERROR] Prediction failed:\n', tb or short)
            # Show popup with actionable details
            from tkinter import messagebox
            detail_lines = [
                f'Chi tiết lỗi:\n',
                f'{short}\n',
            ]
            if tb:
                # Show last 3 lines of traceback (most relevant)
                tb_tail = '\n'.join(tb.strip().splitlines()[-6:])
                detail_lines.append(f'\nTraceback (cuối):\n{tb_tail}')
            detail_lines.append(
                f'\n\nĐường dẫn model:\n{MODEL_PATH}\n'
                f'sklearn: {_SKLEARN_VERSION or "không tìm thấy"}'
            )
            messagebox.showerror('Lỗi dự đoán', ''.join(detail_lines))

        t = threading.Thread(
            target=gui_thread_worker,
            args=(args.report, args.samples, args.interval, root, on_result, on_error),
            daemon=True,
        )
        t.start()

    ttk.Button(container, text='Predict', command=on_click).pack(pady=(6, 10))
    root.mainloop()


# ═══════════════════════════════════════════════════════════════════════════════
# Entry point
# ═══════════════════════════════════════════════════════════════════════════════

def main():
    p = argparse.ArgumentParser(
        description='Battery RUL prediction with time-based estimates'
    )
    p.add_argument('--cli',      action='store_true',
                   help='Run in command-line mode (no GUI)')
    p.add_argument('--report',   default='battery-report.html',
                   help='Path to the Windows battery-report HTML file')
    p.add_argument('--samples',  type=int,   default=8,
                   help='Number of WMI samples to collect')
    p.add_argument('--interval', type=float, default=1.5,
                   help='Seconds between WMI samples')
    p.add_argument('--cpd',      type=float, default=CYCLES_PER_DAY_DEFAULT,
                   help='Cycles per day (CLI time estimate only; GUI uses a live selector)')
    p.add_argument('--profile', choices=list(LAPTOP_PROFILE_THRESHOLDS.keys()), default=DEFAULT_LAPTOP_PROFILE,
                   help='Laptop usage profile used to choose the low-health SOH threshold')
    args = p.parse_args()

    if args.cli:
        run_cli(args)
    else:
        run_gui(args)


if __name__ == '__main__':
    main()
