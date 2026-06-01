"""Battery prediction interface (shrink100 from claude)

Loads `extra_trees_selected_features_shrink100.joblib` (preferred) or falls back to
`extra_trees_selected_features.joblib` / `extra_trees.joblib` or trains a small ExtraTrees model from
`battery_cycle_level_features.csv`. Provides CLI mode and a minimal Tkinter
GUI that runs prediction in a background thread (with pythoncom init).

NEW in this version – Time-based estimates
------------------------------------------
Converts the raw cycle prediction into three human-readable outputs:
  1. Số ngày còn lại + ngày kết thúc (days remaining + end date)
  2. Tháng/năm dự kiến pin xuống tuổi thọ thấp (~80 % SOH)
  3. Bảng dự báo SOH cho 5 năm tới (annual projections)

The conversion key is `cycles_per_day`: how many full charge–discharge cycles the
user performs per day on average.  Typical values:
    0.3  – light user (charge every 3 days)
    0.5  – moderate  (charge every 2 days)     ← default
    1.0  – daily charger
    1.5  – heavy / always plugged in + drain

Usage (CLI):
  python battery_predict_interface_shrink100.py --cli --samples 8 --interval 1.5
  python battery_predict_interface_shrink100.py --cli --cpd 0.7
"""
import argparse
import math
import os
import sys
import threading
import time
from collections import defaultdict
from datetime import date, timedelta          # ← for time estimates

BASE_DIR = os.path.dirname(__file__)
MODELS_DIR = os.path.join(BASE_DIR, "CX2_outputs_full", "06_model_benchmarks", "models")
PREFERRED_MODEL = os.path.join(MODELS_DIR, "extra_trees_selected_features_shrink100.joblib")
ALT_MODEL       = os.path.join(MODELS_DIR, "extra_trees_selected_features.joblib")
ALT_MODEL_2     = os.path.join(MODELS_DIR, "extra_trees.joblib")
FALLBACK_CSV    = os.path.join(BASE_DIR,   "battery_cycle_level_features.csv")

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
# SOH_TRAINING_EOL : the SOH level the model was trained to predict *until*.
#   The model's RUL output = "cycles remaining until battery SOH hits this value."
#   This calibrates deg_per_cycle and MUST NOT be changed by the user at runtime.
SOH_TRAINING_EOL       = 80.0   # industry-standard training EOL (80 % SOH)

# EOL_SOH_PCT_DEFAULT : the user-facing "low health" warning threshold.
#   Defaults to 90 % so the "low health date" appears EARLIER than model EOL.
#   The user can change this interactively via the GUI spinbox.
EOL_SOH_PCT_DEFAULT    = 90.0

# ─── Optional dependency guards ──────────────────────────────────────────────
try:
    import joblib
except Exception:
    joblib = None

try:
    import wmi
except Exception:
    wmi = None

try:
    import pythoncom
except Exception:
    pythoncom = None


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


def collect_wmi_samples(n=8, interval=1.0):
    samples = []
    if wmi is None:
        return samples
    try:
        c = wmi.WMI(namespace="root\\wmi")
        for _ in range(n):
            try:
                rows = c.MonitoringBattery() if hasattr(c, 'MonitoringBattery') else []
            except Exception:
                rows = []
            if rows:
                r = rows[0]
                d = {}
                for prop in r.properties:
                    try:
                        d[prop] = getattr(r, prop)
                    except Exception:
                        d[prop] = None
                samples.append(d)
            time.sleep(interval)
    except Exception:
        return []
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
    buckets = defaultdict(list)
    for s in (samples or []):
        if not isinstance(s, dict):
            continue
        for k, v in s.items():
            try:
                if v is None:
                    continue
                buckets[k].append(float(v))
            except Exception:
                continue

    if fallback_row:
        for k, v in fallback_row.items():
            try:
                buckets[k].append(float(v))
            except Exception:
                pass

    def resolve(name):
        if name in buckets:
            return buckets[name]
        alt = name.replace('Discharge_CapacitymAh', 'Discharge_CapacitymAh')
        if alt in buckets:
            return buckets[alt]
        return []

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
                    if k in buckets and buckets[k]:
                        soh = compute_stat(buckets[k], 'mean')
                        break
            vec.append(float(soh))
            continue

        if feat == 'charge_discharge_capacity_peak_mAh':
            v = 0.0
            for k in ('charge_discharge_capacity_peak_mAh', 'peak_mAh'):
                if k in buckets and buckets[k]:
                    v = compute_stat(buckets[k], 'max')
                    break
            vec.append(float(v))
            continue

        if '_' in feat:
            base, stat = feat.rsplit('_', 1)
            vals = resolve(base) or []
            vec.append(float(compute_stat(vals, stat)))
            continue

        vals = resolve(feat)
        vec.append(float(compute_stat(vals, 'mean')))

    return vec


def load_prediction_model():
    if joblib is None:
        raise RuntimeError('joblib not available')
    if os.path.exists(PREFERRED_MODEL):
        return joblib.load(PREFERRED_MODEL), PREFERRED_MODEL
    if os.path.exists(ALT_MODEL):
        return joblib.load(ALT_MODEL), ALT_MODEL
    if os.path.exists(ALT_MODEL_2):
        return joblib.load(ALT_MODEL_2), ALT_MODEL_2
    try:
        import pandas as pd
        from sklearn.ensemble import ExtraTreesRegressor
    except Exception:
        raise RuntimeError('No model found and pandas/sklearn not available to train fallback')
    if not os.path.exists(FALLBACK_CSV):
        raise FileNotFoundError('No model and no fallback CSV')
    df = pd.read_csv(FALLBACK_CSV)
    if 'RUL_cycle' not in df.columns:
        raise RuntimeError('Fallback CSV missing target column RUL_cycle')
    X = df[[c for c in df.columns if c != 'RUL_cycle']]
    y = df['RUL_cycle']
    model = ExtraTreesRegressor(n_estimators=100, random_state=42)
    model.fit(X, y)
    return model, 'fallback_trained'


def predict_from_environment(report_path='battery-report.html', samples=8, interval=1.5):
    report = parse_battery_report(report_path)
    samples_list = collect_wmi_samples(samples, interval)
    fallback = None
    if not samples_list:
        fallback = read_fallback_csv()
    vec   = build_input_vector(report, samples_list, fallback)
    model, src = load_prediction_model()
    import numpy as np
    arr = np.array(vec, dtype=float).reshape(1, -1)
    y   = model.predict(arr)
    return float(y[0]), vec, src, report


def gui_thread_worker(report_path, samples, interval, callback):
    if pythoncom is not None:
        pythoncom.CoInitialize()
    try:
        pred, vec, src, report = predict_from_environment(report_path, samples, interval)
        callback(pred, vec, src, report)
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
                           eol_soh_pct=EOL_SOH_PCT_DEFAULT):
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

    # ── Time estimates ────────────────────────────────────────────────────────
    soh_raw     = vec[FEATURE_ORDER.index('SOH')]
    cpd         = float(args.cpd)
    eol_soh_pct = float(args.eol)
    est         = compute_time_estimates(pred, soh_raw, cpd, eol_soh_pct)
    if est:
        print(f"\n── Ước tính thời gian  (chu kỳ sạc/ngày = {cpd}) ───────────────")
        print(f"  SOH hiện tại         : {est['soh_pct']:.1f}%")
        print(f"  Tốc độ suy giảm      : {est['deg_per_cycle']:.4f}%/cycle")
        print()
        print(f"  [Kết thúc vòng đời model  — SOH ~{SOH_TRAINING_EOL:.0f}%]")
        print(f"  Số ngày còn lại      : {est['days_remaining']:,.0f} ngày  "
              f"(≈ {est['eol_years']} năm {est['eol_months']} tháng)")
        print(f"  Ngày kết thúc        : {est['eol_date'].strftime('%d/%m/%Y')}")
        print()
        print(f"  [Ngưỡng cảnh báo sớm — SOH ~{eol_soh_pct:.0f}%]")
        if est['threshold_already_crossed']:
            print(f"  ⚠️  SOH đã ở mức ≤ {eol_soh_pct:.0f}% — ngưỡng đã qua rồi")
        else:
            note = ' (ngoài vùng dự đoán model)' if est['threshold_extrapolated'] else ''
            print(f"  Thời gian còn lại    : {est['threshold_days']:,.0f} ngày  "
                  f"(≈ {est['threshold_years']} năm {est['threshold_months']} tháng){note}")
            print(f"  Ngày dự kiến         : {est['threshold_date'].strftime('%d/%m/%Y')}  "
                  f"(tháng {est['threshold_date'].strftime('%m/%Y')})")
        print("\n  Dự báo SOH 5 năm tới:")
        for p in est['projections']:
            bar_len = int(p['soh'] / 5)
            bar     = '█' * bar_len + '░' * (20 - bar_len)
            flag    = '🟢' if p['soh'] >= 90 else ('🟡' if p['soh'] >= 80 else ('🟠' if p['soh'] >= 60 else '🔴'))
            print(f"    {p['date'].strftime('%d/%m/%Y')}  {bar}  {p['soh']:5.1f}%  {flag}")
    else:
        print("\n(Không đủ dữ liệu để ước tính thời gian)")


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
    root.title('Dự đoán tuổi thọ pin')
    root.geometry('860x840')
    pad = 12
    container = ttk.Frame(root, padding=pad)
    container.pack(fill='both', expand=True)

    # ── Top card ──────────────────────────────────────────────────────────────
    top = ttk.Frame(container)
    top.pack(fill='x', pady=(0, 8))

    ttk.Label(
        top, text='Kết quả dự đoán tuổi thọ pin laptop',
        font=('Segoe UI', 14, 'bold')
    ).pack(anchor='w')

    big_font = tkfont.Font(family='Segoe UI', size=36, weight='bold')
    pred_var = tk.StringVar(value='(idle)')
    tk.Label(top, textvariable=pred_var, font=big_font, fg='#0f766e').pack(anchor='w', pady=(6, 2))

    src_var = tk.StringVar(value='Nguồn model: -')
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

    yellow_warning = tk.Frame(warn_frame, bg='#fef3c7', bd=1, relief='solid')
    yellow_lbl     = tk.Label(yellow_warning, text='', bg='#fef3c7', anchor='w', justify='left')
    yellow_lbl.pack(anchor='w', padx=8, pady=6)

    # ── Notebook (two tabs) ───────────────────────────────────────────────────
    nb = ttk.Notebook(container)
    nb.pack(fill='both', expand=True, pady=(4, 0))

    tab_time = ttk.Frame(nb, padding=10)
    nb.add(tab_time, text='⏱  Ước tính thời gian')

    tab_feat = ttk.Frame(nb, padding=8)
    nb.add(tab_feat, text='📊  Thông số đầu vào')

    # ══════════════════════════════════════════════════════════════════════════
    # Tab 1 – Time estimates
    # ══════════════════════════════════════════════════════════════════════════

    # Row 1 – Cycles-per-day
    cpd_row = ttk.Frame(tab_time)
    cpd_row.pack(fill='x', pady=(0, 4))
    ttk.Label(cpd_row, text='Chu kỳ sạc/ngày:', font=('Segoe UI', 10, 'bold')).pack(side='left')
    cpd_var = tk.DoubleVar(value=CYCLES_PER_DAY_DEFAULT)
    ttk.Spinbox(
        cpd_row, from_=0.1, to=3.0, increment=0.1,
        textvariable=cpd_var, width=6, format='%.1f',
    ).pack(side='left', padx=(6, 8))
    ttk.Label(
        cpd_row,
        text='0.3 = nhẹ  │  0.5 = vừa (mặc định)  │  1.0 = sạc mỗi ngày  │  1.5 = rất nhiều',
        foreground='#64748b', font=('Segoe UI', 8),
    ).pack(side='left')

    # Row 2 – Early-warning threshold (eol_soh_pct)
    eol_row = ttk.Frame(tab_time)
    eol_row.pack(fill='x', pady=(0, 4))
    ttk.Label(eol_row, text='Ngưỡng cảnh báo sớm (SOH %):', font=('Segoe UI', 10, 'bold')).pack(side='left')
    eol_soh_pct_var = tk.DoubleVar(value=EOL_SOH_PCT_DEFAULT)
    ttk.Spinbox(
        eol_row, from_=50.0, to=99.0, increment=5.0,
        textvariable=eol_soh_pct_var, width=6, format='%.0f',
    ).pack(side='left', padx=(6, 8))
    ttk.Label(
        eol_row,
        text=(f'Mức SOH bạn coi là "tuổi thọ thấp".  '
              f'Model EOL cố định = {SOH_TRAINING_EOL:.0f}% (trục tính tốc độ suy giảm)'),
        foreground='#64748b', font=('Segoe UI', 8),
    ).pack(side='left')

    ttk.Separator(tab_time, orient='horizontal').pack(fill='x', pady=(6, 10))

    # Section A – Model EOL
    rowA = ttk.Frame(tab_time)
    rowA.pack(fill='x', pady=(0, 6))
    ttk.Label(
        rowA,
        text=f'📅  Kết thúc vòng đời (SOH = {SOH_TRAINING_EOL:.0f}%  — điểm kết thúc của model):',
        font=('Segoe UI', 10, 'bold'),
    ).pack(anchor='w')
    eol_days_var = tk.StringVar(value='—  (chưa dự đoán)')
    ttk.Label(rowA, textvariable=eol_days_var, foreground='#0f766e',
              font=('Segoe UI', 11)).pack(anchor='w', padx=14, pady=(2, 0))

    # Section B – User threshold
    rowB = ttk.Frame(tab_time)
    rowB.pack(fill='x', pady=(0, 6))
    threshold_title_var = tk.StringVar(value=f'🔴  Thời điểm SOH xuống còn {EOL_SOH_PCT_DEFAULT:.0f}% (cảnh báo sớm):')
    ttk.Label(rowB, textvariable=threshold_title_var,
              font=('Segoe UI', 10, 'bold')).pack(anchor='w')
    threshold_var = tk.StringVar(value='—  (chưa dự đoán)')
    ttk.Label(rowB, textvariable=threshold_var, foreground='#b45309',
              font=('Segoe UI', 11, 'bold')).pack(anchor='w', padx=14, pady=(2, 0))

    ttk.Separator(tab_time, orient='horizontal').pack(fill='x', pady=(6, 10))

    # 5-year projection table
    ttk.Label(
        tab_time, text='📈  Dự báo SOH trong 5 năm tới:',
        font=('Segoe UI', 10, 'bold')
    ).pack(anchor='w', pady=(0, 4))

    proj_cols = ('offset', 'yr_date', 'soh', 'status')
    proj_tree = ttk.Treeview(tab_time, columns=proj_cols, show='headings', height=5)
    proj_tree.heading('offset',  text='+Năm')
    proj_tree.heading('yr_date', text='Ngày')
    proj_tree.heading('soh',     text='SOH (%)')
    proj_tree.heading('status',  text='Trạng thái')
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
            f'ℹ️  Tốc độ suy giảm được hiệu chỉnh dựa trên điểm EOL của model (SOH = {SOH_TRAINING_EOL:.0f}%).\n'
            f'    Ngưỡng cảnh báo sớm chỉ thay đổi MỐC THỜI GIAN, không thay đổi tốc độ suy giảm.\n'
            f'    Tuổi thọ thực tế có thể thấp hơn nếu pin suy giảm nhanh hơn ở giai đoạn cuối.'
        ),
        foreground='#64748b', font=('Segoe UI', 8), justify='left',
    ).pack(anchor='w', pady=(8, 0))

    # ══════════════════════════════════════════════════════════════════════════
    # Tab 2 – Feature table (original content, moved to tab)
    # ══════════════════════════════════════════════════════════════════════════

    ttk.Label(
        tab_feat, text='Thông số đầu vào đã lấy từ pin',
        font=('Segoe UI', 12, 'bold')
    ).pack(anchor='w')

    feat_cols = ('param', 'value')
    tree = ttk.Treeview(tab_feat, columns=feat_cols, show='headings', height=16)
    tree.heading('param', text='Thông số')
    tree.heading('value', text='Giá trị')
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
        """Read last_state + cpd_var + eol_soh_pct_var → repopulate Tab 1 widgets.
        Called after every prediction AND whenever either spinbox changes.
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

        try:
            eol_pct = float(eol_soh_pct_var.get())
            if not (1.0 <= eol_pct <= 100.0):
                eol_pct = EOL_SOH_PCT_DEFAULT
        except Exception:
            eol_pct = EOL_SOH_PCT_DEFAULT

        # Update the section-B title to reflect current spinbox value
        threshold_title_var.set(
            f'🔴  Thời điểm SOH xuống còn {eol_pct:.0f}% (cảnh báo sớm):'
        )

        est = compute_time_estimates(pred, soh_raw, cpd, eol_pct)

        if est is None:
            eol_days_var.set('Không đủ dữ liệu để tính')
            threshold_var.set('—')
            for item in proj_tree.get_children():
                proj_tree.delete(item)
            return

        # ── Section A: Model EOL ──────────────────────────────────────────────
        eol_days_var.set(
            f"{est['days_remaining']:,.0f} ngày  "
            f"(≈ {est['eol_years']} năm {est['eol_months']} tháng)  "
            f"—  đến ngày {est['eol_date'].strftime('%d/%m/%Y')}"
        )

        # ── Section B: User threshold ─────────────────────────────────────────
        if est['threshold_already_crossed']:
            threshold_var.set(
                f'⚠️  SOH hiện tại đã ≤ {eol_pct:.0f}% — ngưỡng cảnh báo đã qua rồi'
            )
        else:
            extra_note = '  ⚠️ (ngoài vùng model, dự đoán kém chính xác hơn)' \
                         if est['threshold_extrapolated'] else ''
            threshold_var.set(
                f"Dự kiến: Tháng {est['threshold_date'].strftime('%m/%Y')}  "
                f"({est['threshold_years']} năm {est['threshold_months']} tháng nữa)"
                f"{extra_note}"
            )

        # ── 5-year table ──────────────────────────────────────────────────────
        for item in proj_tree.get_children():
            proj_tree.delete(item)

        for i, p in enumerate(est['projections']):
            sv = p['soh']
            if sv >= 90:
                tag, emoji, label = 'good', '🟢', 'Tốt'
            elif sv >= 80:
                tag, emoji, label = 'ok',   '🟡', 'Bình thường'
            elif sv >= 60:
                tag, emoji, label = 'warn', '🟠', 'Đang xuống cấp – theo dõi'
            else:
                tag, emoji, label = 'bad',  '🔴', 'Cần xem xét thay pin'

            proj_tree.insert('', 'end', tags=(tag,), values=(
                f'+{i + 1} năm',
                p['date'].strftime('%d/%m/%Y'),
                f'{sv:.1f}%',
                f'{emoji}  {label}',
            ))

    # Auto-refresh whenever either spinbox changes
    cpd_var.trace_add('write', refresh_time_display)
    eol_soh_pct_var.trace_add('write', refresh_time_display)

    # ══════════════════════════════════════════════════════════════════════════
    # on_result  (called from background thread via gui_thread_worker)
    # ══════════════════════════════════════════════════════════════════════════

    def on_result(pred, vec, src, report):
        # ── Top card ──────────────────────────────────────────────────────────
        pred_var.set(f'{pred:.2f} cycles')
        src_var.set(f'Nguồn model: {os.path.basename(src)}')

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
                    '⚠️  CẢNH BÁO: SOH > 100% – Full charge capacity > Design capacity.\n'
                    '    Battery report có thể sai hoặc WMI trả về dữ liệu không đúng scale.'
                )
            )
            red_warning.pack(fill='x', pady=(0, 6))
        else:
            red_warning.pack_forget()

        try:
            dmax = vec[FEATURE_ORDER.index('Discharge_CapacitymAh_max')]
            if dmax < 10_000:
                yellow_lbl.config(
                    text=(
                        f'ℹ️  GHI CHÚ: Discharge_CapacitymAh_max = {dmax:.2f} '
                        f'(rất nhỏ so với dữ liệu huấn luyện ~25,000).\n'
                        f'    Tăng --samples lên 15–20 và --interval lên 3–5 giây để cải thiện độ chính xác.'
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
            tree.insert('', 'end', values=(name, f'{val:.4f}'))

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
        yellow_warning.pack_forget()
        t = threading.Thread(
            target=gui_thread_worker,
            args=(args.report, args.samples, args.interval, on_result),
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
                   help='Path to Windows battery-report HTML')
    p.add_argument('--samples',  type=int,   default=8,
                   help='Number of WMI samples to collect')
    p.add_argument('--interval', type=float, default=1.5,
                   help='Seconds between WMI samples')
    p.add_argument('--cpd',      type=float, default=CYCLES_PER_DAY_DEFAULT,
                   help='Cycles per day (CLI time-estimate only; GUI has a live spinbox)')
    p.add_argument('--eol',      type=float, default=EOL_SOH_PCT_DEFAULT,
                   help=f'Early-warning SOH threshold %% (default {EOL_SOH_PCT_DEFAULT:.0f}; GUI has a live spinbox)')
    args = p.parse_args()

    if args.cli:
        run_cli(args)
    else:
        run_gui(args)


if __name__ == '__main__':
    main()
