"""Battery prediction interface (shrink100 copy)

Loads `extra_trees_selected_features_shrink100.joblib` (preferred) or falls back to
`extra_trees_selected_features.joblib` / `extra_trees.joblib` or trains a small ExtraTrees model from
`battery_cycle_level_features.csv`. Provides CLI mode and a minimal Tkinter
GUI that runs prediction in a background thread (with pythoncom init).

Usage (CLI):
  python battery_predict_interface_shrink100.py --cli --samples 8 --interval 1.5
"""
import argparse
import json
import math
import os
import sys
import threading
import time
from collections import defaultdict

BASE_DIR = os.path.dirname(__file__)
MODELS_DIR = os.path.join(BASE_DIR, "CX2_outputs_full", "06_model_benchmarks", "models")
PREFERRED_MODEL = os.path.join(MODELS_DIR, "extra_trees_selected_features_shrink100.joblib")
ALT_MODEL = os.path.join(MODELS_DIR, "extra_trees_selected_features.joblib")
ALT_MODEL_2 = os.path.join(MODELS_DIR, "extra_trees.joblib")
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
    # map available numeric readings into the 18-feature vector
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
        # try multiple keys used in CSV/WMI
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
            full = report.get('full_mWh')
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

        # pattern: base_stat
        if '_' in feat:
            base, stat = feat.rsplit('_', 1)
            vals = resolve(base) or []
            vec.append(float(compute_stat(vals, stat)))
            continue

        # default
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
    # fallback: train a tiny ExtraTrees on CSV if available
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
    vec = build_input_vector(report, samples_list, fallback)
    model, src = load_prediction_model()
    import numpy as np
    arr = np.array(vec, dtype=float).reshape(1, -1)
    y = model.predict(arr)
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


def run_cli(args):
    pred, vec, src, report = predict_from_environment(args.report, args.samples, args.interval)
    print('Prediction (cycles):', pred)
    print('Model source:', src)
    if report.get('cycle_count') is not None:
        print('Cycle count:', report.get('cycle_count'))


def run_gui(args):
    try:
        import tkinter as tk
        from tkinter import ttk
        import tkinter.font as tkfont
    except Exception:
        print('Tkinter not available; run with --cli instead')
        return

    root = tk.Tk()
    root.title('Dự đoán tuổi thọ pin')
    root.geometry('820x640')
    pad = 12
    container = ttk.Frame(root, padding=pad)
    container.pack(fill='both', expand=True)

    # Top card
    top = ttk.Frame(container)
    top.pack(fill='x', pady=(0, 8))
    title = ttk.Label(top, text='Kết quả dự đoán tuổi thọ pin laptop', font=('Segoe UI', 14, 'bold'))
    title.pack(anchor='w')

    big_font = tkfont.Font(family='Segoe UI', size=36, weight='bold')
    pred_var = tk.StringVar(value='(idle)')
    pred_lbl = tk.Label(top, textvariable=pred_var, font=big_font, fg='#0f766e')
    pred_lbl.pack(anchor='w', pady=(6, 2))

    src_var = tk.StringVar(value='Nguồn model: -')
    src_lbl = ttk.Label(top, textvariable=src_var, foreground='#475569')
    src_lbl.pack(anchor='w')

    badges_frame = ttk.Frame(top)
    badges_frame.pack(anchor='w', pady=(8, 0))
    cycle_badge = tk.Label(badges_frame, text='Cycle count: -', bg='#e2e8f0', padx=8, pady=4)
    cycle_badge.pack(side='left', padx=(0, 8))
    peak_badge = tk.Label(badges_frame, text='Peak capacity: -', bg='#e2e8f0', padx=8, pady=4)
    peak_badge.pack(side='left')

    # Warnings
    warn_frame = ttk.Frame(container)
    warn_frame.pack(fill='x', pady=(4, 8))

    red_warning = tk.Frame(warn_frame, bg='#fee2e2', bd=1, relief='solid')
    red_warning.pack(fill='x', pady=(0, 6))
    red_lbl = tk.Label(red_warning, text='')
    red_lbl.pack(anchor='w', padx=8, pady=6)

    yellow_warning = tk.Frame(warn_frame, bg='#fef3c7', bd=1, relief='solid')
    yellow_warning.pack(fill='x')
    yellow_lbl = tk.Label(yellow_warning, text='')
    yellow_lbl.pack(anchor='w', padx=8, pady=6)

    # Feature table
    card = ttk.Frame(container)
    card.pack(fill='both', expand=True)
    ft_title = ttk.Label(card, text='Thông số đầu vào đã lấy từ pin', font=('Segoe UI', 12, 'bold'))
    ft_title.pack(anchor='w')

    cols = ('param', 'value')
    tree = ttk.Treeview(card, columns=cols, show='headings', height=12)
    tree.heading('param', text='Thông số')
    tree.heading('value', text='Giá trị')
    tree.column('param', width=300, anchor='w')
    tree.column('value', width=180, anchor='w')
    vsb = ttk.Scrollbar(card, orient='vertical', command=tree.yview)
    tree.configure(yscrollcommand=vsb.set)
    tree.pack(side='left', fill='both', expand=True, padx=(0,4), pady=8)
    vsb.pack(side='left', fill='y', pady=8)

    def on_result(pred, vec, src, report):
        pred_var.set(f'{pred:.2f} cycles')
        src_var.set(f'Nguồn model: {os.path.basename(src)}')
        cycle = report.get('cycle_count')
        if cycle is not None:
            cycle_badge.config(text=f'Cycle count: {cycle:.0f}')
        # peak from features
        try:
            idx_peak = FEATURE_ORDER.index('charge_discharge_capacity_peak_mAh')
            peak = vec[idx_peak]
            peak_badge.config(text=f'Peak capacity: {peak:.2f} mAh')
        except Exception:
            peak_badge.config(text='Peak capacity: -')

        # Warnings
        soh = None
        try:
            soh_idx = FEATURE_ORDER.index('SOH')
            soh = vec[soh_idx]
        except Exception:
            soh = None
        if soh is not None and soh > 100:
            red_lbl.config(text='⚠️ CANH BÁO: SOH > 100% - Điều này là bất thường. Full charge capacity > Design capacity. Battery report có thể sai.')
            red_warning.pack(fill='x', pady=(0,6))
        else:
            red_warning.forget()

        # small discharge capacity note
        try:
            dmax_idx = FEATURE_ORDER.index('Discharge_CapacitymAh_max')
            dmax = vec[dmax_idx]
            if dmax < 10000:
                yellow_lbl.config(text=f'ℹ️ GHI CHÚ: Discharge_CapacitymAh_max = {dmax:.2f} (rất nhỏ so với dữ liệu huấn luyện ~25,000).\nTăng số mẫu lên 15-20 và khoảng cách lên 3-5 giây để cải thiện độ chính xác.')
                yellow_warning.pack(fill='x')
            else:
                yellow_warning.forget()
        except Exception:
            yellow_warning.forget()

        # populate feature table
        for r in tree.get_children():
            tree.delete(r)
        for name, val in zip(FEATURE_ORDER, vec):
            tree.insert('', 'end', values=(name, f'{val:.4f}'))

    def on_click():
        pred_var.set('Running...')
        red_warning.forget()
        yellow_warning.forget()
        t = threading.Thread(target=gui_thread_worker, args=(args.report, args.samples, args.interval, on_result), daemon=True)
        t.start()

    btn = ttk.Button(container, text='Predict', command=on_click)
    btn.pack(pady=(6,10))
    root.mainloop()


def main():
    p = argparse.ArgumentParser()
    p.add_argument('--cli', action='store_true')
    p.add_argument('--report', default='battery-report.html')
    p.add_argument('--samples', type=int, default=8)
    p.add_argument('--interval', type=float, default=1.5)
    args = p.parse_args()
    if args.cli:
        run_cli(args)
    else:
        run_gui(args)


if __name__ == '__main__':
    main()
