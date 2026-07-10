from pathlib import Path
import joblib
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from sklearn.metrics import mean_absolute_error, mean_squared_error, r2_score
import sys

ROOT = Path(__file__).resolve().parent.parent
MODELS_DIR = ROOT / 'CX2_outputs_full' / '06_model_benchmarks' / 'models'
MODEL_PATHS = {
    'n300': MODELS_DIR / 'extra_trees.joblib',
    'n100': MODELS_DIR / 'extra_trees_selected_features_shrink100.joblib',
    'n50' : MODELS_DIR / 'extra_trees_selected_features_shrink50.joblib',
}
OUT_DIR = ROOT / 'app' / 'visualizations'
OUT_DIR.mkdir(parents=True, exist_ok=True)

if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
from cx2_model_runs._common import load_prepared_data

print('Loading prepared data...')
data = load_prepared_data()
X_test = data.test_df[data.feature_cols]
y_test = data.test_df['RUL_cycle']
print('Test rows', len(X_test))

results = {}
for name, path in MODEL_PATHS.items():
    print('Loading', name, path)
    if not path.exists():
        print('Missing', path)
        continue
    model = joblib.load(path)
    # try to load metadata for feature ordering
    meta_path = Path(str(path)).with_suffix('.metadata.json')
    if meta_path.exists():
        import json
        with open(meta_path, 'r', encoding='utf-8') as f:
            meta = json.load(f)
        feature_cols = meta.get('feature_cols', None)
        if feature_cols is not None:
            X_for_pred = X_test[feature_cols]
        else:
            X_for_pred = X_test
    else:
        X_for_pred = X_test
    preds = model.predict(X_for_pred)
    mae = mean_absolute_error(y_test, preds)
    rmse = float(mean_squared_error(y_test, preds) ** 0.5)
    r2 = r2_score(y_test, preds)
    results[name] = {'preds': preds, 'mae': float(mae), 'rmse': float(rmse), 'r2': float(r2)}
    print(name, 'MAE', mae, 'RMSE', rmse, 'R2', r2)

summary = pd.DataFrame([{'model':k, 'mae':v['mae'], 'rmse':v['rmse'], 'r2':v['r2']} for k,v in results.items()])
summary.to_csv(OUT_DIR / 'models_comparison_metrics.csv', index=False, encoding='utf-8-sig')
print('Wrote metrics to', OUT_DIR / 'models_comparison_metrics.csv')

plt.style.use('default')
fig, axes = plt.subplots(2, max(1,len(results)), figsize=(6*max(1,len(results)), 10))
if len(results)==1:
    axes = np.array(axes).reshape(2,1)
for i, (k,v) in enumerate(results.items()):
    preds = np.array(v['preds']).ravel()
    axes[0, i].scatter(y_test, preds, s=8, alpha=0.6)
    axes[0, i].plot([y_test.min(), y_test.max()], [y_test.min(), y_test.max()], 'r--')
    axes[0, i].set_title(f'True vs Pred ({k})')
    axes[0, i].set_xlabel('True RUL')
    axes[0, i].set_ylabel('Predicted RUL')
    errs = preds - y_test.values
    axes[1, i].hist(errs, bins=50, density=False, alpha=0.8)
    axes[1, i].set_title(f'Error histogram ({k}) — MAE={v["mae"]:.2f}')
    axes[1, i].set_xlabel('Prediction error (pred - true)')

plt.tight_layout()
fig_path = OUT_DIR / 'models_comparison_plots.png'
fig.savefig(fig_path, dpi=150)
print('Saved plot to', fig_path)
