from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path

import joblib
import pandas as pd
from sklearn.metrics import mean_absolute_error, mean_squared_error, r2_score


@dataclass
class DataBundle:
    train_df: pd.DataFrame
    val_df: pd.DataFrame
    test_df: pd.DataFrame
    feature_cols: list[str]


def ensure_project_root() -> Path:
    root_dir = Path(__file__).resolve().parent.parent
    return root_dir


def load_prepared_data() -> DataBundle:
    root_dir = ensure_project_root()

    import sys

    if str(root_dir) not in sys.path:
        sys.path.insert(0, str(root_dir))

    from cx2_full_pipeline import DIR_TS, assign_split_by_battery_cycle_count, clean_and_scale

    ts_path = DIR_TS / "cx2_timeseries_lagged.csv"
    if not ts_path.exists():
        raise FileNotFoundError(f"Missing input file: {ts_path}")

    ts_df = pd.read_csv(ts_path)
    ts_split_df, _ = assign_split_by_battery_cycle_count(ts_df, ratios=(0.7, 0.15, 0.15))
    scaled_df, feature_cols = clean_and_scale(ts_split_df)

    train_df = scaled_df[scaled_df["split"] == "train"].copy()
    val_df = scaled_df[scaled_df["split"] == "val"].copy()
    test_df = scaled_df[scaled_df["split"] == "test"].copy()

    return DataBundle(train_df=train_df, val_df=val_df, test_df=test_df, feature_cols=feature_cols)


def evaluate(y_true, y_pred) -> dict[str, float]:
    return {
        "mae": float(mean_absolute_error(y_true, y_pred)),
        "rmse": float(mean_squared_error(y_true, y_pred) ** 0.5),
        "r2": float(r2_score(y_true, y_pred)),
    }


def save_and_print_predictions(model_name: str, test_df: pd.DataFrame, y_pred) -> None:
    root_dir = ensure_project_root()
    out_dir = root_dir / "CX2_outputs_full" / "06_model_benchmarks" / "predictions"
    out_dir.mkdir(parents=True, exist_ok=True)

    pred_df = test_df[["battery_id", "Cycle_Index", "RUL_cycle"]].copy()
    pred_df["prediction"] = y_pred
    pred_df["abs_error"] = (pred_df["RUL_cycle"] - pred_df["prediction"]).abs()

    out_path = out_dir / f"{model_name}_test_predictions_manual.csv"
    pred_df.to_csv(out_path, index=False, encoding="utf-8-sig")

    print(f"Saved predictions: {out_path}")
    print("Top 20 prediction rows:")
    print(pred_df.head(20).to_string(index=False))


def save_model_artifact(
    model_name: str,
    model,
    feature_cols: list[str],
    val_metrics: dict[str, float],
    test_metrics: dict[str, float],
) -> None:
    root_dir = ensure_project_root()
    model_dir = root_dir / "CX2_outputs_full" / "06_model_benchmarks" / "models"
    model_dir.mkdir(parents=True, exist_ok=True)

    model_path = model_dir / f"{model_name}.joblib"
    meta_path = model_dir / f"{model_name}.metadata.json"

    payload = {
        "model_name": model_name,
        "feature_cols": feature_cols,
        "feature_count": len(feature_cols),
        "val_metrics": val_metrics,
        "test_metrics": test_metrics,
    }

    joblib.dump(model, model_path)
    with open(meta_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    print(f"Saved model artifact: {model_path}")
    print(f"Saved model metadata: {meta_path}")
