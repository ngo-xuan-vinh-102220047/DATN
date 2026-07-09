from __future__ import annotations

from sklearn.ensemble import RandomForestRegressor

from _common import evaluate, load_prepared_data, save_and_print_predictions, save_model_artifact


MODEL_NAME = "random_forest"


def main() -> None:
    data = load_prepared_data()

    x_train = data.train_df[data.feature_cols]
    y_train = data.train_df["RUL_cycle"]
    x_val = data.val_df[data.feature_cols]
    y_val = data.val_df["RUL_cycle"]
    x_test = data.test_df[data.feature_cols]
    y_test = data.test_df["RUL_cycle"]

    model = RandomForestRegressor(n_estimators=300, random_state=42, n_jobs=-1)
    model.fit(x_train, y_train)

    val_pred = model.predict(x_val)
    test_pred = model.predict(x_test)

    val_metrics = evaluate(y_val, val_pred)
    test_metrics = evaluate(y_test, test_pred)

    print(f"=== {MODEL_NAME} ===")
    print("Validation metrics:", val_metrics)
    print("Test metrics:", test_metrics)

    save_and_print_predictions(MODEL_NAME, data.test_df, test_pred)
    save_model_artifact(MODEL_NAME, model, data.feature_cols, val_metrics, test_metrics)


if __name__ == "__main__":
    main()
