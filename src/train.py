"""Train on data/train_test.csv, predict data/validation.csv and the December chart rows.

    python src/train.py

Writes (relative to the repo root):
    validation_predictions.csv                 load_id,predicted_rate   (12,000 rows)
    data/december_chart_inputs.csv             December rows with predicted_rate filled in
    outputs/model_summary.json
Then run the provided scorer (see README).
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from freight import features as F  # noqa: E402
from freight.model import FreightRateModel, ModelConfig  # noqa: E402


def december_rows(template: pd.DataFrame, train: pd.DataFrame, val: pd.DataFrame, mi_day: pd.Series) -> pd.DataFrame:
    """Attach coordinates + the same-day market_index to the fixed December chart rows."""
    cities = pd.concat(
        [
            train[["pickup", "pickup_lat", "pickup_lon"]].rename(columns=lambda c: c.replace("pickup", "city")),
            train[["delivery", "delivery_lat", "delivery_lon"]].rename(columns=lambda c: c.replace("delivery", "city")),
        ]
    ).drop_duplicates("city").set_index("city")
    d = template.copy()
    d["date"] = pd.to_datetime(d["date"])
    for role in ["pickup", "delivery"]:
        d[f"{role}_lat"] = d[role].map(cities["city_lat"])
        d[f"{role}_lon"] = d[role].map(cities["city_lon"])
    d["market_index"] = d["date"].map(mi_day)  # daily market level from validation features
    if d[["pickup_lat", "delivery_lat", "market_index"]].isna().any().any():
        raise ValueError("could not resolve coordinates / market_index for the December rows")
    return d


def main() -> None:
    train = F.load_frame(ROOT / "data" / "train_test.csv")
    val = F.load_frame(ROOT / "data" / "validation.csv")
    template = pd.read_csv(ROOT / "data" / "validation_predictions_template.csv")
    dec_template = pd.read_csv(ROOT / "data" / "december_chart_inputs.csv")

    mi_day = F.daily_market_index(train, val)
    model = FreightRateModel(ModelConfig()).fit(train, mi_day)
    print(f"trained on {int(model.keep_.sum()):,} clean rows; {model.n_outliers_} label outliers removed; "
          f"clean residual sigma = {model.resid_sd_:.4f}")

    # --- 12,000 validation predictions -------------------------------------------------
    pred = pd.Series(model.predict(val), index=val["load_id"])
    out = template[["load_id"]].copy()
    out["predicted_rate"] = out["load_id"].map(pred).round(2)
    assert out["predicted_rate"].notna().all() and (out["predicted_rate"] > 0).all() and len(out) == 12_000
    out.to_csv(ROOT / "validation_predictions.csv", index=False)

    # --- 31 fixed December rows -----------------------------------------------------------
    dec = december_rows(dec_template, train, val, mi_day)
    dec_pred = model.predict(dec)
    completed = dec_template.copy()
    completed["predicted_rate"] = np.round(dec_pred, 2)
    completed.to_csv(ROOT / "data" / "december_chart_inputs.csv", index=False)  # filled in place, as the README asks
    out_dir = ROOT / "outputs"
    out_dir.mkdir(exist_ok=True)
    completed.to_csv(out_dir / "december_predictions.csv", index=False)  # committed copy (data/ is not)

    summary = {
        "n_train_rows": int(len(train)),
        "n_label_outliers_removed": model.n_outliers_,
        "clean_residual_sigma_log": round(model.resid_sd_, 4),
        "lane_shrinkage_k": round(float(model.lane_shrink_k_), 2),
        "validation_pred_mean": float(out["predicted_rate"].mean()),
        "validation_pred_min": float(out["predicted_rate"].min()),
        "validation_pred_max": float(out["predicted_rate"].max()),
        "december_min": float(completed["predicted_rate"].min()),
        "december_max": float(completed["predicted_rate"].max()),
    }
    (out_dir / "model_summary.json").write_text(json.dumps(summary, indent=2))
    print(json.dumps(summary, indent=2))


if __name__ == "__main__":
    main()
