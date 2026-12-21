"""Time-forward validation of the freight-rate model (everything reported in the write-up).

    python src/validate.py

Split design
------------
validation.csv is the *future* (Nov-Dec 2025) relative to train_test.csv (Jan-Oct 2025), so a
random K-fold split would leak the future into training and overstate accuracy. We instead use
expanding-window forward chaining with a two-month horizon (the same distance as Nov-Dec lies
beyond the end of training), stepping one month at a time:

    fold 1: train Jan-Jun   -> test Jul-Aug
    fold 2: train Jan-Jul   -> test Aug-Sep
    fold 3: train Jan-Aug   -> test Sep-Oct      (closest analogue of the real task)

Metrics are reported on (a) "clean" rows - the label outliers (random x3.3 / x0.29 corruption,
see report) are excluded with a mask built from each fold's fitted model (no future leakage) -
and (b) all rows.

Writes outputs/cv_results.csv, outputs/cv_summary.csv, outputs/cold_start.csv,
outputs/random_kfold_contrast.csv, outputs/december_sensitivity.csv
"""
from __future__ import annotations

import sys
import warnings
from pathlib import Path

import lightgbm as lgb
import numpy as np
import pandas as pd

warnings.filterwarnings("ignore")
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from freight import features as F  # noqa: E402
from freight.model import FreightRateModel, ModelConfig  # noqa: E402
from train import december_rows  # noqa: E402

OUT = ROOT / "outputs"
OUT.mkdir(exist_ok=True)

FOLDS = [("2025-06-30", "2025-07-01", "2025-08-31"),
         ("2025-07-31", "2025-08-01", "2025-09-30"),
         ("2025-08-31", "2025-09-01", "2025-10-31")]
CLEAN_THRESHOLD = 0.25
DIST_BANDS = [0, 100, 200, 300, 450, 600, 800, 1000, 1300, 1600, 2000, 2500, 4000]


def metrics(pred: np.ndarray, true: np.ndarray) -> dict:
    e = pred - true
    return dict(MAE=np.mean(np.abs(e)), RMSE=np.sqrt(np.mean(e ** 2)),
                MAPE=100 * np.mean(np.abs(e) / true), MedAPE=100 * np.median(np.abs(e) / true),
                Bias_pct=100 * np.mean(e / true))


# ------------------------------------------------------------------------------ baselines
def raw_matrix(df: pd.DataFrame, mi: pd.Series, wmed: float, with_quote: bool) -> pd.DataFrame:
    c = F.clean_frame(df, mi, wmed)
    X = pd.DataFrame({
        "distance": c["distance"], "weight": c["weight"],
        "equipment": pd.Categorical(c["equipment"], categories=F.EQUIPMENT_LEVELS).codes,
        "pickup_lat": c["pickup_lat"], "pickup_lon": c["pickup_lon"],
        "delivery_lat": c["delivery_lat"], "delivery_lon": c["delivery_lon"],
        "market_index": c["market_index"], "dow": c["date"].dt.dayofweek})
    if with_quote:
        X["quote_signal"] = c["quote_signal"]
    return X


def fit_predict_lgbm(dtr, dte, keep, mi, with_quote):
    wmed = float(dtr["weight"].abs().median())
    y = np.log(dtr["posted_rate"] / dtr["distance"]).to_numpy()
    m = lgb.LGBMRegressor(n_estimators=600, learning_rate=0.04, num_leaves=31, min_child_samples=30,
                          subsample=0.8, subsample_freq=1, colsample_bytree=0.8, verbose=-1, random_state=0)
    m.fit(raw_matrix(dtr, mi, wmed, with_quote)[keep], y[keep])
    return dte["distance"].to_numpy() * np.exp(m.predict(raw_matrix(dte, mi, wmed, with_quote)))


def fit_predict_naive(dtr, dte, keep):
    y = np.log(dtr["posted_rate"] / dtr["distance"])
    band_tr = pd.cut(dtr["distance"], DIST_BANDS)
    med = pd.DataFrame({"e": dtr["equipment"], "b": band_tr, "y": y})[keep].groupby(["e", "b"], observed=True)["y"].median()
    band_te = pd.cut(dte["distance"], DIST_BANDS)
    p = [med.get((e, b), y[keep].median()) for e, b in zip(dte["equipment"], band_te)]
    return dte["distance"].to_numpy() * np.exp(np.array(p))


# ----------------------------------------------------------------------------- experiments
ABLATIONS = {
    "Final model": ModelConfig(),
    "  - no LightGBM stage 2": ModelConfig(use_stage2=False),
    "  - no lane effects": ModelConfig(use_lane_effect=False),
    "  + weekday dummies": ModelConfig(use_dow=True),
    "  - no quarter-end ramp": ModelConfig(use_ramp=False),
    "  - no drift term": ModelConfig(use_drift=False),
    "  - no ramp, no drift": ModelConfig(use_ramp=False, use_drift=False),
}


def run_cv(train: pd.DataFrame, mi: pd.Series) -> pd.DataFrame:
    rows = []
    for tr_end, te_start, te_end in FOLDS:
        dtr = train[train["date"] <= tr_end]
        dte = train[(train["date"] >= te_start) & (train["date"] <= te_end)]
        true = dte["posted_rate"].to_numpy()

        final = FreightRateModel(ModelConfig()).fit(dtr, mi)
        keep = final.keep_
        resid = np.log(true / dte["distance"].to_numpy()) - final.predict_log_rpm(dte)
        clean = np.abs(resid) < CLEAN_THRESHOLD

        preds = {
            "Naive: median rate/mile by equipment x distance band": fit_predict_naive(dtr, dte, keep),
            "LightGBM, raw features incl. quote_signal": fit_predict_lgbm(dtr, dte, keep, mi, True),
            "LightGBM, raw features, no quote_signal": fit_predict_lgbm(dtr, dte, keep, mi, False),
        }
        for name, cfg in ABLATIONS.items():
            m = final if name == "Final model" else FreightRateModel(cfg).fit(dtr, mi)
            preds[name] = m.predict(dte)

        for name, p in preds.items():
            c, a = metrics(p[clean], true[clean]), metrics(p, true)
            rows.append(dict(fold=f"{te_start[:7]}..{te_end[:7]}", model=name, n_test=len(dte), n_clean=int(clean.sum()),
                             **{f"{k}_clean": v for k, v in c.items()}, MAE_all=a["MAE"], RMSE_all=a["RMSE"], MAPE_all=a["MAPE"]))
    return pd.DataFrame(rows)


def run_cold_start(train: pd.DataFrame, mi: pd.Series, reps: int = 4) -> pd.DataFrame:
    """Hold out 8 cities (as 8 validation cities are absent from training) and test the geographic fallback."""
    cities = sorted(set(train["pickup"]) | set(train["delivery"]))
    rng = np.random.default_rng(7)
    tr_end, te_start, te_end = FOLDS[-1]
    res: dict[str, list] = {}
    for _ in range(reps):
        hold = list(rng.choice(cities, 8, replace=False))
        dte = train[(train["date"] >= te_start) & (train["date"] <= te_end)]
        dte = dte[dte["pickup"].isin(hold) | dte["delivery"].isin(hold)]
        true = dte["posted_rate"].to_numpy()
        clean: np.ndarray | None = None
        for name, cfg, seen in [("Cities seen in training (upper bound)", ModelConfig(), True),
                                ("Unseen cities, geographic fallback (final)", ModelConfig(), False),
                                ("Unseen cities, no fallback (city effect = 0)", ModelConfig(geo_neighbours=0), False)]:
            dtr = train[train["date"] <= tr_end]
            if not seen:
                dtr = dtr[~(dtr["pickup"].isin(hold) | dtr["delivery"].isin(hold))]
            m = FreightRateModel(cfg).fit(dtr, mi)
            if clean is None:  # evaluate all 3 variants on the same clean mask from the seen-cities model
                clean = np.abs(np.log(true / dte["distance"].to_numpy()) - m.predict_log_rpm(dte)) < CLEAN_THRESHOLD
            res.setdefault(name, []).append(metrics(m.predict(dte)[clean], true[clean]))
    return pd.DataFrame({k: pd.DataFrame(v).mean() for k, v in res.items()}).T[["MAE", "MAPE"]].round(3)


def run_random_kfold(train: pd.DataFrame, mi: pd.Series) -> pd.DataFrame:
    """Contrast only: what a shuffled 5-fold split would have reported (it leaks the future)."""
    from sklearn.model_selection import KFold

    rows = []
    for a, b in KFold(5, shuffle=True, random_state=0).split(train):
        dtr, dte = train.iloc[a], train.iloc[b]
        true = dte["posted_rate"].to_numpy()
        final = FreightRateModel(ModelConfig()).fit(dtr, mi)
        clean = np.abs(np.log(true / dte["distance"].to_numpy()) - final.predict_log_rpm(dte)) < CLEAN_THRESHOLD
        preds = {"Final model": final.predict(dte),
                 "LightGBM, raw features incl. quote_signal": fit_predict_lgbm(dtr, dte, final.keep_, mi, True),
                 "LightGBM, raw features, no quote_signal": fit_predict_lgbm(dtr, dte, final.keep_, mi, False)}
        for name, p in preds.items():
            rows.append(dict(model=name, **metrics(p[clean], true[clean])))
    return pd.DataFrame(rows).groupby("model", sort=False).mean()[["MAE", "MAPE"]].round(3)


def december_sensitivity(train: pd.DataFrame, val: pd.DataFrame, mi: pd.Series) -> pd.DataFrame:
    tmpl = pd.read_csv(ROOT / "data" / "december_chart_inputs.csv").drop(columns="predicted_rate", errors="ignore")
    dec = december_rows(tmpl, train, val, mi)
    out = {name: FreightRateModel(cfg).fit(train, mi).predict(dec) for name, cfg in ABLATIONS.items()
           if name in ("Final model", "  - no quarter-end ramp", "  - no drift term", "  - no ramp, no drift")}
    D = pd.DataFrame(out, index=dec["date"].dt.strftime("%Y-%m-%d"))
    D.columns = [c.strip("- ").strip() for c in D.columns]
    return D


def main() -> None:
    train = F.load_frame(ROOT / "data" / "train_test.csv")
    val = F.load_frame(ROOT / "data" / "validation.csv")
    mi = F.daily_market_index(train, val)
    pd.set_option("display.width", 250)
    pd.set_option("display.max_columns", 30)

    cv = run_cv(train, mi)
    cv.to_csv(OUT / "cv_results.csv", index=False)
    order = list(dict.fromkeys(cv["model"]))
    summ = cv.groupby("model", sort=False)[["MAE_clean", "RMSE_clean", "MAPE_clean", "MedAPE_clean", "MAE_all", "MAPE_all"]].mean().loc[order]
    summ["MAPE_clean_fold3"] = cv[cv["fold"].str.startswith("2025-09")].set_index("model")["MAPE_clean"].loc[order]
    summ.round(3).to_csv(OUT / "cv_summary.csv")
    print("\n=== forward-chaining CV, mean of 3 folds (clean = label outliers excluded) ===")
    print(summ.round(3).to_string())
    print("\n=== per fold MAPE_clean ===")
    print(cv.pivot(index="model", columns="fold", values="MAPE_clean").loc[order].round(3).to_string())

    cold = run_cold_start(train, mi)
    cold.to_csv(OUT / "cold_start.csv")
    print("\n=== cold start: 8 held-out cities (mean of 4 random draws) ===")
    print(cold.to_string())

    rnd = run_random_kfold(train, mi)
    rnd.to_csv(OUT / "random_kfold_contrast.csv")
    print("\n=== contrast: shuffled 5-fold CV (leaks the future; NOT used for model selection) ===")
    print(rnd.to_string())

    sens = december_sensitivity(train, val, mi)
    sens.to_csv(OUT / "december_sensitivity.csv")
    print("\n=== December mean predicted rate under alternative specifications ===")
    print(sens.mean().round(1).to_string())
    print((100 * (sens.mean() / sens["Final model"].mean() - 1)).round(2).rename("% vs final").to_string())


if __name__ == "__main__":
    main()
