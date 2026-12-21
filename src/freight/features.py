"""Cleaning + feature engineering for the freight-rate model.

Everything here is label-free, so it is applied identically to the labelled
development data, the validation loads and the fixed December chart rows.

Data-quality issues handled (evidence is in the report):
  * weight        : ~0.6% negative (sign flips), ~2.5% capped at 47,500, ~0.6% missing
  * market_index  : ~0.8% missing -> filled with the same-day market level
  * quote_signal  : DROPPED. It is a label-derived feature in 9 of the 10 training
                    months and pure noise in Aug and in all of Nov-Dec (report, Figure 2)
  * posted_rate   : ~1.4% label outliers (handled in model.py, training rows only)
  * cities        : 8 validation cities never occur in training -> geographic fallback
"""
from __future__ import annotations

import numpy as np
import pandas as pd

WEIGHT_CAP = 47_500.0
EQUIPMENT_LEVELS = ["Dry Van", "Flatbed", "Reefer"]
T0 = pd.Timestamp("2025-01-01")
RAMP_DAYS = 30  # length of the quarter-end surge window (days), chosen by forward CV


def load_frame(path: str) -> pd.DataFrame:
    df = pd.read_csv(path)
    df["date"] = pd.to_datetime(df["date"])
    return df


def daily_market_index(*frames: pd.DataFrame) -> pd.Series:
    """Same-day market level = mean market_index of all loads on that date.

    Covariate-only (no labels). Used to (a) fill missing load-level market_index and
    (b) supply the market_index for the fixed December chart rows, which carry none.
    """
    allx = pd.concat([f[["date", "market_index"]] for f in frames])
    return allx.groupby("date")["market_index"].mean().rename("mi_day")


def quarter_end_ramp(dates: pd.Series, ramp_days: int = RAMP_DAYS) -> np.ndarray:
    """0 outside the last `ramp_days` of a quarter, rising linearly to 1 on the last day."""
    qend = dates.dt.to_period("Q").dt.end_time.dt.normalize()
    days_to_end = (qend - dates).dt.days.to_numpy()
    return np.clip(1.0 - days_to_end / ramp_days, 0.0, None)


def clean_frame(df: pd.DataFrame, mi_day: pd.Series, weight_median: float) -> pd.DataFrame:
    """Return the cleaned base columns (no label)."""
    out = df.copy()
    w = out["weight"]
    out["w_missing"] = w.isna().astype(int)
    out["w_neg"] = (w < 0).astype(int)  # sign flips: |w| matches the positive distribution
    out["weight"] = w.abs().fillna(weight_median).clip(upper=WEIGHT_CAP)
    out["w_cap"] = (out["weight"] >= WEIGHT_CAP - 1).astype(int)
    day = out["date"].map(mi_day)
    out["mi_missing"] = out["market_index"].isna().astype(int)
    out["market_index"] = out["market_index"].fillna(day)
    return out


def static_features(c: pd.DataFrame) -> pd.DataFrame:
    """Load-level (time-free) features."""
    f = pd.DataFrame(index=c.index)
    f["log_dist"] = np.log(c["distance"])
    f["distance"] = c["distance"]
    f["weight"] = c["weight"]
    f["equipment"] = pd.Categorical(c["equipment"], categories=EQUIPMENT_LEVELS).codes
    for col in ["pickup_lat", "pickup_lon", "delivery_lat", "delivery_lon"]:
        f[col] = c[col]
    f["dlat"] = c["delivery_lat"] - c["pickup_lat"]
    f["dlon"] = c["delivery_lon"] - c["pickup_lon"]
    return f


def time_features(c: pd.DataFrame, ramp_days: int = RAMP_DAYS) -> pd.DataFrame:
    """Market / calendar terms that need parametric (extrapolating) treatment."""
    f = pd.DataFrame(index=c.index)
    f["log_mi"] = np.log(c["market_index"])
    f["t_months"] = (c["date"] - T0).dt.days / 30.0
    f["qend_ramp"] = quarter_end_ramp(c["date"], ramp_days)
    f["dow"] = c["date"].dt.dayofweek
    return f
