"""Two-stage freight-rate model.

    log(rate / distance) = A(load)  +  B(market, calendar)  +  C(residual structure)

Stage 1  Ridge regression (parametric, extrapolates in time)
           A : spline(log distance) x equipment, spline(weight), origin & destination
               city effects (soft one-hot so cities never seen in training borrow from
               their geographic neighbours), shrunken directed-lane effects
           B : log(market_index) + linear drift + quarter-end ramp
Stage 2  LightGBM on the stage-1 residual with *time-free* load features only
           (lanes, geography x distance interactions). It cannot extrapolate in time,
           so it is deliberately never given a calendar feature.

Label outliers (~1.4% of rows, ~3.5x too high / too low) are found by trimmed
refitting and removed from the training set only.
"""
from __future__ import annotations

from dataclasses import dataclass, field

import lightgbm as lgb
import numpy as np
import pandas as pd
from sklearn.linear_model import Ridge
from sklearn.preprocessing import SplineTransformer

from . import features as F

OUTLIER_THRESHOLD = 0.25  # |log residual|; clean stage-1 residual sigma is ~0.019 and nothing lies in 0.1-0.25


@dataclass
class ModelConfig:
    ridge_alpha: float = 1.0
    use_stage2: bool = True
    use_lane_effect: bool = True
    use_dow: bool = False  # forward CV: weekday dummies add nothing beyond market_index (which has the weekday cycle)
    use_drift: bool = True
    use_ramp: bool = True
    ramp_days: int = 30
    stage2_uses_time: bool = False
    lgbm_params: dict = field(
        default_factory=lambda: dict(
            objective="regression", n_estimators=500, learning_rate=0.03, num_leaves=15,
            min_child_samples=60, subsample=0.8, subsample_freq=1, colsample_bytree=0.8,
            reg_lambda=5.0, verbose=-1, random_state=0,
        )
    )
    geo_neighbours: int = 4


class FreightRateModel:
    def __init__(self, config: ModelConfig | None = None):
        self.cfg = config or ModelConfig()

    # ------------------------------------------------------------------ design matrix
    def _fit_design(self, c: pd.DataFrame) -> None:
        self.dist_spl_ = SplineTransformer(n_knots=8, degree=3, knots="quantile", extrapolation="linear").fit(
            np.log(c[["distance"]])
        )
        self.w_spl_ = SplineTransformer(n_knots=6, degree=3, knots="quantile", extrapolation="constant").fit(c[["weight"]])
        self.cities_ = {}
        self.city_xy_ = {}
        for role in ["pickup", "delivery"]:
            g = c.groupby(role).agg(lat=(f"{role}_lat", "first"), lon=(f"{role}_lon", "first"))
            self.cities_[role] = list(g.index)
            self.city_xy_[role] = g[["lat", "lon"]].to_numpy()

    def _city_matrix(self, c: pd.DataFrame, role: str) -> np.ndarray:
        cats = self.cities_[role]
        index = {n: i for i, n in enumerate(cats)}
        M = np.zeros((len(c), len(cats)))
        xy = self.city_xy_[role]
        cache: dict[str, np.ndarray] = {}
        for r, (name, la, lo) in enumerate(zip(c[role], c[f"{role}_lat"], c[f"{role}_lon"])):
            if name in index:
                M[r, index[name]] = 1.0
                continue
            if name not in cache:  # unseen city -> inverse-distance blend of nearest seen cities
                d = np.hypot(xy[:, 0] - la, (xy[:, 1] - lo) * 0.8)
                v = np.zeros(len(cats))
                if self.cfg.geo_neighbours > 0:
                    nn = np.argsort(d)[: self.cfg.geo_neighbours]
                    w = 1.0 / (d[nn] + 0.5)
                    v[nn] = w / w.sum()
                cache[name] = v
            M[r] = cache[name]
        return M

    def _design(self, c: pd.DataFrame, *, set_slice: bool = False) -> np.ndarray:
        s = F.static_features(c)
        t = F.time_features(c, self.cfg.ramp_days)
        D = self.dist_spl_.transform(np.log(c[["distance"]]))
        W = self.w_spl_.transform(c[["weight"]])
        eq = np.column_stack([(s["equipment"] == k).astype(float) for k in (1, 2)])
        eq_x = eq * s[["log_dist"]].to_numpy()
        eq_x2 = eq * s[["log_dist"]].to_numpy() ** 2
        eq_w = eq * (s[["weight"]].to_numpy() / 1e4)
        mkt_cols = ["log_mi"] + (["t_months"] if self.cfg.use_drift else []) + (["qend_ramp"] if self.cfg.use_ramp else [])
        mkt = t[mkt_cols].to_numpy()
        if set_slice:
            start = D.shape[1] + W.shape[1] + 4 * eq.shape[1]
            self.mkt_slice_ = slice(start, start + mkt.shape[1])
        dow = np.column_stack([(t["dow"] == k).astype(float) for k in range(1, 7)]) if self.cfg.use_dow else np.zeros((len(c), 0))
        return np.hstack([D, W, eq, eq_x, eq_x2, eq_w, mkt, dow, self._city_matrix(c, "pickup"), self._city_matrix(c, "delivery")])

    def _stage2_X(self, c: pd.DataFrame) -> pd.DataFrame:
        X = F.static_features(c)
        if self.cfg.stage2_uses_time:
            X = pd.concat([X, F.time_features(c, self.cfg.ramp_days)], axis=1)
        return X

    # ------------------------------------------------------------------------ fitting
    def fit(self, raw: pd.DataFrame, mi_day: pd.Series) -> "FreightRateModel":
        self.mi_day_ = mi_day
        self.weight_median_ = float(raw["weight"].abs().median())
        c = F.clean_frame(raw, mi_day, self.weight_median_)
        y = np.log(raw["posted_rate"].to_numpy() / raw["distance"].to_numpy())
        self._fit_design(c)
        X = self._design(c, set_slice=True)

        keep = np.ones(len(c), dtype=bool)  # trimmed refitting to find label outliers
        for _ in range(3):
            r1 = Ridge(alpha=self.cfg.ridge_alpha).fit(X[keep], y[keep])
            res = y - r1.predict(X)
            new_keep = np.abs(res) < OUTLIER_THRESHOLD
            if (new_keep == keep).all():
                break
            keep = new_keep
        self.keep_ = keep
        self.n_outliers_ = int((~keep).sum())
        self.ridge_ = r1
        res_all = y - r1.predict(X)
        self.resid_sd_ = float(res_all[keep].std())

        # empirical-Bayes directed-lane effect on the stage-1 residual
        self.lane_eff_: dict[str, float] = {}
        if self.cfg.use_lane_effect:
            lane = (raw["pickup"] + ">" + raw["delivery"]).to_numpy()
            g = pd.DataFrame({"lane": lane[keep], "r": res_all[keep]}).groupby("lane")["r"].agg(["mean", "count", "var"])
            multi = g[g["count"] >= 2]
            noise_var = float(((multi["var"] * (multi["count"] - 1)).sum()) / (multi["count"] - 1).sum())
            signal_var = max(float(np.average(g["mean"] ** 2, weights=g["count"]) - np.average(noise_var / g["count"], weights=g["count"])), 1e-6)
            self.lane_shrink_k_ = noise_var / signal_var  # prior strength in "observations"
            self.lane_eff_ = (g["mean"] * g["count"] / (g["count"] + self.lane_shrink_k_)).to_dict()
        lane_term = self._lane_term(raw)
        res_clean = (res_all - lane_term)[keep]

        self.lgbm_ = None
        if self.cfg.use_stage2:
            S = self._stage2_X(c)
            self.lgbm_ = lgb.LGBMRegressor(**self.cfg.lgbm_params).fit(S[keep], res_clean)
        return self

    def _lane_term(self, raw: pd.DataFrame) -> np.ndarray:
        if not self.lane_eff_:
            return np.zeros(len(raw))
        lane = raw["pickup"] + ">" + raw["delivery"]
        return lane.map(self.lane_eff_).fillna(0.0).to_numpy()

    # ---------------------------------------------------------------------- prediction
    def predict_log_rpm(self, raw: pd.DataFrame, mi_day: pd.Series | None = None) -> np.ndarray:
        c = F.clean_frame(raw, mi_day if mi_day is not None else self.mi_day_, self.weight_median_)
        p = self.ridge_.predict(self._design(c)) + self._lane_term(raw)
        if self.lgbm_ is not None:
            p = p + self.lgbm_.predict(self._stage2_X(c))
        return p

    def market_component(self, raw: pd.DataFrame, mi_day: pd.Series | None = None) -> np.ndarray:
        """Log-rate-per-mile contribution of the market / drift / quarter-end terms (for diagnostics)."""
        c = F.clean_frame(raw, mi_day if mi_day is not None else self.mi_day_, self.weight_median_)
        X = self._design(c)
        return X[:, self.mkt_slice_] @ self.ridge_.coef_[self.mkt_slice_]

    def predict(self, raw: pd.DataFrame, mi_day: pd.Series | None = None) -> np.ndarray:
        return raw["distance"].to_numpy() * np.exp(self.predict_log_rpm(raw, mi_day))
