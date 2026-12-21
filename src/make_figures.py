"""Figures for the report -> outputs/figures/*.png   (python src/make_figures.py)"""
from __future__ import annotations

import sys
import warnings
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
from matplotlib.ticker import NullFormatter, NullLocator
import numpy as np
import pandas as pd

warnings.filterwarnings("ignore")
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
from freight import features as F  # noqa: E402
from freight.model import FreightRateModel, ModelConfig  # noqa: E402

FIG = ROOT / "outputs" / "figures"
FIG.mkdir(parents=True, exist_ok=True)

INK, MUTED, GRID = "#191919", "#666666", "#e4e4e4"
BLUE, ORANGE, GREY = "#257de0", "#f47230", "#9c9c9c"
plt.rcParams.update({
    "font.family": "DejaVu Sans", "font.size": 9.5, "text.color": INK, "axes.labelcolor": MUTED,
    "xtick.color": MUTED, "ytick.color": MUTED, "axes.edgecolor": "#bdbdbd", "axes.spines.top": False,
    "axes.spines.right": False, "axes.grid": True, "grid.color": GRID, "grid.linewidth": 0.7,
    "axes.axisbelow": True, "figure.dpi": 100, "savefig.dpi": 200, "savefig.bbox": "tight",
})


def d(s: str) -> float:
    return mdates.date2num(pd.Timestamp(s))


def save(fig, name: str) -> None:
    fig.savefig(FIG / name, facecolor="white")
    plt.close(fig)
    print("wrote", FIG / name)


# ------------------------------------------------------------------ 1. split design
def fig_split() -> None:
    fig, ax = plt.subplots(figsize=(9.6, 3.3))
    rows = [("Final fit", [("2025-01-01", "2025-11-01", BLUE, "train on all 48,000 labelled rows")]),
            ("Fold 3", [("2025-01-01", "2025-09-01", BLUE, "train"), ("2025-09-01", "2025-11-01", ORANGE, "test")]),
            ("Fold 2", [("2025-01-01", "2025-08-01", BLUE, "train"), ("2025-08-01", "2025-10-01", ORANGE, "test")]),
            ("Fold 1", [("2025-01-01", "2025-07-01", BLUE, "train"), ("2025-07-01", "2025-09-01", ORANGE, "test")])]
    for i, (name, segs) in enumerate(reversed(rows)):
        y = i + 1.3
        for a, b, c, lab in segs:
            ax.broken_barh([(d(a), d(b) - d(a))], (y, 0.6), facecolor=c, edgecolor="white", linewidth=2)
            ax.text((d(a) + d(b)) / 2, y + 0.3, lab, ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
    ax.broken_barh([(d("2025-11-01"), d("2026-01-01") - d("2025-11-01"))], (1.3, 3.6), facecolor="#f2f2f2",
                   edgecolor=GREY, hatch="///", linewidth=0.8)
    ax.text(d("2025-12-01"), 3.1, "validation.csv\n12,000 loads\nNo labels\n(the real test)", ha="center", va="center",
            color=INK, fontsize=9, bbox=dict(facecolor="white", edgecolor="none", pad=3))
    ax.set_yticks([i + 1.6 for i in range(4)])
    ax.set_yticklabels([n for n, _ in reversed(rows)])
    ax.set_ylim(1.1, 5.1)
    ax.xaxis_date()
    ax.xaxis.set_major_locator(mdates.MonthLocator())
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b"))
    ax.set_xlim(d("2025-01-01"), d("2026-01-01"))
    ax.grid(axis="y", visible=False)
    ax.set_title("Time-forward validation: every fold predicts 2 months it has never seen", loc="left", fontsize=11, fontweight="bold")
    save(fig, "fig1_split.png")


# ------------------------------------------------------------ 2. quote_signal regimes
def fig_quote(train: pd.DataFrame, val: pd.DataFrame) -> None:
    allx = pd.concat([train, val])
    corr = allx.groupby("date").apply(lambda g: np.corrcoef(np.log(g["distance"]), g["quote_signal"])[0, 1])
    reg = pd.Series(np.where(corr < -0.5, "A", np.where(corr > 0.5, "B", "C")), index=corr.index)
    names = {"A": ("quote_signal = rate per mile", BLUE), "B": ("quote_signal = inverse of rate", ORANGE), "C": ("quote_signal = pure noise", GREY)}
    fig, ax = plt.subplots(figsize=(9.6, 3.4))
    start = corr.index[0]
    prev = reg.iloc[0]
    for dt, r in list(reg.items())[1:] + [(corr.index[-1] + pd.Timedelta(days=1), None)]:
        if r != prev:
            ax.axvspan(start, dt, color=names[prev][1], alpha=0.14, linewidth=0)
            start, prev = dt, r
    ax.plot(corr.index, corr.values, color=INK, linewidth=1.3)
    ax.axvline(pd.Timestamp("2025-11-01"), color=INK, linewidth=1, linestyle=(0, (4, 3)))
    ax.text(pd.Timestamp("2025-11-03"), 1.12, "validation.csv", fontsize=8.5, color=INK, va="center")
    ax.text(pd.Timestamp("2025-02-14"), -1.17, "= rate per mile", color=BLUE, fontsize=9, ha="center", va="center", fontweight="bold")
    ax.text(pd.Timestamp("2025-05-01"), 1.12, "= inverse of rate", color="#c24a0d", fontsize=9, ha="center", va="center", fontweight="bold")
    ax.text(pd.Timestamp("2025-08-16"), -1.17, "= noise", color=MUTED, fontsize=9, ha="center", va="center", fontweight="bold")
    ax.text(pd.Timestamp("2025-12-01"), -1.17, "= noise", color=MUTED, fontsize=9, ha="center", va="center", fontweight="bold")
    ax.set_ylim(-1.3, 1.3)
    ax.set_xlim(corr.index[0], corr.index[-1])
    ax.set_ylabel("Daily correlation of\nquote_signal with log distance")
    ax.xaxis.set_major_locator(mdates.MonthLocator())
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b"))
    ax.set_title("quote_signal encodes the label in 9 of 10 training months, but not in Aug or Nov-Dec", loc="left", fontsize=11, fontweight="bold", pad=10)
    save(fig, "fig2_quote_signal.png")


# --------------------------------------------------- 3. market level + quarter-end ramp
def fig_level(model: FreightRateModel, train: pd.DataFrame, val: pd.DataFrame) -> None:
    y = np.log(train["posted_rate"] / train["distance"]).to_numpy()
    comp = model.market_component(train)
    static = model.predict_log_rpm(train) - comp
    clean = model.keep_
    obs = pd.Series((y - static)[clean], index=train["date"][clean]).groupby(level=0).mean()
    mod_tr = pd.Series(comp, index=train["date"]).groupby(level=0).mean()
    mod_va = pd.Series(model.market_component(val), index=val["date"]).groupby(level=0).mean()
    ref = obs.mean()
    obs, mod_tr, mod_va = (100 * (s - ref) for s in (obs, mod_tr, mod_va))
    fig, ax = plt.subplots(figsize=(9.6, 3.5))
    for q in ["2025-03-31", "2025-06-30", "2025-09-30", "2025-12-31"]:
        ax.axvline(pd.Timestamp(q), color=GREY, linewidth=0.9, linestyle=(0, (2, 3)))
    ax.plot(obs.index, obs.values, color=BLUE, linewidth=2, label="Observed daily level (load-mix adjusted)")
    ax.plot(mod_tr.index, mod_tr.values, color=ORANGE, linewidth=1.5, label="Model: market_index + drift + quarter-end ramp")
    ax.plot(mod_va.index, mod_va.values, color=ORANGE, linewidth=1.5, linestyle=(0, (3, 2)), label="Same terms, Nov-Dec (no labels exist)")
    ax.text(pd.Timestamp("2025-03-29"), ax.get_ylim()[0] + 0.3, "Q1 end", ha="right", fontsize=8, color=MUTED)
    ax.text(pd.Timestamp("2025-06-28"), ax.get_ylim()[0] + 0.3, "Q2 end", ha="right", fontsize=8, color=MUTED)
    ax.text(pd.Timestamp("2025-09-28"), ax.get_ylim()[0] + 0.3, "Q3 end", ha="right", fontsize=8, color=MUTED)
    ax.text(pd.Timestamp("2025-12-29"), ax.get_ylim()[0] + 0.3, "Q4 end", ha="right", fontsize=8, color=MUTED)
    ax.set_ylabel("Price level vs Jan-Oct average (%)")
    ax.xaxis.set_major_locator(mdates.MonthLocator())
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b"))
    ax.legend(loc="upper left", frameon=False, fontsize=8.5, labelcolor=INK)
    ax.set_title("Prices rise into each quarter end; the model's market terms follow the pattern", loc="left", fontsize=11, fontweight="bold")
    save(fig, "fig3_price_level.png")


# ----------------------------------------------- 4. forecast accuracy + label corruption
def fig_errors(train: pd.DataFrame, mi: pd.Series, model: FreightRateModel) -> None:
    dtr = train[train["date"] <= "2025-08-31"]
    dte = train[(train["date"] >= "2025-09-01") & (train["date"] <= "2025-10-31")]
    m = FreightRateModel(ModelConfig()).fit(dtr, mi)
    pred, true = m.predict(dte), dte["posted_rate"].to_numpy()
    bad = np.abs(np.log(true / pred)) >= 0.25
    fig, (a, b) = plt.subplots(1, 2, figsize=(9.6, 3.9), gridspec_kw=dict(width_ratios=[1.05, 1]))
    a.scatter(pred[~bad], true[~bad], s=3, color=BLUE, alpha=0.35, linewidths=0, label=f"clean rows ({(~bad).mean():.1%})")
    a.scatter(pred[bad], true[bad], s=9, color=ORANGE, alpha=0.9, linewidths=0, label=f"label outliers ({bad.mean():.1%})")
    lim = [60, 30000]
    a.plot(lim, lim, color=INK, linewidth=0.8)
    a.set_xscale("log"); a.set_yscale("log"); a.set_xlim(lim); a.set_ylim(lim)
    a.set_xlabel("Predicted rate ($)"); a.set_ylabel("Actual posted rate ($)")
    a.legend(loc="upper left", frameon=False, fontsize=8.5, markerscale=2.5, labelcolor=INK)
    a.set_title("Fold 3 (train to Aug, test Sep-Oct)", loc="left", fontsize=10, fontweight="bold")

    res = np.log(train["posted_rate"].to_numpy() / model.predict(train))
    ratio = np.exp(res)
    bins = np.logspace(np.log10(0.15), np.log10(6), 70)
    b.hist(ratio[model.keep_], bins=bins, color=BLUE, linewidth=0)
    b.hist(ratio[~model.keep_], bins=bins, color=ORANGE, linewidth=0)
    b.set_xscale("log"); b.set_yscale("log"); b.set_ylim(0.8, 6e4)
    b.set_xticks([0.2, 0.3, 0.5, 1, 2, 3, 5]); b.set_xticklabels(["0.2x", "0.3x", "0.5x", "1x", "2x", "3x", "5x"])
    b.xaxis.set_minor_locator(NullLocator()); b.xaxis.set_minor_formatter(NullFormatter())
    b.set_xlabel("Actual / predicted rate"); b.set_ylabel("Loads (log scale)")
    b.text(0.29, 400, "~0.29x\n337 loads", color="#c24a0d", ha="center", fontsize=8.5)
    b.text(3.3, 700, "~3.3x\n340 loads", color="#c24a0d", ha="center", fontsize=8.5)
    b.text(1.3, 1.5e4, "47,323 clean loads\n(residual sigma = 1.9%)", color=BLUE, ha="left", fontsize=8.5, va="center")
    b.set_title("Training residuals: random 3x / 0.3x label corruption", loc="left", fontsize=10, fontweight="bold")
    fig.tight_layout(w_pad=2.5)
    save(fig, "fig4_errors.png")


def main() -> None:
    train = F.load_frame(ROOT / "data" / "train_test.csv")
    val = F.load_frame(ROOT / "data" / "validation.csv")
    mi = F.daily_market_index(train, val)
    model = FreightRateModel(ModelConfig()).fit(train, mi)
    fig_split()
    fig_quote(train, val)
    fig_level(model, train, val)
    fig_errors(train, mi, model)


if __name__ == "__main__":
    main()
