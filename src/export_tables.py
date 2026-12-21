"""Collect the validation outputs into outputs/report_tables.json (read by report/build_report.js)."""
import json
from pathlib import Path

import pandas as pd

OUT = Path(__file__).resolve().parents[1] / "outputs"
summary = pd.read_csv(OUT / "cv_summary.csv")
folds = pd.read_csv(OUT / "cv_results.csv").pivot(index="model", columns="fold", values="MAPE_clean")
summary = summary.set_index("model").join(folds).reset_index()
tables = {
    "cv": summary.round(3).to_dict("records"),
    "fold_cols": list(folds.columns),
    "cold": pd.read_csv(OUT / "cold_start.csv", index_col=0).reset_index().rename(columns={"index": "model"}).to_dict("records"),
    "random": pd.read_csv(OUT / "random_kfold_contrast.csv").to_dict("records"),
    "december": pd.read_csv(OUT / "december_sensitivity.csv", index_col=0).mean().round(1).to_dict(),
    "model": json.loads((OUT / "model_summary.json").read_text()),
}
(OUT / "report_tables.json").write_text(json.dumps(tables, indent=2))
print(json.dumps(tables, indent=1)[:1800])
