# Freight Rate Prediction Challenge

Predict `posted_rate` for 12,000 future loads (Nov-Dec 2025) from 48,000 labelled loads (Jan-Oct 2025).
The full write-up, with figures, is in [`report/Freight_Rate_Report.pdf`](report/Freight_Rate_Report.pdf).

## Result

Time-forward validation (three expanding-window folds, each forecasting two unseen months), mean of folds:

| Model | MAE | MAPE (clean rows) | MAPE (all rows) |
|---|---|---|---|
| Median rate per mile by equipment and distance band | $80 | 3.59% | 5.91% |
| LightGBM on raw columns (with `quote_signal`) | $77 | 3.53% | 5.78% |
| **Final: ridge + market/quarter-end terms + LightGBM residual** | **$37** | **1.59%** | **3.96%** |

"Clean rows" exclude the 1.4% of `posted_rate` values that are randomly corrupted (see below); "all rows" include them.
Validation labels are not available, so these forward-CV numbers are the best estimate of accuracy.

## Run it

```bash
python -m venv .venv && source .venv/bin/activate      # Windows: .venv\Scripts\activate
python -m pip install -r requirements.txt

# put the provided files in data/:
#   train_test.csv  validation.csv  validation_predictions_template.csv  december_chart_inputs.csv

python src/train.py          # writes validation_predictions.csv, fills data/december_chart_inputs.csv
python score.py --predictions validation_predictions.csv --december-predictions data/december_chart_inputs.csv
```

If `data/` is not present, you can still verify the committed submission files directly:

```bash
python score.py --predictions validation_predictions.csv --december-predictions outputs/december_predictions.csv
```

`score.py` validates both files and creates `scorer_results/candidate_december.png`. Training takes a few seconds and
uses fixed seeds (`random_state=0`). Minor last-decimal differences can occur across LightGBM versions or CPU thread
counts.

Optional (about one minute each):

```bash
python src/validate.py       # forward CV, ablations, cold-start test, December sensitivity -> outputs/*.csv
python src/make_figures.py   # report figures -> outputs/figures/
python src/export_tables.py  # collect CV tables into outputs/report_tables.json
node report/build_report.js  # rebuild report/Freight_Rate_Report.docx (needs `npm i docx`; export PDF from Word/LibreOffice)
```

## What the model does

Target is `log(rate / distance)`; the prediction is `distance * exp(prediction)`.

1. **Ridge regression**: splines of log distance (with equipment interactions) and weight; origin, destination and
   shrunken directed-lane effects; `log(market_index)`; a linear drift; and a ramp over the last 30 days of each quarter.
   Cities missing from training borrow from their four nearest known cities.
2. **LightGBM on the ridge residual** using time-free load features only (it cannot extrapolate in time, so it never sees a date).

## Data issues found and how they are handled

| Issue | Handling |
|---|---|
| `quote_signal` is a copy of rate per mile (5 months) or its inverse (4 months) in training, and noise in Aug and Nov-Dec | Dropped |
| 677 `posted_rate` values (1.4%) multiplied by about 3.3 or 0.29 at random | Removed from training only (trimmed refit) |
| `weight`: negative sign flips, missing values, cap at 47,500 | Absolute value, median imputation |
| `market_index` missing | Filled with the same-day mean of the other loads |
| 8 validation cities never seen in training | Geographic nearest-neighbour fallback |

## Validation design

`validation.csv` is strictly later than the training data, so shuffled K-fold would leak the future. Folds are
expanding-window and forward-chaining (train to Jun / Jul / Aug, test the next two months). A shuffled 5-fold run is
kept in `validate.py` only to show how misleading it is (it reports 1.58% for the raw LightGBM that scores 3.53% forward).

## Layout

```
src/freight/features.py   cleaning and feature engineering
src/freight/model.py      the two-stage model
src/train.py                fit, predict, write submission files
src/validate.py             all validation experiments
src/make_figures.py         report figures
src/export_tables.py        collect validation CSVs into outputs/report_tables.json
report/                     Freight_Rate_Report.pdf / .docx and its builder
outputs/                    validation tables, report_tables.json, figures, december_predictions.csv
scorer_results/             candidate_december.png produced by score.py
validation_predictions.csv  the submission file (load_id,predicted_rate)
```

## Caveats

- The December level extrapolates a slow drift and a quarter-end surge. Without them the December average would be
  1.3% to 5.4% lower; both were clearly better with them in forward CV.
- The December chart rows carry no `market_index`, so the mean index of the validation loads on each date is used.
- Nov-Dec `quote_signal` is judged uninformative from its label-free signature (it matches August); no Nov-Dec labels exist to confirm.
