// Builds report/Freight_Rate_Report.docx from outputs/report_tables.json + figures.
//   node report/build_report.js        (needs: npm i docx)
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell, WidthType, ShadingType,
  AlignmentType, BorderStyle, HeadingLevel, LevelFormat, Footer, PageNumber,
} = require("docx");

const ROOT = path.resolve(__dirname, "..");
const T = JSON.parse(fs.readFileSync(path.join(ROOT, "outputs", "report_tables.json"), "utf8"));
const FIG = (n) => path.join(ROOT, "outputs", "figures", n);
const SCORER_PNG = path.join(ROOT, "scorer_results", "candidate_december.png");

const FONT = "Arial", TEAL = "0F3D4A", MUTED = "5A6B70", PAGE_W = 11906, MARGIN = 1200;
const CW = PAGE_W - 2 * MARGIN; // content width in DXA

// ---------- helpers
const pngSize = (p) => { const b = fs.readFileSync(p); return [b.readUInt32BE(16), b.readUInt32BE(20)]; };
const runs = (text, base = {}) => {
  // **bold** and `code` inline markup
  const out = [];
  text.split(/(\*\*[^*]+\*\*|`[^`]+`)/).forEach((part) => {
    if (!part) return;
    if (part.startsWith("**")) out.push(new TextRun({ text: part.slice(2, -2), bold: true, ...base }));
    else if (part.startsWith("`")) out.push(new TextRun({ text: part.slice(1, -1), font: "Consolas", size: (base.size || 21) - 1, ...base }));
    else out.push(new TextRun({ text: part, ...base }));
  });
  return out;
};
const P = (text, opts = {}) => new Paragraph({ spacing: { after: 110, line: 280 }, ...opts, children: runs(text, opts.run || {}) });
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
const B = (text) => new Paragraph({ numbering: { reference: "bullets", level: 0 }, spacing: { after: 70, line: 270 }, children: runs(text) });
const caption = (t) => new Paragraph({ spacing: { before: 40, after: 200 }, children: [new TextRun({ text: t, italics: true, size: 18, color: MUTED })] });
const callout = (lines) => lines.map((t, i) => new Paragraph({
  spacing: { before: i === 0 ? 60 : 0, after: i === lines.length - 1 ? 160 : 60, line: 276 },
  shading: { type: ShadingType.CLEAR, fill: "EAF3F5" },
  border: { left: { style: BorderStyle.SINGLE, size: 24, color: TEAL, space: 8 } },
  indent: { left: 200, right: 120 },
  children: runs(t),
}));
function figure(file, widthPx, alt) {
  const [w, h] = pngSize(file);
  return new Paragraph({
    alignment: AlignmentType.CENTER, spacing: { before: 120, after: 0 }, keepNext: true,
    children: [new ImageRun({ type: "png", data: fs.readFileSync(file), transformation: { width: widthPx, height: Math.round((widthPx * h) / w) }, altText: { title: alt, description: alt, name: alt } })],
  });
}
const border = { style: BorderStyle.SINGLE, size: 4, color: "C9D3D6" };
const borders = { top: border, bottom: border, left: border, right: border };
function table(headers, rows, widths, opts = {}) {
  const total = widths.reduce((a, b) => a + b, 0);
  const cell = (text, w, o = {}) => new TableCell({
    width: { size: w, type: WidthType.DXA }, borders,
    shading: o.fill ? { type: ShadingType.CLEAR, fill: o.fill } : undefined,
    margins: { top: 60, bottom: 60, left: 90, right: 90 },
    children: [new Paragraph({ keepNext: !!opts.keep && !o.last, alignment: o.align || AlignmentType.LEFT, spacing: { after: 0, line: 250 }, children: runs(String(text), { size: opts.size || 18, color: o.color, bold: o.bold }) })],
  });
  const head = new TableRow({ tableHeader: true, children: headers.map((h, i) => cell(h, widths[i], { fill: TEAL, color: "FFFFFF", bold: true, align: i > 0 && opts.numeric ? AlignmentType.RIGHT : AlignmentType.LEFT })) });
  const body = rows.map((r, ri) => new TableRow({
    cantSplit: true,
    children: r.map((c, i) => cell(c, widths[i], {
      fill: opts.highlight === ri ? "D9EBEF" : ri % 2 ? "F5F8F9" : undefined,
      bold: opts.highlight === ri, align: i > 0 && opts.numeric ? AlignmentType.RIGHT : AlignmentType.LEFT, last: opts.keep && ri === rows.length - 1,
    })),
  }));
  return new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: widths, rows: [head, ...body] });
}
const f1 = (x) => x.toFixed(1), f2 = (x) => x.toFixed(2), usd = (x) => "$" + Math.round(x).toLocaleString("en-US");

// ---------- numbers
const cv = Object.fromEntries(T.cv.map((r) => [r.model.trim(), r]));
const FIN = cv["Final model"], NAIVE = cv["Naive: median rate/mile by equipment x distance band"];
const GB_Q = cv["LightGBM, raw features incl. quote_signal"], GB_NQ = cv["LightGBM, raw features, no quote_signal"];
const rnd = Object.fromEntries(T.random.map((r) => [r.model, r]));
const cold = Object.fromEntries(T.cold.map((r) => [r.model, r]));
const dec = T.december, decBase = dec["Final model"];
const pct = (v) => ((v / decBase - 1) * 100).toFixed(1) + "%";
const M = T.model;
const ABL = [
  ["Final model", "Final model (ridge + LightGBM residual)"],
  ["- no LightGBM stage 2", "  without LightGBM stage 2"],
  ["- no lane effects", "  without lane effects"],
  ["+ weekday dummies", "  plus weekday dummies"],
  ["- no quarter-end ramp", "  without quarter-end ramp"],
  ["- no drift term", "  without drift term"],
  ["- no ramp, no drift", "  without ramp and drift"],
];
const BASE = [
  ["Naive: median rate/mile by equipment x distance band", "Baseline: median rate per mile by equipment and distance band"],
  ["LightGBM, raw features incl. quote_signal", "LightGBM on raw features, with quote_signal"],
  ["LightGBM, raw features, no quote_signal", "LightGBM on raw features, without quote_signal"],
];
const cvRows = [...BASE, ...ABL].map(([k, label]) => {
  const r = cv[k];
  return [label, usd(r.MAE_clean), usd(r.RMSE_clean), f2(r.MAPE_clean) + "%", f2(r.MedAPE_clean) + "%", f2(r["2025-07..2025-08"]) + "%", f2(r["2025-08..2025-09"]) + "%", f2(r["2025-09..2025-10"]) + "%", f2(r.MAPE_all) + "%"];
});

// ---------- document
const kids = [];
kids.push(new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun("Freight Rate Prediction")] }));
kids.push(new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text: "Approach, validation and the fixed December forecast  |  Machine Learning Engineer assessment", color: MUTED, size: 22 })] }));

kids.push(H1("1. Summary"));
kids.push(P("**Task.** Predict `posted_rate` for 12,000 loads dated 1 Nov to 31 Dec 2025 (`validation.csv`, no labels) from 48,000 labelled loads dated 1 Jan to 31 Oct 2025 (`train_test.csv`). The test period lies entirely in the future of the training data, which drives every design choice below."));
kids.push(...callout([
  `**Result.** Forecasting two unseen months ahead, the final model has a mean absolute percentage error of **${f2(FIN.MAPE_clean)}%** (MAE ${usd(FIN.MAE_clean)}) on clean rows, against ${f2(NAIVE.MAPE_clean)}% (${usd(NAIVE.MAE_clean)}) for a median-rate-per-mile baseline and ${f2(GB_Q.MAPE_clean)}% to ${f2(GB_NQ.MAPE_clean)}% for LightGBM on the raw columns. Counting the corrupted labels too, it is ${f2(FIN.MAPE_all)}% (MAE ${usd(FIN.MAE_all)}).`,
  `**Two data traps decided the outcome.** \`quote_signal\` is a function of the label in 9 of the 10 training months and pure noise afterwards, so it was dropped. And 1.4% of \`posted_rate\` values are randomly multiplied by about 3.3 or 0.29, so they were removed from training.`,
  `**Biggest risk.** The December price level relies on a slow drift and a quarter-end surge that the model extrapolates. If those effects stopped, the December average would be 1.3% lower without the surge and 5.4% lower without both (section 5).`,
]));
kids.push(P("**Model.** Ridge regression on log(rate per mile) with distance and weight splines, equipment interactions, origin, destination and lane effects, plus `market_index`, a linear drift and a quarter-end surge term. A LightGBM model fitted to the ridge residuals adds non-linear load-level structure. Predicted rate is distance times the exponentiated prediction."));

kids.push(H1("2. Data exploration and quality"));
kids.push(H2("2.1 What drives the rate"));
kids.push(B("**Distance and equipment.** Rate per mile falls from about $2.87 for loads under 150 miles to $1.91 beyond 2,000 miles. At the median, Flatbed is about 8% and Reefer about 13% above Dry Van."));
kids.push(B("**Weight and geography.** Heavier loads cost more per mile (about -5% below 10,000 lb to +3% above 45,000 lb, relative to average). Cities carry regional effects of roughly +/-3% (Oklahoma City and Houston high, Syracuse and Buffalo low), and individual lanes add about 1% more."));
kids.push(B("**Time.** After distance, the market level is the largest driver. The daily price level follows `market_index`, drifts up about 0.6% per month and surges over roughly the last 30 days of every quarter, by up to about 4% (Figure 5)."));
kids.push(B("**Almost deterministic once cleaned.** After removing corrupted labels, the residual standard deviation is " + (M.clean_residual_sigma_log * 100).toFixed(1) + "% in log terms, so the remaining job is to get the market level right."));

kids.push(H2("2.2 Data-quality issues and how each was handled"));
kids.push(table(["Issue", "Evidence", "Treatment"], [
  ["`quote_signal` encodes the label, then turns to noise", "Jan-Mar, Jun, Sep: equals rate per mile (94% of loads within 2%). Apr-May, Jul, Oct: its inverse (log correlation -0.975). Aug: no relation (-0.03). Nov-Dec in validation.csv has the same label-free signature as August (Figure 1).", "**Dropped.** A model that uses it learns a relationship that does not exist in the validation window."],
  ["Corrupted `posted_rate` (677 loads, 1.41%)", `Actual/predicted is about 3.3x (${340} loads) or 0.29x (${337} loads); every other load is within 8.6% of the fit, so nothing lies between 1.09x and 2.2x (or between 0.45x and 0.92x). Outliers cannot be predicted from the features (classifier AUC 0.50) and are spread evenly over months and equipment (Figure 2).`, "Removed from **training only** with a trimmed ridge refit (|log residual| > 0.25, inside that empty gap). Kept in the all-rows metrics."],
  ["`weight`: 292 negative, 300 missing, 1,204 at exactly 47,500 (validation: 145 / 165 / 301)", "Negative values have the same absolute distribution as positive ones, so they are sign flips. Missing rows show no residual bias (+0.2%). Capped rows sit on the smooth weight trend.", "Use the absolute value; impute the median; no extra indicators needed."],
  ["`market_index` missing (374 rows; validation 249)", "The index is almost constant within a day (SD 0.025 against 0.167 across days).", "Filled with the same-day mean of the other loads (a covariate, not a label)."],
  ["8 cities absent from training", "Allentown, Charlotte, Chicago, Jackson, Knoxville, Laredo, Norfolk, San Diego. 1,447 validation loads (12%) touch one; 1,461 (12%) are on unseen lanes.", "City effect is an inverse-distance blend of the 4 nearest known cities; unseen lanes get no lane effect. Tested by holding out 8 cities (section 4.3)."],
  ["Duplicates, coordinates, distance", "`load_id` is unique, each city has one coordinate pair, distance is about 1.19x great-circle with a few miles of noise per lane.", "No action needed."],
], [2300, 4600, CW - 6900]));
kids.push(P("", { spacing: { after: 60 } }));
kids.push(figure(FIG("fig2_quote_signal.png"), 530, "quote_signal regimes over time"));
kids.push(caption("Figure 1. Daily correlation between quote_signal and log distance. Rate per mile falls with distance, so a copy of it correlates negatively (blue) and its inverse positively (orange). In August and throughout validation.csv, quote_signal is unrelated to distance and to rate."));
kids.push(figure(FIG("fig4_errors.png"), 540, "Predicted versus actual rate and the label-corruption pattern"));
kids.push(caption("Figure 2. Left: fold-3 predictions against actual rates; the clean loads sit on the diagonal and the corrupted ones are far off it. Right: actual/predicted for every training load; the corruption is a clean 3.3x or 0.29x multiplier."));

kids.push(H1("3. Model and reasoning"));
kids.push(P("**Target.** log(rate per mile), converted back with the load's distance. Pricing is multiplicative in distance, equipment and market level, so the log scale turns it into an additive model that behaves for 70-mile and 3,400-mile loads alike."));
kids.push(P("**Why a regularised linear model leads.** Validation starts the day after training ends, and the price level depends on the date. Tree ensembles cannot extrapolate: beyond the last value they have seen they stay flat. That is exactly what the results show: LightGBM on raw columns scores 3.5% to 3.9%, against 1.6% for a model with explicit market, drift and quarter-end terms."));
kids.push(B("**Stage 1, ridge regression** on log rate per mile: cubic splines of log distance (with equipment interactions) and of weight; origin and destination city effects; shrunken directed-lane effects (empirical Bayes, about 2.8 observations of prior strength); `log(market_index)`; a linear drift; and a ramp that rises from 0 to 1 over the last 30 days of each quarter. The ramp length was chosen by forward cross-validation."));
kids.push(B("**Stage 2, LightGBM** on the stage-1 residual using time-free load features only (coordinates, distance, weight, equipment). It never sees a date, so it cannot learn a pattern that fails to extrapolate. The ablation shows it adds almost nothing (0.001 percentage points in MAPE, or $0.07 MAE); it stays as a low-risk safety net for non-linear geography effects."));
kids.push(B("**Deliberately left out:** `quote_signal` (above); month and day-of-year (training never covers Nov-Dec); weekday dummies (they did not help in forward CV, and `market_index` already carries the weekly cycle)."));
kids.push(B("**Loss and outliers.** Corrupted labels are symmetric in log space and unpredictable, so the model targets the typical rate and no outlier-specific correction is applied."));

kids.push(H1("4. Train and validation split"));
kids.push(H2("4.1 Why a time-forward split"));
kids.push(P(`Validation is the future of the training data, and the daily price level is strongly autocorrelated. A shuffled K-fold split lets the model see the days on either side of every test day, which overstates accuracy and rewards features that only work inside the known period. I measured it: a shuffled 5-fold run reports **${f2(rnd["LightGBM, raw features incl. quote_signal"].MAPE)}%** for the raw-feature LightGBM that uses \`quote_signal\`, but the same model scores **${f2(GB_Q.MAPE_clean)}%** when it has to forecast forward, a 2.2x flattery. The final model hardly moves (${f2(rnd["Final model"].MAPE)}% shuffled, ${f2(FIN.MAPE_clean)}% forward). Shuffled CV was therefore never used to choose anything.`));
kids.push(figure(FIG("fig1_split.png"), 600, "Forward-chaining split design"));
kids.push(caption("Figure 3. Expanding-window forward chaining. Each fold trains on everything before its test window and forecasts the next two months, the same horizon as the real task."));
kids.push(H2("4.2 Protocol and metrics"));
kids.push(B("Three folds: train to 30 Jun and test Jul-Aug; train to 31 Jul and test Aug-Sep; train to 31 Aug and test Sep-Oct. Every preprocessing and model step is refitted inside each fold. The last fold is the closest analogue of the real task."));
kids.push(B("Metrics are MAE, RMSE, MAPE and median APE in dollars and percent. **Clean rows** exclude the corrupted labels, so they measure the model; **all rows** include them, so they show what a scorer that includes the corrupted labels would see. Both are reported."));
kids.push(B("The test windows span all three quote_signal regimes (Jul inverse, Aug noise, Sep copy, Oct inverse), so a feature that only works in some months is exposed."));
kids.push(H2("4.3 Results"));
kids.push(table(["Model", "MAE", "RMSE", "MAPE", "MdAPE", "Fold 1", "Fold 2", "Fold 3", "MAPE, all rows"], cvRows,
  [2500, 700, 760, 760, 900, 690, 690, 690, CW - 7690], { numeric: true, size: 16, highlight: 3, keep: true }));
kids.push(caption("Table 1. Forward-chaining CV, mean of three folds on clean rows (MAE and RMSE in dollars). Fold columns show MAPE per fold: Jul-Aug, Aug-Sep, Sep-Oct. The last column includes corrupted labels."));
kids.push(B(`**The quarter-end ramp and the drift are both essential.** Removing the ramp raises MAPE from ${f2(FIN.MAPE_clean)}% to ${f2(cv["- no quarter-end ramp"].MAPE_clean)}%, removing the drift to ${f2(cv["- no drift term"].MAPE_clean)}%, and removing both to ${f2(cv["- no ramp, no drift"].MAPE_clean)}%.`));
kids.push(B(`**The surge is a genuine out-of-sample result.** In fold 2 the model has seen only the Q1 and Q2 quarter-ends and still forecasts Aug-Sep (including the September surge) at ${f2(FIN["2025-08..2025-09"])}% MAPE, vs ${f2(cv["- no quarter-end ramp"]["2025-08..2025-09"])}% without the ramp.`));
kids.push(B(`**Lane effects help** (${f2(cv["- no lane effects"].MAPE_clean)}% without them) and **stage 2 does not matter** (${f2(cv["- no LightGBM stage 2"].MAPE_clean)}% without it). Weekday dummies slightly hurt (${f2(cv["+ weekday dummies"].MAPE_clean)}%), so they were dropped.`));
kids.push(P(`**Unseen cities.** To test the fallback for the 8 cities missing from training, I held out 8 random cities (4 draws) in the last fold. Error on loads touching them was ${f2(cold["Cities seen in training (upper bound)"].MAPE)}% when the cities were known, **${f2(cold["Unseen cities, geographic fallback (final)"].MAPE)}%** with the geographic fallback and ${f2(cold["Unseen cities, no fallback (city effect = 0)"].MAPE)}% with no fallback, so the fallback recovers about 70% of the lost accuracy.`));

kids.push(H1("5. Predictions and the fixed December chart"));
kids.push(P(`\`validation_predictions.csv\` holds 12,000 rows with exactly \`load_id,predicted_rate\`, ids matching the template (mean ${usd(M.validation_pred_mean)}, range ${usd(M.validation_pred_min)} to ${usd(M.validation_pred_max)}). Both output files pass the provided \`score.py\`, which produced the chart below unchanged.`));
kids.push(figure(SCORER_PNG, 610, "December 2025 predicted load rate from score.py"));
kids.push(caption("Figure 4. December 2025 predicted rate for Lexington to Fort Wayne, 360 miles, Dry Van, 32,000 lb (candidate_december.png, produced by score.py)."));
kids.push(P(`The curve runs from ${usd(M.december_min)} on 1 Dec to ${usd(M.december_max)} on 31 Dec (average ${usd(decBase)}). The weekly cycle (about 3% peak to trough) comes from the weekday pattern in \`market_index\`, low on Sunday and Monday and high on Wednesday and Thursday. The climb through the month, 8% from 1 to 31 Dec, is the quarter-end surge plus the slow drift. The fixed December rows carry no \`market_index\`, so I used the mean index of the validation loads on each date, the same daily covariate used to fill gaps elsewhere.`));
kids.push(figure(FIG("fig3_price_level.png"), 600, "Daily price level and the model's market terms"));
kids.push(caption("Figure 5. Observed daily price level (load-mix adjusted) against the model's market, drift and quarter-end terms, extended through Nov-Dec where no labels exist."));
kids.push(P("**How much rests on the extrapolation.** The December level is not directly observable. Refitting without each assumption gives:"));
kids.push(table(["December specification", "Average predicted rate", "vs final", "Forward-CV MAPE"], [
  ["Final model", usd(decBase), "-", f2(FIN.MAPE_clean) + "%"],
  ["Without quarter-end ramp", usd(dec["no quarter-end ramp"]), pct(dec["no quarter-end ramp"]), f2(cv["- no quarter-end ramp"].MAPE_clean) + "%"],
  ["Without drift", usd(dec["no drift term"]), pct(dec["no drift term"]), f2(cv["- no drift term"].MAPE_clean) + "%"],
  ["Without ramp and drift", usd(dec["no ramp, no drift"]), pct(dec["no ramp, no drift"]), f2(cv["- no ramp, no drift"].MAPE_clean) + "%"],
], [3300, 2200, 1500, CW - 7000], { numeric: true, size: 18, highlight: 0, keep: true }));
kids.push(caption("Table 2. December average under alternative specifications. Every alternative was clearly worse in forward CV, which is why the final model keeps both terms."));

kids.push(H1("6. Limitations and next steps"));
kids.push(B("**No labels for Nov-Dec.** The accuracy I can show is forward CV (about 1.6% on clean rows). The quarter-end surge has been observed three times, never for Q4, and the December level is an extrapolation with a plausible downside of 1% to 5% (Table 2)."));
kids.push(B("**Quote signal in Nov-Dec is inferred, not proven.** Its label-free signature matches August, where labels confirm it is noise. If Spotter confirms it is a legitimately available quote in production, it deserves a second look."));
kids.push(B(`**A noise floor from the corrupted labels.** Roughly 59% of the mean absolute error on all forward-CV rows comes from the 1.4% corrupted loads. If the final metric scores such rows, expect roughly ${f1(FIN.MAPE_all)}% MAPE (about ${usd(FIN.MAE_all)} MAE) for any model.`));
kids.push(B("**Next steps.** Refit monthly with the new labels, track the daily residual as the first alarm for a change in the market regime, and add prediction intervals from the 1.9% clean residual."));

kids.push(H1("7. Reproducing the work"));
kids.push(B("`pip install -r requirements.txt`"));
kids.push(B("`python src/train.py` writes `validation_predictions.csv` and fills `data/december_chart_inputs.csv`"));
kids.push(B("`python score.py --predictions validation_predictions.csv --december-predictions data/december_chart_inputs.csv` validates both files and draws the chart"));
kids.push(B("`python src/validate.py` regenerates every validation table; `python src/make_figures.py` regenerates the figures"));
kids.push(P("The code is in `src/freight/` (features and model), with the run instructions in `README.md`.", { spacing: { before: 80 } }));

const doc = new Document({
  creator: "ML assessment", title: "Freight Rate Prediction report",
  styles: {
    default: { document: { run: { font: FONT, size: 21 } } },
    paragraphStyles: [
      { id: "Title", name: "Title", basedOn: "Normal", next: "Normal", run: { font: FONT, size: 44, bold: true, color: TEAL }, paragraph: { spacing: { before: 0, after: 60 }, keepNext: true } },
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 28, bold: true, color: TEAL }, paragraph: { spacing: { before: 300, after: 120 }, keepNext: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 23, bold: true, color: "1F5461" }, paragraph: { spacing: { before: 200, after: 90 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  numbering: { config: [{ reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 460, hanging: 260 } } } }] }] },
  sections: [{
    properties: { page: { size: { width: PAGE_W, height: 16838 }, margin: { top: 900, bottom: 750, left: MARGIN, right: MARGIN } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: "Freight Rate Prediction  |  page ", size: 16, color: MUTED }), new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED })] })] }) },
    children: kids,
  }],
});
Packer.toBuffer(doc).then((buf) => {
  const out = path.join(ROOT, "report", "Freight_Rate_Report.docx");
  fs.writeFileSync(out, buf);
  console.log("wrote", out);
});
