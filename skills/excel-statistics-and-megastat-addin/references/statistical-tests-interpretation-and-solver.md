# Statistical Tests, Plain-Language p-Value Guide, Solver & What-If Analysis

Applied statistics (`STAT 110` & business research) pairing **MegaStat® modules**, **Analysis ToolPak**, **live native Excel formulas**, plain-language **`p-value`** interpretation, and Excel optimization tools (`Goal Seek`, `Scenario Manager`, `Solver`).

---

## 1. Quick Test Selector (Pick the Right Tool!)

| Research Question | Variables | MegaStat® Menu | Analysis ToolPak / Live Formula |
| :--- | :--- | :--- | :--- |
| Summarize center & spread | 1 numeric | `Descriptive Statistics` | `Descriptive Statistics` / `AVERAGE`, `MEDIAN`, `STDEV.S` |
| Bin counts & histogram | 1 numeric | `Frequency Distributions` | `Histogram` / `=FREQUENCY(data, bins)` |
| Confidence interval for mean | 1 numeric | `Confidence Intervals/Sample Size...` | `=CONFIDENCE.T(alpha, s, n)` |
| Compare sample mean to target `μ0` | 1 numeric vs constant | `Hypothesis Tests > Mean vs. Hypothesized Value` | Manual `t = (x̄ - μ0) / (s / √n)`, `T.DIST.2T` |
| Compare 2 **independent** groups | Binary cat + numeric | `Hypothesis Tests > Compare Two Independent Groups` | `t-Test: Two-Sample Assuming Unequal Variances` / `T.TEST(a,b,2,3)` |
| Compare **before vs after** (same subjects) | 2 paired numeric | `Hypothesis Tests > Paired Observations` | `t-Test: Paired Two Sample for Means` / `T.TEST(pre,post,2,1)` |
| Compare **3+ group means** | Multi-cat + numeric | `Analysis of Variance > One-Factor ANOVA` | `Anova: Single Factor` |
| Association between 2 categories | 2 categorical | `Chi-Square / Crosstab` | PivotTable crosstab + expected counts + `CHISQ.TEST` |
| Linear relationship & prediction | 2+ numeric | `Correlation / Regression` | `Correlation` / `Regression` / `CORREL`, `LINEST` |
| Skewed data / small `n` non-normal | Ordinal / non-normal | `Nonparametric Tests` | `RANK.AVG` + Mann-Whitney / Wilcoxon rank math |

---

## 2. Live Native Excel Statistical Formulas (Dynamic, Auto-Updating!)

### 2.1 Descriptive Statistics & Spread
| Metric | Formula (Sample = `.S`, Population = `.P`!) | Common Trap |
| :--- | :--- | :--- |
| Mean / Median / Mode | `=AVERAGE(r)` · `=MEDIAN(r)` · `=MODE.SNGL(r)` | Use `MEDIAN` when skewed by outliers |
| Std Dev / Variance | `=STDEV.S(r)` · `=VAR.S(r)` | Use `.S` for **samples** (`n-1`); `.P` only for full population |
| Min / Max / Range | `=MIN(r)` · `=MAX(r)` · `=MAX(r)-MIN(r)` | Pair Range with `IQR = Q3 - Q1` |
| Quartiles / Percentiles | `=QUARTILE.INC(r, 1)` · `=PERCENTILE.INC(r, 0.9)` | Check `.INC` vs `.EXC` convention in coursework |
| Skewness / Kurtosis | `=SKEW(r)` · `=KURT(r)` | `|Skew| > 1` signals strong skewness |
| Sample Size `n` | `=COUNT(r)` | Ignores text/blanks (verify no missing text numbers!) |
| Standard Error (SE) | `=STDEV.S(r)/SQRT(COUNT(r))` | Spread of the sample mean |

### 2.2 Frequency Distribution & Confidence Intervals
- **Dynamic Frequency Bins (Excel 365 spill):** `=FREQUENCY(A2:A200, E2:E8)` (outputs 1 extra overflow row above max bin).
- **95% Confidence Interval for Population Mean (unknown `σ`, default):**
  ```excel
  Margin = CONFIDENCE.T(0.05, STDEV.S(r), COUNT(r))
  Lower  = AVERAGE(r) - Margin
  Upper  = AVERAGE(r) + Margin
  ```
  *(Use `CONFIDENCE.NORM` only when population `σ` is genuinely known!)*
- **Normal / *t* / Binomial / Poisson Probabilities:**
  - `=NORM.DIST(x, mean, sd, TRUE)` (cumulative `P(X <= x)`) · `=NORM.INV(p, mean, sd)`
  - `=T.DIST.2T(ABS(t_stat), df)` (two-tailed *p*-value)
  - `=BINOM.DIST(k, n, p, FALSE)` (exact `P(X = k)`)
  - `=POISSON.DIST(k, lambda, TRUE)` (`P(X <= k)`)

### 2.3 Hypothesis Tests (*t*-Test, Chi-Square, ANOVA)
- **Two-Sample *t*-Test (Welch unequal variance — safest default!):**
  ```excel
  =T.TEST(GroupA, GroupB, 2, 3)   // tails=2 (two-sided), type=3 (Welch unequal var)
  ```
  - `type = 1`: Paired (`Before`/`After`, equal lengths!).
  - `type = 2`: Equal variances assumed (check Levene/*F*-test first).
- **Chi-Square Independence Test:**
  1. Build Observed table (`O`, e.g., `B2:D3`).
  2. Build Expected table (`E`): `=(RowTotal * ColTotal) / GrandTotal` (**check every expected cell >= 5!**).
  3. Formula: `=CHISQ.TEST(B2:D3, B7:D8)` (returns *p*-value directly!).
  4. Critical value (`α = 0.05`, `df = (r-1)*(c-1)`): `=CHISQ.INV.RT(0.05, df)`.
- **One-Way ANOVA (`Data > Data Analysis > Anova: Single Factor`):**
  - Arrange each group in its **own contiguous column** (zero gaps).
  - Read `F`, `F crit`, and **`P-value`**. If `p < 0.05`, run **post-hoc** pairwise comparisons (e.g., Tukey-Kramer in MegaStat or Bonferroni-adjusted `α' = 0.05 / k` — **never** run unchecked unadjusted *t*-tests!).

### 2.4 Correlation & Regression
- **Correlation matrix:** `Data > Data Analysis > Correlation` (static snapshot) OR dynamic `=CORREL(X, Y)`. *(Remember: correlation ≠ causation! Check scatter plot for nonlinear curves!)*
- **Simple Linear Regression (`y = b0 + b1*x`):**
  - Slope `b1`: `=SLOPE(Y_range, X_range)`
  - Intercept `b0`: `=INTERCEPT(Y_range, X_range)`
  - `R²`: `=RSQ(Y_range, X_range)`
  - Prediction: `=FORECAST.LINEAR(x_new, Y_range, X_range)`
- **Multiple Regression:** `Data > Data Analysis > Regression` (check **`Residuals`** + **`Residual Plots`**!). Key output audit:
  1. **Adjusted `R²`** (penalizes useless extra predictors — always prefer over raw `R²` for multiple predictors!).
  2. **Significance `F`** (overall model test).
  3. Per-variable **`P-value`** & **95% CI** (`Lower 95%`..`Upper 95%` — if interval crosses `0`, predictor isn't significant at `α=0.05`).
  4. **Multicollinearity check:** inspect correlation between predictors (`|r| > 0.8` -> suspect VIF > 5).
  5. **Residual plot:** verify random cloud around `0` (no funnel = homoscedasticity; no curve = linearity).

---

## 3. Plain-Language `p-value` Interpretation Guide

> **Definition (Plain English):** *"Assuming the null hypothesis (`H0` = no difference / no effect) were truly correct, the `p-value` is the probability of observing data at least as extreme as ours purely by random chance."*

| `p-value` (at `α = 0.05`) | Plain-Language Conclusion | Statistical Verdict |
| :--- | :--- | :--- |
| **`p < 0.001`** | Very strong evidence against "no effect" | Reject `H0` (`p < 0.001`) |
| **`0.001 <= p < 0.01`** | Strong evidence against "no effect" | Reject `H0` (`p < 0.01`) |
| **`0.01 <= p < 0.05`** | Moderate evidence against "no effect" | Reject `H0` (`p < 0.05`) |
| **`0.05 <= p < 0.10`** | Weak/suggestive evidence — inconclusive | Fail to reject `H0` |
| **`p >= 0.10`** | Data is consistent with random noise | Fail to reject `H0` |

### 3 Common `p-value` Fallacies (NEVER Write These!)
1. **WRONG:** *"p = 0.03 means there is a 3% chance `H0` is true."* -> **RIGHT:** 3% chance of seeing data this extreme *if* `H0` is true.
2. **WRONG:** *"p = 0.42 proves there is zero difference (`H0` accepted)."* -> **RIGHT:** We **fail to reject `H0`** (could be underpowered / small `n`!).
3. **WRONG:** *"p < 0.001 means the effect is huge and important."* -> **RIGHT:** With `n = 100,000`, a tiny `$0.05` difference yields `p < 0.001`! **Always report Effect Size** (Cohen's `d`, `% change`, `R²`, or Confidence Interval) alongside `p`.

---

## 4. What-If Analysis: `Goal Seek`, `Scenario Manager` & `Solver`

### 4.1 `Goal Seek` (1 Variable, 1 Target)
`Data > Forecast > What-If Analysis > Goal Seek...`
- **Set cell:** Formula cell (e.g., `Profit`, `=B6`).
- **To value:** Target (e.g., `50000`).
- **By changing cell:** Hardcoded input cell (e.g., `UnitsSold`, `B2` — **cannot** be a formula!).
- **Guard:** Always snapshot the baseline input first (`Goal Seek` overwrites the input cell!).

### 4.2 `Scenario Manager` (Compare Multiple Named Futures)
`Data > Forecast > What-If Analysis > Scenario Manager...`
1. Click **`Add...`** -> create **`Best Case`**, **`Base Case`**, **`Worst Case`** specifying up to 32 changing cells.
2. Click **`Summary...`** -> choose **Scenario summary** -> select result cells (`Revenue`, `EBITDA`, `Cash`). Excel generates a clean comparison table! *(Tip: Name cells first so the summary shows labels like `UnitPrice` instead of `$B$3`!)*

### 4.3 `Solver` Add-in (Constrained Optimization)
Enable via `File > Options > Add-ins > Excel Add-ins > Go... > Solver Add-in` -> opens under **`Data > Analyze > Solver`**.

1. **Set Objective:** Single formula cell (e.g., Total Profit) -> **`Max`**, **`Min`**, or **`Value Of`**.
2. **By Changing Variable Cells:** Decision variables (e.g., `Units_A:Units_D`).
3. **Subject to the Constraints:** e.g.:
   - `LaborUsed <= LaborAvailable`
   - `Units_A:Units_D >= 0` *(or check **`Make Unconstrained Variables Non-Negative`**)*
   - `Units_A:Units_D = integer` *(if discrete products — beware slower solving!)*
4. **Select Solving Method:**
   - **`Simplex LP`:** Linear models only (guaranteed **global optimum**, super fast!).
   - **`GRG Nonlinear`:** Smooth nonlinear curves (`x^2`, ratios; may hit local optimum — enable `Multistart`!).
   - **`Evolutionary`:** Non-smooth `IF`/`VLOOKUP`/`MIN`/`MAX` models (slow, heuristic).
5. Click **`Solve`** -> generate **`Answer Report`** + **`Sensitivity Report`** (shows **Shadow Price** = value of 1 extra unit of a binding resource constraint!).

---

## 6. Video-Mined Forecasting (`FORECAST.ETS`), Solver Decisions & Histogram Bins (`v1.5`)

*Distilled from Leila Gharani's [`dRm5MEoA3OI`](https://www.youtube.com/watch?v=dRm5MEoA3OI) (`1.22M` views, 10 chapters), [`j22tLUQQDh4`](https://www.youtube.com/watch?v=j22tLUQQDh4) (`997K` views, 8 chapters), and [`_nUhGuWkSzE`](https://www.youtube.com/watch?v=_nUhGuWkSzE) (`549K` views, 7 chapters).*

### 6.1 `Goal Seek` vs `Solver` Decision Matrix (`dRm5MEoA3OI`)
| Feature | `Goal Seek` (`Data > What-If`) | `Solver` Add-in (`Data > Analyze`) |
| :--- | :--- | :--- |
| Changing cells | **Exactly `1`** cell | Up to **`200`** variables |
| Constraints | None | Multiple (`<=`, `>=`, `=`, `int`, `bin`, `dif`) |
| Goal types | Target exact value only | **Maximize / Minimize / Exact Value** |
| Best real use | Break-even units, target loan rate | Budget allocation across projects, staffing shifts, product mix |
- **Pro Solver Rule:** Always **reference constraint cells** (e.g., `$C$10 <= $D$10`), never hardcode `50000` inside the Solver dialog — lets managers tweak assumptions and click `Solve` again cleanly!

### 6.2 Seasonal Time-Series Forecasting (`Forecast Sheet` / `FORECAST.ETS`)
For monthly/daily revenue with repeating seasonality (Ramadan/Q4 spikes, weekend POS peaks):
1. Select clean evenly spaced timeline + values → **`Data > Forecast Sheet`** (creates chart + table + Upper/Lower Confidence Bounds automatically!).
2. Under **`Options`**:
   - **Seasonality:** leave `Detect automatically` first, or override explicitly (`12` monthly, `7` daily, `4` quarterly).
   - **Missing Points:** `Interpolation` (default) for gaps vs `Zeros` for closed-store days.
   - **Duplicate Timestamps:** aggregate via `SUM` or `AVERAGE` *before* forecasting!
3. Underlying live formulas (Excel 2016+):
   - Point forecast: `=FORECAST.ETS(target_date, actual_values, timeline, [seasonality], [data_completion], [aggregation])`
   - Confidence interval (`95%`): `=FORECAST.ETS.CONFINT(target_date, actual_values, timeline, 0.95, ...)`
   - Sanity-check model fit: `=FORECAST.ETS.STAT(actual_values, timeline, 8)` (returns `SMAPE` error % — lower is better; flag forecasts where `SMAPE > 25%`!).

### 6.3 Clean Histogram Bin Sizing (`_nUhGuWkSzE`)
- Never trust default auto-bins when outliers distort distributions (e.g., executive salary `$250K` squashing `$2K–$8K` staff bars!).
- Right-click horizontal axis → **`Format Axis > Axis Options`**:
  - Set a **human round `Bin width`** (e.g., `$500` or `5 days`) using Freedman–Diaconis / Sturges (`~6–12` clean bins).
  - Enable **`Overflow bin`** (groups extreme highs into `> $10,000`) and **`Underflow bin`** (`<= $1,000`) so the core distribution reads sharply while preserving 100% of observations!
  - Set **`Gap Width = 5%`** (histograms touch or near-touch — distinct from categorical bar charts!).
