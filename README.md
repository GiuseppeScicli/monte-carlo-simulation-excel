# Monte Carlo Simulation in Excel

**Statistical simulation built entirely with worksheet formulas: random number generators, random variate generation, Monte Carlo inference and regression experiments.**

![Excel 2016+](https://img.shields.io/badge/Excel-2016%2B-217346?logo=microsoftexcel&logoColor=white)
![No VBA](https://img.shields.io/badge/VBA-none-lightgrey)
![License: MIT](https://img.shields.io/badge/License-MIT-blue)

![The JB_Power sheet in Excel: editable inputs, live results, self-updating conclusions and chart](images/excel_workbook_preview.png)
*The `JB_Power` sheet of `03_Monte_Carlo_Inference.xlsx`: editable inputs (yellow), live results, written conclusions and the chart all recalculate with every press of F9.*

This project collects four Excel workbooks on the core topics of the MSc course *Simulation Methods for Statistics*. Every simulation, test and conclusion is a live formula: there are no macros, no add-ins and no pasted values. Press **F9** and every Monte Carlo study runs again with new random numbers; tables, charts and written conclusions update to match. (The logistic-map and middle-square generators are deterministic: they change only when you edit their seeds.)

The workbooks are designed to show two things:

* **Statistics.** I can design a simulation study, choose the right test, compare simulated results with theory and read the evidence critically (including spotting when a method does not work).
* **Excel.** I can build large, structured, auditable models: about 575,000 formulas across 17 analysis sheets, organised with a consistent layout, documented inputs and self-updating results.

---

## Key findings

| Study | Result |
|---|---|
| Logistic map as a random number generator | The raw sequence fails uniformity (arcsine law). The transform (2/π)·asin(√x) fixes the marginal law: from the default seed it passes KS, Ljung–Box and the runs test, while the χ² test still rejects at 5% (p ≈ 0.04). The lag plot shows that each value remains a deterministic function of the previous one. |
| LCG1 vs LCG2 | Neither generator meets the Hull–Dobell full-period conditions. For 1,260 of the 1,267 possible clock seeds LCG1 cycles after **36** values and fails the test battery. LCG2 reaches period **990** for 96% of seeds (198 or 30 for the rest) and then passes the uniformity and runs tests; Ljung–Box can still reject for some seeds (for example seed 994, p ≈ 0.003). |
| Acceptance–rejection for the inverse Gaussian | The proposed Gamma envelope is **not valid**: its tail is lighter than the target's, so no finite M exists, and with M = 1.7 it misses **10.4%** of the target probability. F(18, 4) is a valid envelope with M ≥ **3.40**. |
| Kumaraswamy calibration | a = 3.23, b = 5.92 give E(X) = 0.500 and Var(X) = 0.025. Numerical integration matches the exact Beta-function moments to 10⁻¹¹. |
| Jarque–Bera at n = 100 | The simulated 4% critical value is about 6.2 (a 1,000-replication run moves by roughly ±0.3; a 200,000-replication check gives 6.20), against 6.44 for χ²(2), so the asymptotic test is slightly conservative (actual size ≈ 3.7%). Power against Gamma(12, 1.83) is only about **40%**. |
| Two-sample z test with Gamma populations | Size stays close to 5%. Simulated power is about 85%, against 82% from the large-sample formula. |
| Trimmed mean on Cauchy data | The trimmed mean is about **1.9× more concentrated** (IQR) than the sample mean, and the median about 2.3×. With n = 6 and one value trimmed per tail, the trimmed mean still contains X(2) and X(5), so like the mean it has no finite variance. The IQR is the right yardstick. |
| Misspecified regression | Fitting a line to a cubic model, OLS estimates the pseudo-true slope **28**, not the structural coefficient 10. |
| Omitted-variable bias | With ρ(X, Z) = 0.7 the short-regression estimate centres on **0.19** instead of 0.75, exactly as the formula βX + βZ·ρσZ/σX predicts. |

*Simulated figures change at every recalculation. The ones above are typical values.*

---

## Repository structure

```
monte-carlo-simulation-excel/
├── workbooks/
│   ├── 01_Pseudo_Random_Generators.xlsx
│   ├── 02_Random_Variate_Generation.xlsx
│   ├── 03_Monte_Carlo_Inference.xlsx
│   └── 04_Regression_Simulation.xlsx
├── images/            # figures used in this README
├── presentation/      # project slides (English and Italian)
└── LICENSE
```

---

## Module 1: Pseudo-random number generators

`workbooks/01_Pseudo_Random_Generators.xlsx`

Three classic generators are built from scratch with recursive formulas. Each one is validated with the same test battery: chi-square and Kolmogorov–Smirnov for uniformity, Ljung–Box on 20 autocorrelations for independence, the runs up-and-down test for patterns, and direct detection of the cycle length.

| Sheet | Content |
|---|---|
| `Logistic_Map` | x(k+1) = λx(k)(1 − x(k)), raw and arcsine-corrected sequence |
| `Middle_Square` | Von Neumann's method with three 8-digit seeds, automatic ranking of the seeds on each criterion |
| `LCG_Comparison` | Two linear congruential generators from the same clock-based seed (`NOW()`), period measurement |

![Lag plots](images/m1_lag_plots.png)

**Excel highlights:**
* Exact integer arithmetic for 16-digit squares, avoiding floating-point loss (x = h·10⁴ + l).
* KS statistic from `SMALL`-sorted samples.
* Lagged correlations with `CORREL(INDEX(..):INDEX(..))`.
* Cycle detection with `MATCH`.

---

## Module 2: Random variate generation

`workbooks/02_Random_Variate_Generation.xlsx`

| Sheet | Technique |
|---|---|
| `AR_Inverse_Gaussian` | Acceptance–rejection with two candidate envelopes. sup f/g is checked on a grid, along with the probability left uncovered. The chi-square test uses the closed-form IG CDF. |
| `AR_Cauchy` | Acceptance–rejection, Normal vs Student-t(1) envelope, optimal M = 1/γ. Chi-square test on equiprobable classes from Cauchy quantiles. |
| `Kumaraswamy_Calibration` | Parameter calibration to target moments. Numerical vs exact moments (`GAMMALN`), with a two-way sensitivity table and colour scale. |
| `Mixed_Distribution` | Composition method for a mixed discrete/continuous variable: `INDEX/MATCH` inverse transform plus closed-form Kumaraswamy quantile |
| `Bivariate_Normal` | Cholesky construction with common random numbers and Fisher-z confidence intervals for ρ |
| `Exp_Order_Statistics` | Max, min and sum of five exponentials, tested with KS and chi-square against their exact laws (including Erlang) |

![Acceptance-rejection](images/m2_acceptance_rejection.png)

---

## Module 3: Monte Carlo inference

`workbooks/03_Monte_Carlo_Inference.xlsx`

Each sheet holds 1,000 replications, one row per simulated sample, with the statistics computed next to the raw data.

| Sheet | Question |
|---|---|
| `JB_Size` | What is the real critical value of the Jarque–Bera test at n = 100, and does χ²(2) already hold? |
| `JB_Power` | How often does JB detect a Gamma(12, 1.83) population? (asymptotic and size-adjusted power) |
| `ZTest_Size` | Is the two-sample z statistic N(0,1) when populations are skewed and samples small? |
| `ZTest_Power` | Simulated power vs the large-sample power formula |
| `Trimmed_Mean_Cauchy` | Mean vs trimmed mean vs median when the variance does not exist |

![Size and power](images/m3_size_and_power.png)

**Excel highlights:**
* Central moments with `DEVSQ` and `SUMPRODUCT` on each row.
* Critical values with `PERCENTILE.INC`.
* Simulated p-values with `COUNTIF`.
* Monte Carlo standard errors behind every estimated size and power.

---

## Module 4: Regression by simulation

`workbooks/04_Regression_Simulation.xlsx`

| Sheet | Experiment |
|---|---|
| `OLS_Misspecified` | 200 linear fits of a cubic model, with the pseudo-true slope computed in closed form from the moments of the uniform distribution |
| `OVB_Independent` | Short vs long regression when the omitted Z is independent of X: no bias, but more variance |
| `OVB_Correlated` | Same with ρ = 0.7: bias, variance inflation and RMSE compared with theory |

![Regression experiments](images/m4_regression.png)

**Excel highlights:**
* Two-regressor OLS coefficients from the covariance matrix (`COVARIANCE.P`, `VAR.P`), without the Analysis ToolPak.
* Theoretical standard deviations for normal regressors placed next to the simulated ones.

---

## How the workbooks are organised

Every workbook opens on an **Overview** sheet with the list of analyses (hyperlinked), the key results pulled live from each sheet and a legend. Every analysis sheet follows the same top-down layout:

1. **Title, objective and method.** What the sheet does and how.
2. **Parameters.** Editable inputs in blue on yellow. Change them and everything updates. Sample sizes and replication counts are fixed by the sheet layout: they appear in grey italic, are computed from the layout (`ROWS`/`COLUMNS`) and feed every formula that needs them.
3. **Results.** The main statistics, with key figures in green.
4. **Conclusions.** Written by `IF()`/`TEXT()` formulas, so the verdict always matches the current numbers.
5. **Charts.** Native Excel charts linked to the tables.
6. **Helper tables and simulated data.** Everything is visible and auditable.

## Skills demonstrated

| Statistics & simulation | Excel |
|---|---|
| PRNG design and testing (χ², KS, Ljung–Box, runs) | Large structured models (up to 330k formulas in one file) |
| Inverse transform, acceptance–rejection, composition | Array logic without dynamic arrays: `SUMPRODUCT`, `COUNTIFS`, `INDEX/MATCH` |
| Envelope validity and efficiency of samplers | Statistical functions: `NORM/GAMMA/F/T/CHISQ.*`, `PERCENTILE.INC`, `LINEST`-free OLS |
| Size, power and size-adjusted power of tests | Self-updating narrative conclusions with `IF` + `TEXT` |
| Robust estimation, heavy-tailed distributions | Conditional formatting, hyperlinks, native charts, cross-sheet links |
| Misspecification, omitted-variable bias, RMSE | Consistent documentation and colour-coded input/output design |

## How to use

1. Download the `workbooks/` folder and open any file in **Excel 2016 or later** (also Microsoft 365).
2. Start from the **Overview** sheet.
3. Press **F9** to rerun all simulations, or edit any yellow input cell.
4. `03_Monte_Carlo_Inference.xlsx` holds about 250,000 random cells. If Excel feels slow, set *Formulas → Calculation Options → Manual* and press F9 when needed.

The README figures were drawn from one recalculated draw of the workbooks, so your numbers will differ slightly every time you recalculate.

## Background

The project grew out of the exercises of the MSc course *Simulation Methods for Statistics*. For this portfolio the material is organised by topic into four workbooks that share the same structure, with every result checked against theory or a formal test.

## Author

**Giuseppe Scicli** · [LinkedIn](https://www.linkedin.com/in/giuseppe-scicli-2830421b7) · [GitHub](https://github.com/GiuseppeScicli)

Released under the [MIT License](LICENSE).
