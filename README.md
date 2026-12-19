# Sector portfolio allocation and backtest (Excel VBA)

Backtest of Markowitz portfolios built on the sector indices of the S&P 500 and the STOXX Europe 600. The portfolios are re-estimated every six months on past data only and tested on the following months. Written in Excel VBA, with Solver for the optimisation.

Academic project, BSc Applied Economics (Economics and Financial Engineering), Université Paris-Dauphine - PSL, 2026. Ranked 1st in the class.

There are two workbooks:

| Workbook | What it does |
|---|---|
| `1_markowitz.xlsm` | Backtests minimum-variance and maximum certainty-equivalent portfolios, using historical average returns as expected returns. |
| `2_previsions.xlsm` | Same backtest, but expected returns come from regressions on valuation and macroeconomic variables. |

**The data file, `Data.xlsx`, is not published because it contains Bloomberg data. The code and the results can be read here, but the macros cannot be run without it.**

## Method

- **Universes:** 24 S&P 500 industry groups and 19 STOXX Europe 600 supersectors (18 in the forecast model), monthly net total return indices.
- **Rolling window:** each portfolio is estimated on the previous 72 months, and its weights are kept constant for the next 6 months. Only data known at the rebalancing date is used.
- **Portfolios (Solver):**
  - minimum variance;
  - maximum certainty equivalent, `E(r) - λ/2 × σ²`, with risk aversion λ = 1, 3 and 5;
  - each one with and without short selling.
- **Benchmarks:** equal-weighted portfolio of the sectors and the market index (SPX, SXXP).
- **Metrics:** annualised return and volatility, Sharpe ratio (risk-free rate set to 0), certainty equivalent, maximum drawdown, Calmar ratio, kurtosis, 5% VaR (normal and historical), average Herfindahl concentration of the weights.
- **Forecast model (`2_previsions.xlsm`):** for each sector and each window, the next 6-month return is regressed (OLS, with `LINEST`) on two variables taken at the end of the previous month:
  - model 1: sector dividend yield and the 10Y-3M term spread;
  - model 2: sector P/E ratio and the OECD composite leading indicator.

  The forecast is turned into a monthly expected return. The covariance matrix is still estimated on past returns.

## Results

All figures come from the workbooks in this repository. The charts are redrawn from the result files produced by the macros, to make them easier to read. The two backtests below are out-of-sample and without short selling. Sharpe ratios use a zero risk-free rate.

### Historical mean returns (`1_markowitz.xlsm`)

S&P 500 from October 2007, STOXX 600 from December 2006, both to February 2026.

| Sharpe ratio (max drawdown) | S&P 500 | STOXX 600 |
|---|---:|---:|
| Minimum variance | 0.75 (35%) | 0.61 (39%) |
| Max certainty equivalent, λ = 1 | 0.59 (49%) | 0.26 (73%) |
| Max certainty equivalent, λ = 3 | 0.65 (47%) | 0.21 (70%) |
| Max certainty equivalent, λ = 5 | 0.62 (46%) | 0.23 (64%) |
| Equal-weighted | 0.66 (52%) | 0.48 (53%) |
| Index | 0.68 (51%) | 0.45 (54%) |

![Backtest with historical mean returns](images/1_markowitz_backtest.svg)

Minimum variance gives the best Sharpe ratio in both universes, and its maximum drawdown is about 15 points lower than the index's. On average, more than 80% of it is invested in defensive sectors (utilities, health care, consumer staples, telecoms). In the US, this also means a lower return than the index, 9.3% a year against 10.6%.

In the US, the maximum certainty-equivalent portfolios have the highest returns, from 11.0% a year (λ = 5) to 13.1% (λ = 1), against 10.6% for the index. They mostly buy the sectors with the best past returns, and in the US these sectors kept doing well. More than half of the gains come from retailing and semiconductors. The volatility is also higher, so the Sharpe ratios stay slightly below the index's.

This did not work in Europe, where the same portfolios return less than the index. Past winners did not keep their lead in the same way, and basic resources cost them the most. These portfolios hold very few sectors (between 1.5 and 3.5 on average), so the result depends a lot on a few good or bad picks.

<details>
<summary><b>Other indicators</b> (click to expand)</summary>

Return, volatility and certainty equivalent (computed with λ = 3 for every portfolio) are annualised. The 5% VaR is expressed as a monthly return. The HHI is the average Herfindahl index of the weights: a value close to 1 means a very concentrated portfolio.

**S&P 500**

| | Return | Volatility | Calmar ratio | Certainty equivalent | VaR, normal | VaR, historical | Excess kurtosis | HHI |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| Minimum variance | 9.3% | 12.5% | 0.26 | 7.0% | -5.1% | -5.4% | 1.14 | 0.22 |
| Max certainty equivalent, λ = 1 | 13.1% | 22.2% | 0.27 | 5.7% | -9.3% | -11.8% | 0.96 | 0.89 |
| Max certainty equivalent, λ = 3 | 12.9% | 19.9% | 0.27 | 7.0% | -8.3% | -10.2% | 1.23 | 0.67 |
| Max certainty equivalent, λ = 5 | 11.0% | 17.7% | 0.24 | 6.3% | -7.4% | -8.7% | 2.09 | 0.52 |
| Equal-weighted | 10.6% | 15.9% | 0.20 | 6.8% | -6.6% | -7.3% | 1.76 | 0.04 |
| Index | 10.6% | 15.6% | 0.21 | 6.9% | -6.5% | -8.0% | 1.01 | – |

**STOXX 600**

| | Return | Volatility | Calmar ratio | Certainty equivalent | VaR, normal | VaR, historical | Excess kurtosis | HHI |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| Minimum variance | 7.4% | 12.1% | 0.19 | 5.2% | -5.1% | -4.8% | 1.63 | 0.31 |
| Max certainty equivalent, λ = 1 | 5.4% | 21.3% | 0.07 | -1.4% | -9.5% | -9.3% | 3.98 | 0.77 |
| Max certainty equivalent, λ = 3 | 3.9% | 18.6% | 0.06 | -1.3% | -8.4% | -9.4% | 3.51 | 0.60 |
| Max certainty equivalent, λ = 5 | 3.8% | 16.5% | 0.06 | -0.2% | -7.4% | -7.3% | 2.12 | 0.49 |
| Equal-weighted | 7.2% | 15.1% | 0.14 | 3.8% | -6.5% | -6.6% | 1.97 | 0.05 |
| Index | 6.5% | 14.6% | 0.12 | 3.4% | -6.3% | -6.4% | 1.53 | – |

</details>

<br>

### OLS forecasts (`2_previsions.xlsm`)

S&P 500 from May 2009, STOXX 600 from September 2010, both to February 2026. Model 1 uses the dividend yield and the term spread, model 2 the P/E ratio and the OECD leading indicator.

| Sharpe ratio (max drawdown) | S&P 500 | STOXX 600 |
|---|---:|---:|
| Minimum variance | 1.04 (20%) | 0.84 (22%) |
| Max certainty equivalent, λ = 1, model 1 | 0.76 (45%) | 0.16 (51%) |
| Max certainty equivalent, λ = 3, model 1 | 0.84 (38%) | 0.31 (40%) |
| Max certainty equivalent, λ = 5, model 1 | 0.86 (36%) | 0.42 (39%) |
| Max certainty equivalent, λ = 1, model 2 | 0.78 (28%) | 0.33 (40%) |
| Max certainty equivalent, λ = 3, model 2 | 0.89 (27%) | 0.43 (38%) |
| Max certainty equivalent, λ = 5, model 2 | 0.99 (28%) | 0.46 (36%) |
| Equal-weighted | 1.05 (23%) | 0.74 (25%) |
| Index | 1.05 (24%) | 0.73 (23%) |

![Backtest with OLS forecasts](images/2_forecast_backtest.svg)

In the US, all the portfolios based on forecasts return more than the index, between 16.1% and 18.3% a year against 14.9%. Semiconductors contribute the most with both models. As in the first backtest, the volatility is higher too, so the Sharpe ratios stay below the index's. Model 1 has the highest returns, but its drawdowns are much larger than those of model 2.

In Europe, they all return less than the index (9.6% a year). Autos are the worst pick for model 1, construction for model 2. Neither model beats the minimum-variance portfolio, which does not use expected returns at all.

Model 2 has the better Sharpe ratios in both universes. For both models, the Sharpe ratio goes up with risk aversion, so the portfolios do better when they rely less on the forecasts. The forecasts themselves are fragile: the average R² is about 20% in sample, and for almost every sector the coefficients change sign at some point during the backtest. The portfolios also hold only one or two sectors on average, so a few picks make most of the result.

These backtests start later because the valuation data does not go back as far, so the results cannot be compared directly with the previous section.

<details>
<summary><b>Other indicators</b> (click to expand)</summary>

Return, volatility and certainty equivalent (computed with λ = 3 for every portfolio) are annualised. The 5% VaR is expressed as a monthly return. The HHI is the average Herfindahl index of the weights: a value close to 1 means a very concentrated portfolio.

**S&P 500**

| | Return | Volatility | Calmar ratio | Certainty equivalent | VaR, normal | VaR, historical | Excess kurtosis | HHI |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| Minimum variance | 12.2% | 11.8% | 0.60 | 10.2% | -4.6% | -4.7% | 0.87 | 0.23 |
| Max certainty equivalent, λ = 1, model 1 | 17.3% | 22.9% | 0.39 | 9.5% | -9.3% | -8.8% | 1.45 | 0.97 |
| Max certainty equivalent, λ = 3, model 1 | 18.3% | 21.9% | 0.48 | 11.1% | -8.8% | -8.8% | 1.62 | 0.90 |
| Max certainty equivalent, λ = 5, model 1 | 17.6% | 20.5% | 0.49 | 11.3% | -8.2% | -8.0% | 1.89 | 0.79 |
| Max certainty equivalent, λ = 1, model 2 | 16.1% | 20.6% | 0.58 | 9.7% | -8.4% | -8.4% | 0.52 | 0.95 |
| Max certainty equivalent, λ = 3, model 2 | 16.2% | 18.3% | 0.59 | 11.2% | -7.3% | -7.9% | 0.31 | 0.76 |
| Max certainty equivalent, λ = 5, model 2 | 16.8% | 16.9% | 0.60 | 12.5% | -6.6% | -6.8% | 0.12 | 0.69 |
| Equal-weighted | 14.8% | 14.1% | 0.65 | 11.8% | -5.4% | -5.7% | 1.05 | 0.04 |
| Index | 14.9% | 14.2% | 0.62 | 11.9% | -5.5% | -6.0% | 0.60 | – |

**STOXX 600**

| | Return | Volatility | Calmar ratio | Certainty equivalent | VaR, normal | VaR, historical | Excess kurtosis | HHI |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| Minimum variance | 10.1% | 12.0% | 0.46 | 7.9% | -4.8% | -4.3% | 1.89 | 0.31 |
| Max certainty equivalent, λ = 1, model 1 | 3.2% | 19.8% | 0.06 | -2.7% | -9.0% | -9.3% | 1.38 | 0.91 |
| Max certainty equivalent, λ = 3, model 1 | 5.6% | 18.2% | 0.14 | 0.7% | -8.0% | -7.7% | 2.06 | 0.77 |
| Max certainty equivalent, λ = 5, model 1 | 7.1% | 16.9% | 0.18 | 2.8% | -7.3% | -7.4% | 3.09 | 0.67 |
| Max certainty equivalent, λ = 1, model 2 | 6.5% | 19.6% | 0.16 | 0.8% | -8.6% | -8.0% | 1.34 | 0.92 |
| Max certainty equivalent, λ = 3, model 2 | 7.8% | 18.1% | 0.20 | 2.9% | -7.9% | -7.2% | 1.53 | 0.78 |
| Max certainty equivalent, λ = 5, model 2 | 7.8% | 16.9% | 0.22 | 3.6% | -7.3% | -6.4% | 1.90 | 0.71 |
| Equal-weighted | 10.2% | 13.7% | 0.41 | 7.3% | -5.6% | -5.2% | 2.26 | 0.06 |
| Index | 9.6% | 13.1% | 0.43 | 7.0% | -5.4% | -5.4% | 1.57 | – |

</details>

<br>

## Limits

- With short selling and no limit on leverage, the maximum certainty-equivalent portfolios take extreme positions and lose more than their capital, so only the results without short selling are reported above. The minimum-variance portfolio holds up (Sharpe ratio of 0.73 in the US and 0.48 in Europe).
- Each regression is estimated on 72 months of overlapping 6-month returns, so the residuals are autocorrelated. The t-stats and the R² look better than they really are, so they say little about whether the coefficients are significant.
- Transaction costs are ignored.
- The 6-month forecast is divided by 6 to get a monthly expected return, which ignores compounding. This only concerns the input of the optimisation: the annualised returns of the backtests are compounded.

## Running the workbooks

The macros need the file `Data.xlsx`, which you select when they start. It holds the monthly series of each sector index, with one sheet per universe, and a sheet of macroeconomic indicators.

1. Open a workbook and enable macros. The Solver add-in must be enabled in Excel.
2. On the `optimisation` sheet, choose the universe (`S&P500` or `STOXX600`) and, in `2_previsions.xlsm`, the model (1 or 2).
3. Click **Tout exécuter**. The results are saved in a new file in the same folder.

The VBA code is also exported as text in [`vba/`](vba), so it can be read without opening Excel. Comments and interface are in French.
