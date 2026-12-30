---
name: returns-risk-analysis
description: Analyze historical investment price data, calculate return and risk metrics, and explain the assumptions and limitations of the results.
---

# Returns and risk analysis

Use this skill when a user needs to assess an investment's historical performance or risk from a dated price series. Treat historical measures as descriptive, not as forecasts or investment advice.

## Workflow

1. Confirm the asset, date range, price field, currency, and sampling frequency. Check for adjusted prices when distributions or corporate actions may matter.
2. Validate that observations are dated, ordered, have positive numeric prices, and do not contain unexplained gaps or duplicates. Do not silently fill missing data.
3. For a quick command-line analysis, prepare a CSV with `date` and `price` columns and run `node scripts/build.js <prices.csv>`. Use `--periods-per-year` to match the sampling frequency (252 for trading days, 12 for monthly observations), and optionally set `--risk-free-rate` as an annual decimal such as `0.02`.
4. Explain the reported values, input period, frequency assumption, risk-free rate, and any data-quality limitations. Avoid implying that past performance predicts future results.

## Metrics and conventions

The script calculates simple period returns from consecutive prices, total return, annualized geometric return, annualized sample volatility, annualized downside deviation relative to the per-period risk-free rate, annualized Sharpe and Sortino ratios, and maximum drawdown. Ratios are `null` when their denominator is zero.

Annualization uses the number of observed return periods and the configured periods per year. The default is 252. Prices must be positive and dated in ascending order using `YYYY-MM-DD`. The script does not adjust prices for dividends, splits, fees, taxes, or inflation.

## Supporting script

- `scripts/build.js` reads a dated price CSV and writes the metrics as JSON to standard output. It has no third-party dependencies.
