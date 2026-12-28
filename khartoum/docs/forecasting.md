# Forecasting in Khartoum

## Check a forecast in two minutes

Open **Example gallery → Paddock** or [Paddock.khartoum](../examples/Paddock.khartoum). The Riding school sheet holds three years of monthly bookings. The Forecast sheet shows the next six months.

1. Look at `H4`. The detected cycle is 12 months. The first forecast in `C52` is about 237.45 bookings. Its 95% interval runs from about 211.29 to 263.61.
2. Enter `80%` in `H3`. Columns D and E move closer together. The point forecast stays the same. Enter the percent sign so the cell stores `0.8`.
3. Enter `0` in `H2` to fit just the trend. Try `12` for a fixed annual cycle, or `1` to detect it again.
4. On **Riding school**, select `A1:B37` and choose **Data → Forecast sheet…**. Set **Test periods** to `3`. Check the mean absolute error against the last three actual counts. The chart keeps those actuals visible while the model predicts them using earlier history.

The [Excel version](../examples/Paddock.xlsx) includes the source observations, formulas and chart. In Excel, use a version that supports both ETS and dynamic arrays.

## Start with your own observations

Choose one time column and one matching column of measurements. Use numeric periods or actual date cells. In the dialog, select the future horizon, chart style, confidence interval, missing-value rule and duplicate handling. The preview uses the worksheet evaluator. **Create sheet** makes one undoable change.

The generated sheet links to the original cells. Editing a measurement recalculates the report. If you append rows or change which observations share a time, generate a new report for the revised ranges. The chart accepts up to 4,096 historical and future periods combined. Keep two or more distinct training times and enough complete history to estimate the requested cycle.

## Use a formula directly

With times in `A2:A37`, observations in `B2:B37` and the next six dates in `A38:A43`, enter the following in `C38`. Leave space through `C43` for the results.

```text
=FORECAST.ETS(A38:A43,$B$2:$B$37,$A$2:$A$37,12,1,1)
```

For the interval, put a half-width in `D38`, the lower bound in `E38` and the upper bound in `F38`.

```text
=FORECAST.ETS.CONFINT(A38:A43,$B$2:$B$37,$A$2:$A$37,95%,12,1,1)
=C38#-D38#
=C38#+D38#
```

The last three arguments select the seasonal cycle, missing-value treatment and aggregation. Seasonality `1` requests automatic detection, `0` selects trend only and `2` through `8760` set a cycle length. Missing-value mode `1` uses the mean of the bracketing observations for each gap and `0` inserts zeros. Aggregation codes `1` through `7` select AVERAGE, COUNT, COUNTA, MAX, MEDIAN, MIN and SUM in order.

Use `=FORECAST.ETS.SEASONALITY(B2:B37,A2:A37)` to inspect the detected cycle. `=FORECAST.ETS.STAT(B2:B37,A2:A37,6,12)` reports model mean absolute error for the 12-period fit. The dialog's test error measures the periods you specifically held out. These errors can differ.

| STAT code | Result |
|---|---|
| 1, 2, 3 | Level, trend and seasonal smoothing coefficients |
| 4, 5 | Mean absolute scaled error and symmetric mean absolute percentage error |
| 6, 7 | Mean absolute error and root mean squared error |
| 8 | Timeline step |

Microsoft describes the [Forecast Sheet workflow](https://support.microsoft.com/en-us/excel/create-a-forecast-in-excel-for-windows), [point forecasts](https://support.microsoft.com/en-us/excel/functions/forecast-ets-function), [cycle detection](https://support.microsoft.com/en-us/excel/functions/forecast-ets-seasonality-function), [intervals](https://support.microsoft.com/en-us/excel/functions/forecast-ets-confint-function) and [statistics](https://support.microsoft.com/en-us/excel/functions/forecast-ets-stat-function).

## What the Blood evaluator does

- **Prepare the timeline.** Sort observations, combine duplicate dates and infer a regular cadence. Month-aligned and month-end dates use the calendar. For other series, times have to fall within a tenth of a step of the inferred grid. More than 30% missing points or a target before the last training date can produce `#NUM!`.
- **Find the cycle.** Remove a fitted slope, score lagged correlations and check promising periods in full. A tapered frequency comparison helps distinguish a short cycle from a longer harmonic. This draws on [Vlachos, Yu and Castelli's work on periodicity](https://research.ibm.com/publications/on-periodicity-detection-and-structural-periodic-similarity).
- **Fit an additive model.** Estimate starting level, trend and, where applicable, a phase offset. Test a finite grid of smoothing coefficients using a validation window. A short series can be extended for initialization and parameter choice. The final fit walks the observed history. For an innovation `e`, the updates add `αe` to the predicted level, `βe` to the slope and `γe` to the phase offset. The slope coefficient here is in innovation form. The [Holt–Winters overview](https://otexts.com/fpp3/holt-winters.html) explains the underlying additive model.
- **Predict.** Add the projected trend and seasonal offset to the final level. The interval uses a normal quantile and accumulated forecast-error variance. For fractional steps the implementation interpolates the phase offsets and variances. Short-series initialization and the candidate coefficient grid follow empirical results in DNA Calc's [short-history notes](https://handbook.dnacalc.com/notes/FN-FORECAST.ETS-001.html) and [seasonal fit notes](https://handbook.dnacalc.com/notes/FN-FORECAST.ETS-002.html).

These choices approximate Excel. Weak cycles, nearly tied periods, short series, irregular timestamps, unexpected changes in trend and different Excel versions can give different estimates. Test a holdout before relying on the fit. An interval describes uncertainty under the model and can miss future observations.

[Workbook guide](excel.md) · [Analysis](analysis.md) · [Compatibility and checks](compatibility.md)

<!-- source checkout -->
In the source checkout, see [timeline preparation](../forecast_time.blood), [cycle detection](../seasonality.blood), [model fitting](../forecast_fit.blood), [formula dispatch](../forecast.blood) and [native tests](../forecast_tests.blood). The [browser test](../web/forecast.cjs) checks the preview, a held-out period, interval edits and file reopening. The [Excel fixture runner](../../benchmarks/real/forecast-examples.cjs) removes cached answers on import and repeats the check after export.
