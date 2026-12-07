# Amazon Business Unit Profitability, Forecasting & Scenario Analysis

**Author:** Ikechukwu Ralph Okoroafor  
**Tools:** Microsoft Excel, Power Query, Power BI, and DAX

**Live Power BI report:** [Open Amazon Finance Analysis](https://app.powerbi.com/view?r=eyJrIjoiMDFjMGUyZTItZWNlZC00MTA0LWFkY2YtNGZlYWM4MWFmZDBiIiwidCI6ImY2YjZkZDViLWYwMmYtNDQxYS05OWEwLTE2MmFjNTA2MGJkMiIsImMiOjZ9&embedImagePlaceholder=true)

Use the report's page navigation to explore **ActualPerformance**, **ForecastScenarios**, and **ForecastAccuracy**.

I built an Excel financial model and a three-page Power BI report to analyze Amazon's North America, International, and AWS segments. The project connects historical profitability analysis with a four-quarter forecast, alternative planning scenarios, and a backtest against a simple benchmark.

This is an independent portfolio project based on public financial disclosures. Forecasts are illustrative model outputs, not Amazon guidance.

| Analysis | Period |
|---|---|
| Historical results | Q1 2023–Q3 2026 |
| Forward forecast | Q4 2026–Q3 2027 |
| Backtest evaluation | Q4 2025–Q3 2026 |

Source amounts are recorded in **USD millions**. Dashboard monetary measures and the forecast results below are presented in **USD billions**.

## Key findings

- **Profit contribution differs from revenue contribution.** During Q1–Q3 2026, AWS generated **21.54% of revenue** and **61.16% of operating income**. Segment revenue share alone gives an incomplete picture of profitability.
- **The Base scenario projects $928.28B of revenue and $131.76B of operating income** across Q4 2026–Q3 2027. This is a rolling four-quarter forecast spanning two calendar years.
- **The model beat the prior-year benchmark in this backtest.** Revenue WAPE was **4.72% versus 13.31%**, while operating income WAPE was **19.91% versus 27.51%**. Operating income bias of **−18.80%** shows that the fixed-margin approach underestimated income over the test period.

## Dashboard previews

Click any screenshot to open the full interactive Power BI report.

### Actual performance

Revenue, operating income, operating margin, comparable-period revenue growth, and segment contribution. The 2026 view includes Q1–Q3; its revenue growth compares those quarters with Q1–Q3 2025.

[![Amazon actual performance dashboard](ActualPerformance.png)](https://app.powerbi.com/view?r=eyJrIjoiMDFjMGUyZTItZWNlZC00MTA0LWFkY2YtNGZlYWM4MWFmZDBiIiwidCI6ImY2YjZkZDViLWYwMmYtNDQxYS05OWEwLTE2MmFjNTA2MGJkMiIsImMiOjZ9&embedImagePlaceholder=true)

### Forecast and scenarios

Quarterly segment forecasts, a single-scenario view, and a comparison of Base, Upside, and Downside outcomes.

[![Amazon forecast and scenario dashboard](ForecastScenarios.png)](https://app.powerbi.com/view?r=eyJrIjoiMDFjMGUyZTItZWNlZC00MTA0LWFkY2YtNGZlYWM4MWFmZDBiIiwidCI6ImY2YjZkZDViLWYwMmYtNDQxYS05OWEwLTE2MmFjNTA2MGJkMiIsImMiOjZ9&embedImagePlaceholder=true)

### Forecast accuracy

Actual-versus-forecast trends, model and benchmark WAPE, and forecast bias by segment.

[![Amazon forecast accuracy dashboard](ForecastAccuracy.png)](https://app.powerbi.com/view?r=eyJrIjoiMDFjMGUyZTItZWNlZC00MTA0LWFkY2YtNGZlYWM4MWFmZDBiIiwidCI6ImY2YjZkZDViLWYwMmYtNDQxYS05OWEwLTE2MmFjNTA2MGJkMiIsImMiOjZ9&embedImagePlaceholder=true)

## Forecast methodology

The Base scenario uses each segment's Q1–Q3 2026 revenue growth relative to Q1–Q3 2025 and its Q1–Q3 2026 operating margin.

| Segment | Base revenue growth | Base operating margin |
|---|---:|---:|
| North America | 11.35% | 7.84% |
| International | 12.52% | 3.77% |
| AWS | 35.06% | 38.60% |

Displayed rates are rounded; calculations retain full precision. Each forecast quarter uses the corresponding prior-year quarter's segment revenue:

```text
Forecast Revenue = Prior-Year Same-Quarter Revenue × (1 + Scenario Revenue Growth)
Forecast Operating Income = Forecast Revenue × Scenario Operating Margin
```

Using the corresponding prior-year quarter preserves its revenue pattern. Growth and segment operating margins remain constant within each scenario across the four forecast quarters.

| Scenario | Revenue growth assumption | Operating margin assumption |
|---|---|---|
| Base | Historical segment growth shown above | Historical segment margin shown above |
| Upside | Base + 5 percentage points | Base + 1 percentage point |
| Downside | Base − 5 percentage points | Base − 1 percentage point |

These adjustments are illustrative planning sensitivities. Percentage-point changes are added directly to the rates.

### Four-quarter forecast results

**Period: Q4 2026–Q3 2027. All monetary values below are USD billions.**

| Scenario | Revenue | Operating income | Operating margin | Operating income vs Base |
|---|---:|---:|---:|---:|
| Base | $928.28 | $131.76 | 14.19% | $0.00 |
| Upside | $968.15 | $146.69 | 15.15% | +$14.93 |
| Downside | $888.40 | $117.62 | 13.24% | −$14.13 |

Consolidated operating margin is total operating income divided by total revenue. Even with constant segment margins, the consolidated margin can change as segment revenue weights change.

## Backtest and benchmark

For the backtest, growth assumptions use Q1–Q3 2025 versus Q1–Q3 2024, and margin assumptions use Q1–Q3 2025. Those assumptions are held fixed to forecast Q4 2025–Q3 2026: **four quarters and 12 segment-quarter observations**.

The benchmark predicts each segment's revenue and operating income using its actual result from the same quarter of the prior year.

```text
Error = Forecast − Actual
WAPE = Sum of Absolute Errors ÷ Sum of Actual Results
Bias = Sum of Errors ÷ Sum of Actual Results
```

Lower WAPE indicates better accuracy. Negative bias indicates underforecasting. Combined metrics use the underlying dollar totals rather than a simple average of segment percentages.

| Metric | Model | Prior-year benchmark |
|---|---:|---:|
| Revenue WAPE | 4.72% | 13.31% |
| Operating income WAPE | 19.91% | 27.51% |
| Revenue bias | −3.02% | −13.31% |
| Operating income bias | −18.80% | −26.99% |

**Planning implication:** revenue tracking was stronger than operating income tracking in this test. A useful next modeling improvement would be to investigate quarterly margin variation and refresh income assumptions as new results become available.

## Model structure and checks

- **Excel:** structured historical tables, source URLs, reconciliation checks, PivotTables, SUMIFS, XLOOKUP, scenario assumptions, forecasts, and backtest calculations.
- **Power Query:** imports the historical, forecast, and backtest tables and assigns data types.
- **Power BI:** separate Actuals, Forecast, and Backtest fact tables connected to Dates, Segments, and Scenarios dimensions through seven primary relationships.
- **DAX:** monetary measures, weighted operating margins, comparable-period revenue growth, segment shares, scenario selection, WAPE, and bias.

The dataset contains **45 historical records**, **36 forecast records**, and **12 backtest records**. Historical totals are reconciled to reported results. Forecast revenues, operating income, signed errors, and absolute errors are checked for consistency.

## Files and how to use them

| File | Contents |
|---|---|
| [Amazon_Financial_Analysis.xlsx](Amazon_Financial_Analysis.xlsx) | Historical data, source links, reconciliations, assumptions, forecasts, and validation calculations |
| [AmazonFinanceAnalysis.pbix](AmazonFinanceAnalysis.pbix) | Three-page Power BI report and semantic model |

1. Download the Excel workbook and Power BI report.
2. Open the workbook to review the source data, assumptions, and calculations.
3. Open the PBIX file in Power BI Desktop to explore the report.
4. To refresh from your downloaded workbook, update the Excel source path in Power BI's Data source settings, then refresh the model.
5. Use the Year slicer on ActualPerformance, the Scenario and Segment slicers on ForecastScenarios, and the Segment slicer on ForecastAccuracy.

## Sources and limitations

Historical results come from [Amazon Investor Relations quarterly releases](https://ir.aboutamazon.com/quarterly-results/default.aspx). The historical table's `SourceURL` column links each record to its supporting release. The latest period included is covered by [Amazon's third-quarter 2026 results](https://ir.aboutamazon.com/news-release/news-release-details/2026/Amazon-com-Announces-Third-Quarter-Results/).

The model focuses on segment revenue and operating income. It uses fixed growth and margin assumptions, so quarterly cost changes, event timing, and exceptional items can create forecast errors. The scenarios are illustrative sensitivities rather than statistical confidence intervals. Validation covers one four-quarter test window; its results do not establish accuracy across other periods.
