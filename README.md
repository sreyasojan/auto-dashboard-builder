# Auto Dashboard Builder for Excel (VBA)

Turn any Excel table into an interactive dashboard with one macro: KPI cards with sparklines, live insight sentences, slicers, a timeline, charts, and a data quality report. No manual pivot tables, no chart wiring.

![Smart Logistics dashboard](images/smart_logistics_dashboard.png)

## What it does

Click a cell in your data, run `BuildDashboard`, and it:

1. **Reads your columns** and works out what each one is: date, number, category, ID or coordinates.
2. **Plans the dashboard**: up to 5 measures, 8 categories, 5 slicers and 16 charts, with a variety of chart types.
3. **Builds hidden pivot tables** and links every card, chart and slicer to them.
4. **Writes the dashboard sheet**: banner, KPI cards with sparklines and period-over-period arrows, key insight sentences, slicers, a timeline and charts.
5. **Writes a data quality report** (blanks, duplicates, extreme values, mixed types, spelling variants).

Everything is live. Click a slicer or drag the timeline and the cards, charts and insight sentences all change.

| Dashboard | Data quality report |
|---|---|
| ![Superstore dashboard](images/global_superstore_dashboard.png) | ![Data quality report](images/data_quality_report.png) |

**Works without a date column too.** The student performance data has no dates, so the dashboard has no timeline or trend charts. Grades and absences are averaged, and coded columns such as parents' education levels become categories.

![Student performance dashboard (no date column)](images/maths_dashboard.png)

## Features

- **Auto detection** of dates (including dates stored as text), numbers, categories, IDs and GPS coordinates
- **KPI cards** with sparklines and "up/down vs previous period"
- **Key insights** written by formulas, for example "Standard Class is the top ship mode by total sales". Each ranking ignores the slicer of its own field, so the statement stays meaningful while you filter.
- **Slicers and a timeline**, all aligned to a cell grid
- **Charts that suit the data**: trend, weekday pattern, rankings with Top 10, shares. Flat charts and over-repeated fields are skipped.
- **Buttons on the dashboard**: Refresh, Reset filters, Export PDF, Export PNG
- **Theme-linked colours**: change the look from Page Layout > Themes
- **Safe to run**: a hidden backup copy of your sheet is made first, and rebuilding replaces only that sheet's own dashboard

## Quick start

1. Open a workbook with your data (or one of the sample files).
2. Press `Alt+F11`, choose **File > Import File**, and select `AutoDashboard.bas`.
3. Choose **Debug > Compile VBAProject** to confirm it compiles cleanly.
4. Click any cell inside your data, then run `BuildDashboard` (`Alt+F8`).
5. Accept the prompt, type a dashboard title (or press OK to take the suggestion).
6. After the data changes, click **Refresh** on the dashboard or run `RefreshDashboard`.

Save the file as `.xlsm` so the macros and the dashboard buttons keep working. The buttons run the macros of the workbook that contains the code.

## Before you run it: prepare your data

The macro guesses from **cell values, cell formats and header names**. A little preparation gives much better results.

1. **One header row, no blank rows or columns inside the data, no merged cells.** At least 5 data rows.
2. **Dates should be real dates.** Text dates such as `31-07-2012` are converted automatically when at least 90% of the values parse. If every date is ambiguous (all days 12 or below), your Windows date order is used, so check the result.
3. **Format money and percentages in the cells** (for example `$#,##0` or `0%`). The cards and charts follow the cell format.
4. **Use descriptive header names.** Words in a header change how a column is treated:

| Treated as | Header words (whole words) |
|---|---|
| **Averaged** | price, percent, discount, margin, average, avg, rating, score, grade, ratio, rate, age, temperature, humidity, utilization |
| **Summed** (never auto-averaged) | amount, sales, revenue, quantity, units, profit, cost, spend, income, salary, total, volume, count |
| **ID (skipped)** | id, no, number, code, phone, zip, postal, mobile, sku |
| **Coordinates (skipped)** | latitude, longitude, lat, lon, lng |

5. **Values between 0 and 100 with many different values** (marks, grades, scores) are averaged automatically, even without a keyword.
6. **Small whole-number codes** (1-5 ratings, 0-4 levels, 0/1 flags) are treated as categories, not amounts.

If a column is treated wrongly, **rename its header** (for example `Humidity` to `Average Humidity`) and rebuild. A header that already starts with "Average" appears on the card as "Avg ...".

## Settings

Constants at the top of the module:

| Setting | Meaning |
|---|---|
| `THEME_ACCENT` | Which theme accent colour (1-6) the dashboard uses |
| `ASK_TITLE` | Ask for a dashboard title during the build |
| `ASK_WHERE_TO_SAVE` | Show a Save dialog for PDF and PNG exports |
| `MAX_PER_FIELD` | Maximum charts for one field (default 2) |
| `FLAT_PCT` | Skip a chart of averages whose bars differ by less than this (default 10%) |
| `AUTO_AVG_SMALL_RANGE` | Average 0-100 columns with many values |
| `TREND_COLORS` | Green up / red down arrows on the cards |

## Requirements and limitations

- **Windows desktop Excel only** (Excel 2016 or later with slicers, timelines and sparklines). It does not work on Mac or Excel Online.
- Uses **up to 5 measures, 8 categories, 5 slicers and 16 charts**. Extra columns are ignored.
- Which measures reach the five card slots is chosen automatically, so some numeric columns may not appear. Rename a header to change the ranking.
- The data quality report gives **warnings, not errors**. Extreme values and negative numbers can be perfectly valid.
- Big tables take longer: roughly one minute for about 50,000 rows by 24 columns on a typical PC.
- Built-in measure logic is heuristic. Always glance at the cards and insight sentences to confirm they make sense for your data.

## Tested on

| Dataset | Rows | What it exercised |
|---|---|---|
| Smart Logistics Supply Chain (Kaggle, CC0) | 1,000 | Timestamps to months, sensor averages, coordinates skipped, asset slicer |
| Global Superstore | 51,290 | Dates stored as text, timeline, sparklines, large data, quality report |
| Student performance (maths) | 397 | No date column, coded categories, grades averaged |

Data sources:

- **Smart Logistics Supply Chain Dataset** by Ziya on Kaggle, licence CC0 (public domain): https://www.kaggle.com/datasets/ziya07/smart-logistics-supply-chain-dataset. The sample workbook in `samples/` contains this data.
- **Global Superstore** and the **student performance (maths)** dataset are public sample datasets. Their data files are **not included** in this repository; only screenshots of the resulting dashboards are shown.

## Repository contents

```
AutoDashboard.bas          the VBA module (import it into Excel)
samples/                   sample workbook(s) with the macro and a built dashboard
images/                    screenshots used in this README
README.md
```

## How it works (short version)

`ClassifyColumns` reads each column's values and format. `PlanColumns` and `PlanSpecs` choose measures, categories, slicers and charts. `BuildPivots` creates the hidden Calc sheet with one pivot per chart. `BuildDashboardSheet` writes the cards, insights, slicers and charts. `WriteQualityReport` writes the data quality sheet. `RefreshDashboard` refreshes the data and the pivots.

## Author

**Sreya MS** - [LinkedIn](https://www.linkedin.com/in/sreyams)

## License

MIT License. See the [LICENSE](LICENSE) file. This covers the code in this repository. The Smart Logistics sample data keeps its own CC0 licence.
