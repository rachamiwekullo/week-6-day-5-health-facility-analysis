# Kenya Health Facility Network, 2024

A Python analysis of Kenya's health-facility network using county-level counts by Kenya Essential Package for Health (KEPH) level. The project audits the source workbook, calculates county-level KPIs, saves a CSV and three charts, and includes a five-slide HTML summary.

## Headline result

**30 of the 40 counties included in the KPI analysis have no Level 5 or Level 6 hospital.** Those counties have 11,198 Level 2-3 facilities and 779 Level 4+ hospitals; only 16 of the hospitals are Level 5 or 6.

## Features

- **Workbook inspection:** Reads the first worksheet and reports its dimensions, columns, missing values, and county coverage.
- **Data cleaning:** Removes exact duplicate rows, standardizes selected county and facility-type labels, and extracts the numeric KEPH level.
- **County analysis:** Produces facility totals and Level 2-6 counts for each county present in the workbook.
- **KPI reporting:** Calculates referral load, higher-tier hospital coverage gaps, and Level 2 dependence for the 40 counties used in the analysis.
- **Charts:** Generates referral-load, hospital-pyramid, and Level 2-dependence charts.
- **Presentation:** Includes a self-contained HTML deck with five slides, keyboard navigation, and print support.

## Project Structure

- `Health.xlsx` — Source workbook with 2024 facility counts.
- `health.py` — Runs the workbook audit, cleans the data, calculates KPIs, and generates the CSV and charts.
- `output/county_table.csv` — County-level facility counts and derived metrics.
- `output/chart1_referral_load.png` — Counties with the highest Level 2-3 to Level 4+ ratios.
- `output/chart2_hospital_pyramid.png` — Level 4, Level 5, and Level 6 facility totals.
- `output/chart3_level2_dependence.png` — Counties with the highest Level 2 shares.
- `Kenya_Health_Facility_Network_2024.html` — Existing five-slide interactive summary.
- `health.md` — This project documentation.

## Expected Workbook

`health.py` expects `Health.xlsx` beside the script and reads its first worksheet. The supplied workbook has one worksheet with these columns:

| Column | Type | Description | Example |
| --- | --- | --- | --- |
| `Level` | Text | KEPH facility level | `Level 2` |
| `Facility Type` | Text | Facility classification | `Dispensary` |
| `County` | Text | Kenyan county name | `Baringo` |
| `Year` | Integer | Reporting year | `2024` |
| `Value` | Integer | Number of facilities for the row | `9` |

The current workbook contains 403 rows and reports on 2024 only.

## Report Calculations

| KPI | Calculation | Result |
| --- | --- | --- |
| Referral load | Total Level 2-3 facilities divided by total Level 4+ hospitals across the 40 analysed counties | 14.4:1; median county ratio 15.2:1 |
| Hospital coverage gap | Counties with zero Level 5 and Level 6 hospitals divided by analysed counties | 75% (30 of 40) |
| Level 2 dependence | Level 2 facilities divided by all facilities in the analysed counties | 71.2%; 8 counties are at 83% or higher |

The five counties above a 25:1 referral-load ratio are Garissa, Nyandarua, West Pokot, Samburu, and Kwale.

## Cleaning and Validation Decisions

| Step | Input condition | Decision | Reason |
| --- | --- | --- | --- |
| Workbook path | Default run | Resolve `Health.xlsx` beside `health.py` | The default command works from another current directory |
| Exact duplicate records | Repeated complete rows | Remove exact duplicates before KPI aggregation | Prevents repeated source records from inflating facility totals |
| County labels | Known spelling or spacing variants | Standardize selected variants for coverage checks and analysis | Groups equivalent county names |
| Facility types | Known capitalization or spelling variants | Standardize selected facility-type labels | Keeps equivalent labels consistent |
| KEPH level | Text such as `Level 2` | Extract the level number for grouping | Enables Level 2-6 summaries |
| Incomplete county totals | Baringo, Nairobi, Nyeri, Nakuru, and Kisumu have 12-36 facilities each | Exclude these five counties from KPI calculations | Their source totals are too low to represent complete county data |
| Missing counties | Kirinyaga and Mombasa are absent | Report as coverage gaps; do not impute values | Kenya has 47 counties, but the workbook does not include these two |

The source contains 9 exact duplicate rows, all associated with the repeated Taita Taveta records. The KPI step removes them (403 rows to 394; 12,267 to 12,121 facilities). The KPI population then excludes the five incomplete counties, leaving 11,977 facilities across 40 counties.

## Result

For the supplied workbook:

- **Source rows:** 403; **after exact deduplication:** 394
- **Facility total:** 12,267 raw; 12,121 after deduplication
- **KPI scope:** 40 counties and 11,977 facilities
- **Level 2-3 facilities:** 11,198
- **Level 4+ hospitals:** 779, including 763 Level 4, 15 Level 5, and 1 Level 6
- **Counties without a Level 5 or Level 6 hospital:** 30 of 40
- **Referral load:** 14.4:1 overall; 15.2:1 median county
- **Level 2 share:** 71.2% overall; 8 counties have a share of at least 83%
- **Missing expected counties:** Kirinyaga and Mombasa

The generated county table shows Level 2 shares from 27.1% to 90.7% among the 40 analysed counties. The existing HTML deck states a range of 66%-91%; verify that figure before reusing the deck as a current report.

## Installation

Use Python 3.10 or later and install the packages used by the analysis:

```powershell
python -m pip install pandas numpy matplotlib openpyxl
```

## Usage

From the Day 5 project directory, run:

```powershell
python health.py
```

The script writes `county_table.csv` and the three chart PNGs to `output/`. To open the existing presentation, open `Kenya_Health_Facility_Network_2024.html` in a browser. Use the left and right arrow keys or the on-screen controls to navigate; use the browser's print command to print the slides.

## Using a Different Workbook

Replace `Health.xlsx` beside `health.py` and keep the expected column names and data types. The current analysis is designed for the 2024 workbook. The script contains both the workbook audit and KPI workflow; use the default run above when changing inputs so both parts analyze the same file.

## Caveats

- Only 40 counties are included in the KPIs. Five counties are excluded for incomplete totals, and Kirinyaga and Mombasa are absent from the source.
- The audit's “duplicate county rows” diagnostic counts repeated county labels across facility records; it reports 403 for this workbook and should not be interpreted as 403 duplicate records. The KPI workflow separately removes 9 exact duplicate rows.
- Zero facility counts are flagged by the audit, but the script does not determine whether each zero is an error or a valid count.
- Garissa's referral ratio is 229:1, based on one Level 4+ hospital; verify the register before using it for planning.
- The HTML presentation is an existing static deliverable. The Python script generates the CSV and charts, not the HTML deck.
- The data covers one year and is not adjusted for population, county area, travel distance, or facility capacity. Treat the KPIs as screening indicators, not standalone investment decisions.

## Report Workflow

```text
Health.xlsx
    |
    v
health.py
Audit + clean + calculate KPIs
    |
    +-------------------------------+
    v                               v
output/county_table.csv       output/chart1-3 PNGs

Kenya_Health_Facility_Network_2024.html
Existing five-slide presentation (open in a browser)
```