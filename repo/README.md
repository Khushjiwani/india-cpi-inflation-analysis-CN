# 🇮🇳 India CPI Inflation – Case Study (National Statistical Office)

An end-to-end analysis of India's Consumer Price Index (CPI), Jan-2013 → May-2023, built as a **fully formula-driven Excel workbook** (≈14,500 live formulas, 0 errors) with a reproducible Python build script.

![Excel](https://img.shields.io/badge/Excel-formulas-217346) ![Python](https://img.shields.io/badge/Python-openpyxl%20%7C%20pandas-3776AB) ![License](https://img.shields.io/badge/license-MIT-blue)

## 🎯 Problem statement
As an analyst at the National Statistical Office, use the CPI index data (Rural / Urban / Rural+Urban, 27 categories) to answer five business questions on category contribution, year-on-year inflation, food-price trends, COVID-19 impact and the link with imported oil prices.

## 🔑 Key findings

| # | Question | Finding |
|---|---|---|
| 1 | Largest contributor to the basket (May-23) | **Food ≈ 49.6 %**, then Recreation/Personal care/Intoxicants 13.0 %, Clothing & Footwear 8.6 % |
| 2 | Highest-inflation year since 2017 | **2022 – avg 6.6 % YoY** (Rural 6.85 %); driven by Russia–Ukraine war, wheat shortfall/export curbs, fuel & clothing costs. (Dec-to-Dec basis: 2019 at 7.35 % due to onion/vegetable spike) |
| 3 | Food, Jun-22 → May-23 | Highest MoM **Oct-22 (+1.01 %)**, lowest **Dec-22 (−1.35 %)**; Spices & Cereals pushed prices up, Oils & fats (−16 %) and Vegetables (−8 %) pulled down |
| 4 | COVID-19 | General inflation 4.8 % → 5.8 % → 5.9 % (pre / COVID yr / post). **Transport 2.5 % → 9.3 %**; Health dipped to 4.8 % then surged to 7.9 % |
| 5 | Oil link | No category is strongly correlated (≥0.5). Meat & fish 0.49 (same month); with 1-month lag Fruits 0.43, **Fuel & light 0.41**, Transport 0.31 → muted pass-through from administered pump prices |

### Charts
| | |
|---|---|
| ![Q1](images/q1_contribution.png) | ![Q2](images/q2_yoy_inflation.png) |
| ![Q3](images/q3_food_contribution.png) | ![Q4](images/q4_covid.png) |
| ![Q5](images/q5_oil_correlation.png) | |

## 📁 Repository structure
```
├── data/
│   ├── raw/        All_India_CPI_Index_Jan2013_May2023.csv   (original dataset, untouched)
│   └── external/   indian_basket_crude_monthly_usd_bbl.csv    (PPAC oil prices, for Q5)
├── workbook/       CPI_Inflation_Case_Study_Complete.xlsx     (final deliverable)
├── scripts/        build_workbook.py                          (regenerates the workbook)
├── images/         chart PNGs used in this README
├── docs/           data_quality_log.md                        (issues, imputation, methodology)
├── requirements.txt · LICENSE · .gitignore
```

## 📊 Workbook sheets
| Sheet | Purpose |
|---|---|
| **Summary** | Headline answers (live formulas), insights, data-quality log |
| Raw Data | Original CSV |
| Clean Data | Fixed month typos, inserted/imputed values (yellow), date + lookup key |
| Category Map | Category → bucket mapping (editable) |
| **Q1 Contribution** | Sector drop-down + month override, bucket shares, chart |
| **Q2 YoY Inflation** | Monthly YoY (Rural/Urban/Combined), annual table, driver analysis for any year |
| **Q3 Food Trend** | MoM table for 12 food items, highs/lows, contribution to food inflation |
| **Q4 COVID Impact** | Pre/during/post comparison for key categories, event timeline |
| **Q5 Oil Link** | CORREL matrix (same month & 1-month lag) vs oil MoM % |
| Oil Data | Indian-basket crude series with sources |

Colour code: **blue** = input · **green** = cross-sheet link · black = formula · **yellow** = imputed value / adjustable assumption.

## 🧹 Data quality (highlights)
Two month typos, **April 2019 missing**, COVID-lockdown NAs (Apr/May-2020), Rural Housing not published, and some carried-forward values. All handled and documented in [`docs/data_quality_log.md`](docs/data_quality_log.md).

## ▶️ How to use
**Just open the workbook:** `workbook/CPI_Inflation_Case_Study_Complete.xlsx` (Excel 2010+ or LibreOffice).

**Rebuild from source:**
```bash
pip install -r requirements.txt
python scripts/build_workbook.py
```
The script writes the formulas; open the file in Excel (or run a LibreOffice recalculation) once so values are cached.

## ⚠️ Limitations
* Index-sum contribution treats the 24 leaf categories equally (as defined in the case); official CPI uses expenditure weights.
* Oil prices were compiled from PPAC publications; Oct-2021 is derived and Jan-2021 is missing – verify before external use.
* Correlation ≠ causation; n = 27 monthly observations.

## 📚 Sources
* CPI index data – Ministry of Statistics & Programme Implementation (MoSPI), Government of India
* Indian-basket crude prices – Petroleum Planning & Analysis Cell (PPAC), MoPNG

## 📝 License
MIT – see [LICENSE](LICENSE).
