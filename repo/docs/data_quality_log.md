# Data Quality Log & Assumptions

| # | Issue found in source | Treatment |
|---|---|---|
| 1 | Month typos: `"November "` (Rural 2013) and `"Marcrh"` (Rural+Urban 2014) | Standardised by formula in the *Clean Data* sheet |
| 2 | **April 2019 missing** for all 3 sectors (369 → 372 rows in source) | 3 rows inserted, linearly interpolated between Mar-19 and May-19 |
| 3 | Apr-20 / May-20 values `NA` (COVID lockdown, data not collected) | Linear interpolation between Mar-20 and Jun-20 (gap-aware); real Apr-20 values kept. 199 imputed cells in total (yellow) |
| 4 | Rural *Housing* is `NA` / `-` (not published for rural India) | Left blank; Rural bucket totals exclude Housing. Rural+Urban Housing = Urban Housing |
| 5 | Jun-20 and Jul-20 indices identical for almost all categories | Left as-is, flagged (likely carried forward in source) |
| 6 | Mar-23 equals Feb-23 for most food items (0 % MoM) | Left as-is, flagged |
| 7 | File name says "Upto April 23" but data runs to **May 2023** | "Latest month" = May-2023 |
| 8 | Case text mentions Nov-2023 (5.55 %) – outside the data range | Not analysed |

## Methodology
* **Contribution (Q1)** = bucket's sum of index values ÷ sum of the 24 leaf-category index values. Aggregates (Food & beverages, Clothing & footwear, General index) are excluded to avoid double counting.
* **YoY** = Index(t) ÷ Index(t-12) − 1.  **MoM** = Index(t) ÷ Index(t-1) − 1.  CPI values are never summed across months.
* **Q5 correlation** = Excel `CORREL` between category MoM % and Indian-basket crude MoM %, Mar-2021 → May-2023 (27 pairs), same month and with a 1-month lag. Strength: ≥0.5 strong, 0.3–0.49 moderate, <0.3 weak.

## External data
`data/external/indian_basket_crude_monthly_usd_bbl.csv` – monthly average Indian-basket crude price (US$/bbl) from PPAC (Ministry of Petroleum & Natural Gas) monthly snapshots and Rajya Sabha replies. Oct-2021 is derived from a reported YoY change (approx.). Jan-2021 was not retrieved. **Verify against ppac.gov.in before external use.**
