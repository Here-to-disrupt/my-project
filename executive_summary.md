# Executive Summary — Financial Analysis
**Date**: 2026-03-08 | **Analyst**: FP&A Data Analyst Agent | **Data Period**: Single cross-sectional snapshot (20 SKUs)

---

## 1. Situation Overview

The workbook contains a single-sheet product profitability dataset covering 20 SKUs, each identified by a numeric-alpha label (e.g., 369_A). The dataset records Selling Price, Quantity, Unit Cost, and Profit for each SKU. All SKUs share a uniform selling price of 174 and a uniform unit cost of 150, making this a pure-volume-driven profitability model. This analysis covers SKU-level profitability decomposition, volume concentration, scenario modelling, and a forward-looking forecast, with the important caveat that no time-series data exists — all forecasts are assumption-based extrapolations.

---

## 2. Key Findings — Historical Performance

- **Total Portfolio Revenue: 149,292 | Total Gross Profit: 20,592 | Gross Margin: 13.79%**. These figures represent the current-period snapshot across 858 total units sold.

- **Volume is the sole driver of profitability.** Because all 20 SKUs carry an identical selling price (174) and identical unit cost (150), gross profit is a mechanical function: GP = 24 x Quantity. R-squared between quantity and GP = 1.000 (perfect linear). No price mix, no cost differentiation, no product mix effects exist.

- **Extreme volume dispersion across the SKU base (CV = 65%).** Quantities range from 1 unit (SKU 936_A) to 100 units (SKU 397_A). The mean is 42.9 units but the median is 37.5, indicating a right-skewed distribution where a small number of high-volume SKUs dominate.

- **Top 5 SKUs generate 48% of total gross profit; Top 10 generate 76%.** The portfolio exhibits Pareto-like concentration: SKUs 397_A (100 units), 902_A (91 units), 382_A (80 units), 639_A (79 units), and 638_A (62 units) collectively produce 9,888 of 20,592 total GP.

- **Bottom quartile (Q1) contributes only 7% of total GP despite representing 25% of SKU count.** The five lowest-volume SKUs (quantities 1–18) generate 1,440 in combined GP — less than half the output of a single top-tier SKU.

- **SKU 936_A (Qty = 1) is a statistical outlier** — it contributes 24 in GP (0.1% of total). This may reflect a new listing, a data-entry error, or a near-delisted item and warrants operational investigation.

---

## 3. Performance Drivers

| Rank | Driver | Relationship | Quantified Impact |
|------|--------|--------------|-------------------|
| 1 | **Volume (Quantity)** | GP = 24 x Qty | Each additional unit sold adds exactly 24 in GP; 10% volume growth adds 2,059 in GP |
| 2 | **Selling Price** | GP = (Price - 150) x Qty | A 1-unit price increase (174 to 175) adds 858 in GP at current volumes — a 4.2% GP uplift |
| 3 | **Unit Cost** | GP = (174 - Cost) x Qty | A 1-unit cost reduction (150 to 149) adds 858 in GP — identical leverage as price |
| — | **Product Mix** | Not applicable | All SKUs carry identical margin; mix shift has zero GP impact under current pricing |
| — | **Seasonality** | Undeterminable | Single snapshot; no temporal data to detect or quantify seasonal patterns |

---

## 4. Scenario Outlook

| Scenario | Volume vs Base | Total Quantity | Total Revenue | Total Gross Profit | Gross Margin % |
|----------|---------------|---------------|---------------|--------------------|----------------|
| **Downside (-20% volume)** | -20% | 686 | 119,433 | 16,473 | 13.79% |
| **Base (Current)** | 0% | 858 | 149,292 | 20,592 | 13.79% |
| **Upside (+20% volume)** | +20% | 1,029 | 179,150 | 24,710 | 13.79% |
| **Stretch (+40% volume)** | +40% | 1,201 | 209,008 | 28,828 | 13.79% |

**Probability-weighted expected GP (25% / 50% / 25% weighting across Downside / Base / Upside)**: approx. 20,592 (base, given equal GP% impact).

**Top 3 swing factors differentiating Downside from Upside:**
1. **Volume growth velocity** — the single largest lever given fixed margins.
2. **Retention of high-volume SKUs** (397_A, 902_A, 382_A) — loss of one top-tier SKU disproportionately erodes GP.
3. **Pricing power** — a structural price increase is currently unexploited; even a 174 to 179 move (+2.9%) would increase GP by ~29% at current volumes (to ~26,490).

---

## 5. Forecast Summary & Confidence

**12-Month Forecast (Monthly GP, Base Scenario):**
- Starting point: ~71.5 units/month derived from the 858-unit snapshot.
- Base assumes 1.2% monthly volume compounding (~15% annualised).
- Projected FY2026 Gross Profit: ~23,800 (Base) | ~20,592 (Downside / flat) | ~29,400 (Upside, 2.5% MoM).

**3-Year Outlook (Annual GP, Base Scenario):**
- FY2026: ~20,592 | FY2027: ~23,681 | FY2028: ~27,233 (Base, 15% pa volume growth).
- Upside CAGR (34% pa): FY2028 GP ~36,995.

**Confidence Rating: LOW.**
The dataset is a single cross-sectional snapshot with no dates, no time-series history, and no external benchmark data. All growth assumptions are analyst judgment. This forecast should be used as a directional planning tool only. A full time-series model requires at minimum 12 months of actual transaction data.

**Primary uncertainty sources:**
1. Unknown demand trajectory — is this a growing, mature, or declining product line?
2. No visibility on cost structure variability (are costs truly fixed or do they flex with volume at scale?).
3. No channel, customer, or geographic context to anchor growth assumptions.

---

## 6. Data Quality Flags

| Issue | Severity | Impact on Analysis |
|-------|----------|--------------------|
| No time dimension (no dates) | **Critical** | Forecasts are assumption-driven, not data-derived |
| Single-price, single-cost model | Moderate | Cannot perform price-mix or cost-efficiency analysis |
| SKU 936_A (Qty = 1) possible outlier | Minor | Negligible GP impact (0.1%); flag for operational review |
| No product category or segment metadata | Minor | Segmentation limited to volume quartile proxy |
| No currency label | Minor | Assumed single currency throughout |

All 120 data cells (20 rows x 6 columns) are populated. Zero missing values. Zero duplicate rows. Profit formula verified correct for all 20 rows (Profit = (174 - 150) x Quantity confirmed).

---

## 7. Business Implications

1. **This is a volume-leverage business.** With fixed price and fixed cost, every operational decision reduces to one question: how do we sell more units? Marketing spend, distribution expansion, and inventory availability are the strategic levers — not pricing or procurement.

2. **The bottom quartile requires a strategic review.** Five SKUs generating only 7% of GP consume catalog, inventory, and operational overhead. A range rationalisation exercise (eliminating or replacing the bottom 4–5 SKUs) could concentrate resources on volume-generating lines with zero margin dilution.

3. **Pricing is an untapped lever.** The current 13.79% gross margin is thin. A price increase of just 6 units (174 to 180, or +3.4%) would improve the gross margin to 16.67% and increase GP by ~5,148 at current volumes — a 25% GP improvement without selling a single additional unit.

4. **Concentration risk is elevated.** The top 5 SKUs (25% of the range) produce 48% of GP. Loss of a distribution listing, stock-out, or demand shift for even one of these SKUs has outsized impact. Safety stock and demand planning should prioritise these items.

5. **No time-series data is a significant planning liability.** Management cannot currently determine whether volumes are growing or declining, whether there is seasonality, or whether the current snapshot is representative. Implementing a periodic reporting cadence (monthly actuals vs. plan) is a prerequisite for meaningful FP&A.

---

## 8. Recommended Next Steps

| Priority | Action | Suggested Owner | Timeline |
|----------|--------|-----------------|----------|
| 1 (Critical) | Implement monthly revenue & volume tracking by SKU to build a time series | FP&A / Data Team | Within 30 days |
| 2 (High) | Conduct pricing analysis — test price elasticity at 179 and 184 to quantify demand sensitivity | Commercial / Pricing | Within 45 days |
| 3 (High) | Review bottom-quartile SKUs (936_A, 541_A, 274_A, 843_A, 154_A) — assess whether to rationalise, re-promote, or delist | Category Management | Within 60 days |
| 4 (High) | Model cost reduction scenarios — even a 2-unit cost saving (150 to 148) adds ~1,716 in GP at current volumes | Procurement / Operations | Within 60 days |
| 5 (Medium) | Add segment / category / channel metadata to the dataset to enable richer analysis | Data / Commercial | Within 90 days |
| 6 (Medium) | Build a dynamic pricing model — sensitivity analysis shows price is the highest-leverage single variable per unit of change | FP&A | Within 90 days |
| 7 (Low) | Investigate SKU 936_A (Qty = 1) — confirm whether this is a data error, a new product launch, or a de-listing candidate | Commercial / Data | Within 30 days |

---

*This analysis was produced by the FP&A Data Analyst Agent on 2026-03-08. All calculations are traceable to source data in `New Microsoft Excel Worksheet.xlsx`. Forecasts carry a LOW confidence rating due to the single-period nature of the source data. All output files are located at `C:\Users\YOGA SLIM 7I\my-project\`.*
