# 📈 Same Store Sales Analysis

Year-over-Year booking revenue comparison for a mid-size vacation rental portfolio (123 properties, $3.1M revenue, 1,507 reservations). Identifies which properties are pacing ahead or behind, analyzes channel distribution shifts, and provides actionable insights for revenue optimization.

---

## Overview

Same Store Sales (SSS) analysis compares revenue performance only for properties that existed in **both** periods — isolating organic growth from portfolio expansion. This project builds a complete pipeline from raw PMS data to executive-ready dashboards.

**Key results:**
- **41 same-store properties** qualified for YoY comparison (active in both 2025 and 2026)
- Portfolio revenue is tracked across **5 standardized channels**: Airbnb, Booking.com, VRBO, Direct Booking, and Others — mapped from 25+ raw PMS status codes
- Identified the **top 10 properties** with the largest Direct Booking revenue decline, quantifying revenue, reservation count, and booked nights lost per unit
- Built a **channel cannibalization analysis** showing whether OTA growth (Airbnb/VRBO) displaced Direct Booking revenue at the unit level
- **Price tier segmentation** (Luxury / Mid / Budget based on 2025 ADR) revealed which tiers are most dependent on OTA channels vs. direct
- Automated **pacing model** classifies each property into 4 tiers: Pacing Ahead (>10%), Ahead (0-10%), Behind (0-10%), Behind (>10%)

---

## Project Structure

```
├── channel_mapping.sql          # Standardize PMS channel codes → 5 categories
├── data_cleaning.sql            # CTE pipeline: raw → validated → clean
├── sss_yoy_comparison.sql       # Property-level YoY revenue comparison
├── channel_performance.sql      # Channel mix, commission impact, net revenue
├── pacing_analysis.sql          # Monthly/weekly booking pace with trend flags
├── sss_analysis.py              # Main Python script — SSS & Pacing Analysis
├── build_dashboard.py           # Excel dashboard generation (openpyxl)
├── direct_booking_analysis.py   # Deep dive into direct booking performance
├── top10_direct_losers.py       # Identifies largest direct booking declines
└── extend_dashboard.py          # Additional dashboard tabs and charts
```

---

## SQL Pipeline

The analysis flows through a series of SQL queries built on a shared CTE architecture:

**1. Channel Mapping** (`channel_mapping.sql`)
- Maps 25+ raw PMS status prefixes into 5 standardized channels
- Categories: Airbnb, Booking.com, VRBO, Direct Booking, Others
- Excludes owner stays and maintenance blocks

**2. Data Cleaning** (`data_cleaning.sql`)
- CTE-based pipeline: `raw_with_mapping` → `validated` → `cleaned`
- Handles combined/double listings by splitting revenue equally
- Validates revenue > 0 and proper date ranges

**3. YoY Comparison** (`sss_yoy_comparison.sql`)
- Filters to same-store properties (revenue in both 2025 and 2026)
- Trims 2025 data to match latest 2026 date for apples-to-apples YTD
- Classifies each property: Pacing Ahead (>10%), Ahead (0-10%), Behind (0-10%), Behind (>10%)

**4. Channel Performance** (`channel_performance.sql`)
- Channel-level revenue with mix % and YoY shift
- Commission impact analysis with industry-standard rates
- Net revenue calculation after estimated OTA fees

**5. Pacing Analysis** (`pacing_analysis.sql`)
- Monthly and weekly booking pace with cumulative running totals
- Acceleration/deceleration trend flags using window functions
- Executive summary: strongest/weakest months, overall trend direction

---

## Python Scripts

| Script | Purpose |
|--------|---------|
| `sss_analysis.py` | Core analysis: loads raw data, applies channel mapping, computes SSS metrics |
| `build_dashboard.py` | Generates Excel dashboard with charts using openpyxl |
| `direct_booking_analysis.py` | Analyzes direct booking channel trends and decline drivers |
| `top10_direct_losers.py` | Ranks properties with largest direct booking revenue losses |
| `extend_dashboard.py` | Adds supplementary dashboard tabs (channel breakdown, pacing) |

---

## Tools & Technologies

![Python](https://img.shields.io/badge/Python-3776AB?style=for-the-badge&logo=python&logoColor=white)
![SQL](https://img.shields.io/badge/SQL-4479A1?style=for-the-badge&logo=postgresql&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)

- **Python** — Data processing, analysis automation, dashboard generation
- **SQL (PostgreSQL)** — CTE-based data pipeline, YoY calculations, window functions
- **Excel** — Final dashboard output with charts and formatting

---

## Key Metrics

| Metric | Definition |
|--------|-----------|
| SSS Revenue | Revenue from properties present in both comparison periods |
| YoY Growth % | (Revenue 2026 - Revenue 2025) / Revenue 2025 |
| Channel Mix % | Channel revenue / Total portfolio revenue |
| Mix Shift (pp) | Change in channel share between periods |
| Pacing Status | Classification based on YTD revenue trajectory |
| Net Revenue | Gross revenue minus estimated OTA commissions |

---

## Methodology

- Revenue is measured by **booking creation date** (not stay date)
- Only properties with revenue in **both** 2025 and 2026 qualify for SSS comparison
- Combined/double listings (e.g., "Dragonfly and Flamingo") are split equally across component properties
- The 2025 comparison window is **dynamically trimmed** to match the latest 2026 data point, ensuring an apples-to-apples YTD comparison
- Commission rates in the channel performance analysis are industry estimates (Airbnb 3%, Booking.com 15%, VRBO 5%, Direct 3% processing) — adjust to match actual contract terms

---

## Analysis Outputs

The Python scripts generate a multi-tab Excel dashboard (`SSS_Dashboard.xlsx`) with:

| Sheet | Contents |
|-------|----------|
| Overview | Portfolio headline KPIs, segment-level summary with YoY metrics |
| YoY by Channel | Revenue by channel (2025 vs 2026), bar chart + pie chart for channel share |
| Property Ranking | All 41 SSS properties ranked worst-to-best by YoY %, with pacing status and dominant channel |
| Detail | Flat property x channel dataset ready for BI tools |
| Direct Booking Summary | Portfolio-wide direct booking KPIs: revenue, reservations, nights, ABV, ADR proxy |
| Direct Booking by Unit | Per-unit direct booking metrics with YoY comparison |
| Top 10 Website Losses | Units with largest direct booking decline: revenue, reservations, and nights lost |
| Channel Cannibalization | Did OTA growth displace direct bookings? Portfolio and unit-level analysis |
| Price Tier Analysis | Channel mix by price tier (Luxury / Mid / Budget) |
| Monthly YoY | Month-by-month revenue comparison (Jan-Apr), total and by channel |
