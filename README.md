# 📈 Same Store Sales Analysis

Year-over-Year booking revenue comparison for a mid-size vacation rental portfolio (123 properties, $3.1M revenue, 1,507 reservations). Identifies which properties are pacing ahead or behind, analyzes channel distribution shifts, and provides actionable insights for revenue optimization.

---

## Overview

Same Store Sales (SSS) analysis compares revenue performance only for properties that existed in **both** periods — isolating organic growth from portfolio expansion. This project builds a complete pipeline from raw PMS data to executive-ready dashboards.

**Key findings:**
- Identified top 10 properties driving YoY revenue decline
- Quantified channel mix shift from Direct Booking to OTA channels
- Built automated pacing model comparing YTD 2026 vs. 2025 at matching calendar windows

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

## Data Notes

- Revenue is measured by **booking creation date** (not stay date)
- Combined/double listings are split equally across component properties
- The 2025 comparison window is dynamically trimmed to match the latest 2026 data point
- Commission rates are industry estimates — adjust to match actual contract terms
