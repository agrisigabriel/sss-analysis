/*
================================================================================
  BOOKING PACE ANALYSIS — 2025 vs 2026
================================================================================
  Purpose:  Compare monthly and cumulative booking pace between 2025 and 2026
            to identify acceleration or deceleration trends in revenue generation.

  Depends on:
    - channel_mapping         (standardized channel lookup table)
    - data_cleaning CTEs      (cleaning and validation logic)

  Key concepts:
    - "Pace" = rate at which bookings (and revenue) are created over time,
      measured by booking creation date (not check-in date)
    - A property "pacing ahead" means it has accumulated more revenue at the
      same calendar point compared to the prior year
    - Cumulative pace curves reveal whether growth is front-loaded, steady,
      or back-loaded

  Output sections (toggle via final SELECT):
    A. Monthly booking pace comparison
    B. Cumulative revenue pace (running total by creation date)
    C. Weekly pace for granular trend detection
    D. Pace acceleration/deceleration flags
================================================================================
*/


-- ============================================================================
-- CTE 1: CLEANED RESERVATIONS
-- ============================================================================

WITH cleaned AS (
    SELECT
        r.property_name,
        CAST(r.creation_date AS DATE)    AS creation_date,
        CAST(r.revenue AS DECIMAL(12,2)) AS revenue,
        m.standardized_channel,
        EXTRACT(YEAR FROM CAST(r.creation_date AS DATE))  AS creation_year,
        EXTRACT(MONTH FROM CAST(r.creation_date AS DATE)) AS creation_month,
        EXTRACT(WEEK FROM CAST(r.creation_date AS DATE))  AS creation_week,
        EXTRACT(DOY FROM CAST(r.creation_date AS DATE))   AS day_of_year

    FROM reservations_raw AS r
    INNER JOIN channel_mapping AS m
        ON r.raw_channel = m.raw_channel_value

    WHERE r.revenue > 0
      AND CAST(r.creation_date AS DATE) >= '2025-01-01'
),


-- ============================================================================
-- CTE 2: SAME STORE FILTER
-- ============================================================================

same_store_properties AS (
    SELECT property_name
    FROM cleaned
    GROUP BY property_name
    HAVING COUNT(DISTINCT creation_year) = 2
),


-- ============================================================================
-- CTE 3: COMPARABLE YTD WINDOW
-- ============================================================================

ytd_boundary AS (
    SELECT
        MAX(creation_date)                   AS latest_2026_date,
        EXTRACT(DOY FROM MAX(creation_date)) AS cutoff_day_of_year
    FROM cleaned
    WHERE creation_year = 2026
),


-- ============================================================================
-- CTE 4: SSS YTD DATASET
-- ============================================================================

sss_ytd AS (
    SELECT c.*
    FROM cleaned AS c
    INNER JOIN same_store_properties AS sp
        ON c.property_name = sp.property_name
    CROSS JOIN ytd_boundary AS b
    WHERE c.creation_year = 2026
       OR (c.creation_year = 2025
           AND c.day_of_year <= b.cutoff_day_of_year)
),


-- ============================================================================
-- CTE 5: MONTHLY PACE COMPARISON
-- ============================================================================
-- Aggregate revenue and booking count by month for each year.
-- Only includes months that exist in both years for fair comparison.

monthly_pace AS (
    SELECT
        creation_month,
        TO_CHAR(TO_DATE(creation_month::TEXT, 'MM'), 'Mon') AS month_name,

        SUM(CASE WHEN creation_year = 2025 THEN revenue ELSE 0 END)
            AS revenue_2025,

        SUM(CASE WHEN creation_year = 2026 THEN revenue ELSE 0 END)
            AS revenue_2026,

        COUNT(CASE WHEN creation_year = 2025 THEN 1 END)
            AS bookings_2025,

        COUNT(CASE WHEN creation_year = 2026 THEN 1 END)
            AS bookings_2026

    FROM sss_ytd
    GROUP BY creation_month
),


-- ============================================================================
-- CTE 6: MONTHLY PACE WITH YoY METRICS
-- ============================================================================

monthly_pace_yoy AS (
    SELECT
        creation_month,
        month_name,
        revenue_2025,
        revenue_2026,
        bookings_2025,
        bookings_2026,

        -- Monthly revenue delta
        (revenue_2026 - revenue_2025) AS monthly_delta,

        -- Monthly YoY growth %
        CASE
            WHEN revenue_2025 > 0
            THEN ROUND(100.0 * (revenue_2026 - revenue_2025) / revenue_2025, 1)
            ELSE NULL
        END AS monthly_yoy_pct,

        -- Cumulative revenue (running total across months)
        SUM(revenue_2025) OVER (ORDER BY creation_month
            ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW)
            AS cumulative_revenue_2025,

        SUM(revenue_2026) OVER (ORDER BY creation_month
            ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW)
            AS cumulative_revenue_2026,

        -- Cumulative bookings
        SUM(bookings_2025) OVER (ORDER BY creation_month
            ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW)
            AS cumulative_bookings_2025,

        SUM(bookings_2026) OVER (ORDER BY creation_month
            ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW)
            AS cumulative_bookings_2026

    FROM monthly_pace
),


-- ============================================================================
-- CTE 7: CUMULATIVE PACE WITH TREND FLAGS
-- ============================================================================

monthly_pace_final AS (
    SELECT
        creation_month,
        month_name,
        revenue_2025,
        revenue_2026,
        monthly_delta,
        monthly_yoy_pct,
        bookings_2025,
        bookings_2026,
        cumulative_revenue_2025,
        cumulative_revenue_2026,

        -- Cumulative delta
        (cumulative_revenue_2026 - cumulative_revenue_2025)
            AS cumulative_delta,

        -- Cumulative YoY growth %
        CASE
            WHEN cumulative_revenue_2025 > 0
            THEN ROUND(
                100.0 * (cumulative_revenue_2026 - cumulative_revenue_2025)
                      / cumulative_revenue_2025, 1)
            ELSE NULL
        END AS cumulative_yoy_pct,

        -- Trend flag: is this month accelerating or decelerating vs prior month?
        CASE
            WHEN LAG(monthly_yoy_pct) OVER (ORDER BY creation_month) IS NULL
                THEN 'Baseline'
            WHEN monthly_yoy_pct > LAG(monthly_yoy_pct) OVER (ORDER BY creation_month)
                THEN 'Accelerating'
            WHEN monthly_yoy_pct < LAG(monthly_yoy_pct) OVER (ORDER BY creation_month)
                THEN 'Decelerating'
            ELSE 'Stable'
        END AS pace_trend

    FROM monthly_pace_yoy
),


-- ============================================================================
-- CTE 8: WEEKLY PACE (for granular trend detection)
-- ============================================================================

weekly_pace AS (
    SELECT
        creation_week,

        SUM(CASE WHEN creation_year = 2025 THEN revenue ELSE 0 END)
            AS revenue_2025,

        SUM(CASE WHEN creation_year = 2026 THEN revenue ELSE 0 END)
            AS revenue_2026,

        COUNT(CASE WHEN creation_year = 2025 THEN 1 END)
            AS bookings_2025,

        COUNT(CASE WHEN creation_year = 2026 THEN 1 END)
            AS bookings_2026,

        -- Weekly delta
        SUM(CASE WHEN creation_year = 2026 THEN revenue ELSE 0 END)
      - SUM(CASE WHEN creation_year = 2025 THEN revenue ELSE 0 END)
            AS weekly_delta,

        -- Weekly YoY %
        CASE
            WHEN SUM(CASE WHEN creation_year = 2025 THEN revenue ELSE 0 END) > 0
            THEN ROUND(
                100.0
                * (SUM(CASE WHEN creation_year = 2026 THEN revenue ELSE 0 END)
                 - SUM(CASE WHEN creation_year = 2025 THEN revenue ELSE 0 END))
                / SUM(CASE WHEN creation_year = 2025 THEN revenue ELSE 0 END), 1)
            ELSE NULL
        END AS weekly_yoy_pct

    FROM sss_ytd
    GROUP BY creation_week
),


-- ============================================================================
-- CTE 9: PACE SUMMARY METRICS
-- ============================================================================
-- High-level indicators for executive reporting.

pace_summary AS (
    SELECT
        -- Months where 2026 outpaced 2025
        SUM(CASE WHEN monthly_delta > 0 THEN 1 ELSE 0 END)  AS months_ahead,
        SUM(CASE WHEN monthly_delta <= 0 THEN 1 ELSE 0 END) AS months_behind,

        -- Best and worst performing months
        MAX(CASE WHEN monthly_yoy_pct = (SELECT MAX(monthly_yoy_pct) FROM monthly_pace_final)
            THEN month_name END) AS strongest_month,
        MAX(monthly_yoy_pct) AS strongest_month_yoy_pct,

        MIN(CASE WHEN monthly_yoy_pct = (SELECT MIN(monthly_yoy_pct) FROM monthly_pace_final)
            THEN month_name END) AS weakest_month,
        MIN(monthly_yoy_pct) AS weakest_month_yoy_pct,

        -- Overall trend: are recent months improving or declining?
        -- Compare average YoY% of last 2 months vs first 2 months
        ROUND(
            AVG(CASE WHEN creation_month >= (SELECT MAX(creation_month) - 1 FROM monthly_pace_final)
                     THEN monthly_yoy_pct END)
          - AVG(CASE WHEN creation_month <= (SELECT MIN(creation_month) + 1 FROM monthly_pace_final)
                     THEN monthly_yoy_pct END),
            1
        ) AS recent_vs_early_trend_pp

    FROM monthly_pace_final
)


-- ============================================================================
-- OUTPUT A: Monthly Pace Comparison (default)
-- ============================================================================
-- Shows month-by-month revenue, cumulative totals, and trend direction.

SELECT
    creation_month,
    month_name,
    revenue_2025,
    revenue_2026,
    monthly_delta,
    monthly_yoy_pct,
    bookings_2025,
    bookings_2026,
    cumulative_revenue_2025,
    cumulative_revenue_2026,
    cumulative_delta,
    cumulative_yoy_pct,
    pace_trend
FROM monthly_pace_final
ORDER BY creation_month;


-- ============================================================================
-- OUTPUT B: Weekly Pace Detail (uncomment to run)
-- ============================================================================
/*
SELECT
    creation_week,
    revenue_2025,
    revenue_2026,
    weekly_delta,
    weekly_yoy_pct,
    bookings_2025,
    bookings_2026
FROM weekly_pace
ORDER BY creation_week;
*/


-- ============================================================================
-- OUTPUT C: Pace Summary for Executive Reporting (uncomment to run)
-- ============================================================================
/*
SELECT * FROM pace_summary;
*/


-- ============================================================================
-- OUTPUT D: Property-Level Monthly Pace (uncomment to run)
-- ============================================================================
-- Useful for identifying which properties are driving pace changes.
/*
SELECT
    property_name,
    creation_month,
    SUM(CASE WHEN creation_year = 2025 THEN revenue ELSE 0 END) AS revenue_2025,
    SUM(CASE WHEN creation_year = 2026 THEN revenue ELSE 0 END) AS revenue_2026,
    SUM(CASE WHEN creation_year = 2026 THEN revenue ELSE 0 END)
  - SUM(CASE WHEN creation_year = 2025 THEN revenue ELSE 0 END) AS delta
FROM sss_ytd
GROUP BY property_name, creation_month
ORDER BY property_name, creation_month;
*/
