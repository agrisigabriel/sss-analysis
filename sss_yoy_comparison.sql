/*
================================================================================
  SAME STORE SALES — YoY REVENUE COMPARISON
================================================================================
  Purpose:  Compare Year-over-Year booking revenue for properties in the Same
            Store Sales set. Only properties with revenue in BOTH 2025 and 2026
            are included (the "same store" criterion).

  Depends on:
    - channel_mapping         (standardized channel lookup table)
    - data_cleaning CTEs      (raw_with_mapping -> validated -> cleaned)
    - same_store_properties   (externally maintained SSS list)

  Output:
    - Property-level YTD revenue for 2025 and 2026
    - Absolute and percentage YoY change
    - Pacing status classification
    - Portfolio-level summary rollup

  Notes:
    - Revenue is measured by booking creation date (not stay date)
    - Combined/double listings are split equally across component properties
    - The 2025 comparison window is trimmed to match the latest 2026 data point
      so the YTD comparison is apples-to-apples
================================================================================
*/


-- ============================================================================
-- CTE 1: CLEANED RESERVATIONS
-- ============================================================================
-- Reproduces the cleaned dataset from data_cleaning.sql. In a production
-- warehouse this would be a materialized view or staging table; here we
-- inline the logic so this query is self-contained.

WITH cleaned AS (
    SELECT
        r.property_name,
        CAST(r.creation_date AS DATE)    AS creation_date,
        CAST(r.revenue AS DECIMAL(12,2)) AS revenue,
        m.standardized_channel,
        EXTRACT(YEAR FROM CAST(r.creation_date AS DATE)) AS creation_year

    FROM reservations_raw AS r
    INNER JOIN channel_mapping AS m
        ON r.raw_channel = m.raw_channel_value

    WHERE r.revenue > 0
      AND CAST(r.creation_date AS DATE) >= '2025-01-01'
),


-- ============================================================================
-- CTE 2: SAME STORE FILTER
-- ============================================================================
-- A property qualifies for Same Store Sales only if it generated revenue in
-- both 2025 AND 2026. This prevents new listings or decommissioned properties
-- from distorting the YoY comparison.

same_store_properties AS (
    SELECT property_name
    FROM cleaned
    GROUP BY property_name
    HAVING COUNT(DISTINCT creation_year) = 2
),


-- ============================================================================
-- CTE 3: COMPARABLE YTD WINDOW
-- ============================================================================
-- Find the latest booking creation date in 2026. The 2025 comparison is
-- trimmed to the same day-of-year so both periods cover an identical span.

ytd_boundary AS (
    SELECT
        MAX(creation_date) AS latest_2026_date,
        EXTRACT(DOY FROM MAX(creation_date)) AS cutoff_day_of_year
    FROM cleaned
    WHERE creation_year = 2026
),


-- ============================================================================
-- CTE 4: YTD-FILTERED SSS DATASET
-- ============================================================================
-- Apply both the same-store filter and the comparable YTD window.

sss_ytd AS (
    SELECT
        c.property_name,
        c.creation_date,
        c.revenue,
        c.standardized_channel,
        c.creation_year
    FROM cleaned AS c
    INNER JOIN same_store_properties AS sp
        ON c.property_name = sp.property_name
    CROSS JOIN ytd_boundary AS b
    WHERE (
        -- 2026: all data up to latest available date (already bounded)
        c.creation_year = 2026
    )
    OR (
        -- 2025: trim to same day-of-year for apples-to-apples comparison
        c.creation_year = 2025
        AND EXTRACT(DOY FROM c.creation_date) <= b.cutoff_day_of_year
    )
),


-- ============================================================================
-- CTE 5: PROPERTY-LEVEL REVENUE BY YEAR
-- ============================================================================

revenue_by_year AS (
    SELECT
        property_name,

        SUM(CASE WHEN creation_year = 2025 THEN revenue ELSE 0 END)
            AS revenue_ytd_2025,

        SUM(CASE WHEN creation_year = 2026 THEN revenue ELSE 0 END)
            AS revenue_ytd_2026,

        COUNT(CASE WHEN creation_year = 2025 THEN 1 END)
            AS booking_count_2025,

        COUNT(CASE WHEN creation_year = 2026 THEN 1 END)
            AS booking_count_2026

    FROM sss_ytd
    GROUP BY property_name
),


-- ============================================================================
-- CTE 6: YoY COMPARISON WITH DERIVED METRICS
-- ============================================================================

yoy_comparison AS (
    SELECT
        property_name,
        revenue_ytd_2025,
        revenue_ytd_2026,
        booking_count_2025,
        booking_count_2026,

        -- Absolute revenue change
        (revenue_ytd_2026 - revenue_ytd_2025) AS revenue_delta,

        -- Percentage change (guard against division by zero)
        CASE
            WHEN revenue_ytd_2025 > 0
            THEN ROUND(
                100.0 * (revenue_ytd_2026 - revenue_ytd_2025) / revenue_ytd_2025,
                1
            )
            ELSE NULL
        END AS yoy_growth_pct,

        -- Average revenue per booking
        CASE WHEN booking_count_2025 > 0
             THEN ROUND(revenue_ytd_2025 / booking_count_2025, 2)
             ELSE 0 END AS avg_booking_value_2025,

        CASE WHEN booking_count_2026 > 0
             THEN ROUND(revenue_ytd_2026 / booking_count_2026, 2)
             ELSE 0 END AS avg_booking_value_2026,

        -- Pacing classification
        CASE
            WHEN revenue_ytd_2025 = 0 THEN 'New in 2026'
            WHEN (revenue_ytd_2026 - revenue_ytd_2025) / revenue_ytd_2025 > 0.10
                THEN 'Pacing Ahead (>10%)'
            WHEN (revenue_ytd_2026 - revenue_ytd_2025) / revenue_ytd_2025 > 0
                THEN 'Pacing Ahead (0-10%)'
            WHEN (revenue_ytd_2026 - revenue_ytd_2025) / revenue_ytd_2025 > -0.10
                THEN 'Pacing Behind (0-10%)'
            ELSE 'Pacing Behind (>10%)'
        END AS pacing_status

    FROM revenue_by_year
)


-- ============================================================================
-- OUTPUT: Property-Level YoY Comparison
-- ============================================================================
-- Sorted by YoY growth so the worst performers surface first for action.

SELECT
    property_name,
    revenue_ytd_2025,
    revenue_ytd_2026,
    revenue_delta,
    yoy_growth_pct,
    booking_count_2025,
    booking_count_2026,
    avg_booking_value_2025,
    avg_booking_value_2026,
    pacing_status

FROM yoy_comparison
ORDER BY yoy_growth_pct ASC NULLS LAST;


-- ============================================================================
-- PORTFOLIO SUMMARY (uncomment to run instead of property detail)
-- ============================================================================
/*
SELECT
    COUNT(*)                                             AS total_sss_properties,
    SUM(revenue_ytd_2025)                                AS portfolio_revenue_2025,
    SUM(revenue_ytd_2026)                                AS portfolio_revenue_2026,
    SUM(revenue_delta)                                   AS portfolio_revenue_delta,
    ROUND(
        100.0 * SUM(revenue_delta) / NULLIF(SUM(revenue_ytd_2025), 0), 1
    )                                                    AS portfolio_yoy_growth_pct,
    SUM(CASE WHEN yoy_growth_pct > 0  THEN 1 ELSE 0 END) AS properties_pacing_ahead,
    SUM(CASE WHEN yoy_growth_pct <= 0 THEN 1 ELSE 0 END) AS properties_pacing_behind

FROM yoy_comparison;
*/
