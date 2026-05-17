/*
================================================================================
  CHANNEL PERFORMANCE ANALYSIS
================================================================================
  Purpose:  Analyze booking revenue by distribution channel (Airbnb, Booking.com,
            VRBO, Direct Booking, Others) with YoY comparison, channel mix
            shifts, and commission impact estimates.

  Depends on:
    - channel_mapping         (standardized channel lookup table)
    - data_cleaning CTEs      (cleaning and validation logic)

  Output sections (toggle via final SELECT):
    A. Channel-level YoY revenue summary
    B. Channel mix comparison (share of wallet)
    C. Commission impact analysis (estimated net revenue by channel)
    D. Property-level channel breakdown

  Notes:
    - Commission rates are industry estimates and should be adjusted to match
      actual contract terms per OTA
    - Direct Booking channel carries no OTA commission but may have payment
      processing fees (~3%) which are included in the estimate
================================================================================
*/


-- ============================================================================
-- CTE 1: CLEANED RESERVATIONS (same logic as data_cleaning.sql)
-- ============================================================================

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
        MAX(creation_date)                              AS latest_2026_date,
        EXTRACT(DOY FROM MAX(creation_date))            AS cutoff_day_of_year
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
           AND EXTRACT(DOY FROM c.creation_date) <= b.cutoff_day_of_year)
),


-- ============================================================================
-- CTE 5: ESTIMATED COMMISSION RATES
-- ============================================================================
-- Industry-standard OTA commission rates for vacation rentals.
-- Adjust these values to reflect your actual negotiated rates.

commission_rates AS (
    SELECT 'Airbnb'         AS channel, 0.03  AS host_commission_rate, 'Host-only model (3% host fee)'          AS rate_notes UNION ALL
    SELECT 'Booking.com',                0.15,                        'Standard 15% commission'                              UNION ALL
    SELECT 'VRBO',                       0.05,                        'Host fee model (5% typical)'                          UNION ALL
    SELECT 'Direct Booking',             0.03,                        'Payment processing only (~3%)'                        UNION ALL
    SELECT 'Others',                     0.15,                        'Assumed 15% for misc OTAs/wholesalers'
),


-- ============================================================================
-- CTE 6: CHANNEL-LEVEL REVENUE AGGREGATION
-- ============================================================================

channel_revenue AS (
    SELECT
        standardized_channel AS channel,

        SUM(CASE WHEN creation_year = 2025 THEN revenue ELSE 0 END)
            AS revenue_2025,

        SUM(CASE WHEN creation_year = 2026 THEN revenue ELSE 0 END)
            AS revenue_2026,

        COUNT(CASE WHEN creation_year = 2025 THEN 1 END)
            AS bookings_2025,

        COUNT(CASE WHEN creation_year = 2026 THEN 1 END)
            AS bookings_2026

    FROM sss_ytd
    GROUP BY standardized_channel
),


-- ============================================================================
-- CTE 7: CHANNEL PORTFOLIO TOTALS (for mix % calculation)
-- ============================================================================

portfolio_totals AS (
    SELECT
        SUM(CASE WHEN creation_year = 2025 THEN revenue ELSE 0 END) AS total_2025,
        SUM(CASE WHEN creation_year = 2026 THEN revenue ELSE 0 END) AS total_2026
    FROM sss_ytd
),


-- ============================================================================
-- CTE 8: CHANNEL SUMMARY WITH MIX AND COMMISSION
-- ============================================================================

channel_summary AS (
    SELECT
        cr.channel,

        -- Revenue
        cr.revenue_2025,
        cr.revenue_2026,
        (cr.revenue_2026 - cr.revenue_2025) AS revenue_delta,

        -- YoY growth %
        CASE
            WHEN cr.revenue_2025 > 0
            THEN ROUND(100.0 * (cr.revenue_2026 - cr.revenue_2025)
                        / cr.revenue_2025, 1)
            ELSE NULL
        END AS yoy_growth_pct,

        -- Booking counts
        cr.bookings_2025,
        cr.bookings_2026,

        -- Average booking value
        CASE WHEN cr.bookings_2025 > 0
             THEN ROUND(cr.revenue_2025 / cr.bookings_2025, 2)
             ELSE 0 END AS avg_booking_2025,

        CASE WHEN cr.bookings_2026 > 0
             THEN ROUND(cr.revenue_2026 / cr.bookings_2026, 2)
             ELSE 0 END AS avg_booking_2026,

        -- Channel mix (share of total revenue)
        CASE WHEN pt.total_2025 > 0
             THEN ROUND(100.0 * cr.revenue_2025 / pt.total_2025, 1)
             ELSE 0 END AS mix_pct_2025,

        CASE WHEN pt.total_2026 > 0
             THEN ROUND(100.0 * cr.revenue_2026 / pt.total_2026, 1)
             ELSE 0 END AS mix_pct_2026,

        -- Mix shift (positive = channel gained share)
        CASE WHEN pt.total_2025 > 0 AND pt.total_2026 > 0
             THEN ROUND(
                 (100.0 * cr.revenue_2026 / pt.total_2026)
               - (100.0 * cr.revenue_2025 / pt.total_2025), 1)
             ELSE NULL END AS mix_shift_pp,

        -- Commission impact
        comm.host_commission_rate,
        ROUND(cr.revenue_2025 * comm.host_commission_rate, 2)
            AS estimated_commission_2025,
        ROUND(cr.revenue_2026 * comm.host_commission_rate, 2)
            AS estimated_commission_2026,
        ROUND(cr.revenue_2025 * (1 - comm.host_commission_rate), 2)
            AS net_revenue_2025,
        ROUND(cr.revenue_2026 * (1 - comm.host_commission_rate), 2)
            AS net_revenue_2026

    FROM channel_revenue AS cr
    CROSS JOIN portfolio_totals AS pt
    LEFT JOIN commission_rates AS comm
        ON cr.channel = comm.channel
)


-- ============================================================================
-- OUTPUT A: Channel YoY Summary with Mix and Commission Impact (default)
-- ============================================================================

SELECT
    channel,
    revenue_2025,
    revenue_2026,
    revenue_delta,
    yoy_growth_pct,
    bookings_2025,
    bookings_2026,
    avg_booking_2025,
    avg_booking_2026,
    mix_pct_2025,
    mix_pct_2026,
    mix_shift_pp,
    host_commission_rate,
    estimated_commission_2025,
    estimated_commission_2026,
    net_revenue_2025,
    net_revenue_2026
FROM channel_summary
ORDER BY revenue_2026 DESC;


-- ============================================================================
-- OUTPUT B: Commission Savings Opportunity (uncomment to run)
-- ============================================================================
-- Shows how much the portfolio would save by shifting OTA bookings to Direct.
/*
SELECT
    'Portfolio Commission Summary' AS label,
    SUM(estimated_commission_2025) AS total_commission_2025,
    SUM(estimated_commission_2026) AS total_commission_2026,
    SUM(estimated_commission_2026) - SUM(estimated_commission_2025)
        AS commission_change,
    SUM(net_revenue_2025)          AS total_net_revenue_2025,
    SUM(net_revenue_2026)          AS total_net_revenue_2026,
    ROUND(100.0 * SUM(estimated_commission_2026) / NULLIF(SUM(revenue_2026), 0), 1)
        AS blended_commission_rate_pct
FROM channel_summary;
*/


-- ============================================================================
-- OUTPUT C: Property x Channel Breakdown (uncomment to run)
-- ============================================================================
-- Detailed revenue by property and channel for each year.
/*
SELECT
    property_name,
    standardized_channel AS channel,
    SUM(CASE WHEN creation_year = 2025 THEN revenue ELSE 0 END) AS revenue_2025,
    SUM(CASE WHEN creation_year = 2026 THEN revenue ELSE 0 END) AS revenue_2026,
    SUM(revenue) AS revenue_total,
    COUNT(*) AS total_bookings
FROM sss_ytd
GROUP BY property_name, standardized_channel
ORDER BY property_name, revenue_total DESC;
*/
