/*
================================================================================
  SSS & PACING ANALYSIS — DATA CLEANING LAYER
================================================================================
  Purpose:  Transform raw reservation data into a clean, analysis-ready dataset
            for Same Store Sales (YoY) and channel performance analysis.

  Pipeline: Raw reservations → Channel mapping → Validation → Clean output

  Key decisions:
    - Channel names are standardized via a curated mapping table
    - Owner stays and maintenance blocks are excluded (not rental revenue)
    - Zero-revenue cancellations are excluded; cancellation fees are kept
    - Unmapped channels are flagged for audit before removal
================================================================================
*/


-- ============================================================================
-- CTE 1: RAW JOIN WITH CHANNEL MAPPING
-- ============================================================================
-- Join every reservation to the mapping table so we can standardize channel
-- names. LEFT JOIN ensures we don't silently drop records — unmapped channels
-- are flagged for audit rather than lost.

WITH raw_with_mapping AS (
    SELECT
        r.property_name,
        r.creation_date,
        r.revenue,
        r.raw_channel,

        -- Pull the standardized name from the mapping table (NULL if no match)
        m.standardized_channel,

        -- Diagnostic flag: lets us quantify how much data has no mapping.
        -- This column is created BEFORE any filtering so we can audit data
        -- loss in downstream reporting.
        CASE
            WHEN m.standardized_channel IS NOT NULL THEN 'Mapped'
            ELSE 'Unmapped'
        END AS channel_mapping_status

    FROM reservations_raw AS r
    LEFT JOIN channel_mapping AS m
        ON r.raw_channel = m.raw_channel_value
),


-- ============================================================================
-- CTE 2: DATA VALIDATION
-- ============================================================================
-- Apply business rules to flag records that should be excluded from analysis.
-- Each rule is tracked as a separate flag so we can measure exactly why
-- records are dropped — critical for data quality audits.

validated AS (
    SELECT
        *,

        -- Rule 1: Channel must have a valid mapping
        -- Records without a mapping typically come from internal system
        -- statuses (maintenance blocks, owner holds) that are not real
        -- guest bookings and should not appear in revenue analysis.
        CASE
            WHEN channel_mapping_status = 'Unmapped'
                 OR standardized_channel IN ('', '-', '0')
            THEN 'FAIL: no valid channel mapping'
            ELSE 'PASS'
        END AS validation_channel,

        -- Rule 2: Revenue must be a positive number
        -- Zero or negative revenue indicates cancelled bookings with no
        -- cancellation fee, blocked dates, or data entry errors.
        -- Cancellation fees (revenue > 0 on a cancelled booking) are
        -- intentionally kept — they represent real earned income.
        CASE
            WHEN revenue IS NULL OR revenue <= 0
            THEN 'FAIL: invalid revenue'
            ELSE 'PASS'
        END AS validation_revenue,

        -- Rule 3: Only include the analysis window (2025+)
        -- Historical data before 2025 is outside the SSS comparison scope.
        CASE
            WHEN CAST(creation_date AS DATE) < '2025-01-01'
            THEN 'FAIL: outside analysis window'
            ELSE 'PASS'
        END AS validation_date

    FROM raw_with_mapping
),


-- ============================================================================
-- CTE 3: FINAL CLEANED DATASET
-- ============================================================================
-- Only records that pass ALL validation rules make it to the output.
-- This is the table that downstream SSS and pacing queries should reference.

cleaned AS (
    SELECT
        property_name,
        CAST(creation_date AS DATE)    AS creation_date,
        CAST(revenue AS DECIMAL(12,2)) AS revenue,
        standardized_channel,
        channel_mapping_status

    FROM validated
    WHERE validation_channel = 'PASS'
      AND validation_revenue = 'PASS'
      AND validation_date    = 'PASS'
),


-- ============================================================================
-- CTE 4: DATA QUALITY SUMMARY
-- ============================================================================
-- Shows the impact of each cleaning rule on the dataset.
-- Useful for stakeholder reporting: "we removed X% of rows because..."

quality_summary AS (
    SELECT
        COUNT(*)                                              AS total_rows_before,

        SUM(CASE WHEN validation_channel != 'PASS' THEN 1 ELSE 0 END)
            AS removed_invalid_channel,

        SUM(CASE WHEN validation_revenue != 'PASS' THEN 1 ELSE 0 END)
            AS removed_invalid_revenue,

        SUM(CASE WHEN validation_date != 'PASS' THEN 1 ELSE 0 END)
            AS removed_outside_date_range,

        SUM(CASE WHEN validation_channel = 'PASS'
                  AND validation_revenue = 'PASS'
                  AND validation_date    = 'PASS'
             THEN 1 ELSE 0 END)
            AS total_rows_after,

        ROUND(
            100.0 - (
                100.0
                * SUM(CASE WHEN validation_channel = 'PASS'
                           AND validation_revenue = 'PASS'
                           AND validation_date    = 'PASS'
                      THEN 1 ELSE 0 END)
                / NULLIF(COUNT(*), 0)
            ), 1
        ) AS pct_removed

    FROM validated
)


-- ============================================================================
-- OUTPUT: Toggle which result set you need
-- ============================================================================

-- Option A: Return the cleaned dataset (default for pipeline use)
SELECT * FROM cleaned
ORDER BY property_name, creation_date;

-- Option B: Return the data quality summary (uncomment for auditing)
-- SELECT * FROM quality_summary;

-- Option C: Return unmapped channels for investigation (uncomment to debug)
-- SELECT DISTINCT raw_channel, COUNT(*) AS record_count
-- FROM raw_with_mapping
-- WHERE channel_mapping_status = 'Unmapped'
-- GROUP BY raw_channel
-- ORDER BY record_count DESC;
