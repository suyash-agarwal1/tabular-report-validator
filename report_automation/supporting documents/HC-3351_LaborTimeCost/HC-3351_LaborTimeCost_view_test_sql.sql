-- =============================================================================
-- HC-3351  |  Labor Time vs Cost — Quick View Validation Queries
-- =============================================================================
-- PURPOSE
--   Fast sanity-check queries to run against GOLD_INSIGHTS view before or
--   during automation testing.  Lighter-weight than the full SQL file.
--
-- TENANT : LoudounCountyPublicSchools20240425
-- VIEW   : AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
-- =============================================================================


-- VT-01  Total row count (last 92 days on start_date)
SELECT COUNT(*) AS total_rows
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid  = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE);


-- VT-02  Sample first 50 rows (default sort: end_date DESC)
SELECT
    work_order_number, wo_status, work_category, work_order_title,
    total_hours, total_cost,
    site, location, asset, asset_category,
    assigned_user_full_name, assigned_user_department,
    wo_labor_id, labor_user_full_name, labor_user_department,
    labor_description, start_date, end_date,
    hours, regular_overtime_flag, labor_total_cost
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid  = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)
ORDER BY end_date DESC
LIMIT 50;


-- VT-03  Column completeness (nulls in required columns)
SELECT
    COUNT(*)                                                             AS total_rows,
    SUM(IFF(work_order_number IS NULL OR work_order_number='',1,0))     AS null_wo_number,
    SUM(IFF(labor_user_full_name IS NULL OR labor_user_full_name='',1,0)) AS null_user,
    SUM(IFF(start_date IS NULL, 1, 0))                                  AS null_start_date,
    SUM(IFF(end_date   IS NULL, 1, 0))                                  AS null_end_date,
    SUM(IFF(hours      IS NULL, 1, 0))                                  AS null_hours,
    SUM(IFF(wo_labor_id IS NULL, 1, 0))                                 AS null_labor_id
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid  = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE);


-- VT-04  Date filter range check (all rows within last 92 days)
SELECT
    MIN(start_date) AS earliest_start,
    MAX(start_date) AS latest_start,
    MIN(end_date)   AS earliest_end,
    MAX(end_date)   AS latest_end,
    SUM(IFF(start_date < DATEADD('day', -92, CURRENT_DATE), 1, 0)) AS outside_window
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid = 'LoudounCountyPublicSchools20240425';
-- EXPECTED: outside_window = 0


-- VT-05  Regular/Overtime flag distribution
SELECT
    COALESCE(regular_overtime_flag, '(null)') AS flag,
    COUNT(*)                                  AS row_count,
    ROUND(SUM(hours), 2)                      AS total_hours,
    ROUND(SUM(labor_total_cost), 2)           AS total_cost
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid  = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)
GROUP BY 1
ORDER BY 1;


-- VT-06  Labor cost integrity check (negative costs = data issue)
SELECT COUNT(*) AS negative_cost_rows
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid       = 'LoudounCountyPublicSchools20240425'
  AND labor_total_cost < 0
  AND start_date      >= DATEADD('day', -92, CURRENT_DATE);
-- EXPECTED: 0


-- VT-07  Distinct filter value counts
SELECT
    COUNT(DISTINCT labor_user_full_name)    AS distinct_users,
    COUNT(DISTINCT assigned_user_department) AS distinct_departments,
    COUNT(DISTINCT work_category)           AS distinct_work_categories,
    COUNT(DISTINCT site)                    AS distinct_sites,
    COUNT(DISTINCT wo_status)               AS distinct_statuses
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid  = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE);


-- VT-08  Top 10 users by total hours
SELECT
    labor_user_full_name,
    ROUND(SUM(hours), 2)            AS total_hours,
    ROUND(SUM(labor_total_cost), 2) AS total_cost,
    COUNT(DISTINCT wo_labor_id)     AS labor_records
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid  = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)
  AND labor_user_full_name <> ''
GROUP BY 1
ORDER BY total_hours DESC
LIMIT 10;


-- VT-09  Top 10 departments by total hours
SELECT
    COALESCE(NULLIF(assigned_user_department,''), '(blank)') AS department,
    ROUND(SUM(hours), 2)            AS total_hours,
    ROUND(SUM(labor_total_cost), 2) AS total_cost,
    COUNT(DISTINCT wo_labor_id)     AS labor_records
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid  = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)
GROUP BY 1
ORDER BY total_hours DESC
LIMIT 10;


-- VT-10  Numeric summary (hours and cost range)
SELECT
    MIN(hours)            AS min_hours,
    MAX(hours)            AS max_hours,
    ROUND(AVG(hours), 4)  AS avg_hours,
    MIN(labor_total_cost) AS min_labor_cost,
    MAX(labor_total_cost) AS max_labor_cost,
    MIN(total_hours)      AS min_total_hours_wo,
    MAX(total_hours)      AS max_total_hours_wo,
    MIN(total_cost)       AS min_total_cost_wo,
    MAX(total_cost)       AS max_total_cost_wo
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid  = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE);


-- VT-11  RLS site distribution
SELECT
    site_id,
    site,
    COUNT(*) AS row_count
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid  = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)
GROUP BY site_id, site
ORDER BY row_count DESC;
