-- =============================================================================
-- BIDS-5840  |  Asset Hierarchy Report -- Quick View Validation Queries
-- =============================================================================
-- PURPOSE
--   Fast sanity-check queries to run against the Gold Insights view
--   ae_insights_rpt_asset_hierarchy before / during automation testing.
--   These are lighter-weight than the full SQL file and intended for
--   manual spot-checking or quick pre-run validation.
--
-- TENANT : LoudounCountyPublicSchools20240425
-- VIEW   : AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
-- =============================================================================


-- =============================================================================
-- VT-01  Total row count
-- =============================================================================
SELECT COUNT(*) AS total_rows
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425';


-- =============================================================================
-- VT-02  Sample of first 50 rows (default sort: asset ASC)
-- =============================================================================
SELECT
    site,
    root_asset_number,
    root_asset,
    parent_asset_number,
    parent_asset,
    asset_number,
    asset,
    asset_hierarchy_level_0,
    asset_hierarchy_level_1,
    asset_hierarchy_level_2,
    location,
    category,
    total_cost,
    labor_cost,
    part_cost,
    downtime,
    full_name
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425'
ORDER BY asset ASC
LIMIT 50;


-- =============================================================================
-- VT-03  Column completeness check (nulls / blanks in key columns)
-- =============================================================================
SELECT
    COUNT(*)                                           AS total_rows,
    SUM(IFF(asset_number IS NULL OR asset_number = '', 1, 0))  AS null_asset_number,
    SUM(IFF(asset        IS NULL OR asset        = '', 1, 0))  AS null_asset_name,
    SUM(IFF(site         IS NULL OR site         = '', 1, 0))  AS null_site,
    SUM(IFF(location     IS NULL OR location     = '', 1, 0))  AS null_location,
    SUM(IFF(category     IS NULL OR category     = '', 1, 0))  AS null_category,
    SUM(IFF(total_cost   IS NULL,                      1, 0))  AS null_total_cost,
    SUM(IFF(asset_hierarchy_level_0 IS NULL OR asset_hierarchy_level_0 = '', 1, 0)) AS null_level_0
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425';


-- =============================================================================
-- VT-04  Hierarchy depth distribution
-- =============================================================================
SELECT
    IFF(asset_hierarchy_level_0 <> '', 'Has L0', 'No L0') AS level_0_present,
    IFF(asset_hierarchy_level_1 <> '', 'Has L1', 'No L1') AS level_1_present,
    IFF(asset_hierarchy_level_2 <> '', 'Has L2', 'No L2') AS level_2_present,
    IFF(asset_hierarchy_level_3 <> '', 'Has L3', 'No L3') AS level_3_present,
    COUNT(*) AS cnt
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425'
GROUP BY 1, 2, 3, 4
ORDER BY cnt DESC;


-- =============================================================================
-- VT-05  Total cost integrity (total < labor + part = data issue)
-- =============================================================================
SELECT COUNT(*) AS bad_total_cost_rows
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid  = 'LoudounCountyPublicSchools20240425'
  AND total_cost > 0
  AND ROUND(total_cost, 2) < ROUND(labor_cost + part_cost, 2);
-- EXPECTED: 0


-- =============================================================================
-- VT-06  Parent-child integrity (parent exists as asset in same dataset)
-- =============================================================================
SELECT COUNT(*) AS orphan_child_count
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy child
WHERE child.accountid            = 'LoudounCountyPublicSchools20240425'
  AND child.parent_asset_number  <> ''
  AND NOT EXISTS (
      SELECT 1
      FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy p
      WHERE p.accountid   = child.accountid
        AND p.asset_number = child.parent_asset_number
  );
-- EXPECTED: 0


-- =============================================================================
-- VT-07  Filter distinct value counts (Asset #, Location, Category)
-- =============================================================================
SELECT
    COUNT(DISTINCT asset_number) AS distinct_asset_numbers,
    COUNT(DISTINCT location)     AS distinct_locations,
    COUNT(DISTINCT category)     AS distinct_categories
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425';


-- =============================================================================
-- VT-08  Assets by category
-- =============================================================================
SELECT
    COALESCE(NULLIF(category,''), '(blank)') AS category,
    COUNT(DISTINCT asset_number)             AS asset_count
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425'
GROUP BY 1
ORDER BY asset_count DESC, category ASC;


-- =============================================================================
-- VT-09  Assets by location (top 20)
-- =============================================================================
SELECT
    COALESCE(NULLIF(location,''), '(blank)') AS location,
    COUNT(DISTINCT asset_number)             AS asset_count
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425'
GROUP BY 1
ORDER BY asset_count DESC, location ASC
LIMIT 20;


-- =============================================================================
-- VT-10  Numeric column summary (min/max/avg for cost metrics)
-- =============================================================================
SELECT
    MIN(downtime)                         AS min_downtime,
    MAX(downtime)                         AS max_downtime,
    AVG(downtime)                         AS avg_downtime,
    MIN(total_cost)                       AS min_total_cost,
    MAX(total_cost)                       AS max_total_cost,
    AVG(total_cost)                       AS avg_total_cost,
    MIN(labor_hours)                      AS min_labor_hours,
    MAX(labor_hours)                      AS max_labor_hours,
    MIN(non_pm_wo_trend_likelihood)       AS min_trend_likelihood,
    MAX(non_pm_wo_trend_likelihood)       AS max_trend_likelihood
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425';


-- =============================================================================
-- VT-11  RLS site distribution
-- =============================================================================
SELECT
    site_id,
    site,
    COUNT(*) AS row_count
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425'
GROUP BY site_id, site
ORDER BY row_count DESC;


-- =============================================================================
-- VT-12  Forecasted next WO date sanity (should be >= today for most assets)
-- =============================================================================
SELECT
    COUNT(*)                                          AS total_with_forecast,
    SUM(IFF(forecasted_next_non_pm_wo_date < CURRENT_DATE, 1, 0)) AS overdue_forecasts,
    SUM(IFF(forecasted_next_non_pm_wo_date IS NULL,         1, 0)) AS null_forecasts,
    MIN(forecasted_next_non_pm_wo_date)               AS earliest_forecast,
    MAX(forecasted_next_non_pm_wo_date)               AS latest_forecast
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425';
