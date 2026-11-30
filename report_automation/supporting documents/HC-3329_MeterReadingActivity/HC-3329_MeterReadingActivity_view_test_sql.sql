-- =============================================================================
-- TEST QUERY  :  ae_insights_rpt_meter_reading_activity  (AE_STAGING.GOLD_INSIGHTS)
-- JIRA        :  HC-3329
-- Mapping doc :  Meter_reading_activity_mapping.xlsx
-- Purpose     :  Validate the report model returns the correct columns, values,
--                calculated fields, filter behaviour, and sort order
--                for tenant LoudounCountyPublicSchools20240425.
--                Run each numbered section individually and compare
--                the results against the Superset report / py script output.
--
-- Report model: ae_insights_rpt_meter_reading_activity
--   dbt materialization : incremental (delete+insert), cluster_by meter_reading_key
--   9 display columns   : asset_number, asset, make, model, asset_user_full_name,
--                         meter_title, reading_type, reading_date, meter_reading_value
--   Internal columns    : accountid, site_id, asset_id, meter_reading_key,
--                         meter_reading_id, asset_user_key, asset_user_index,
--                         asset_user_id, processed_at
-- =============================================================================


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 1 ── Full column list check (9 report display columns)
--              Verifies all 9 expected columns exist in the model and are
--              returned in the correct display order.
--
--   Mapping doc → Model column:
--     Asset Number       → ASSET_NUMBER        (ae_silver.asset.assetno)
--     Asset Name         → ASSET               (ae_silver.asset.name)
--     Make               → MAKE                (ae_silver.asset.make)
--     Model              → MODEL               (ae_silver.asset.model)
--     User               → ASSET_USER_FULL_NAME (firstname + lastname)
--     Meter Title        → METER_TITLE         (ae_silver.metertitle.name)
--     Reading Type       → READING_TYPE        (metertype → localizedfield, field_group=12)
--     Reading Date/Time  → READING_DATE        (ae_silver.meterreading.dateread)
--     Meter Reading Value→ METER_READING_VALUE (ROUND(valueread, 2))
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    ASSET_NUMBER,              -- Asset Number    : ae_silver.asset.assetno
    ASSET,                     -- Asset Name      : ae_silver.asset.name
    MAKE,                      -- Make            : ae_silver.asset.make
    MODEL,                     -- Model           : ae_silver.asset.model
    ASSET_USER_FULL_NAME,      -- User            : firstname + ' ' + lastname
    METER_TITLE,               -- Meter Title     : ae_silver.metertitle.name
    READING_TYPE,              -- Reading Type    : metertype → localizedfield (field_group=12)
    READING_DATE,              -- Reading Date/Time : ae_silver.meterreading.dateread (timestamp)
    METER_READING_VALUE        -- Meter Reading Value : ROUND(valueread, 2)
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity
WHERE accountid    = 'LoudounCountyPublicSchools20240425'
  AND reading_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND reading_date <  CURRENT_DATE()
ORDER BY reading_date DESC
LIMIT 100;
-- EXPECTED: 100 rows with all 9 columns; nulls acceptable for optional fields (make, model, user)


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 2 ── Row count check
--              Expected to match the Superset API row count (within 1%).
--              The py script uses DAYS_BACK=92 so the date window is:
--              DATEADD(DAY,-92,CURRENT_DATE()) <= reading_date < CURRENT_DATE()
-- ─────────────────────────────────────────────────────────────────────────────
SELECT COUNT(*) AS total_rows
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity
WHERE accountid    = 'LoudounCountyPublicSchools20240425'
  AND reading_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND reading_date <  CURRENT_DATE();
-- EXPECTED: matches API row count (TC-03 in py script, within 1%)


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 3 ── Reading Type distribution check
--              Confirms all localized meter type names present; no unexpected NULLs.
--              Known values depend on tenant configuration (e.g. Miles, Hours, Temperature).
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    READING_TYPE,
    COUNT(*)                                                         AS row_count,
    ROUND(COUNT(*) * 100.0 / SUM(COUNT(*)) OVER (), 1)              AS pct
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity
WHERE accountid    = 'LoudounCountyPublicSchools20240425'
  AND reading_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND reading_date <  CURRENT_DATE()
GROUP BY READING_TYPE
ORDER BY row_count DESC;
-- EXPECTED: each READING_TYPE = non-empty localized string; compare against TC-10 filter analysis


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 4 ── Required non-null columns check
--              Mapping says these must always be populated:
--                READING_DATE, METER_TITLE, READING_TYPE, METER_READING_VALUE
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    SUM(CASE WHEN READING_DATE          IS NULL                              THEN 1 ELSE 0 END) AS null_reading_date,
    SUM(CASE WHEN METER_TITLE           IS NULL OR METER_TITLE           = '' THEN 1 ELSE 0 END) AS null_meter_title,
    SUM(CASE WHEN READING_TYPE          IS NULL OR READING_TYPE          = '' THEN 1 ELSE 0 END) AS null_reading_type,
    SUM(CASE WHEN METER_READING_VALUE   IS NULL                              THEN 1 ELSE 0 END) AS null_meter_reading_value,
    SUM(CASE WHEN ASSET_NUMBER          IS NULL OR ASSET_NUMBER          = '' THEN 1 ELSE 0 END) AS null_asset_number,
    COUNT(*)                                                                 AS total_rows
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity
WHERE accountid    = 'LoudounCountyPublicSchools20240425'
  AND reading_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND reading_date <  CURRENT_DATE();
-- EXPECTED: null_reading_date = 0, null_meter_title = 0, null_reading_type = 0,
--           null_meter_reading_value = 0, null_asset_number = 0


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 5 ── Calculated field: Meter Reading Value = ROUND(valueread, 2)
--              Validates that the model correctly rounds raw values to 2 d.p.
--              Any rows returned = rounding discrepancy in the model.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    rpt.reading_date,
    rpt.asset_number,
    rpt.meter_title,
    rpt.meter_reading_value                             AS rpt_value,
    ROUND(mr.valueread, 2)                             AS expected_value,
    ABS(rpt.meter_reading_value
          - ROUND(mr.valueread, 2))                    AS discrepancy
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity  rpt
JOIN AE_STAGING.GOLD.ae__meterreading  mr
  ON mr.meterreadingid = rpt.meter_reading_id
 AND mr.accountid      = rpt.accountid
WHERE rpt.accountid    = 'LoudounCountyPublicSchools20240425'
  AND rpt.reading_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND rpt.reading_date <  CURRENT_DATE()
  AND ABS(rpt.meter_reading_value - ROUND(mr.valueread, 2)) > 0.001
ORDER BY ABS(rpt.meter_reading_value - ROUND(mr.valueread, 2)) DESC;
-- EXPECTED: 0 rows  (no rounding discrepancies)


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 6 ── Numeric range sanity check
--              Confirms METER_READING_VALUE contains no negative or extreme
--              values that indicate bad data.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    MIN(METER_READING_VALUE)                                         AS min_value,
    MAX(METER_READING_VALUE)                                         AS max_value,
    AVG(METER_READING_VALUE)                                         AS avg_value,
    SUM(CASE WHEN METER_READING_VALUE < 0 THEN 1 ELSE 0 END)        AS negative_count,
    COUNT(*)                                                         AS total_rows
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity
WHERE accountid    = 'LoudounCountyPublicSchools20240425'
  AND reading_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND reading_date <  CURRENT_DATE();
-- EXPECTED: negative_count = 0; values are plausible for the meter type


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 7 ── Default sort order check
--              Chart config: ORDER BY READING_DATE DESC (newest first).
--              Top-20 rows must be in descending timestamp order.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    ROW_NUMBER() OVER (ORDER BY READING_DATE DESC)                   AS position,
    READING_DATE,
    ASSET_NUMBER,
    METER_TITLE,
    READING_TYPE
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity
WHERE accountid    = 'LoudounCountyPublicSchools20240425'
  AND reading_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND reading_date <  CURRENT_DATE()
ORDER BY READING_DATE DESC
LIMIT 20;
-- EXPECTED: position 1 = most recent reading; READING_DATE values are non-increasing
-- Compare row-by-row against Superset API TC-05a/TC-05b output


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 8 ── Tenant isolation check
--              Confirms the model contains data ONLY for the target tenant.
--              Returns distinct accountid values in the date window.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    accountid,
    COUNT(*)                          AS row_count,
    MIN(reading_date)                 AS earliest_date,
    MAX(reading_date)                 AS latest_date
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity
WHERE reading_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND reading_date <  CURRENT_DATE()
GROUP BY accountid
ORDER BY row_count DESC;
-- EXPECTED: one row per tenant; row for 'LoudounCountyPublicSchools20240425'
-- should match SECTION 2 count


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 9 ── Multi-window row count (mirrors TC-11 in py script)
--              Checks row counts across 4 rolling date windows: 7d/30d/60d/92d.
--              Compare against Superset API TC-11 output.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT '7d'  AS window, DATEADD(DAY, -7,  CURRENT_DATE()) AS date_from, CURRENT_DATE() AS date_to, COUNT(*) AS row_count
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND reading_date >= DATEADD(DAY, -7, CURRENT_DATE()) AND reading_date < CURRENT_DATE()

UNION ALL

SELECT '30d', DATEADD(DAY, -30, CURRENT_DATE()), CURRENT_DATE(), COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND reading_date >= DATEADD(DAY, -30, CURRENT_DATE()) AND reading_date < CURRENT_DATE()

UNION ALL

SELECT '60d', DATEADD(DAY, -60, CURRENT_DATE()), CURRENT_DATE(), COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND reading_date >= DATEADD(DAY, -60, CURRENT_DATE()) AND reading_date < CURRENT_DATE()

UNION ALL

SELECT '92d', DATEADD(DAY, -92, CURRENT_DATE()), CURRENT_DATE(), COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND reading_date >= DATEADD(DAY, -92, CURRENT_DATE()) AND reading_date < CURRENT_DATE()

ORDER BY window;
-- EXPECTED: counts match TC-11 window results from the py script (within 1%)


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 10 ── Distinct Meter Title filter values (mirrors TC-10 filter check)
--               Returns all distinct METER_TITLE values per 92-day window.
--               Compare against Superset API "Meter Title" filter dropdown.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    METER_TITLE,
    COUNT(*)              AS reading_count,
    MIN(READING_DATE)     AS earliest_reading,
    MAX(READING_DATE)     AS latest_reading
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity
WHERE accountid    = 'LoudounCountyPublicSchools20240425'
  AND reading_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND reading_date <  CURRENT_DATE()
  AND METER_TITLE IS NOT NULL AND METER_TITLE != ''
GROUP BY METER_TITLE
ORDER BY METER_TITLE;
-- EXPECTED: list matches distinct METER_TITLE values visible in the Superset
--           "Meter Title" filter dropdown (TC-10 in py script)


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 11 ── Distinct Reading Type filter values
--               Returns all distinct READING_TYPE values per 92-day window.
--               Compare against the Superset "Reading Type" filter dropdown.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    READING_TYPE,
    COUNT(*)              AS reading_count,
    MIN(READING_DATE)     AS earliest_reading,
    MAX(READING_DATE)     AS latest_reading
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity
WHERE accountid    = 'LoudounCountyPublicSchools20240425'
  AND reading_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND reading_date <  CURRENT_DATE()
  AND READING_TYPE IS NOT NULL AND READING_TYPE != ''
GROUP BY READING_TYPE
ORDER BY READING_TYPE;
-- EXPECTED: list matches distinct READING_TYPE values in Superset filter dropdown
