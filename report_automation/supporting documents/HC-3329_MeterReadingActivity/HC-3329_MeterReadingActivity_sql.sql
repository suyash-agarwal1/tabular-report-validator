-- =============================================================================
-- HC-3329  |  Meter Reading Activity Report
-- SOURCE TABLE QUERY  vs  ae_insights_rpt_meter_reading_activity
-- =============================================================================
-- PURPOSE
--   Rebuild the Meter Reading Activity dataset from raw AE Silver source tables
--   (as documented in Meter_reading_activity_mapping.xlsx) and compare it against
--   AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity.
--
-- SCHEMAS
--   AE Silver source  -->  AE_STAGING.GOLD  (ae_silver.* / ae__* base views)
--   Report model      -->  AE_STAGING.GOLD_INSIGHTS  (ae_insights_rpt_*)
--
-- SOURCE TABLE COLUMN MAP  (confirmed from Meter_reading_activity_mapping.xlsx)
-- ─────────────────────────────────────────────────────────────────────────────
--   Report Column         Source Table                   Source Column(s)
-- ─────────────────────────────────────────────────────────────────────────────
--   Asset Number          ae_silver.asset                assetno
--   Asset Name            ae_silver.asset                name  (→ asset)
--   Make                  ae_silver.asset                make
--   Model                 ae_silver.asset                model
--   User                  ae_silver.user                 firstname + lastname
--                         (via ae_silver.assetuser, userindex not restricted)
--   Meter Title           ae_silver.metertitle           name  (→ meter_title)
--   Reading Type          ae_silver.metertype            localizednameid
--                         → ae_silver.localizedfield     localized_field (field_group=12)
--   Reading Date/Time     ae_silver.meterreading         dateread
--   Meter Reading Value   ae_silver.meterreading         ROUND(valueread, 2)
-- ─────────────────────────────────────────────────────────────────────────────
--
-- KEY INTERNAL FIELDS (not in Superset report, used for joins / RLS):
--   accountid             ae_silver.meterreading.accountid   (tenant filter)
--   site_id               ae_silver.site.siteid              (RLS SITE_ID)
--   asset_id              ae_silver.asset.assetid
--   meter_reading_key     surrogate key  (accountid + meterreadingid)
--   meter_reading_id      ae_silver.meterreading.meterreadingid
--
-- COMPOSITE KEY for row-matching between QUERY A and QUERY B:
--   meter_reading_id (meterreadingid from ae_silver.meterreading)
--   — unique per reading row; used for TC-12 joins.
--
-- TENANT : LoudounCountyPublicSchools20240425
-- PERIOD : Last 92 days  (DATEADD(DAY,-92,CURRENT_DATE()) <= dateread < CURRENT_DATE())
-- =============================================================================


-- =============================================================================
-- QUERY A  ──  Source table reconstruction  (AE_STAGING.GOLD / ae_silver.*)
--             Rebuilds exactly what the report model should return,
--             directly from the raw AE Silver source tables.
--             Run alongside QUERY B for row-by-row comparison.
-- =============================================================================
SELECT
    -- ── Internal / not in report ──────────────────────────────────────────────
    mr.accountid,
    mr.meterreadingid                                              AS meter_reading_id,
    COALESCE(ast.siteid, 0)                                        AS site_id,       -- RLS column

    -- ── Asset Number ──────────────────────────────────────────────────────────
    -- Mapping: ae_silver.asset.assetno → asset_number
    COALESCE(ast.assetno, '')                                       AS asset_number,

    -- ── Asset Name ────────────────────────────────────────────────────────────
    -- Mapping: ae_silver.asset.name → asset
    COALESCE(ast.name, '')                                          AS asset,

    -- ── Make ──────────────────────────────────────────────────────────────────
    -- Mapping: ae_silver.asset.make → make (direct pass-through)
    COALESCE(ast.make, '')                                          AS make,

    -- ── Model ─────────────────────────────────────────────────────────────────
    -- Mapping: ae_silver.asset.model → model (direct pass-through)
    COALESCE(ast.model, '')                                         AS model,

    -- ── User (asset_user_full_name) ───────────────────────────────────────────
    -- Mapping: ae_silver.assetuser → ae_silver.user → firstname + lastname
    -- Logic: ARRAY_COMPACT removes NULLs, ARRAY_TO_STRING joins with space
    COALESCE(
        ARRAY_TO_STRING(
            ARRAY_COMPACT(ARRAY_CONSTRUCT(usr.firstname, usr.lastname)),
            ' '
        ),
        ''
    )                                                               AS asset_user_full_name,

    -- ── Meter Title ───────────────────────────────────────────────────────────
    -- Mapping: ae_silver.metertitle.name → meter_title
    COALESCE(mt.name, '')                                           AS meter_title,

    -- ── Reading Type ──────────────────────────────────────────────────────────
    -- Mapping: ae_silver.metertype.localizednameid
    --          → ae_silver.localizedfield.value  (field_group = 12)
    COALESCE(lf_mty.value, '')                                      AS reading_type,

    -- ── Reading Date/Time ─────────────────────────────────────────────────────
    -- Mapping: ae_silver.meterreading.dateread (raw timestamp, no transformation)
    mr.dateread                                                     AS reading_date,

    -- ── Meter Reading Value ───────────────────────────────────────────────────
    -- Mapping: ROUND(ae_silver.meterreading.valueread, 2)
    ROUND(mr.valueread, 2)                                          AS meter_reading_value

FROM AE_STAGING.GOLD.ae__meterreading              mr

-- ── Asset (asset_number, asset_name, make, model, site) ───────────────────────
LEFT JOIN  AE_STAGING.GOLD.ae__asset               ast
        ON ast.assetid   = mr.assetid
       AND ast.accountid = mr.accountid

-- ── AssetUser → User (asset_user_full_name) ───────────────────────────────────
-- Mapping: ae_silver.assetuser joined to ae_silver.user via userid
-- Note: no userindex filter applied at source level (rpt joins bridge_asset_user)
LEFT JOIN  AE_STAGING.GOLD.ae__assetuser           au
        ON au.assetid   = ast.assetid
       AND au.accountid = ast.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__user                usr
        ON usr.userid   = au.userid
       AND usr.accountid = au.accountid

-- ── MeterTitle → name (meter_title) ──────────────────────────────────────────
LEFT JOIN  AE_STAGING.GOLD.ae__metertitle          mt
        ON mt.metertitleid = mr.metertitleid
       AND mt.accountid    = mr.accountid

-- ── MeterType → MeterTitle → LocalizedField (reading_type, field_group=12) ───
LEFT JOIN  AE_STAGING.GOLD.ae__metertype           mty
        ON mty.metertypeid = mt.metertypeid
       AND mty.accountid   = mt.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield      lf_mty
        ON lf_mty.localizedfieldid = mty.localizednameid
       AND lf_mty.accountid        = mty.accountid

WHERE
    mr.accountid = 'LoudounCountyPublicSchools20240425'
    -- Tenant-enabled check (mirrors rpt EXISTS subquery)
    AND EXISTS (
        SELECT 1
        FROM AE_STAGING.GOLD.ae__adminclient admn
        WHERE admn.accountid  = mr.accountid
          AND admn.isenabled  = TRUE
    )
    -- Date window: last 92 days
    AND mr.dateread >= DATEADD(DAY, -92, CURRENT_DATE())
    AND mr.dateread <  CURRENT_DATE()

ORDER BY
    mr.dateread DESC               -- default sort: newest first
;


-- =============================================================================
-- QUERY B  ──  Report model output  (same tenant + date window)
--             Run alongside QUERY A to compare results side-by-side.
--             Columns match the 9 display columns + internal fields for joining.
-- =============================================================================
SELECT
    accountid,
    meter_reading_id,
    site_id,
    asset_number,
    asset             AS asset,
    make,
    model,
    asset_user_full_name,
    meter_title,
    reading_type,
    reading_date,
    meter_reading_value
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity
WHERE accountid    = 'LoudounCountyPublicSchools20240425'
  AND reading_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND reading_date <  CURRENT_DATE()
ORDER BY reading_date DESC
;


-- =============================================================================
-- QUERY C  ──  Row count comparison
--             Both counts should match (or be within 1% tolerance).
-- =============================================================================
SELECT 'SOURCE_TABLES (AE_STAGING.GOLD ae__meterreading)' AS source, COUNT(*) AS row_count
FROM AE_STAGING.GOLD.ae__meterreading mr
WHERE mr.accountid = 'LoudounCountyPublicSchools20240425'
  AND mr.dateread >= DATEADD(DAY, -92, CURRENT_DATE())
  AND mr.dateread <  CURRENT_DATE()

UNION ALL

SELECT 'ae_insights_rpt_meter_reading_activity (AE_STAGING.GOLD_INSIGHTS)', COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity
WHERE accountid    = 'LoudounCountyPublicSchools20240425'
  AND reading_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND reading_date <  CURRENT_DATE()
;
-- EXPECTED: both counts equal (or within 1%)


-- =============================================================================
-- QUERY D  ──  Missing rows check  (in source but NOT in report model)
--             Returns readings that exist in ae__meterreading but are absent
--             from ae_insights_rpt_meter_reading_activity.
--             Uses meter_reading_id (meterreadingid) as the composite key.
-- =============================================================================
SELECT
    src.meter_reading_id,
    src.accountid,
    src.reading_date,
    src.asset_number,
    src.meter_title,
    src.reading_type,
    src.meter_reading_value,
    'IN SOURCE -- MISSING FROM RPT MODEL' AS status
FROM (
    SELECT
        mr.meterreadingid                AS meter_reading_id,
        mr.accountid,
        mr.dateread                      AS reading_date,
        COALESCE(ast.assetno, '')        AS asset_number,
        COALESCE(mt.name, '')            AS meter_title,
        ROUND(mr.valueread, 2)           AS meter_reading_value
    FROM AE_STAGING.GOLD.ae__meterreading  mr
    LEFT JOIN AE_STAGING.GOLD.ae__asset    ast
           ON ast.assetid   = mr.assetid AND ast.accountid = mr.accountid
    LEFT JOIN AE_STAGING.GOLD.ae__metertitle mt
           ON mt.metertitleid = mr.metertitleid AND mt.accountid = mr.accountid
    WHERE mr.accountid = 'LoudounCountyPublicSchools20240425'
      AND mr.dateread >= DATEADD(DAY, -92, CURRENT_DATE())
      AND mr.dateread <  CURRENT_DATE()
) src
LEFT JOIN (
    SELECT meter_reading_id, reading_date
    FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity
    WHERE accountid    = 'LoudounCountyPublicSchools20240425'
      AND reading_date >= DATEADD(DAY, -92, CURRENT_DATE())
      AND reading_date <  CURRENT_DATE()
) rpt
  ON rpt.meter_reading_id = src.meter_reading_id
WHERE rpt.meter_reading_id IS NULL
ORDER BY src.reading_date DESC
;
-- EXPECTED: 0 rows  (no missing rows)


-- =============================================================================
-- QUERY E  ──  Calculated field accuracy check  (Meter Reading Value rounding)
--             Validates ROUND(valueread, 2) in the report model against the
--             raw valueread from ae__meterreading.
--             Any rows returned = rounding discrepancy in the model.
-- =============================================================================
SELECT
    rpt.reading_date,
    rpt.asset_number,
    rpt.meter_title,
    rpt.meter_reading_value                             AS rpt_value,
    ROUND(mr.valueread, 2)                             AS expected_value,
    ROUND(rpt.meter_reading_value
          - ROUND(mr.valueread, 2), 6)                 AS discrepancy
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_meter_reading_activity  rpt
JOIN AE_STAGING.GOLD.ae__meterreading  mr
  ON mr.meterreadingid = rpt.meter_reading_id
 AND mr.accountid      = rpt.accountid
WHERE rpt.accountid    = 'LoudounCountyPublicSchools20240425'
  AND rpt.reading_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND rpt.reading_date <  CURRENT_DATE()
  AND ABS(rpt.meter_reading_value - ROUND(mr.valueread, 2)) > 0.001
ORDER BY ABS(rpt.meter_reading_value - ROUND(mr.valueread, 2)) DESC
;
-- EXPECTED: 0 rows  (no rounding discrepancies)
