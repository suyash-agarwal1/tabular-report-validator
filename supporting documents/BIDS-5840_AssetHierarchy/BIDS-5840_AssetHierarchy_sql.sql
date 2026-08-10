-- =============================================================================
-- BIDS-5840  |  Asset Hierarchy Report -- Dashboard View
-- SOURCE TABLE RECONSTRUCTION  vs  ae_insights_rpt_asset_hierarchy
-- =============================================================================
-- PURPOSE
--   Rebuild the Asset Hierarchy dataset from AE Silver / GOLD_INSIGHTS
--   intermediate models (as documented in Asset_Hierarchy_mapping_sheet.xlsx)
--   and compare it against AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy.
--
-- SCHEMAS
--   AE Silver source (raw)  -->  AE_STAGING.GOLD          (ae__* base views)
--   Insight dim models      -->  AE_STAGING.GOLD_INSIGHTS  (ae_insights_dim_*)
--   Cost aggregation model  -->  AE_STAGING.GOLD_INSIGHTS  (ae_insights_rpt_asset_cost)
--   Report model            -->  AE_STAGING.GOLD_INSIGHTS  (ae_insights_rpt_asset_hierarchy)
--
-- NOTE ON LAYER-2 APPROACH
--   Unlike tabular reports, the Asset Hierarchy model is built via a dbt chain:
--     ae_insights_dim_asset  (with vw_ae_asset__enriched for asset_path)
--     ae_insights_rpt_asset_cost  (cost aggregations per asset_key)
--     ae_insights_dim_site/location/category  (localized dimension lookups)
--     ae_insights_dim_user + ae_insights_bridge_wo_user  (assigned user)
--   Query A therefore uses these intermediate GOLD_INSIGHTS models as the
--   "source of truth", not the raw ae__ Silver tables, because the hierarchy
--   path construction is non-trivial (recursive self-join + localized lookups).
--
-- SOURCE COLUMN MAP  (from Asset_Hierarchy_mapping_sheet.xlsx)
-- ─────────────────────────────────────────────────────────────────────────────
--   Report Column                 Source / Logic
-- ─────────────────────────────────────────────────────────────────────────────
--   Site                          ae_insights_dim_site → localized site name
--   Root Asset #                  ae_insights_dim_asset → root asset assetno
--   Root Asset Name               ae_insights_dim_asset → root asset name
--   Parent Asset #                ae_insights_dim_asset → parent asset assetno
--   Parent Asset Name             ae_insights_dim_asset → parent asset name
--   Asset # (filter)              ae_insights_dim_asset → assetno
--   Asset Name                    ae_insights_dim_asset → name
--   Hierarchy Level 0-6           ae_insights_dim_asset → SPLIT(asset_path,' -> ')[n]
--   Location (filter)             ae_insights_dim_location → localized location name
--   Category (filter)             ae_insights_dim_category → localized category name
--   Downtime                      ae_insights_rpt_asset_cost → SUM(downtime)
--   Labor Hours                   ae_insights_rpt_asset_cost → SUM(labor_hours)
--   Labor Cost ($)                ae_insights_rpt_asset_cost → SUM(labor_cost)
--   Part Cost ($)                 ae_insights_rpt_asset_cost → SUM(part_cost)
--   Total Cost ($)                ae_insights_rpt_asset_cost → SUM(total_wo_cost)
--   Average Labor Hours           DIV0NULL(SUM(labor_hours), COUNT(work_order_id))
--   Average Cost ($)              DIV0NULL(SUM(labor_cost+part_cost), COUNT(work_order_id))
--   Avg Days Between Non-PM WOs   DIV0NULL(SUM(NonPM days), non_pm_wo_count)
--   Avg Non-PM WO Cost ($)        DIV0NULL(SUM(NonPM cost), non_pm_wo_count)
--   Projected Annual Non-PM WO Cost DIV0NULL(365*SUM(NonPM cost), SUM(NonPM days))
--   Forecasted Next Non-PM WO Date  DATEADD(day, avg_days, CONVERT_TIMEZONE('UTC',CURRENT_DATE))
--   Non-PM WO Trend Likelihood    Pearson r(WO_sequence, inter-event days) for NonPM WOs
--   Originated Date               ae_insights_rpt_asset_cost → originateddate
--   Days Between WOs by Origin Type  ae_insights_rpt_asset_cost → days_between_wo_by_origin_type
--   Assigned User                 ae_insights_dim_user → ARRAY_TO_STRING(first_name, last_name)
-- ─────────────────────────────────────────────────────────────────────────────
--
-- TENANT : LoudounCountyPublicSchools20240425
-- NOTE   : This report has NO date filter on the hierarchy itself.
--          Cost data aggregates up to 3 years of work order history.
-- =============================================================================


-- =============================================================================
-- QUERY A  --  Source reconstruction from AE_STAGING.GOLD raw ae__* Silver tables
--             (True Layer-2: raw source, NOT the intermediate GOLD_INSIGHTS models)
--
-- TABLE INVENTORY  (all from AE_STAGING.GOLD)
-- ─────────────────────────────────────────────────────────────────────────────
--   ae__asset          assetid, assetno, name, parentassetid, rootassetid,
--                      siteid, locationid, categoryid, accountid
--   ae__site           siteid, localizednameid, accountid
--   ae__location       locationid, localizednameid, accountid
--   ae__category       categoryid, localizednameid, accountid
--   ae__localizedfield localizedfieldid, value, accountid
--                        field_group 2 = site names
--                        field_group 6 = category names
--                        field_group 7 = location names
--   ae__workorder      workorderid, dateoriginated, downtime, origin, accountid
--                        origin: 1 = PM, 0/NULL = NonPM  (adjust if schema differs)
--   ae__wosource       workorderid, assetid, accountid   (WO → asset linkage)
--   ae__wolabor        workorderid, hours, costperhour, accountid
--   ae__wopart         workorderid, initialquantity, costperunit, accountid
--   ae__wotoolcrib     workorderid, quantity, costperunit, accountid
--   ae__wouser         workorderid, userid, userindex, accountid
--                        userindex = 1 → primary assigned user
--   ae__user           userid, firstname, lastname, accountid
--   ae__adminclient    accountid, isenabled  (tenant enabled check)
--
-- KEY DESIGN DECISIONS
-- ─────────────────────────────────────────────────────────────────────────────
-- 1. asset_path is NOT a column in ae__asset.  It is built recursively here
--    using a WITH RECURSIVE CTE that walks up parentassetid until the root,
--    concatenating asset names with ' -> ' as the separator.
--    This mirrors exactly what vw_ae_asset__enriched does in the dbt chain.
-- 2. Cost aggregations use 4 CTEs (wo_lines → wo_with_days → asset_costs)
--    to replicate the logic in ae_insights_rpt_asset_cost:
--      labor/parts/equipment rolled up from ae__wolabor, ae__wopart, ae__wotoolcrib
--      inter-WO days computed with LAG() per (asset, origin_type, originated_date)
--      Pearson r approximated with Snowflake CORR() on (wo_sequence, days)
-- 3. Assigned user = primary user (userindex=1) from the most recent WO per asset.
-- =============================================================================

WITH RECURSIVE

-- ── CTE 1: Recursive asset hierarchy path ────────────────────────────────────
-- Anchor  : root assets  (parentassetid IS NULL)
-- Recursive: each child appends its name to its parent's path with ' -> '
-- Result  : asset_path = 'Level0 -> Level1 -> Level2 -> ...'
-- ─────────────────────────────────────────────────────────────────────────────
asset_path_cte AS (

    -- Anchor member: root assets (no parent)
    SELECT
        assetid,
        accountid,
        assetno                    AS asset_number,
        name                       AS asset,
        parentassetid,
        rootassetid,
        siteid,
        locationid,
        categoryid,
        name::VARCHAR(4000)        AS asset_path,
        0                          AS depth
    FROM AE_STAGING.GOLD.ae__asset
    WHERE parentassetid IS NULL
      AND accountid = 'LoudounCountyPublicSchools20240425'
      AND EXISTS (
            SELECT 1 FROM AE_STAGING.GOLD.ae__adminclient admn
             WHERE admn.accountid = 'LoudounCountyPublicSchools20240425'
               AND admn.isenabled = TRUE
          )

    UNION ALL

    -- Recursive member: each child of any already-resolved ancestor
    SELECT
        a.assetid,
        a.accountid,
        a.assetno,
        a.name,
        a.parentassetid,
        a.rootassetid,
        a.siteid,
        a.locationid,
        a.categoryid,
        (apc.asset_path || ' -> ' || a.name)::VARCHAR(4000),
        apc.depth + 1
    FROM AE_STAGING.GOLD.ae__asset         a
    JOIN asset_path_cte                    apc
      ON apc.assetid   = a.parentassetid
     AND apc.accountid = a.accountid
    WHERE a.accountid = 'LoudounCountyPublicSchools20240425'
),

-- ── CTE 2: Work-order transaction lines per (asset, WO) ──────────────────────
-- Joins ae__workorder to ae__wosource to resolve which asset each WO touches,
-- then LEFT JOINs labor, parts, and equipment to aggregate cost per WO.
-- Note: ae__workorder.origin = 1 for PM-originated WOs, 0/NULL for corrective.
--       Adjust the CASE expression if your AE schema uses a different column.
-- ─────────────────────────────────────────────────────────────────────────────
wo_lines AS (
    SELECT
        ws.assetid,
        ws.accountid,
        wo.workorderid,
        CAST(wo.dateoriginated AS DATE)                         AS originated_date,
        COALESCE(wo.downtime, 0)                                AS downtime,
        -- origin_type from ae__workorder.origin (PM=1, NonPM=0/NULL)
        CASE WHEN wo.origin = 1 THEN 'PM' ELSE 'NonPM' END     AS origin_type,
        -- Labor: hours and cost from ae__wolabor
        COALESCE(SUM(wl.hours),                         0)      AS labor_hours,
        COALESCE(SUM(wl.hours      * wl.costperhour),   0)      AS labor_cost,
        -- Parts/materials: quantity and cost from ae__wopart
        COALESCE(SUM(wp.initialquantity * wp.costperunit), 0)   AS part_cost,
        -- Equipment usage: quantity and cost from ae__wotoolcrib
        COALESCE(SUM(wtc.quantity  * wtc.costperunit),  0)      AS equipment_cost

    FROM AE_STAGING.GOLD.ae__workorder       wo

    -- Asset linkage: ae__wosource maps workorderid to assetid
    JOIN  AE_STAGING.GOLD.ae__wosource       ws
       ON ws.workorderid = wo.workorderid
      AND ws.accountid   = wo.accountid

    -- Labor lines (ae__wolabor)
    LEFT JOIN AE_STAGING.GOLD.ae__wolabor    wl
           ON wl.workorderid = wo.workorderid
          AND wl.accountid   = wo.accountid

    -- Part/material lines (ae__wopart)
    LEFT JOIN AE_STAGING.GOLD.ae__wopart     wp
           ON wp.workorderid = wo.workorderid
          AND wp.accountid   = wo.accountid

    -- Equipment usage lines (ae__wotoolcrib)
    LEFT JOIN AE_STAGING.GOLD.ae__wotoolcrib wtc
           ON wtc.workorderid = wo.workorderid
          AND wtc.accountid   = wo.accountid

    WHERE wo.accountid = 'LoudounCountyPublicSchools20240425'

    GROUP BY
        ws.assetid, ws.accountid, wo.workorderid,
        CAST(wo.dateoriginated AS DATE), wo.downtime,
        CASE WHEN wo.origin = 1 THEN 'PM' ELSE 'NonPM' END
),

-- ── CTE 3: Inter-WO days using LAG window function ───────────────────────────
-- For each WO per asset per origin_type, calculate days since the previous WO
-- of the same origin_type (mirrors days_between_wo_by_origin_type in rpt_asset_cost).
-- Also assigns a sequence number used in the Pearson r calculation.
-- ─────────────────────────────────────────────────────────────────────────────
wo_with_days AS (
    SELECT
        *,
        DATEDIFF(
            'day',
            LAG(originated_date) OVER (
                PARTITION BY assetid, accountid, origin_type
                ORDER BY originated_date ASC
            ),
            originated_date
        )                       AS days_between_wo_by_origin_type,
        ROW_NUMBER() OVER (
            PARTITION BY assetid, accountid, origin_type
            ORDER BY originated_date ASC
        )                       AS wo_number_by_origin_type
    FROM wo_lines
),

-- ── CTE 4: Asset-level cost aggregations ─────────────────────────────────────
-- Rolls all per-WO metrics up to asset level.
-- Mirrors the aggregation logic in ae_insights_rpt_asset_cost.
-- ─────────────────────────────────────────────────────────────────────────────
asset_costs AS (
    SELECT
        assetid,
        accountid,

        -- ── Core cost totals ─────────────────────────────────────────────
        SUM(COALESCE(downtime,        0))::NUMBER(38,2)         AS downtime,
        SUM(COALESCE(labor_hours,     0))::NUMBER(38,2)         AS labor_hours,
        SUM(COALESCE(labor_cost,      0))::NUMBER(38,2)         AS labor_cost,
        SUM(COALESCE(part_cost,       0))::NUMBER(38,2)         AS part_cost,
        -- total_cost = labor + parts + equipment
        (  SUM(COALESCE(labor_cost,     0))
         + SUM(COALESCE(part_cost,      0))
         + SUM(COALESCE(equipment_cost, 0))
        )::NUMBER(38,2)                                         AS total_cost,

        -- ── Per-WO averages ───────────────────────────────────────────────
        DIV0NULL(
            SUM(COALESCE(labor_hours, 0)),
            COUNT(DISTINCT workorderid)
        )                                                       AS average_labor_hours,

        DIV0NULL(
            SUM(COALESCE(labor_cost, 0)) + SUM(COALESCE(part_cost, 0)),
            COUNT(DISTINCT workorderid)
        )                                                       AS average_cost,

        -- ── Non-PM averages ───────────────────────────────────────────────
        -- average_days_between_non_pm_wo:
        --   total NonPM inter-event days ÷ number of NonPM work orders
        DIV0NULL(
            SUM(IFF(origin_type = 'NonPM',
                    COALESCE(days_between_wo_by_origin_type, 0), 0)),
            SUM(IFF(origin_type = 'NonPM', 1, 0))
        )                                                       AS average_days_between_non_pm_wo,

        -- average_non_pm_wo_cost:
        --   total NonPM (labor + part) cost ÷ number of NonPM work orders
        DIV0NULL(
            SUM(IFF(origin_type = 'NonPM',
                    COALESCE(labor_cost, 0) + COALESCE(part_cost, 0), 0)),
            SUM(IFF(origin_type = 'NonPM', 1, 0))
        )                                                       AS average_non_pm_wo_cost,

        -- ── Projected annual NonPM cost ───────────────────────────────────
        -- Formula: 365 × total_NonPM_cost ÷ total_NonPM_elapsed_days
        DIV0NULL(
            365 * SUM(IFF(origin_type = 'NonPM',
                          COALESCE(labor_cost, 0) + COALESCE(part_cost, 0), 0)),
            SUM(IFF(origin_type = 'NonPM',
                    COALESCE(days_between_wo_by_origin_type, 0), 0))
        )                                                       AS projected_annual_non_pm_wo_cost,

        -- ── Forecasted next NonPM WO date ─────────────────────────────────
        -- = today (UTC) + average_days_between_non_pm_wo
        -- NULL when no NonPM history or avg = 0
        DATEADD(
            day,
            IFF(
                DIV0NULL(
                    SUM(IFF(origin_type = 'NonPM',
                            COALESCE(days_between_wo_by_origin_type, 0), 0)),
                    SUM(IFF(origin_type = 'NonPM', 1, 0))
                ) = 0,
                NULL,
                DIV0NULL(
                    SUM(IFF(origin_type = 'NonPM',
                            COALESCE(days_between_wo_by_origin_type, 0), 0)),
                    SUM(IFF(origin_type = 'NonPM', 1, 0))
                )
            ),
            CONVERT_TIMEZONE('UTC', CURRENT_DATE)
        )                                                       AS forecasted_next_non_pm_wo_date,

        -- ── Non-PM WO Trend Likelihood (Pearson r) ────────────────────────
        -- Pearson correlation between WO sequence number and inter-event days
        -- for NonPM WOs only.  +1 = intervals growing (reliability improving),
        -- -1 = intervals shrinking (accelerating failures), ~0 = no trend.
        -- Snowflake CORR() is mathematically equivalent to the inline formula
        -- in the mapping doc:
        --   (N×Σ(i×d) − Σi×Σd) / sqrt(abs((N×Σi²−(Σi)²) × (N×Σd²−(Σd)²)))
        CORR(
            IFF(origin_type = 'NonPM', wo_number_by_origin_type::FLOAT, NULL),
            IFF(origin_type = 'NonPM', days_between_wo_by_origin_type::FLOAT, NULL)
        )                                                       AS non_pm_wo_trend_likelihood,

        -- ── Pass-through WO detail fields ────────────────────────────────
        MAX(originated_date)                                    AS originated_date,
        MAX(days_between_wo_by_origin_type)                     AS days_between_wo_by_origin_type

    FROM wo_with_days
    GROUP BY assetid, accountid
),

-- ── CTE 5: Last assigned user per asset ──────────────────────────────────────
-- ae__wouser (userindex=1) → ae__user → firstname + lastname
-- FIRST_VALUE ordered by originated_date DESC picks the most-recent WO's user.
-- ─────────────────────────────────────────────────────────────────────────────
asset_last_user AS (
    SELECT DISTINCT
        ws.assetid,
        ws.accountid,
        FIRST_VALUE(
            COALESCE(
                ARRAY_TO_STRING(
                    ARRAY_COMPACT(ARRAY_CONSTRUCT(u.firstname, u.lastname)),
                    ' '
                ), ''
            )
        ) OVER (
            PARTITION BY ws.assetid, ws.accountid
            ORDER BY wo.dateoriginated DESC
            ROWS BETWEEN UNBOUNDED PRECEDING AND UNBOUNDED FOLLOWING
        )                                                       AS full_name
    FROM AE_STAGING.GOLD.ae__workorder       wo
    JOIN  AE_STAGING.GOLD.ae__wosource       ws
       ON ws.workorderid = wo.workorderid
      AND ws.accountid   = wo.accountid
    LEFT JOIN AE_STAGING.GOLD.ae__wouser     wu
           ON wu.workorderid = wo.workorderid
          AND wu.accountid   = wo.accountid
          AND wu.userindex   = 1          -- primary assigned user only
    LEFT JOIN AE_STAGING.GOLD.ae__user       u
           ON u.userid    = wu.userid
          AND u.accountid = wu.accountid
    WHERE wo.accountid = 'LoudounCountyPublicSchools20240425'
)

-- ── Main SELECT ───────────────────────────────────────────────────────────────
SELECT

    -- ── Internal / RLS ────────────────────────────────────────────────────
    apt.accountid,
    apt.assetid                                                 AS asset_id,
    COALESCE(apt.siteid, 0)                                     AS site_id,

    -- ── Site (localized name) ─────────────────────────────────────────────
    -- ae__asset.siteid
    --   → ae__site.siteid  (field_group 2 in dbt)
    --     → ae__site.localizednameid
    --       → ae__localizedfield.value
    COALESCE(lf_site.value, '')                                 AS site,

    -- ── Root Asset ────────────────────────────────────────────────────────
    -- ae__asset self-joined on rootassetid
    COALESCE(rast.assetno, '')                                  AS root_asset_number,
    COALESCE(rast.name,    '')                                  AS root_asset,

    -- ── Parent Asset ──────────────────────────────────────────────────────
    -- ae__asset self-joined on parentassetid
    COALESCE(past.assetno, '')                                  AS parent_asset_number,
    COALESCE(past.name,    '')                                  AS parent_asset,

    -- ── Asset ─────────────────────────────────────────────────────────────
    COALESCE(apt.asset_number, '')                              AS asset_number,
    COALESCE(apt.asset,        '')                              AS asset,

    -- ── Hierarchy levels ──────────────────────────────────────────────────
    -- Derived from the recursive CTE asset_path, split on ' -> '.
    -- Level 0 is always the root asset name; empty string when path is
    -- shallower than that level (mirrors dbt COALESCE logic).
    COALESCE(SPLIT(apt.asset_path, ' -> ')[0]::VARCHAR, '')     AS asset_hierarchy_level_0,
    COALESCE(SPLIT(apt.asset_path, ' -> ')[1]::VARCHAR, '')     AS asset_hierarchy_level_1,
    COALESCE(SPLIT(apt.asset_path, ' -> ')[2]::VARCHAR, '')     AS asset_hierarchy_level_2,
    COALESCE(SPLIT(apt.asset_path, ' -> ')[3]::VARCHAR, '')     AS asset_hierarchy_level_3,
    COALESCE(SPLIT(apt.asset_path, ' -> ')[4]::VARCHAR, '')     AS asset_hierarchy_level_4,
    COALESCE(SPLIT(apt.asset_path, ' -> ')[5]::VARCHAR, '')     AS asset_hierarchy_level_5,
    COALESCE(SPLIT(apt.asset_path, ' -> ')[6]::VARCHAR, '')     AS asset_hierarchy_level_6,

    -- ── Location (localized name) ─────────────────────────────────────────
    -- ae__asset.locationid
    --   → ae__location.locationid  (field_group 7 in dbt)
    --     → ae__location.localizednameid
    --       → ae__localizedfield.value
    COALESCE(lf_loc.value, '')                                  AS location,

    -- ── Category (localized name) ─────────────────────────────────────────
    -- ae__asset.categoryid
    --   → ae__category.categoryid  (field_group 6 in dbt)
    --     → ae__category.localizednameid
    --       → ae__localizedfield.value
    COALESCE(lf_cat.value, '')                                  AS category,

    -- ── Cost aggregations (from asset_costs CTE) ──────────────────────────
    COALESCE(ac.downtime,     0)                                AS downtime,
    COALESCE(ac.labor_hours,  0)                                AS labor_hours,
    COALESCE(ac.labor_cost,   0)                                AS labor_cost,
    COALESCE(ac.part_cost,    0)                                AS part_cost,
    COALESCE(ac.total_cost,   0)                                AS total_cost,
    ac.average_labor_hours                                      AS average_labor_hours,
    ac.average_cost                                             AS average_cost,
    ac.average_days_between_non_pm_wo                           AS average_days_between_non_pm_wo,
    ac.average_non_pm_wo_cost                                   AS average_non_pm_wo_cost,
    ac.projected_annual_non_pm_wo_cost                          AS projected_annual_non_pm_wo_cost,
    ac.forecasted_next_non_pm_wo_date                           AS forecasted_next_non_pm_wo_date,
    ac.non_pm_wo_trend_likelihood                               AS non_pm_wo_trend_likelihood,
    ac.originated_date                                          AS originated_date,
    ac.days_between_wo_by_origin_type                           AS days_between_wo_by_origin_type,

    -- ── Assigned user (from asset_last_user CTE) ──────────────────────────
    -- ae__wouser (userindex=1) → ae__user → firstname + lastname
    COALESCE(alu.full_name, '')                                 AS full_name

FROM asset_path_cte                                              apt

-- ── Site: ae__asset.siteid → ae__site → ae__localizedfield ────────────────────
LEFT JOIN AE_STAGING.GOLD.ae__site                               st
       ON st.siteid    = apt.siteid
      AND st.accountid = apt.accountid
LEFT JOIN AE_STAGING.GOLD.ae__localizedfield                     lf_site
       ON lf_site.localizedfieldid = st.localizednameid
      AND lf_site.accountid        = st.accountid

-- ── Root asset: self-join on ae__asset.rootassetid ────────────────────────────
LEFT JOIN AE_STAGING.GOLD.ae__asset                              rast
       ON rast.assetid   = apt.rootassetid
      AND rast.accountid = apt.accountid

-- ── Parent asset: self-join on ae__asset.parentassetid ───────────────────────
LEFT JOIN AE_STAGING.GOLD.ae__asset                              past
       ON past.assetid   = apt.parentassetid
      AND past.accountid = apt.accountid

-- ── Location: ae__asset.locationid → ae__location → ae__localizedfield ────────
LEFT JOIN AE_STAGING.GOLD.ae__location                           loc
       ON loc.locationid = apt.locationid
      AND loc.accountid  = apt.accountid
LEFT JOIN AE_STAGING.GOLD.ae__localizedfield                     lf_loc
       ON lf_loc.localizedfieldid = loc.localizednameid
      AND lf_loc.accountid        = loc.accountid

-- ── Category: ae__asset.categoryid → ae__category → ae__localizedfield ────────
LEFT JOIN AE_STAGING.GOLD.ae__category                           cat
       ON cat.categoryid = apt.categoryid
      AND cat.accountid  = apt.accountid
LEFT JOIN AE_STAGING.GOLD.ae__localizedfield                     lf_cat
       ON lf_cat.localizedfieldid = cat.localizednameid
      AND lf_cat.accountid        = cat.accountid

-- ── Cost aggregations (asset_costs CTE) ──────────────────────────────────────
LEFT JOIN asset_costs                                             ac
       ON ac.assetid   = apt.assetid
      AND ac.accountid = apt.accountid

-- ── Last assigned user (asset_last_user CTE) ─────────────────────────────────
LEFT JOIN asset_last_user                                         alu
       ON alu.assetid   = apt.assetid
      AND alu.accountid = apt.accountid

WHERE apt.accountid = 'LoudounCountyPublicSchools20240425'

ORDER BY apt.asset ASC
;


-- =============================================================================
-- QUERY B  --  Report model output  (same tenant)
--             Run alongside QUERY A to compare results side-by-side.
--             Columns match the 31 display columns + internal fields for joining.
-- =============================================================================
SELECT
    accountid,
    asset_key,
    site_id,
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
    asset_hierarchy_level_3,
    asset_hierarchy_level_4,
    asset_hierarchy_level_5,
    asset_hierarchy_level_6,
    location,
    category,
    downtime,
    labor_hours,
    labor_cost,
    part_cost,
    total_cost,
    average_labor_hours,
    average_cost,
    average_days_between_non_pm_wo,
    average_non_pm_wo_cost,
    projected_annual_non_pm_wo_cost,
    forecasted_next_non_pm_wo_date,
    non_pm_wo_trend_likelihood,
    originated_date,
    days_between_wo_by_origin_type,
    full_name
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425'
ORDER BY asset ASC
;


-- =============================================================================
-- QUERY C  --  Row count comparison
-- =============================================================================
SELECT
    'ae_insights_dim_asset (source)'              AS source,
    COUNT(*)                                       AS row_count
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_dim_asset
WHERE accountid = 'LoudounCountyPublicSchools20240425'

UNION ALL

SELECT
    'ae_insights_rpt_asset_hierarchy (report)',
    COUNT(DISTINCT asset_key)
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425'
;
-- EXPECTED: counts match or are within 1% (some assets may lack cost rows)


-- =============================================================================
-- QUERY D  --  Missing assets check  (in dim but NOT in report model)
-- =============================================================================
SELECT
    dim.asset_key,
    dim.accountid,
    dim.asset_number,
    dim.asset,
    'IN dim_asset -- MISSING FROM REPORT MODEL' AS status
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_dim_asset   dim
LEFT JOIN AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy rpt
       ON rpt.asset_key  = dim.asset_key
      AND rpt.accountid  = dim.accountid
WHERE dim.accountid   = 'LoudounCountyPublicSchools20240425'
  AND rpt.asset_key IS NULL
ORDER BY dim.asset ASC
;
-- EXPECTED: 0 rows  (every asset in dim_asset appears in the report)


-- =============================================================================
-- QUERY E  --  Total Cost accuracy check
--             Validates:  total_cost = labor_cost + part_cost + non_inventory_cost + other_cost
--             Any rows returned = cost calculation discrepancy.
-- =============================================================================
SELECT
    rpt.asset_key,
    rpt.asset_number,
    rpt.asset,
    rpt.total_cost                                 AS rpt_total_cost,
    rpt.labor_cost + rpt.part_cost                 AS sum_labor_part,
    rpt.total_cost - (rpt.labor_cost + rpt.part_cost) AS remainder_non_inv_other,
    ROUND(ABS(rpt.total_cost
              - (rpt.labor_cost + rpt.part_cost)), 2) AS abs_diff
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy rpt
WHERE rpt.accountid   = 'LoudounCountyPublicSchools20240425'
  AND rpt.total_cost  > 0
  AND ROUND(rpt.total_cost, 2) < ROUND(rpt.labor_cost + rpt.part_cost, 2)
  -- total_cost < labor+part = data issue (total should be >= sum of components)
ORDER BY abs_diff DESC
;
-- EXPECTED: 0 rows  (total_cost should always be >= labor_cost + part_cost)


-- =============================================================================
-- QUERY F  --  Hierarchy integrity check
--             Every PARENT_ASSET_NUMBER should exist as an ASSET_NUMBER in the
--             same tenant's dataset (except roots where parent = '').
-- =============================================================================
SELECT
    child.asset_key,
    child.asset_number,
    child.asset,
    child.parent_asset_number,
    'PARENT NOT FOUND IN DATASET' AS issue
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy child
WHERE child.accountid            = 'LoudounCountyPublicSchools20240425'
  AND child.parent_asset_number  <> ''
  AND NOT EXISTS (
      SELECT 1
      FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy parent_row
      WHERE parent_row.accountid   = child.accountid
        AND parent_row.asset_number = child.parent_asset_number
  )
ORDER BY child.asset ASC
;
-- EXPECTED: 0 rows  (all parent references resolve)


-- =============================================================================
-- QUERY G  --  Filter distinct values (for TC-10 / TC-15 filter presence check)
-- =============================================================================
SELECT 'ASSET_NUMBER' AS filter_col, COUNT(DISTINCT asset_number) AS distinct_count,
       MIN(asset_number) AS sample_min, MAX(asset_number) AS sample_max
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425'

UNION ALL

SELECT 'LOCATION', COUNT(DISTINCT location), MIN(location), MAX(location)
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425'

UNION ALL

SELECT 'CATEGORY', COUNT(DISTINCT category), MIN(category), MAX(category)
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425'
;


-- =============================================================================
-- QUERY H  --  Assets by Category (for TC-11 aggregate breakdown)
-- =============================================================================
SELECT
    category,
    COUNT(DISTINCT asset_key) AS asset_count
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND category  <> ''
GROUP BY category
ORDER BY asset_count DESC, category ASC
;


-- =============================================================================
-- QUERY I  --  Assets by Location (for TC-11 aggregate breakdown)
-- =============================================================================
SELECT
    location,
    COUNT(DISTINCT asset_key) AS asset_count
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND location  <> ''
GROUP BY location
ORDER BY asset_count DESC, location ASC
;


-- =============================================================================
-- QUERY J  --  RLS site distribution (for TC-13)
-- =============================================================================
SELECT
    site_id,
    COUNT(*) AS row_count,
    CASE WHEN site_id IN (/* paste allowed SITE_IDs from JWT here */)
         THEN 'IN RLS' ELSE 'OUT OF RLS' END AS rls_status
FROM AE_STAGING.GOLD_INSIGHTS.ae_insights_rpt_asset_hierarchy
WHERE accountid = 'LoudounCountyPublicSchools20240425'
GROUP BY site_id
ORDER BY site_id
;
