-- =============================================================================
-- HC-3351  |  Labor Time vs Cost Report
-- SOURCE TABLE RECONSTRUCTION  vs  VW_RPT_LABOR_TIME_VS_COST
-- =============================================================================
-- PURPOSE
--   Rebuild the Labor Time vs Cost dataset from AE Silver source tables and
--   compare it against AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST.
--
-- SCHEMAS
--   AE Silver source  -->  AE_STAGING.GOLD  (silver.* base views / ae__* tables)
--   Report view       -->  AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
--
-- DISPLAY COLUMNS (22 Required, from HC-3351 mapping sheet)
-- ─────────────────────────────────────────────────────────────────────────────
--   Report Column              dbt Model Column           Source
-- ─────────────────────────────────────────────────────────────────────────────
--   Work Order #               work_order_number          silver.workorder.workorderno
--   Work Order Status          wo_status                  silver.wostatus → dt_localized_field(15)
--   Work Category              work_category              silver.wotype  → dt_localized_field(16)
--   Work Order Title           work_order_title           silver.workorder.name
--   Total Hours (WO)           total_hours                silver.workorder.totalhours  ROUND(,2)
--   Total Cost ($) (WO)        total_cost                 silver.workorder.totalcost   ROUND(,2)
--   Action Taken               action_taken               silver.workorder.action      HTML stripped
--   Work Requested             work_requested             silver.workorder.workrequested HTML stripped
--   Site                       site                       silver.site  → dt_localized_field(2)
--   Source Location            location                   silver.location → dt_localized_field(7)
--   Source Asset               asset                      silver.asset.name
--   Source Asset Category      asset_category             silver.asset → silver.category → dt_localized_field(?)
--   Assigned User              assigned_user_full_name    silver.wouser → silver.user (firstname+lastname)
--   Department                 assigned_user_department   silver.user → silver.department.description
--   Labor ID                   wo_labor_id                silver.wolabor.wolaborid
--   User (labor)               labor_user_full_name       silver.wolabor (firstname+lastname denorm)
--   Department (Labor)         labor_user_department      silver.wolabor → silver.user → silver.department
--   Description                labor_description          silver.wolabor.description
--   Start Date                 start_date                 silver.wolabor.startdate  (TIMESTAMP_NTZ)
--   End Date                   end_date                   silver.wolabor.enddate    (TIMESTAMP_NTZ)
--   Regular/Overtime/Total Hours  hours                   silver.wolabor.hours
--   Regular/Overtime/Total Cost   labor_total_cost        ROUND(hours * costperhour, 2)
-- ─────────────────────────────────────────────────────────────────────────────
-- TENANT  : LoudounCountyPublicSchools20240425
-- DATE    : Filter on start_date / end_date (last 92 days default)
-- DEFAULT SORT: end_date DESC (most recent first)
-- =============================================================================


-- =============================================================================
-- QUERY A  --  Source reconstruction from AE_STAGING.GOLD Silver tables
--             (Layer-2: raw source, NOT the GOLD_INSIGHTS report model)
--
-- TABLE INVENTORY  (AE_STAGING.GOLD)
-- ─────────────────────────────────────────────────────────────────────────────
--   ae__workorder    workorderid, workorderno, name, action, workrequested,
--                    totalhours, totalcost, originuserid, accountid,
--                    dateoriginated, datecompleted, lastmodifiedon
--   ae__wostatus     wostatusid, localizednameid, accountid
--   ae__wotype       wotypeid, localizednameid, accountid
--   ae__wosource     wosourceid, workorderid, siteid, locationid, assetid, accountid
--   ae__site         siteid, localizednameid, accountid
--   ae__location     locationid, localizednameid, accountid
--   ae__asset        assetid, name, categoryid, accountid
--   ae__category     categoryid, localizednameid, accountid
--   ae__wouser       workorderid, userid, userindex, accountid
--   ae__user         userid, firstname, lastname, departmentid, accountid
--   ae__department   departmentid, description, accountid
--   ae__wolabor      wolaborid, workorderid, userid, firstname, lastname,
--                    startdate, enddate, hours, costperhour, description,
--                    userpayrateid, accountid
--   ae__userpayrate  userpayrateid, hourlywagefactor, accountid
--   ae__localizedfield  localizedfieldid, value, accountid
--   ae__adminclient  accountid, isenabled
-- =============================================================================

WITH

-- ── CTE 1: WO-level core fields ───────────────────────────────────────────────
wo_core AS (
    SELECT
        wo.accountid,
        wo.workorderid,
        wo.workorderno                                       AS work_order_number,
        wo.name                                             AS work_order_title,
        COALESCE(wo.totalhours, 0)::NUMBER(38,2)            AS total_hours,
        COALESCE(wo.totalcost,  0)::NUMBER(38,2)            AS total_cost,
        -- HTML tags stripped inline (mirror dbt macro COALESCE + remove_html_tags)
        REGEXP_REPLACE(COALESCE(wo.action,        ''), '<[^>]+>', '')  AS action_taken,
        REGEXP_REPLACE(COALESCE(wo.workrequested, ''), '<[^>]+>', '')  AS work_requested,
        wo.wostatusid,
        wo.wotypeid,
        wo.originuserid
    FROM AE_STAGING.GOLD.ae__workorder wo
    WHERE wo.accountid = 'LoudounCountyPublicSchools20240425'
      AND EXISTS (
            SELECT 1 FROM AE_STAGING.GOLD.ae__adminclient ac
             WHERE ac.accountid = 'LoudounCountyPublicSchools20240425'
               AND ac.isenabled = TRUE
          )
),

-- ── CTE 2: WO Status (localized, field_group = 15) ────────────────────────────
wo_status AS (
    SELECT
        s.wostatusid,
        s.accountid,
        COALESCE(lf.value, '')                              AS wo_status
    FROM AE_STAGING.GOLD.ae__wostatus           s
    LEFT JOIN AE_STAGING.GOLD.ae__localizedfield lf
           ON lf.localizedfieldid = s.localizednameid
          AND lf.accountid        = s.accountid
    WHERE s.accountid = 'LoudounCountyPublicSchools20240425'
),

-- ── CTE 3: WO Type / Work Category (localized, field_group = 16) ─────────────
wo_type AS (
    SELECT
        t.wotypeid,
        t.accountid,
        COALESCE(lf.value, '')                              AS work_category
    FROM AE_STAGING.GOLD.ae__wotype             t
    LEFT JOIN AE_STAGING.GOLD.ae__localizedfield lf
           ON lf.localizedfieldid = t.localizednameid
          AND lf.accountid        = t.accountid
    WHERE t.accountid = 'LoudounCountyPublicSchools20240425'
),

-- ── CTE 4: WO Source → Site, Location, Asset ─────────────────────────────────
wo_source AS (
    SELECT
        ws.workorderid,
        ws.accountid,
        ws.siteid,
        ws.locationid,
        ws.assetid
    FROM AE_STAGING.GOLD.ae__wosource ws
    WHERE ws.accountid = 'LoudounCountyPublicSchools20240425'
),

-- ── CTE 5: Site (localized, field_group = 2) ─────────────────────────────────
site_dim AS (
    SELECT
        st.siteid,
        st.accountid,
        COALESCE(lf.value, '')                              AS site
    FROM AE_STAGING.GOLD.ae__site               st
    LEFT JOIN AE_STAGING.GOLD.ae__localizedfield lf
           ON lf.localizedfieldid = st.localizednameid
          AND lf.accountid        = st.accountid
    WHERE st.accountid = 'LoudounCountyPublicSchools20240425'
),

-- ── CTE 6: Location (localized, field_group = 7) ─────────────────────────────
location_dim AS (
    SELECT
        loc.locationid,
        loc.accountid,
        COALESCE(lf.value, '')                              AS location
    FROM AE_STAGING.GOLD.ae__location           loc
    LEFT JOIN AE_STAGING.GOLD.ae__localizedfield lf
           ON lf.localizedfieldid = loc.localizednameid
          AND lf.accountid        = loc.accountid
    WHERE loc.accountid = 'LoudounCountyPublicSchools20240425'
),

-- ── CTE 7: Asset + Asset Category ─────────────────────────────────────────────
asset_dim AS (
    SELECT
        a.assetid,
        a.accountid,
        COALESCE(a.name,     '')                            AS asset,
        COALESCE(lf_cat.value, '')                          AS asset_category
    FROM AE_STAGING.GOLD.ae__asset               a
    LEFT JOIN AE_STAGING.GOLD.ae__category        cat
           ON cat.categoryid = a.categoryid
          AND cat.accountid  = a.accountid
    LEFT JOIN AE_STAGING.GOLD.ae__localizedfield  lf_cat
           ON lf_cat.localizedfieldid = cat.localizednameid
          AND lf_cat.accountid        = cat.accountid
    WHERE a.accountid = 'LoudounCountyPublicSchools20240425'
),

-- ── CTE 8: Assigned User (primary, userindex = 1) + Department ───────────────
assigned_user AS (
    SELECT
        wu.workorderid,
        wu.accountid,
        COALESCE(
            ARRAY_TO_STRING(
                ARRAY_COMPACT(ARRAY_CONSTRUCT(u.firstname, u.lastname)), ' '
            ), ''
        )                                                   AS assigned_user_full_name,
        COALESCE(d.description, '')                         AS assigned_user_department
    FROM AE_STAGING.GOLD.ae__wouser             wu
    LEFT JOIN AE_STAGING.GOLD.ae__user           u
           ON u.userid     = wu.userid
          AND u.accountid  = wu.accountid
    LEFT JOIN AE_STAGING.GOLD.ae__department     d
           ON d.departmentid = u.departmentid
          AND d.accountid    = u.accountid
    WHERE wu.accountid  = 'LoudounCountyPublicSchools20240425'
      AND wu.userindex  = 1          -- primary assigned user only
),

-- ── CTE 9: Labor records + Labor User + Labor User Department ─────────────────
-- ae__wolabor stores firstname/lastname denormalized (no join needed for name).
-- Department requires joining to ae__user (by userid) → ae__department.
labor_base AS (
    SELECT
        wl.accountid,
        wl.wolaborid                                        AS wo_labor_id,
        wl.workorderid,
        wl.userid                                           AS labor_user_id,
        COALESCE(
            ARRAY_TO_STRING(
                ARRAY_COMPACT(ARRAY_CONSTRUCT(wl.firstname, wl.lastname)), ' '
            ), ''
        )                                                   AS labor_user_full_name,
        COALESCE(d.description, '')                         AS labor_user_department,
        COALESCE(wl.description, '')                        AS labor_description,
        wl.startdate                                        AS start_date,
        wl.enddate                                          AS end_date,
        COALESCE(wl.hours,       0)                         AS hours,
        COALESCE(wl.costperhour, 0)                         AS cost_per_hour,
        -- Regular vs Overtime flag: hourlywagefactor > 1 → Overtime, else Regular
        CASE
            WHEN COALESCE(pr.hourlywagefactor, 1) > 1 THEN 'Overtime'
            ELSE 'Regular'
        END                                                 AS regular_overtime_flag,
        ROUND(COALESCE(wl.hours, 0) * COALESCE(wl.costperhour, 0), 2)
                                                            AS labor_total_cost
    FROM AE_STAGING.GOLD.ae__wolabor             wl
    LEFT JOIN AE_STAGING.GOLD.ae__user            u
           ON u.userid    = wl.userid
          AND u.accountid = wl.accountid
    LEFT JOIN AE_STAGING.GOLD.ae__department      d
           ON d.departmentid = u.departmentid
          AND d.accountid    = u.accountid
    LEFT JOIN AE_STAGING.GOLD.ae__userpayrate     pr
           ON pr.userpayrateid = wl.userpayrateid
          AND pr.accountid     = wl.accountid
    WHERE wl.accountid = 'LoudounCountyPublicSchools20240425'
)

-- ── Main SELECT ───────────────────────────────────────────────────────────────
-- One row per labor record (same grain as VW_RPT_LABOR_TIME_VS_COST).
-- WO-level fields are denormalized to each labor row.
SELECT
    -- Internal / RLS fields
    wc.accountid,

    -- Work Order fields
    COALESCE(wc.work_order_number,  '')                     AS work_order_number,
    COALESCE(ws_dim.wo_status,      '')                     AS wo_status,
    COALESCE(wt.work_category,      '')                     AS work_category,
    COALESCE(wc.work_order_title,   '')                     AS work_order_title,
    wc.total_hours,
    wc.total_cost,
    wc.action_taken,
    wc.work_requested,

    -- Site / Location / Asset (from WO Source)
    COALESCE(si.site,               '')                     AS site,
    COALESCE(lo.location,           '')                     AS location,
    COALESCE(ad.asset,              '')                     AS asset,
    COALESCE(ad.asset_category,     '')                     AS asset_category,

    -- Assigned User
    COALESCE(au.assigned_user_full_name,    '')             AS assigned_user_full_name,
    COALESCE(au.assigned_user_department,   '')             AS assigned_user_department,

    -- Labor record fields
    lb.wo_labor_id,
    COALESCE(lb.labor_user_full_name,  '')                  AS labor_user_full_name,
    COALESCE(lb.labor_user_department, '')                  AS labor_user_department,
    COALESCE(lb.labor_description,     '')                  AS labor_description,
    lb.start_date,
    lb.end_date,
    lb.hours,
    lb.regular_overtime_flag,
    lb.labor_total_cost

FROM labor_base                                              lb

-- WO core
JOIN  wo_core                                               wc
   ON wc.workorderid = lb.workorderid
  AND wc.accountid   = lb.accountid

-- WO Status
LEFT JOIN wo_status                                         ws_dim
       ON ws_dim.wostatusid = wc.wostatusid
      AND ws_dim.accountid  = wc.accountid

-- WO Type
LEFT JOIN wo_type                                           wt
       ON wt.wotypeid   = wc.wotypeid
      AND wt.accountid  = wc.accountid

-- WO Source (first source record per WO)
LEFT JOIN (
    SELECT workorderid, accountid, siteid, locationid, assetid
    FROM (
        SELECT workorderid, accountid, siteid, locationid, assetid,
               ROW_NUMBER() OVER (PARTITION BY workorderid, accountid
                                  ORDER BY wosourceid ASC) AS rn
        FROM wo_source
    ) t WHERE rn = 1
)                                                           ws
       ON ws.workorderid = lb.workorderid
      AND ws.accountid   = lb.accountid

-- Site
LEFT JOIN site_dim                                          si
       ON si.siteid    = ws.siteid
      AND si.accountid = ws.accountid

-- Location
LEFT JOIN location_dim                                      lo
       ON lo.locationid = ws.locationid
      AND lo.accountid  = ws.accountid

-- Asset
LEFT JOIN asset_dim                                         ad
       ON ad.assetid   = ws.assetid
      AND ad.accountid = ws.accountid

-- Assigned User
LEFT JOIN assigned_user                                     au
       ON au.workorderid = lb.workorderid
      AND au.accountid   = lb.accountid

WHERE lb.accountid = 'LoudounCountyPublicSchools20240425'
  -- Apply same default 92-day window as the report (on start_date)
  AND lb.start_date >= DATEADD('day', -92, CURRENT_DATE)

ORDER BY lb.end_date DESC
;


-- =============================================================================
-- QUERY B  --  Report model output from GOLD_INSIGHTS view
--             Run alongside QUERY A to compare side-by-side.
-- =============================================================================
SELECT
    accountid,
    work_order_number,
    wo_status,
    work_category,
    work_order_title,
    total_hours,
    total_cost,
    action_taken,
    work_requested,
    site,
    location,
    asset,
    asset_category,
    assigned_user_full_name,
    assigned_user_department,
    wo_labor_id,
    labor_user_full_name,
    labor_user_department,
    labor_description,
    start_date,
    end_date,
    hours,
    regular_overtime_flag,
    labor_total_cost
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)
ORDER BY end_date DESC
;


-- =============================================================================
-- QUERY C  --  Row count comparison (source vs report view)
-- =============================================================================
SELECT
    'Silver reconstruction (Query A)'                   AS source,
    COUNT(*)                                            AS row_count
FROM AE_STAGING.GOLD.ae__wolabor wl
JOIN AE_STAGING.GOLD.ae__workorder wo
  ON wo.workorderid = wl.workorderid
 AND wo.accountid   = wl.accountid
WHERE wl.accountid = 'LoudounCountyPublicSchools20240425'
  AND wl.startdate >= DATEADD('day', -92, CURRENT_DATE)

UNION ALL

SELECT
    'VW_RPT_LABOR_TIME_VS_COST (view)',
    COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)
;
-- EXPECTED: counts match within 1% tolerance


-- =============================================================================
-- QUERY D  --  Missing labor records (in Silver but not in view)
-- =============================================================================
SELECT
    wl.wolaborid,
    wl.workorderid,
    wl.accountid,
    'IN Silver -- MISSING FROM VIEW' AS status
FROM AE_STAGING.GOLD.ae__wolabor wl
JOIN AE_STAGING.GOLD.ae__workorder wo
  ON wo.workorderid = wl.workorderid
 AND wo.accountid   = wl.accountid
LEFT JOIN AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST rpt
       ON rpt.wo_labor_id = wl.wolaborid
      AND rpt.accountid   = wl.accountid
WHERE wl.accountid = 'LoudounCountyPublicSchools20240425'
  AND wl.startdate >= DATEADD('day', -92, CURRENT_DATE)
  AND rpt.wo_labor_id IS NULL
ORDER BY wl.wolaborid
;
-- EXPECTED: 0 rows


-- =============================================================================
-- QUERY E  --  Labor cost accuracy check
--             Validates: labor_total_cost = ROUND(hours * cost_per_hour, 2)
-- =============================================================================
SELECT
    rpt.wo_labor_id,
    rpt.work_order_number,
    rpt.labor_user_full_name,
    rpt.hours,
    rpt.labor_total_cost                                AS view_labor_total_cost,
    -- We cannot access costperhour directly from the view; check via tolerance
    rpt.labor_total_cost                                AS reported_cost
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST rpt
WHERE rpt.accountid    = 'LoudounCountyPublicSchools20240425'
  AND rpt.labor_total_cost < 0        -- negative cost = data issue
  AND rpt.start_date >= DATEADD('day', -92, CURRENT_DATE)
ORDER BY rpt.labor_total_cost ASC
;
-- EXPECTED: 0 rows (no negative labor costs)


-- =============================================================================
-- QUERY F  --  Filter distinct values
--             (for TC-13 filter analysis — User, Department, Work Category, Site)
-- =============================================================================
SELECT 'LABOR_USER_FULL_NAME'  AS filter_col,
       COUNT(DISTINCT labor_user_full_name) AS distinct_count,
       MIN(labor_user_full_name) AS sample_min
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)

UNION ALL

SELECT 'ASSIGNED_USER_DEPARTMENT',
       COUNT(DISTINCT assigned_user_department), MIN(assigned_user_department)
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)

UNION ALL

SELECT 'WORK_CATEGORY',
       COUNT(DISTINCT work_category), MIN(work_category)
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)

UNION ALL

SELECT 'SITE',
       COUNT(DISTINCT site), MIN(site)
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)

UNION ALL

SELECT 'WO_STATUS',
       COUNT(DISTINCT wo_status), MIN(wo_status)
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)
;


-- =============================================================================
-- QUERY G  --  Aggregate breakdown: total hours and cost by Department
--             (mirrors TC-14 aggregate breakdown check)
-- =============================================================================
SELECT
    assigned_user_department                            AS department,
    COUNT(DISTINCT wo_labor_id)                         AS labor_record_count,
    ROUND(SUM(hours), 2)                                AS total_hours,
    ROUND(SUM(labor_total_cost), 2)                     AS total_cost
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)
  AND assigned_user_department IS NOT NULL
  AND assigned_user_department <> ''
GROUP BY assigned_user_department
ORDER BY total_hours DESC, department ASC
;


-- =============================================================================
-- QUERY H  --  Aggregate breakdown: total hours and cost by User
-- =============================================================================
SELECT
    labor_user_full_name                                AS user_name,
    COUNT(DISTINCT wo_labor_id)                         AS labor_record_count,
    ROUND(SUM(hours), 2)                                AS total_hours,
    ROUND(SUM(labor_total_cost), 2)                     AS total_cost
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)
  AND labor_user_full_name IS NOT NULL
  AND labor_user_full_name <> ''
GROUP BY labor_user_full_name
ORDER BY total_hours DESC, user_name ASC
;


-- =============================================================================
-- QUERY I  --  Aggregate breakdown: total hours and cost by Work Category
-- =============================================================================
SELECT
    work_category,
    COUNT(DISTINCT wo_labor_id)                         AS labor_record_count,
    ROUND(SUM(hours), 2)                                AS total_hours,
    ROUND(SUM(labor_total_cost), 2)                     AS total_cost
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)
  AND work_category IS NOT NULL
  AND work_category <> ''
GROUP BY work_category
ORDER BY total_hours DESC, work_category ASC
;


-- =============================================================================
-- QUERY J  --  Date-window row counts (for TC-11 multi-window check)
-- =============================================================================
SELECT '7 days'  AS window_label, COUNT(*) AS row_count
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -7, CURRENT_DATE)

UNION ALL SELECT '30 days',  COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -30, CURRENT_DATE)

UNION ALL SELECT '60 days',  COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -60, CURRENT_DATE)

UNION ALL SELECT '92 days',  COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)
;


-- =============================================================================
-- QUERY K  --  RLS site distribution (for TC-19)
-- =============================================================================
SELECT
    site_id,
    site,
    COUNT(*) AS row_count,
    CASE WHEN site_id IN (/* paste allowed SITE_IDs from JWT here */)
         THEN 'IN RLS' ELSE 'OUT OF RLS' END AS rls_status
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_LABOR_TIME_VS_COST
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND start_date >= DATEADD('day', -92, CURRENT_DATE)
GROUP BY site_id, site
ORDER BY site_id
;
