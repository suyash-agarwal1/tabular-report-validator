-- =============================================================================
-- TEST QUERY  :  VW_RPT_TRANSACTION_DETAILS  (AE_STAGING.GOLD_INSIGHTS)
-- JIRA        :  HC-3352
-- Mapping doc :  transaxtion_detail_mapping.xlsx
-- Purpose     :  Validate the view returns the correct columns, values,
--                calculated fields, filter behaviour, and sort order
--                for tenant LoudounCountyPublicSchools20240425.
--                Run each numbered section individually and compare
--                the results against the Superset report / py script output.
--
-- View DDL confirmed:
--   VW_RPT_TRANSACTION_DETAILS = SELECT * FROM RPT_TRANSACTION_DETAILS
--   RPT_TRANSACTION_DETAILS has 68 columns; 32 are exposed in the Superset chart.
-- =============================================================================


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 1 ── Full column list check (32 report columns in display order)
--              Verifies all 32 expected columns exist in the view and are
--              returned correctly for the target tenant + date window.
--
--   Mapping doc → View column:
--     Transaction Type      → TRANSACTION_TYPE
--     Site                  → SITE
--     Location              → LOCATION
--     Supplier / Employee   → SUPPLIER_EMPLOYEE
--     Project               → PROJECT
--     Work Order #          → WORK_ORDER_NUMBER
--     Transaction Date      → TRANSACTION_DATE   (anchor column for date filter)
--     Reg/OT                → REGULAR_OVERTIME_FLAG
--     Work Requested        → WORK_REQUESTED
--     Work Category         → WORK_CATEGORY
--     Trns Description      → TRANSACTION_DESCRIPTION
--     Work Type             → WORK_TYPE
--     Originator            → ORIGINATOR_USER_FULL_NAME
--     WO Cost Center #      → COST_CENTER_NUMBER
--     WO Cost Center        → COST_CENTER
--     Trn Cost Center #     → TRANSACTION_COST_CENTER_NUMBER
--     Trn Cost Center       → TRANSACTION_COST_CENTER
--     Quantity              → QUANTITY
--     Unit Cost             → UNIT_COST
--     Total Cost            → TOTAL_COST
--     Purchased By          → PURCHASED_BY
--     Email                 → EMAIL
--     Payment Type          → PAYMENT_TYPE
--     Pmt Type Record #     → PMT_TYPE_RECORD_NUMBER
--     Action Taken          → ACTION_TAKEN
--     Part / Labor ID       → PART_LABOR_ID
--     Originated Date       → ORIGINATED_DATE
--     Expected Date         → EXPECTED_DATE
--     Completion Date       → COMPLETED_DATE
--     Assigned To           → ASSIGNED_USER_FULL_NAME
--     WO Status             → WO_STATUS
--     Purchase Order #      → PURCHASE_ORDER_NUMBER
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    TRANSACTION_TYPE,           -- Transaction Type   : Labor / Materials / Contract / Rental / Issue
    SITE,                       -- Site               : Site name from DIM_SITE
    LOCATION,                   -- Location           : Location name from DIM_LOCATION
    SUPPLIER_EMPLOYEE,          -- Supplier/Employee  : Supplier name or employee full name
    PROJECT,                    -- Project            : DIM_PROJECT.PROJECT
    WORK_ORDER_NUMBER,          -- Work Order #       : FCT_WORK_ORDER.WORK_ORDER_NUMBER
    TRANSACTION_DATE,           -- Transaction Date   : anchor date; DATE_USED (part) / END_DATE (labor)
    REGULAR_OVERTIME_FLAG,      -- Reg/OT             : Regular / Overtime (labor only)
    WORK_REQUESTED,             -- Work Requested     : FCT_WORK_ORDER.WORK_REQUESTED
    WORK_CATEGORY,              -- Work Category      : DIM_WORK_CATEGORY.WORK_CATEGORY
    TRANSACTION_DESCRIPTION,    -- Trns Description   : employee name (labor) / part name (part)
    WORK_TYPE,                  -- Work Type          : DIM_WORK_TYPE.WORK_TYPE
    ORIGINATOR_USER_FULL_NAME,  -- Originator         : DIM_USER (originator_user_id)
    COST_CENTER_NUMBER,         -- WO Cost Center #   : DIM_COST_CENTER (WO level)
    COST_CENTER,                -- WO Cost Center     : DIM_COST_CENTER (WO level)
    TRANSACTION_COST_CENTER_NUMBER, -- Trn CC #       : DIM_COST_CENTER (transaction level)
    TRANSACTION_COST_CENTER,    -- Trn Cost Center    : DIM_COST_CENTER (transaction level)
    QUANTITY,                   -- Quantity           : hours (labor) / initial_quantity (part)
    UNIT_COST,                  -- Unit Cost          : cost_per_hour (labor) / cost_per_unit (part)
    TOTAL_COST,                 -- Total Cost         : QUANTITY * UNIT_COST
    PURCHASED_BY,               -- Purchased By       : FCT_WORK_ORDER_PART.CREATED_BY
    EMAIL,                      -- Email              : DIM_USER.EMAIL (assigned user)
    PAYMENT_TYPE,               -- Payment Type       : FCT_WORK_ORDER_PART.USAGE_TYPE
    PMT_TYPE_RECORD_NUMBER,     -- Pmt Type Record #  : invoice reference / PO ref
    ACTION_TAKEN,               -- Action Taken       : FCT_WORK_ORDER.ACTION_TAKEN
    PART_LABOR_ID,              -- Part/Labor ID      : WO_LABOR_ID or WO_PART_ID
    ORIGINATED_DATE,            -- Originated Date    : FCT_WORK_ORDER.ORIGINATED_DATE
    EXPECTED_DATE,              -- Expected Date      : FCT_WORK_ORDER.EXPECTED_DATE
    COMPLETED_DATE,             -- Completion Date    : FCT_WORK_ORDER.COMPLETED_DATE
    ASSIGNED_USER_FULL_NAME,    -- Assigned To        : BRIDGE_WO_USER → DIM_USER full name
    WO_STATUS,                  -- WO Status          : DIM_WO_STATUS.WO_STATUS
    PURCHASE_ORDER_NUMBER       -- Purchase Order #   : FCT_WORK_ORDER_PART.PURCHASE_ORDER_NUMBER
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
WHERE accountid        = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
ORDER BY transaction_date DESC
LIMIT 100;
-- EXPECTED: 100 rows with all 32 columns populated (nulls acceptable for optional fields)


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 2 ── Row count check
--              Expected to match the Superset API row count (within 1%).
--              The py script uses DAYS_BACK=92 so the date window is:
--              DATEADD(DAY,-92,CURRENT_DATE()) <= transaction_date < CURRENT_DATE()
-- ─────────────────────────────────────────────────────────────────────────────
SELECT COUNT(*) AS total_rows
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
WHERE accountid        = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE();
-- EXPECTED: matches API row count (TC-03 in py script, within 1%)


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 3 ── Transaction Type distribution check
--              Confirms all expected types are present and no unexpected types.
--              Known types: Labor, Materials, Contract Services, Rentals, Issue, Workorder
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    TRANSACTION_TYPE,
    COUNT(*) AS row_count,
    ROUND(COUNT(*) * 100.0 / SUM(COUNT(*)) OVER (), 1) AS pct
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
WHERE accountid        = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
GROUP BY TRANSACTION_TYPE
ORDER BY row_count DESC;
-- EXPECTED: only known transaction types; no NULL or unexpected values


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 4 ── Required non-null columns check
--              Mapping says these must always be populated:
--                TRANSACTION_DATE, TRANSACTION_TYPE, WORK_ORDER_NUMBER,
--                QUANTITY, TOTAL_COST
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    SUM(CASE WHEN TRANSACTION_DATE   IS NULL                   THEN 1 ELSE 0 END) AS null_transaction_date,
    SUM(CASE WHEN TRANSACTION_TYPE   IS NULL OR TRANSACTION_TYPE   = '' THEN 1 ELSE 0 END) AS null_transaction_type,
    SUM(CASE WHEN WORK_ORDER_NUMBER  IS NULL OR WORK_ORDER_NUMBER  = '' THEN 1 ELSE 0 END) AS null_work_order_number,
    SUM(CASE WHEN QUANTITY           IS NULL                   THEN 1 ELSE 0 END) AS null_quantity,
    SUM(CASE WHEN TOTAL_COST         IS NULL                   THEN 1 ELSE 0 END) AS null_total_cost,
    COUNT(*) AS total_rows
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
WHERE accountid        = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE();
-- EXPECTED: all null_* columns = 0


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 5 ── Calculated field: Total Cost = Quantity * Unit Cost
--              Any rows returned = miscalculation in the RPT table.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    TRANSACTION_DATE,
    WORK_ORDER_NUMBER,
    TRANSACTION_TYPE,
    QUANTITY,
    UNIT_COST,
    TOTAL_COST                                          AS total_cost_from_view,
    ROUND(QUANTITY * UNIT_COST, 2)                      AS total_cost_expected,
    ROUND(TOTAL_COST - (QUANTITY * UNIT_COST), 2)       AS discrepancy
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
WHERE accountid        = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
  AND QUANTITY   IS NOT NULL
  AND UNIT_COST  IS NOT NULL
  AND TOTAL_COST IS NOT NULL
  AND ABS(TOTAL_COST - (QUANTITY * UNIT_COST)) > 0.01
ORDER BY ABS(TOTAL_COST - (QUANTITY * UNIT_COST)) DESC;
-- EXPECTED: 0 rows  (no calculation discrepancies)


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 6 ── Numeric range sanity check
--              Confirms QUANTITY, UNIT_COST, TOTAL_COST contain no negative or
--              extreme values that indicate bad data.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    MIN(QUANTITY)   AS min_quantity,   MAX(QUANTITY)   AS max_quantity,
    MIN(UNIT_COST)  AS min_unit_cost,  MAX(UNIT_COST)  AS max_unit_cost,
    MIN(TOTAL_COST) AS min_total_cost, MAX(TOTAL_COST) AS max_total_cost,
    SUM(CASE WHEN QUANTITY   < 0 THEN 1 ELSE 0 END) AS negative_quantity_count,
    SUM(CASE WHEN UNIT_COST  < 0 THEN 1 ELSE 0 END) AS negative_unit_cost_count,
    SUM(CASE WHEN TOTAL_COST < 0 THEN 1 ELSE 0 END) AS negative_total_cost_count,
    COUNT(*) AS total_rows
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
WHERE accountid        = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE();
-- EXPECTED: negative_*_count = 0; min values >= 0


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 7 ── Default sort order check
--              Chart config: ORDER BY TRANSACTION_DATE DESC (newest first).
--              This query checks the top 20 rows are in descending date order.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    ROW_NUMBER() OVER (ORDER BY TRANSACTION_DATE DESC) AS position,
    TRANSACTION_DATE,
    WORK_ORDER_NUMBER,
    TRANSACTION_TYPE,
    SUPPLIER_EMPLOYEE
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
WHERE accountid        = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
ORDER BY TRANSACTION_DATE DESC
LIMIT 20;
-- EXPECTED: position 1 = most recent transaction; dates are non-increasing
-- Compare TRANSACTION_DATE values row-by-row against Superset API TC-05a/TC-05b output


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 8 ── Tenant isolation check
--              Confirms the view contains data ONLY for the target tenant.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    accountid,
    COUNT(*)                          AS row_count,
    MIN(transaction_date)             AS earliest_date,
    MAX(transaction_date)             AS latest_date
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
WHERE transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
GROUP BY accountid
ORDER BY row_count DESC;
-- EXPECTED: one row per tenant; only 'LoudounCountyPublicSchools20240425' for this test


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 9 ── Multi-window row count (mirrors TC-11 in py script)
--              Checks row counts across 4 rolling date windows.
--              Compare against Superset API TC-11 output.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT '7d'  AS window, DATEADD(DAY,-7, CURRENT_DATE()) AS date_from, CURRENT_DATE() AS date_to, COUNT(*) AS row_count
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY,-7, CURRENT_DATE()) AND transaction_date < CURRENT_DATE()
UNION ALL
SELECT '30d', DATEADD(DAY,-30, CURRENT_DATE()), CURRENT_DATE(), COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY,-30, CURRENT_DATE()) AND transaction_date < CURRENT_DATE()
UNION ALL
SELECT '60d', DATEADD(DAY,-60, CURRENT_DATE()), CURRENT_DATE(), COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY,-60, CURRENT_DATE()) AND transaction_date < CURRENT_DATE()
UNION ALL
SELECT '92d', DATEADD(DAY,-92, CURRENT_DATE()), CURRENT_DATE(), COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY,-92, CURRENT_DATE()) AND transaction_date < CURRENT_DATE()
ORDER BY window;
-- EXPECTED: counts match TC-11 window results from the py script (within 1%)


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 10 ── Distinct Transaction Type values (mirrors TC-10 filter check)
--               Compare against the Superset API "Transaction Type" filter
--               dropdown values across the 92-day window.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    TRANSACTION_TYPE,
    COUNT(*)              AS row_count,
    MIN(TRANSACTION_DATE) AS earliest,
    MAX(TRANSACTION_DATE) AS latest
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
WHERE accountid        = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
  AND TRANSACTION_TYPE IS NOT NULL AND TRANSACTION_TYPE != ''
GROUP BY TRANSACTION_TYPE
ORDER BY TRANSACTION_TYPE;
-- EXPECTED: list matches distinct TRANSACTION_TYPE values visible in the
--           Superset filter dropdown (TC-10 in py script)


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 11 ── Row-level spot check: FCT source vs view values
--               For a sample of PART_LABOR_KEYs, compare key field values
--               between the FCT source (Query A) and the view (Query B).
--               Any rows returned = data discrepancy in the RPT table.
-- ─────────────────────────────────────────────────────────────────────────────
WITH src AS (
    -- Labor
    SELECT fwol.wo_labor_key AS part_labor_key, fwol.hours AS quantity,
           fwol.cost_per_hour AS unit_cost,
           ROUND(fwol.hours * fwol.cost_per_hour, 2) AS total_cost,
           fwol.transaction_type, CAST(fwol.end_date AS DATE) AS transaction_date
    FROM AE_STAGING.GOLD_INSIGHTS.FCT_WORK_ORDER_LABOR fwol
    WHERE fwol.accountid = 'LoudounCountyPublicSchools20240425'
      AND CAST(fwol.end_date AS DATE) >= DATEADD(DAY, -92, CURRENT_DATE())
      AND CAST(fwol.end_date AS DATE) <  CURRENT_DATE()
    UNION ALL
    -- Parts
    SELECT fwop.wo_part_key AS part_labor_key, fwop.initial_quantity AS quantity,
           fwop.cost_per_unit AS unit_cost,
           ROUND(fwop.initial_quantity * fwop.cost_per_unit, 2) AS total_cost,
           COALESCE(fwop.transaction_type, 'Materials'), CAST(fwop.date_used AS DATE) AS transaction_date
    FROM AE_STAGING.GOLD_INSIGHTS.FCT_WORK_ORDER_PART fwop
    WHERE fwop.accountid = 'LoudounCountyPublicSchools20240425'
      AND CAST(fwop.date_used AS DATE) >= DATEADD(DAY, -92, CURRENT_DATE())
      AND CAST(fwop.date_used AS DATE) <  CURRENT_DATE()
),
vw AS (
    SELECT part_labor_key, quantity, unit_cost, total_cost, transaction_type, transaction_date
    FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
    WHERE accountid = 'LoudounCountyPublicSchools20240425'
      AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
      AND transaction_date <  CURRENT_DATE()
)
SELECT
    src.part_labor_key,
    src.transaction_date,
    src.transaction_type,
    src.quantity        AS src_quantity,   vw.quantity        AS vw_quantity,
    src.unit_cost       AS src_unit_cost,  vw.unit_cost       AS vw_unit_cost,
    src.total_cost      AS src_total_cost, vw.total_cost      AS vw_total_cost,
    CASE WHEN ABS(COALESCE(src.quantity,0)  - COALESCE(vw.quantity,0))  > 0.01 THEN 'QUANTITY_DIFF'
         WHEN ABS(COALESCE(src.unit_cost,0) - COALESCE(vw.unit_cost,0)) > 0.01 THEN 'UNIT_COST_DIFF'
         WHEN ABS(COALESCE(src.total_cost,0)- COALESCE(vw.total_cost,0))> 0.01 THEN 'TOTAL_COST_DIFF'
         ELSE 'OTHER_DIFF'
    END AS mismatch_type
FROM src
JOIN vw ON vw.part_labor_key = src.part_labor_key
WHERE ABS(COALESCE(src.quantity,0)   - COALESCE(vw.quantity,0))   > 0.01
   OR ABS(COALESCE(src.unit_cost,0)  - COALESCE(vw.unit_cost,0))  > 0.01
   OR ABS(COALESCE(src.total_cost,0) - COALESCE(vw.total_cost,0)) > 0.01
ORDER BY src.transaction_date DESC
LIMIT 50;
-- EXPECTED: 0 rows  (no value discrepancies between FCT source and view)
