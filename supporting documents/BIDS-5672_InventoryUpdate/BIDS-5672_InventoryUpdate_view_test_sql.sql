-- =============================================================================
-- TEST QUERY  :  vw_rpt_inventory_update  (AE_STAGING.GOLD_INSIGHTS)
-- JIRA        :  BIDS-5672
-- Mapping doc :  inv_update_mapping.xlsx
-- Purpose     :  Validate the view returns the correct columns, values,
--                calculated fields, filter behaviour, and sort order
--                for tenant LoudounCountyPublicSchools20240425.
--                Run each numbered section individually and compare
--                the results against the Superset report / py script output.
-- =============================================================================

-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 1 ── Full column list check
--              Verifies all 12 report columns exist in the view and are
--              returned in the correct display order.
--              Mapping:
--                Trns Date        -> TRANSACTION_DATE   (CreatedDate of PartTransaction)
--                Trns Type        -> TRANSACTION_TYPE   (hardcoded 'Update', TRANSACTIONTYPE=2)
--                Note             -> NOTE
--                Part Name        -> PART               (AE__PART.Name)
--                Part No          -> PART_NUMBER
--                Description      -> DESCRIPTION        (AE__PART.Description)
--                Unit of Measure  -> CONTAINER_UNIT     (ContainerUnitName / MeasurementUnit)
--                Quantity Before  -> QUANTITY_BEFORE    (QuantityBefore)
--                Quantity After   -> QUANTITY_AFTER     (QuantityAfter)
--                Adjusted         -> QUANTITY_DIFFERENCE (QuantityAfter - QuantityBefore)
--                Unit Cost ($)    -> UNIT_COST          (PriceAfter)
--                Trn. Total ($)   -> TOTAL_COST         ((QuantityAfter-QuantityBefore)*PriceAfter)
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    TRANSACTION_DATE,       -- Trns Date       : CreatedDate of PartTransaction
    TRANSACTION_TYPE,       -- Trns Type        : Should always be 'Update' (TRANSACTIONTYPE=2)
    NOTE,                   -- Note             : Adjustment note on part transaction
    PART,                   -- Part Name        : AE__PART.Name
    PART_NUMBER,            -- Part No
    DESCRIPTION,            -- Description      : AE__PART.Description
    CONTAINER_UNIT,         -- Unit of Measure  : ContainerUnitName / MeasurementUnit
    QUANTITY_BEFORE,        -- Quantity Before  : QuantityBefore
    QUANTITY_AFTER,         -- Quantity After   : QuantityAfter
    QUANTITY_DIFFERENCE,    -- Adjusted         : QuantityAfter - QuantityBefore
    UNIT_COST,              -- Unit Cost ($)    : PriceAfter
    TOTAL_COST              -- Trn. Total ($)   : (QuantityAfter-QuantityBefore) * PriceAfter
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())   -- last 92 days
  AND transaction_date <  CURRENT_DATE()
ORDER BY transaction_date DESC                                  -- default sort: newest first
LIMIT 100;


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 2 ── Row count check
--              Expected to match the Superset API row count (within 1%).
--              The py script uses DAYS_BACK=92 so the date window is:
--              DATEADD(DAY, -92, CURRENT_DATE()) <= transaction_date < CURRENT_DATE()
-- ─────────────────────────────────────────────────────────────────────────────
SELECT COUNT(*) AS total_rows
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE();


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 3 ── Transaction Type filter check
--              Mapping says TRANSACTIONTYPE = 2 (update transactions only).
--              The view should expose this as TRANSACTION_TYPE = 'Update'.
--              This query confirms NO other transaction types leak through.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    TRANSACTION_TYPE,
    COUNT(*) AS row_count
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
GROUP BY TRANSACTION_TYPE
ORDER BY TRANSACTION_TYPE;
-- EXPECTED: exactly 1 row -> TRANSACTION_TYPE = 'Update' (or equivalent label)


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 4 ── Calculated field: Adjusted = Quantity After - Quantity Before
--              Mapping: QUANTITY_DIFFERENCE = QuantityAfter - QuantityBefore
--              Any rows returned here are miscalculations in the view.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    TRANSACTION_DATE,
    PART,
    QUANTITY_BEFORE,
    QUANTITY_AFTER,
    QUANTITY_DIFFERENCE                            AS adjusted_from_view,
    (QUANTITY_AFTER - QUANTITY_BEFORE)             AS adjusted_expected,
    (QUANTITY_DIFFERENCE
        - (QUANTITY_AFTER - QUANTITY_BEFORE))      AS discrepancy
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
  AND ABS(QUANTITY_DIFFERENCE - (QUANTITY_AFTER - QUANTITY_BEFORE)) > 0.01
ORDER BY transaction_date DESC;
-- EXPECTED: 0 rows  (no discrepancies)


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 5 ── Calculated field: Trn. Total = Adjusted * Unit Cost
--              Mapping: TOTAL_COST = (QuantityAfter - QuantityBefore) * PriceAfter
--              Any rows returned here are miscalculations in the view.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    TRANSACTION_DATE,
    PART,
    QUANTITY_DIFFERENCE                                   AS adjusted,
    UNIT_COST,
    TOTAL_COST                                            AS total_from_view,
    ROUND(QUANTITY_DIFFERENCE * UNIT_COST, 2)             AS total_expected,
    ROUND(TOTAL_COST
        - (QUANTITY_DIFFERENCE * UNIT_COST), 2)           AS discrepancy
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
  AND ABS(TOTAL_COST - (QUANTITY_DIFFERENCE * UNIT_COST)) > 0.01
ORDER BY ABS(TOTAL_COST - (QUANTITY_DIFFERENCE * UNIT_COST)) DESC;
-- EXPECTED: 0 rows  (no discrepancies)


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 6 ── Null check on required columns
--              Mapping says these fields must always be populated:
--                TRANSACTION_DATE, TRANSACTION_TYPE, PART (Part Name),
--                QUANTITY_BEFORE, QUANTITY_AFTER
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    SUM(CASE WHEN TRANSACTION_DATE IS NULL THEN 1 ELSE 0 END)  AS null_transaction_date,
    SUM(CASE WHEN TRANSACTION_TYPE IS NULL
              OR TRANSACTION_TYPE = ''  THEN 1 ELSE 0 END)     AS null_transaction_type,
    SUM(CASE WHEN PART IS NULL
              OR PART = ''             THEN 1 ELSE 0 END)       AS null_part_name,
    SUM(CASE WHEN QUANTITY_BEFORE IS NULL THEN 1 ELSE 0 END)   AS null_quantity_before,
    SUM(CASE WHEN QUANTITY_AFTER  IS NULL THEN 1 ELSE 0 END)   AS null_quantity_after,
    COUNT(*)                                                    AS total_rows
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE();
-- EXPECTED: all null_* columns = 0


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 7 ── Default sort order check
--              Mapping / chart config: ORDER BY TRANSACTION_DATE DESC
--              This query checks the top 20 rows are in descending date order.
--              Compare the transaction_date sequence with the Superset API output.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    ROW_NUMBER() OVER (ORDER BY transaction_date DESC) AS position,
    TRANSACTION_DATE,
    PART,
    TRANSACTION_TYPE
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
ORDER BY transaction_date DESC
LIMIT 20;
-- EXPECTED: position 1 = most recent transaction, position 20 = oldest in top-20
-- Compare TRANSACTION_DATE values row-by-row against Superset API TC-05a/TC-05b output


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 8 ── Tenant isolation check
--              Confirms the view contains data ONLY for the target tenant.
--              Returns all distinct accountid values.
--              EXPECTED: exactly 1 row = 'LoudounCountyPublicSchools20240425'
--              (after the py script's WHERE accountid = '...' filter is applied)
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    accountid,
    COUNT(*) AS row_count
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
WHERE transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
GROUP BY accountid
ORDER BY row_count DESC;
-- EXPECTED: one row per tenant — confirms tenant filter in py script is needed
-- The row for 'LoudounCountyPublicSchools20240425' should match SECTION 2 count


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 9 ── Multi-window row count (mirrors TC-12 in the py script)
--              Checks row counts across 4 rolling date windows:
--              7d / 30d / 60d / 92d — compare against Superset API TC-12 output
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    '7d'  AS window,
    DATEADD(DAY, -7,  CURRENT_DATE()) AS date_from,
    CURRENT_DATE()                    AS date_to,
    COUNT(*)                          AS row_count
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -7, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()

UNION ALL

SELECT
    '30d', DATEADD(DAY, -30, CURRENT_DATE()), CURRENT_DATE(), COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -30, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()

UNION ALL

SELECT
    '60d', DATEADD(DAY, -60, CURRENT_DATE()), CURRENT_DATE(), COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -60, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()

UNION ALL

SELECT
    '92d', DATEADD(DAY, -92, CURRENT_DATE()), CURRENT_DATE(), COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()

ORDER BY window;
-- EXPECTED: counts match TC-12 window results from the py script (within 1%)


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 10 ── Distinct Part Name values (mirrors TC-11 filter check)
--               Returns all distinct part names per 92-day window.
--               Compare against the Superset API "Part Name" filter dropdown values.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    PART                              AS part_name,
    COUNT(*)                          AS transaction_count,
    MIN(TRANSACTION_DATE)             AS earliest_transaction,
    MAX(TRANSACTION_DATE)             AS latest_transaction
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
  AND PART IS NOT NULL
  AND PART != ''
GROUP BY PART
ORDER BY PART;
-- EXPECTED: list matches the distinct PART values visible in the Superset filter
--           dropdown for the Part Name column (TC-11 in py script)


-- ─────────────────────────────────────────────────────────────────────────────
-- SECTION 11 ── Data-type sanity check on numeric columns
--               Confirms QUANTITY_BEFORE, QUANTITY_AFTER, QUANTITY_DIFFERENCE,
--               UNIT_COST, TOTAL_COST contain no negative anomalies or extremes
--               that would indicate bad data.
-- ─────────────────────────────────────────────────────────────────────────────
SELECT
    MIN(QUANTITY_BEFORE)      AS min_qty_before,
    MAX(QUANTITY_BEFORE)      AS max_qty_before,
    MIN(QUANTITY_AFTER)       AS min_qty_after,
    MAX(QUANTITY_AFTER)       AS max_qty_after,
    MIN(QUANTITY_DIFFERENCE)  AS min_adjusted,
    MAX(QUANTITY_DIFFERENCE)  AS max_adjusted,
    MIN(UNIT_COST)            AS min_unit_cost,
    MAX(UNIT_COST)            AS max_unit_cost,
    MIN(TOTAL_COST)           AS min_total_cost,
    MAX(TOTAL_COST)           AS max_total_cost,
    COUNT(*)                  AS total_rows
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
WHERE accountid = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE();
-- EXPECTED: no extreme outliers; UNIT_COST and TOTAL_COST >= 0
