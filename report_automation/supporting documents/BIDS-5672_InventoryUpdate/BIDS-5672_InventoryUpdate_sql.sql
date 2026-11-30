-- =============================================================================
-- BIDS-5672  |  Inventory Update Report
-- SOURCE TABLE QUERY  vs  vw_rpt_inventory_update
-- =============================================================================
-- PURPOSE
--   Rebuild the Inventory Update dataset from raw AE source tables
--   (as documented in inv_update_mapping.xlsx) and compare it against
--   AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update.
--
-- SCHEMAS  (confirmed via Superset /api/v1/database/2/tables/)
--   AE source tables  -->  AE_STAGING.GOLD          (ae__* prefix views)
--   Report view       -->  AE_STAGING.GOLD_INSIGHTS  (vw_rpt_*)
--
-- SOURCE TABLE COLUMN MAP  (confirmed via /api/v1/database/2/table/{name}/gold/)
--   Report Column      Source Table            Source Column(s)
--   ─────────────────────────────────────────────────────────────────────────
--   Trns Date          ae__parttransaction     transactiondate
--   Trns Type          ae__parttransaction     transactiontype = 2 → 'Update'
--   Note               ae__parttransaction     note
--   Part Name          ae__part                name
--   Part No            ae__part                partno
--   Description        ae__part                description
--   Unit of Measure    ae__measurementunit     localizednameid
--                      ae__localizedfield      value
--                      (linked via ae__partsupplier.containerunitid)
--   Quantity Before    ae__parttransaction     quantitybefore
--   Quantity After     ae__parttransaction     quantityafter
--   Adjusted           ae__parttransaction     quantityafter - quantitybefore
--   Unit Cost ($)      ae__parttransaction     priceafter
--   Trn. Total ($)     ae__parttransaction     (quantityafter - quantitybefore) * priceafter
--
-- TENANT  : LoudounCountyPublicSchools20240425
-- PERIOD  : Last 92 days  (DATEADD(DAY,-92,CURRENT_DATE()) <= col < CURRENT_DATE())
-- =============================================================================


-- =============================================================================
-- QUERY A  ──  Source table reconstruction
--             Rebuilds exactly what the report view should return,
--             directly from the raw AE source tables in GOLD schema.
--             Run this and compare against QUERY B row-by-row.
-- =============================================================================
SELECT
    -- ── Trns Date ─────────────────────────────────────────────────────────────
    -- Mapping: AE__PartTransaction.CreatedDate / transactiondate
    pt.transactiondate                                             AS transaction_date,

    -- ── Trns Type ─────────────────────────────────────────────────────────────
    -- Mapping: transactiontype = 2 means Update transaction
    'Update'                                                       AS transaction_type,

    -- ── Note ──────────────────────────────────────────────────────────────────
    -- Mapping: AE__PARTTRANSACTION.NOTE
    pt.note                                                        AS note,

    -- ── Part Name ─────────────────────────────────────────────────────────────
    -- Mapping: AE__PART.Name  (renamed from "Item Number" to "Part Name")
    p.name                                                         AS part,

    -- ── Part No ───────────────────────────────────────────────────────────────
    -- ae__part column confirmed as: partno
    p.partno                                                       AS part_number,

    -- ── Description ───────────────────────────────────────────────────────────
    -- Mapping: AE__PART.Description
    p.description                                                  AS description,

    -- ── Unit of Measure ───────────────────────────────────────────────────────
    -- Mapping: ae__MeasurementUnit → ae__localizedfield (localizednameid → value)
    -- Join chain: ae__partsupplier.containerunitid
    --             → ae__measurementunit.measurementunitid
    --             → ae__measurementunit.localizednameid
    --             → ae__localizedfield.localizedfieldid
    --             → ae__localizedfield.value
    lf_mu.value                                                    AS container_unit,

    -- ── Quantity Before ───────────────────────────────────────────────────────
    pt.quantitybefore                                              AS quantity_before,

    -- ── Quantity After ────────────────────────────────────────────────────────
    pt.quantityafter                                               AS quantity_after,

    -- ── Adjusted ──────────────────────────────────────────────────────────────
    -- Mapping: QuantityAfter - QuantityBefore
    (pt.quantityafter - pt.quantitybefore)                         AS quantity_difference,

    -- ── Unit Cost ($) ─────────────────────────────────────────────────────────
    -- Mapping: AE__PartTransaction.PriceAfter
    pt.priceafter                                                  AS unit_cost,

    -- ── Trn. Total ($) ────────────────────────────────────────────────────────
    -- Mapping: (QuantityAfter - QuantityBefore) * PriceAfter
    ((pt.quantityafter - pt.quantitybefore) * pt.priceafter)       AS total_cost,

    -- Tenant (kept for joining / cross-checking)
    pt.accountid

FROM       AE_STAGING.GOLD.ae__parttransaction   pt

-- ── Part (Name, PartNo, Description) ──────────────────────────────────────────
INNER JOIN AE_STAGING.GOLD.ae__part              p
       ON  p.partid    = pt.partid
       AND p.accountid = pt.accountid

-- ── PartSupplier → ContainerUnitId (Unit of Measure link) ─────────────────────
-- Mapping comment: left outer join [Zion].PartSupplier ps on ps.PartId = p.PartId
--LEFT  JOIN AE_STAGING.GOLD.ae__partsupplier      ps
  --     ON  ps.partid    = p.partid
    --   AND ps.accountid = p.accountid

-- ── MeasurementUnit → LocalizedNameId ─────────────────────────────────────────
-- Mapping comment: left outer join [Zion].MeasurementUnit mu
--                    on ps.ContainerUnitId = mu.MeasurementUnitId
-- ── TransactionUserId -> UserId ─────────────────────────────────────────

LEFT JOIN AE_STAGING.GOLD.AE__USER usr
        on pt.transactionuserid = usr.userid
        and pt.accountid = usr.accountid
--  ───────────────────────────────────────── to get the Trasanction User id ─────────────────────────────────────────
LEFT JOIN AE_STAGING.GOLD.AE__SITE s
        on s.siteid = p.siteid
        and s.accountid = p.accountid

        
LEFT  JOIN AE_STAGING.GOLD.ae__measurementunit   mu
       ON  p.unitid = mu.measurementunitid
       AND p.accountid         = mu.accountid

-- ── LocalizedField → readable label (Unit of Measure display value) ───────────
-- Mapping comment: left outer join [Zion].[localizedfield] muf
--                    on mu.LocalizedNameId = muf.localizedfieldid
LEFT  JOIN AE_STAGING.GOLD.ae__localizedfield    lf_mu
       ON  mu.localizednameid = lf_mu.localizedfieldid
       AND mu.accountid        = lf_mu.accountid

WHERE
    pt.accountid       = 'LoudounCountyPublicSchools20240425'
    -- Filter: Update transactions only (transactiontype = 2)
    AND pt.transactiontype = 2
    -- Date window: last 92 days (matching py script DAYS_BACK=92)
    AND pt.transactiondate >= DATEADD(DAY, -92, CURRENT_DATE())
    AND pt.transactiondate <  CURRENT_DATE()

ORDER BY
    pt.transactiondate DESC                 -- default sort: newest first
;


-- =============================================================================
-- QUERY B  ──  Report view output  (same tenant + date window)
--             Run alongside QUERY A to compare results side-by-side.
-- =============================================================================
SELECT
    transaction_date,
    transaction_type,
    note,
    part,
    part_number,
    description,
    container_unit,
    quantity_before,
    quantity_after,
    quantity_difference,
    unit_cost,
    total_cost,
    accountid
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
WHERE
    accountid        = 'LoudounCountyPublicSchools20240425'
    AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
    AND transaction_date <  CURRENT_DATE()
ORDER BY
    transaction_date DESC
;


-- =============================================================================
-- QUERY C  ──  Row count comparison
--             Both counts should match (or be within 1% tolerance).
-- =============================================================================
SELECT 'SOURCE_TABLES (AE_STAGING.GOLD)'   AS source, COUNT(*) AS row_count
FROM AE_STAGING.GOLD.ae__parttransaction  pt
INNER JOIN AE_STAGING.GOLD.ae__part       p
       ON  p.partid    = pt.partid
       AND p.accountid = pt.accountid
WHERE pt.accountid        = 'LoudounCountyPublicSchools20240425'
  AND pt.transactiontype  = 2
  AND pt.transactiondate >= DATEADD(DAY, -92, CURRENT_DATE())
  AND pt.transactiondate <  CURRENT_DATE()

UNION ALL

SELECT 'VW_RPT_INVENTORY_UPDATE (AE_STAGING.GOLD_INSIGHTS)', COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
WHERE accountid        = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
;
-- EXPECTED: both counts equal


-- =============================================================================
-- QUERY D  ──  Missing rows check  (in source but NOT in view)
--             Returns rows that exist in the raw tables but are absent
--             from the view — indicates data loss in the view logic.
--             Uses transactiondate + partid + quantitybefore as composite key.
-- =============================================================================
SELECT
    src.transaction_date,
    src.part,
    src.part_number,
    src.quantity_before,
    src.quantity_after,
    src.quantity_difference,
    src.unit_cost,
    src.total_cost,
    'IN SOURCE -- MISSING FROM VIEW'  AS status
FROM (
    SELECT
        pt.transactiondate                                             AS transaction_date,
        pt.partid,
        p.name                                                         AS part,
        p.partno                                                       AS part_number,
        pt.quantitybefore                                              AS quantity_before,
        pt.quantityafter                                               AS quantity_after,
        (pt.quantityafter - pt.quantitybefore)                         AS quantity_difference,
        pt.priceafter                                                  AS unit_cost,
        ((pt.quantityafter - pt.quantitybefore) * pt.priceafter)       AS total_cost
    FROM       AE_STAGING.GOLD.ae__parttransaction  pt
    INNER JOIN AE_STAGING.GOLD.ae__part             p
           ON  p.partid    = pt.partid
           AND p.accountid = pt.accountid
    WHERE pt.accountid        = 'LoudounCountyPublicSchools20240425'
      AND pt.transactiontype  = 2
      AND pt.transactiondate >= DATEADD(DAY, -92, CURRENT_DATE())
      AND pt.transactiondate <  CURRENT_DATE()
) src
LEFT JOIN (
    SELECT
        transaction_date,
        part_number,
        quantity_before,
        quantity_after
    FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update
    WHERE accountid        = 'LoudounCountyPublicSchools20240425'
      AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
      AND transaction_date <  CURRENT_DATE()
) vw
  ON  vw.transaction_date = src.transaction_date
  AND vw.part_number      = src.part_number
  AND vw.quantity_before  = src.quantity_before
  AND vw.quantity_after   = src.quantity_after
WHERE vw.transaction_date IS NULL
ORDER BY src.transaction_date DESC
;
-- EXPECTED: 0 rows  (no missing rows)


-- =============================================================================
-- QUERY E  ──  Calculated field accuracy check  (Source vs View)
--             Validates Adjusted and Trn. Total in the view against
--             the mapping doc formulas applied to the source columns.
--             Any rows returned = calculation discrepancy in the view.
-- =============================================================================
SELECT
    vw.transaction_date,
    vw.part,
    vw.part_number,
    -- Adjusted check
    vw.quantity_difference                                   AS view_adjusted,
    (vw.quantity_after - vw.quantity_before)                 AS expected_adjusted,
    ROUND(vw.quantity_difference
          - (vw.quantity_after - vw.quantity_before), 6)     AS adjusted_discrepancy,
    -- Trn. Total check
    vw.total_cost                                            AS view_total,
    ROUND(vw.quantity_difference * vw.unit_cost, 2)          AS expected_total,
    ROUND(vw.total_cost
          - (vw.quantity_difference * vw.unit_cost), 2)      AS total_discrepancy
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update  vw
WHERE
    vw.accountid        = 'LoudounCountyPublicSchools20240425'
    AND vw.transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
    AND vw.transaction_date <  CURRENT_DATE()
    AND (
          ABS(vw.quantity_difference - (vw.quantity_after - vw.quantity_before)) > 0.01
       OR ABS(vw.total_cost - (vw.quantity_difference * vw.unit_cost))           > 0.01
    )
ORDER BY vw.transaction_date DESC
;
-- EXPECTED: 0 rows  (no calculation discrepancies)
