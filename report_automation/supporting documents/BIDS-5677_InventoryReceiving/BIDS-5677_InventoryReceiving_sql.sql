-- =============================================================================
-- BIDS-5677  |  Inventory Receiving Report
-- SOURCE TABLE QUERY  vs  AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_receipt
-- =============================================================================
-- PURPOSE
--   Rebuild the Inventory Receiving dataset from raw AE source tables
--   (as documented in inventory_receiving_mapping_sheet.xlsx) and compare it
--   against AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_receipt.
--
-- SCHEMAS
--   AE source tables  -->  AE_STAGING.GOLD   (AE__* tables)
--   Report view       -->  AE_STAGING.GOLD_INSIGHTS  (vw_rpt_*)
--
-- SOURCE TABLE COLUMN MAP  (confirmed from inventory_receiving_mapping_sheet.xlsx)
-- ─────────────────────────────────────────────────────────────────────────────
--   Report Column          Source Table(s)                   Source Column(s)
-- ─────────────────────────────────────────────────────────────────────────────
--   Transaction Date       AE__INVENTORYTRANSACTION           CREATEDON
--   Transaction Type       (hardcoded literal)                'Receiving'  (TYPE=6)
--   Supplier Name          AE__SUPPLIER                       SUPPLIERNO
--                          fallback: AE__inventorytransactionreceipt.SUPPLIERID
--   Part Name              AE__PART                           NAME
--   PO Number              AE__inventorytransactionreceipt    PURCHASEORDERREFNO
--   Description            AE__PART                           DESCRIPTION
--   Storage Information    AE__PARTLOCATION                   STORAGEVALUE1
--   Location               AE__LOCATION                       LOCATIONNO
--                          fallback: AE__InventoryTransactionDetail.LOCATIONID
--   TransactedByUser       AE__USER                           FIRSTNAME + LASTNAME
--   Quantity               AE__InventoryTransactionDetail     QUANTITY
--   Unit of Measure        AE__MeasurementUnit                MEASUREMENTUNITNO
--                          fallback: AE__inventorytransactionreceipt.CONTAINERUNITID
--   Unit Cost              AE__InventoryTransactionDetail     UNITPRICE
--   Transaction Total      (calculated)                       QUANTITY * UNITPRICE
-- ─────────────────────────────────────────────────────────────────────────────
--
-- KEY INTERNAL FIELDS (not in Superset report, used for joins / RLS):
--   accountid               AE__INVENTORYTRANSACTION.ACCOUNTID   (tenant filter)
--   inventory_transaction_id AE__INVENTORYTRANSACTION.INVENTORYTRANSACTIONID
--                                                               (row match key)
--   site_id                 AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_receipt.SITE_ID
--                           (RLS column — exists in view only, not on GOLD tables)
--
-- COMPOSITE KEY for row-matching between QUERY A and QUERY B:
--   inventory_transaction_id  (INVENTORYTRANSACTIONID from AE__INVENTORYTRANSACTION)
--   → unique per transaction line; used for TC-13 joins.
--
-- TENANT : LoudounCountyPublicSchools20240425
-- PERIOD : Last 92 days  (transaction_date >= DATEADD(DAY,-92,CURRENT_DATE()))
-- =============================================================================


-- =============================================================================
-- QUERY A  ──  Source table reconstruction  (AE_STAGING.GOLD  AE__* tables)
--             Rebuilds exactly what the report view should return,
--             directly from the raw AE source tables.
--             Run alongside QUERY B for row-by-row comparison.
-- =============================================================================
SELECT
    -- ── Internal / not in report ────────────────────────────────────────────
    it.ACCOUNTID,
    it.INVENTORYTRANSACTIONID                                           AS inventory_transaction_id,

    -- ── Transaction Date ────────────────────────────────────────────────────
    -- Mapping: AE__INVENTORYTRANSACTION.CREATEDON → transaction_date
    TO_VARCHAR(it.CREATEDON, 'MM/DD/YYYY')                             AS transaction_date,

    -- ── Transaction Type ────────────────────────────────────────────────────
    -- Mapping: TYPE = 6 → hardcoded literal 'Receiving'
    'Receiving'                                                         AS inventory_transaction_type,

    -- ── Supplier Name ───────────────────────────────────────────────────────
    -- Mapping: AE__SUPPLIER.SUPPLIERNO  (fallback: raw SUPPLIERID)
    COALESCE(sup.SUPPLIERNO, CAST(itr.SUPPLIERID AS VARCHAR), '')       AS supplier,

    -- ── Part Name ───────────────────────────────────────────────────────────
    -- Mapping: AE__PART.NAME
    COALESCE(p.NAME, '')                                                AS part,

    -- ── PO Number ───────────────────────────────────────────────────────────
    -- Mapping: AE__inventorytransactionreceipt.PURCHASEORDERREFNO
    COALESCE(itr.PURCHASEORDERREFNO, '')                                AS purchase_order_reference_number,

    -- ── Description ─────────────────────────────────────────────────────────
    -- Mapping: AE__PART.DESCRIPTION
    COALESCE(p.DESCRIPTION, '')                                         AS description,

    -- ── Storage Information ──────────────────────────────────────────────────
    -- Mapping: AE__PARTLOCATION.STORAGEVALUE1
    COALESCE(pl.STORAGEVALUE1, '')                                      AS part_storage_info,

    -- ── Location ────────────────────────────────────────────────────────────
    -- Mapping: AE__LOCATION.LOCATIONNO  (fallback: raw LOCATIONID)
    COALESCE(loc.LOCATIONNO, CAST(itd.LOCATIONID AS VARCHAR), '')       AS location,

    -- ── TransactedByUser ────────────────────────────────────────────────────
    -- Mapping: AE__USER.FIRSTNAME + LASTNAME (trimmed concat)
    TRIM(COALESCE(u.FIRSTNAME, '') || ' ' || COALESCE(u.LASTNAME, '')) AS transacted_by_user_name,

    -- ── Quantity ────────────────────────────────────────────────────────────
    -- Mapping: AE__InventoryTransactionDetail.QUANTITY
    itd.QUANTITY                                                        AS quantity,

    -- ── Unit of Measure ─────────────────────────────────────────────────────
    -- Mapping: AE__MeasurementUnit.MEASUREMENTUNITNO  (fallback: raw CONTAINERUNITID)
    COALESCE(mu.MEASUREMENTUNITNO, CAST(itr.CONTAINERUNITID AS VARCHAR), '') AS container_unit,

    -- ── Unit Cost ───────────────────────────────────────────────────────────
    -- Mapping: AE__InventoryTransactionDetail.UNITPRICE
    itd.UNITPRICE                                                       AS unit_price,

    -- ── Transaction Total ───────────────────────────────────────────────────
    -- Mapping: QUANTITY * UNITPRICE  (calculated field)
    itd.QUANTITY * itd.UNITPRICE                                        AS transaction_total_cost

FROM AE_STAGING.GOLD.AE__INVENTORYTRANSACTION              it

-- ── Receipt details (PO#, Supplier, Unit of Measure) ────────────────────────
LEFT JOIN AE_STAGING.GOLD.AE__inventorytransactionreceipt  itr
    ON  itr.INVENTORYTRANSACTIONID = it.INVENTORYTRANSACTIONID
    AND itr.ACCOUNTID              = 'LoudounCountyPublicSchools20240425'

-- ── Line item (Quantity, Unit Price, LocationID) ─────────────────────────────
LEFT JOIN AE_STAGING.GOLD.AE__InventoryTransactionDetail   itd
    ON  itd.INVENTORYTRANSACTIONID = it.INVENTORYTRANSACTIONID
    AND itd.ACCOUNTID              = 'LoudounCountyPublicSchools20240425'

-- ── Part (Part Name, Description) ───────────────────────────────────────────
LEFT JOIN AE_STAGING.GOLD.AE__PART                         p
    ON  p.PARTID                   = it.PARTID
    AND p.ACCOUNTID                = 'LoudounCountyPublicSchools20240425'

-- ── Part Location (Storage Information) ─────────────────────────────────────
LEFT JOIN AE_STAGING.GOLD.AE__PARTLOCATION                 pl
    ON  pl.PARTID                  = p.PARTID
    AND pl.LOCATIONID              = itd.LOCATIONID
    AND pl.ACCOUNTID               = 'LoudounCountyPublicSchools20240425'

-- ── User (TransactedByUser) ──────────────────────────────────────────────────
LEFT JOIN AE_STAGING.GOLD.AE__USER                         u
    ON  u.USERID                   = it.TRANSACTEDBYUSERID
    AND u.ACCOUNTID                = 'LoudounCountyPublicSchools20240425'

-- ── Location (Location display name) ────────────────────────────────────────
LEFT JOIN AE_STAGING.GOLD.AE__LOCATION                     loc
    ON  loc.LOCATIONID             = itd.LOCATIONID
    AND loc.ACCOUNTID              = 'LoudounCountyPublicSchools20240425'

-- ── Supplier (Supplier Name display) ────────────────────────────────────────
LEFT JOIN AE_STAGING.GOLD.AE__SUPPLIER                     sup
    ON  sup.SUPPLIERID             = itr.SUPPLIERID
    AND sup.ACCOUNTID              = 'LoudounCountyPublicSchools20240425'

-- ── Unit of Measure (display name) ──────────────────────────────────────────
LEFT JOIN AE_STAGING.GOLD.AE__MeasurementUnit              mu
    ON  mu.MEASUREMENTUNITID       = itr.CONTAINERUNITID
    AND mu.ACCOUNTID               = 'LoudounCountyPublicSchools20240425'

WHERE
    it.TYPE      = 6                                  -- Receiving transactions only
    AND it.ACCOUNTID = 'LoudounCountyPublicSchools20240425'
    AND CAST(it.CREATEDON AS DATE) >= DATEADD(DAY, -92, CURRENT_DATE())
    AND CAST(it.CREATEDON AS DATE) <  CURRENT_DATE()

ORDER BY
    it.CREATEDON DESC                                 -- default sort: newest first
;
-- EXPECTED: matches row count and field values from QUERY B


-- =============================================================================
-- QUERY B  ──  Report view output  (AE_STAGING.GOLD_INSIGHTS)
--             Same tenant + date window as QUERY A.
--             Run alongside QUERY A to compare results side-by-side.
-- =============================================================================
SELECT
    accountid,
    inventory_transaction_id,
    inventory_transaction_type,
    supplier,
    part,
    purchase_order_reference_number,
    description,
    part_storage_info,
    location,
    transacted_by_user_name,
    quantity,
    container_unit,
    unit_price,
    transaction_total_cost
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_receipt
WHERE accountid        = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
ORDER BY transaction_date DESC
;
-- EXPECTED: matches row count and field values from QUERY A


-- =============================================================================
-- QUERY C  ──  Row count comparison
--             Both counts should match (or be within 1% tolerance).
-- =============================================================================
SELECT 'SOURCE_TABLES (AE_STAGING.GOLD AE__INVENTORYTRANSACTION)' AS source,
       COUNT(*) AS row_count
FROM AE_STAGING.GOLD.AE__INVENTORYTRANSACTION it
LEFT JOIN AE_STAGING.GOLD.AE__InventoryTransactionDetail itd
    ON itd.INVENTORYTRANSACTIONID = it.INVENTORYTRANSACTIONID
    AND itd.ACCOUNTID = 'LoudounCountyPublicSchools20240425'
WHERE it.TYPE      = 6
  AND it.ACCOUNTID = 'LoudounCountyPublicSchools20240425'
  AND CAST(it.CREATEDON AS DATE) >= DATEADD(DAY, -92, CURRENT_DATE())
  AND CAST(it.CREATEDON AS DATE) <  CURRENT_DATE()

UNION ALL

SELECT 'vw_rpt_inventory_receipt (AE_STAGING.GOLD_INSIGHTS)',
       COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_receipt
WHERE accountid        = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
;
-- EXPECTED: both counts equal (or within 1%)


-- =============================================================================
-- QUERY D  ──  Missing rows check  (in GOLD source but NOT in report view)
--             Returns transactions that exist in AE__INVENTORYTRANSACTION but
--             are absent from vw_rpt_inventory_receipt.
--             Uses inventory_transaction_id as the composite key.
-- =============================================================================
SELECT
    src.inventory_transaction_id,
    src.accountid,
    src.transaction_date,
    src.part,
    src.supplier,
    src.quantity,
    src.transaction_total_cost,
    'IN GOLD SOURCE -- MISSING FROM VIEW' AS status
FROM (
    SELECT
        it.INVENTORYTRANSACTIONID                                           AS inventory_transaction_id,
        it.ACCOUNTID,
        CAST(it.CREATEDON AS DATE)                                          AS transaction_date,
        COALESCE(p.NAME, '')                                                AS part,
        COALESCE(sup.SUPPLIERNO, CAST(itr.SUPPLIERID AS VARCHAR), '')       AS supplier,
        itd.QUANTITY                                                        AS quantity,
        itd.QUANTITY * itd.UNITPRICE                                        AS transaction_total_cost
    FROM AE_STAGING.GOLD.AE__INVENTORYTRANSACTION it
    LEFT JOIN AE_STAGING.GOLD.AE__inventorytransactionreceipt itr
        ON itr.INVENTORYTRANSACTIONID = it.INVENTORYTRANSACTIONID AND itr.ACCOUNTID = it.ACCOUNTID
    LEFT JOIN AE_STAGING.GOLD.AE__InventoryTransactionDetail itd
        ON itd.INVENTORYTRANSACTIONID = it.INVENTORYTRANSACTIONID AND itd.ACCOUNTID = it.ACCOUNTID
    LEFT JOIN AE_STAGING.GOLD.AE__PART p
        ON p.PARTID = it.PARTID AND p.ACCOUNTID = it.ACCOUNTID
    LEFT JOIN AE_STAGING.GOLD.AE__SUPPLIER sup
        ON sup.SUPPLIERID = itr.SUPPLIERID AND sup.ACCOUNTID = itr.ACCOUNTID
    WHERE it.TYPE      = 6
      AND it.ACCOUNTID = 'LoudounCountyPublicSchools20240425'
      AND CAST(it.CREATEDON AS DATE) >= DATEADD(DAY, -92, CURRENT_DATE())
      AND CAST(it.CREATEDON AS DATE) <  CURRENT_DATE()
) src
LEFT JOIN (
    SELECT inventory_transaction_id, transaction_date
    FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_receipt
    WHERE accountid        = 'LoudounCountyPublicSchools20240425'
      AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
      AND transaction_date <  CURRENT_DATE()
) rpt
  ON rpt.inventory_transaction_id = src.inventory_transaction_id
WHERE rpt.inventory_transaction_id IS NULL
ORDER BY src.transaction_date DESC
;
-- EXPECTED: 0 rows  (no missing rows)


-- =============================================================================
-- QUERY E  ──  Calculated field accuracy check  (Transaction Total)
--             Validates QUANTITY * UNIT_PRICE in the report view against the
--             raw values from AE__InventoryTransactionDetail.
--             Any rows returned = calculation discrepancy in the view.
-- =============================================================================
SELECT
    rpt.transaction_date,
    rpt.part,
    rpt.supplier,
    rpt.quantity                                       AS rpt_quantity,
    rpt.unit_price                                     AS rpt_unit_price,
    rpt.transaction_total_cost                         AS rpt_total,
    ROUND(itd.QUANTITY * itd.UNITPRICE, 6)             AS expected_total,
    ROUND(rpt.transaction_total_cost
          - (itd.QUANTITY * itd.UNITPRICE), 6)         AS discrepancy
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_receipt  rpt
JOIN AE_STAGING.GOLD.AE__InventoryTransactionDetail      itd
  ON itd.INVENTORYTRANSACTIONID = rpt.inventory_transaction_id
 AND itd.ACCOUNTID              = rpt.accountid
WHERE rpt.accountid        = 'LoudounCountyPublicSchools20240425'
  AND rpt.transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND rpt.transaction_date <  CURRENT_DATE()
  AND ABS(rpt.transaction_total_cost - (itd.QUANTITY * itd.UNITPRICE)) > 0.001
ORDER BY ABS(rpt.transaction_total_cost - (itd.QUANTITY * itd.UNITPRICE)) DESC
;
-- EXPECTED: 0 rows  (no calculation discrepancies)


-- =============================================================================
-- QUERY F  ──  View DDL inspection
--             Pull the view definition to understand computed columns / joins.
-- =============================================================================
SELECT GET_DDL('VIEW', 'AE_STAGING.GOLD_INSIGHTS.VW_RPT_INVENTORY_RECEIPT');


-- =============================================================================
-- QUERY G  ──  RLS site distribution check
--             Shows which SITE_IDs appear in the view for this tenant and date
--             window. Use to verify RLS is filtering correctly — all SITE_IDs
--             present should be within the JWT's allowed SITE_ID IN (...) list.
-- =============================================================================
SELECT
    SITE_ID,
    COUNT(*) AS row_count
FROM AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_receipt
WHERE accountid        = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
GROUP BY SITE_ID
ORDER BY SITE_ID
;
-- EXPECTED: only SITE_IDs within the JWT's allowed list appear
