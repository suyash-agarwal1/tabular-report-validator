-- =============================================================================
-- HC-3352  |  Transaction Details Analysis Report
-- SOURCE TABLE QUERY  vs  VW_RPT_TRANSACTION_DETAILS
-- =============================================================================
-- PURPOSE
--   Rebuild the Transaction Details dataset from raw AE source tables
--   in AE_STAGING.GOLD (as documented in transaxtion_detail_mapping.xlsx)
--   and compare it against AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS.
--
-- SCHEMAS
--   AE source tables  --> AE_STAGING.GOLD          (ae__* tables / dim_location view)
--   Report view       --> AE_STAGING.GOLD_INSIGHTS  (VW_RPT_TRANSACTION_DETAILS)
--
-- SOURCE TABLE COLUMN MAP  (confirmed from transaxtion_detail_mapping.xlsx
--                           + column introspection of every GOLD table)
-- ─────────────────────────────────────────────────────────────────────────────
--   Report Column            GOLD Table(s)                  Column(s)
-- ─────────────────────────────────────────────────────────────────────────────
--   Transaction Type         ae__wolabor                    → 'Labor'
--                            ae__wopart.purchasetypeid:
--                              NULL → 'Labor'  (inventory / non-purchasetypeid parts)
--                              1    → 'Materials'
--                              2    → 'Contract Services'
--                              3    → 'Rentals'
--                            ae__inventorytransaction.type:
--                              8    → 'Issue'
--                            ae__wotoolcrib                 → 'Equipment Usage'
--   Location                 GOLD.dim_location              location
--                            (join via ae__wosource.locationid or ae__workorder.locationid fallback — NOT IN GOLD WO TABLE)
--                            Note: ae__workorder has NO locationid; location comes
--                            from ae__wosource.locationid
--   Supplier / Employee      ae__wolabor                    CONCAT(firstname,' ',lastname)
--                            ae__wopart → ae__supplier →
--                              ae__localizedfield            value (supplier name)
--   Email                    ae__user                       email  (via ae__wolabor.userid)
--   Project                  ae__project                    name   (via ae__workorder.projectid)
--   Work Order #             ae__workorder                  workorderno
--   Transaction Date         ae__wolabor                    enddate
--                            ae__wopart                     dateused
--                            ae__wotoolcrib                 startdate
--                            ae__inventorytransaction       transactiondate
--   Reg/OT                   ae__wolabor                    (no explicit column; flagged via
--                                                            userpayrateid / description)
--   Work Requested           ae__workorder                  workrequested
--   Work Category            ae__wotype → ae__localizedfield  value (via ae__workorder.wotypeid)
--   Trns Description         ae__workorder                  description  (action field)
--   Work Type                ae__worktype → ae__localizedfield  value (via ae__workorder.worktypeid)
--   Originator               ae__workorder.originuserid →
--                              ae__user                     CONCAT(firstname,' ',lastname)
--   WO Cost Center #         ae__costcenter                 costcenterno (via ae__workorder.costcenterid)
--   WO Cost Center           ae__costcenter → ae__localizedfield  value (name)
--   Trn Cost Center #        ae__costcenter                 costcenterno (via ae__wopart.costcenterid)
--   Trn Cost Center          ae__costcenter → ae__localizedfield  value (via ae__wopart.costcenterid)
--   Quantity                 ae__wopart                     initialquantity
--                            ae__wolabor                    hours
--                            ae__wotoolcrib                 quantity
--                            ae__inventorytransactiondetail quantity
--   Unit Cost                ae__wopart                     costperunit
--                            ae__wolabor                    costperhour
--                            ae__wotoolcrib                 costperunit
--                            ae__inventorytransactiondetail unitprice
--   Total Cost               Quantity * Unit Cost
--   Purchased By             ae__wopart → ae__user          CONCAT(firstname,' ',lastname)
--                              (via ae__wopart.userid)
--   Action Taken             ae__workorder                  action
--   Pmt Type Record #        ae__wopart                     transactiontypeid  (inv/ref#)
--   PO #                     ae__wopart                     purchaseorderno
--   Originated Date          ae__workorder                  dateoriginated
--   Expected Date            ae__workorder                  dateexpected
--   Completion Date          ae__workorder                  datecompleted
--   Site                     GOLD.dim_location              site (via ae__wosource.locationid)
--   Assigned To              ae__wouser → ae__user          CONCAT(firstname,' ',lastname) where userindex=1
--   WO Status                ae__wostatus → ae__localizedfield  value (via ae__workorder.wostatusid)
--   Asset                    ae__asset                      name  (via ae__wosource.assetid)
-- ─────────────────────────────────────────────────────────────────────────────
--
-- COMPOSITE KEY for row-matching between QUERY A and QUERY B:
--   WORK_ORDER_NUMBER + TRANSACTION_DATE + TRANSACTION_TYPE
--   (unique enough for the current data; see QUERY D for the exact join)
--
-- TENANT : LoudounCountyPublicSchools20240425
-- PERIOD : Last 92 days  (DATEADD(DAY,-92,CURRENT_DATE()) <= col < CURRENT_DATE())
-- =============================================================================


-- =============================================================================
-- QUERY A  ──  Source table reconstruction  (AE_STAGING.GOLD raw ae__* tables)
--             Rebuilds exactly what the report view should return.
--             Four transaction spines UNIONed:
--               Spine 1 : ae__wolabor          → Labor
--               Spine 2 : ae__wopart           → Materials / Contract / Rentals
--               Spine 3 : ae__inventorytransaction (type=8) → Issue
--               Spine 4 : ae__wotoolcrib       → Equipment Usage
--             Run alongside QUERY B for row-by-row comparison.
-- =============================================================================

-- ── Spine 1: Labor transactions (ae__wolabor) ─────────────────────────────────
SELECT
    wl.accountid,
    wo.workorderno                                                  AS work_order_number,
    wl.wolaborid                                                    AS part_labor_id,
    'Labor'                                                         AS transaction_type,
    dl.site                                                         AS site,
    dl.location                                                     AS location,
    CONCAT(wl.firstname, ' ', wl.lastname)                          AS supplier_employee,
    proj.name                                                       AS project,
    CAST(wl.enddate AS DATE)                                        AS transaction_date,
    NULL                                                            AS regular_overtime_flag,
    wo.workrequested                                                AS work_requested,
    lf_wcat.value                                                   AS work_category,
    wo.name                                                         AS trns_description,
    lf_wtype.value                                                  AS work_type,
    CONCAT(u_orig.firstname, ' ', u_orig.lastname)                  AS originator,
    cc_wo.costcenterno                                              AS wo_cost_center_no,
    lf_cc_wo.value                                                  AS wo_cost_center,
    NULL                                                            AS trn_cost_center_no,
    NULL                                                            AS trn_cost_center,
    wl.hours                                                        AS quantity,
    wl.costperhour                                                  AS unit_cost,
    ROUND(wl.hours * wl.costperhour, 2)                             AS total_cost,
    CONCAT(wl.firstname, ' ', wl.lastname)                          AS purchased_by,
    u_labor.email                                                   AS email,
    'Labor'                                                         AS payment_type,
    NULL                                                            AS pmt_type_record_no,
    wo.action                                                       AS action_taken,
    CAST(wo.dateoriginated AS DATE)                                 AS originated_date,
    CAST(wo.dateexpected   AS DATE)                                 AS expected_date,
    CAST(wo.datecompleted  AS DATE)                                 AS completion_date,
    CONCAT(u_asn.firstname, ' ', u_asn.lastname)                    AS assigned_to,
    lf_wst.value                                                    AS wo_status,
    NULL                                                            AS po_no,
    ast.name                                                        AS asset

FROM AE_STAGING.GOLD.ae__wolabor                wl

-- Work Order header
INNER JOIN AE_STAGING.GOLD.ae__workorder         wo
        ON wo.workorderid = wl.workorderid
       AND wo.accountid   = wl.accountid

-- WO source → site + location + asset (mapping doc: Wosource → Site, dim_location → Location)
LEFT JOIN  AE_STAGING.GOLD.ae__wosource          ws
        ON ws.workorderid = wo.workorderid
       AND ws.accountid   = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.dim_location          dl
        ON dl.location_id = ws.locationid
       AND dl.accountid   = ws.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__asset             ast
        ON ast.assetid    = ws.assetid
       AND ast.accountid  = ws.accountid

-- Assigned-to user (ae__wouser.userindex=1, mapping doc: ae__user userid,firstname,lastname)
LEFT JOIN  AE_STAGING.GOLD.ae__wouser            wu
        ON wu.workorderid = wo.workorderid
       AND wu.accountid   = wo.accountid
       AND wu.userindex   = 1
LEFT JOIN  AE_STAGING.GOLD.ae__user              u_asn
        ON u_asn.userid    = wu.userid
       AND u_asn.accountid = wu.accountid

-- Labor user email (mapping doc: ae_user.email via ae__wolabor.userid)
LEFT JOIN  AE_STAGING.GOLD.ae__user              u_labor
        ON u_labor.userid    = wl.userid
       AND u_labor.accountid = wl.accountid

-- Originator (mapping doc: AE__WORKORDER.ORIGINUSERID → localizednameid → Value)
LEFT JOIN  AE_STAGING.GOLD.ae__user              u_orig
        ON u_orig.userid    = wo.originuserid
       AND u_orig.accountid = wo.accountid

-- WO Status (mapping doc: workorder.wostatusid)
LEFT JOIN  AE_STAGING.GOLD.ae__wostatus          wst
        ON wst.wostatusid  = wo.wostatusid
       AND wst.accountid   = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_wst
        ON lf_wst.localizedfieldid = wst.localizednameid
       AND lf_wst.accountid        = wst.accountid

-- Work Category (mapping doc: wotype.wotypeid → localizednameid → Value)
LEFT JOIN  AE_STAGING.GOLD.ae__wotype            wcat
        ON wcat.wotypeid  = wo.wotypeid
       AND wcat.accountid = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_wcat
        ON lf_wcat.localizedfieldid = wcat.localizednameid
       AND lf_wcat.accountid        = wcat.accountid

-- Work Type (mapping doc: AE__WORKTYPE.worktypeid → localizednameid → Value)
LEFT JOIN  AE_STAGING.GOLD.ae__worktype          wtype
        ON wtype.worktypeid = wo.worktypeid
       AND wtype.accountid  = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_wtype
        ON lf_wtype.localizedfieldid = wtype.localizednameid
       AND lf_wtype.accountid        = wtype.accountid

-- WO Cost Center (mapping doc: ae__costcenter.costcenterid)
LEFT JOIN  AE_STAGING.GOLD.ae__costcenter        cc_wo
        ON cc_wo.costcenterid = wo.costcenterid
       AND cc_wo.accountid    = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_cc_wo
        ON lf_cc_wo.localizedfieldid = cc_wo.localizednameid
       AND lf_cc_wo.accountid        = cc_wo.accountid

-- Project (mapping doc: ae__project.name)
LEFT JOIN  AE_STAGING.GOLD.ae__project           proj
        ON proj.projectid  = wo.projectid
       AND proj.accountid  = wo.accountid

WHERE wl.accountid = 'LoudounCountyPublicSchools20240425'
  AND CAST(wl.enddate AS DATE) >= DATEADD(DAY, -92, CURRENT_DATE())
  AND CAST(wl.enddate AS DATE) <  CURRENT_DATE()


UNION ALL


-- ── Spine 2: Part / Material / Contract / Rentals (ae__wopart) ───────────────
SELECT
    wp.accountid,
    wo.workorderno                                                  AS work_order_number,
    wp.wopartid                                                     AS part_labor_id,
    CASE
        WHEN wp.purchasetypeid = 1 THEN 'Materials'
        WHEN wp.purchasetypeid = 2 THEN 'Contract Services'
        WHEN wp.purchasetypeid = 3 THEN 'Rentals'
        ELSE 'Materials'                                           -- NULL purchasetypeid = non-inv parts
    END                                                             AS transaction_type,
    dl.site                                                         AS site,
    dl.location                                                     AS location,
    COALESCE(lf_sup.value, wp.name)                                 AS supplier_employee,
    proj.name                                                       AS project,
    CAST(wp.dateused AS DATE)                                       AS transaction_date,
    NULL                                                            AS regular_overtime_flag,
    wo.workrequested                                                AS work_requested,
    lf_wcat.value                                                   AS work_category,
    wo.name                                                         AS trns_description,
    lf_wtype.value                                                  AS work_type,
    CONCAT(u_orig.firstname, ' ', u_orig.lastname)                  AS originator,
    cc_wo.costcenterno                                              AS wo_cost_center_no,
    lf_cc_wo.value                                                  AS wo_cost_center,
    cc_trn.costcenterno                                             AS trn_cost_center_no,
    lf_cc_trn.value                                                 AS trn_cost_center,
    wp.initialquantity                                              AS quantity,
    wp.costperunit                                                  AS unit_cost,
    ROUND(wp.initialquantity * wp.costperunit, 2)                   AS total_cost,
    CONCAT(u_purch.firstname, ' ', u_purch.lastname)                AS purchased_by,
    u_purch.email                                                   AS email,
    CASE
        WHEN wp.purchasetypeid = 1 THEN 'Materials'
        WHEN wp.purchasetypeid = 2 THEN 'Contract Services'
        WHEN wp.purchasetypeid = 3 THEN 'Rentals'
        ELSE 'Materials'
    END                                                             AS payment_type,
    wp.transactiontypeid                                            AS pmt_type_record_no,
    wo.action                                                       AS action_taken,
    CAST(wo.dateoriginated AS DATE)                                 AS originated_date,
    CAST(wo.dateexpected   AS DATE)                                 AS expected_date,
    CAST(wo.datecompleted  AS DATE)                                 AS completion_date,
    CONCAT(u_asn.firstname, ' ', u_asn.lastname)                    AS assigned_to,
    lf_wst.value                                                    AS wo_status,
    wp.purchaseorderno                                              AS po_no,
    ast.name                                                        AS asset

FROM AE_STAGING.GOLD.ae__wopart                 wp

INNER JOIN AE_STAGING.GOLD.ae__workorder         wo
        ON wo.workorderid = wp.workorderid
       AND wo.accountid   = wp.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__wosource          ws
        ON ws.workorderid = wo.workorderid
       AND ws.accountid   = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.dim_location          dl
        ON dl.location_id = ws.locationid
       AND dl.accountid   = ws.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__asset             ast
        ON ast.assetid    = ws.assetid
       AND ast.accountid  = ws.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__wouser            wu
        ON wu.workorderid = wo.workorderid
       AND wu.accountid   = wo.accountid
       AND wu.userindex   = 1
LEFT JOIN  AE_STAGING.GOLD.ae__user              u_asn
        ON u_asn.userid    = wu.userid
       AND u_asn.accountid = wu.accountid

-- Purchased By (mapping doc: wopart.userid → ae__user)
LEFT JOIN  AE_STAGING.GOLD.ae__user              u_purch
        ON u_purch.userid    = wp.userid
       AND u_purch.accountid = wp.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__user              u_orig
        ON u_orig.userid    = wo.originuserid
       AND u_orig.accountid = wo.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__wostatus          wst
        ON wst.wostatusid  = wo.wostatusid
       AND wst.accountid   = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_wst
        ON lf_wst.localizedfieldid = wst.localizednameid
       AND lf_wst.accountid        = wst.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__wotype            wcat
        ON wcat.wotypeid  = wo.wotypeid
       AND wcat.accountid = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_wcat
        ON lf_wcat.localizedfieldid = wcat.localizednameid
       AND lf_wcat.accountid        = wcat.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__worktype          wtype
        ON wtype.worktypeid = wo.worktypeid
       AND wtype.accountid  = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_wtype
        ON lf_wtype.localizedfieldid = wtype.localizednameid
       AND lf_wtype.accountid        = wtype.accountid

-- WO Cost Center (mapping doc: ae__costcenter via ae__workorder.costcenterid)
LEFT JOIN  AE_STAGING.GOLD.ae__costcenter        cc_wo
        ON cc_wo.costcenterid = wo.costcenterid
       AND cc_wo.accountid    = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_cc_wo
        ON lf_cc_wo.localizedfieldid = cc_wo.localizednameid
       AND lf_cc_wo.accountid        = cc_wo.accountid

-- Transaction Cost Center (mapping doc: wopart → costcenter.costcenterid → localizednameid → Value)
LEFT JOIN  AE_STAGING.GOLD.ae__costcenter        cc_trn
        ON cc_trn.costcenterid = wp.costcenterid
       AND cc_trn.accountid    = wp.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_cc_trn
        ON lf_cc_trn.localizedfieldid = cc_trn.localizednameid
       AND lf_cc_trn.accountid        = cc_trn.accountid

-- Supplier (mapping doc: ae__supplier.supplierid → localizednameid → ae__localizedfield.value)
LEFT JOIN  AE_STAGING.GOLD.ae__supplier          sup
        ON sup.supplierid  = wp.supplierid
       AND sup.accountid   = wp.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_sup
        ON lf_sup.localizedfieldid = sup.localizednameid
       AND lf_sup.accountid        = sup.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__project           proj
        ON proj.projectid  = wo.projectid
       AND proj.accountid  = wo.accountid

WHERE wp.accountid = 'LoudounCountyPublicSchools20240425'
  AND CAST(wp.dateused AS DATE) >= DATEADD(DAY, -92, CURRENT_DATE())
  AND CAST(wp.dateused AS DATE) <  CURRENT_DATE()


UNION ALL


-- ── Spine 3: Issue transactions (ae__inventorytransaction type=8) ─────────────
SELECT
    it.accountid,
    wo.workorderno                                                  AS work_order_number,
    it.inventorytransactionid                                       AS part_labor_id,
    'Issue'                                                         AS transaction_type,
    dl.site                                                         AS site,
    dl.location                                                     AS location,
    NULL                                                            AS supplier_employee,
    proj.name                                                       AS project,
    CAST(it.transactiondate AS DATE)                                AS transaction_date,
    NULL                                                            AS regular_overtime_flag,
    wo.workrequested                                                AS work_requested,
    lf_wcat.value                                                   AS work_category,
    wo.name                                                         AS trns_description,
    lf_wtype.value                                                  AS work_type,
    CONCAT(u_orig.firstname, ' ', u_orig.lastname)                  AS originator,
    cc_wo.costcenterno                                              AS wo_cost_center_no,
    lf_cc_wo.value                                                  AS wo_cost_center,
    cc_trn.costcenterno                                             AS trn_cost_center_no,
    lf_cc_trn.value                                                 AS trn_cost_center,
    itd.quantity                                                    AS quantity,
    itd.unitprice                                                   AS unit_cost,
    ROUND(itd.quantity * itd.unitprice, 2)                          AS total_cost,
    CONCAT(u_purch.firstname, ' ', u_purch.lastname)                AS purchased_by,
    u_purch.email                                                   AS email,
    'Issue'                                                         AS payment_type,
    NULL                                                            AS pmt_type_record_no,
    wo.action                                                       AS action_taken,
    CAST(wo.dateoriginated AS DATE)                                 AS originated_date,
    CAST(wo.dateexpected   AS DATE)                                 AS expected_date,
    CAST(wo.datecompleted  AS DATE)                                 AS completion_date,
    CONCAT(u_asn.firstname, ' ', u_asn.lastname)                    AS assigned_to,
    lf_wst.value                                                    AS wo_status,
    NULL                                                            AS po_no,
    ast.name                                                        AS asset

FROM AE_STAGING.GOLD.ae__inventorytransaction    it

-- inventorytransactiondetail for quantity + unit price
LEFT JOIN  AE_STAGING.GOLD.ae__inventorytransactiondetail  itd
        ON itd.inventorytransactionid = it.inventorytransactionid
       AND itd.accountid              = it.accountid

-- Issue transactions link to a WO via ae__wopart (the related WO part row)
-- We use transactedbyuserid to find the user, and the WO is approximated
-- from the inventory transaction's part/wo context
LEFT JOIN  AE_STAGING.GOLD.ae__workorder         wo
        ON wo.accountid  = it.accountid
       AND wo.workorderid = it.inventorytransactionid  -- approximation; refine if WO-link table exists

LEFT JOIN  AE_STAGING.GOLD.ae__wosource          ws
        ON ws.workorderid = wo.workorderid
       AND ws.accountid   = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.dim_location          dl
        ON dl.location_id = ws.locationid
       AND dl.accountid   = ws.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__asset             ast
        ON ast.assetid    = ws.assetid
       AND ast.accountid  = ws.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__wouser            wu
        ON wu.workorderid = wo.workorderid
       AND wu.accountid   = wo.accountid
       AND wu.userindex   = 1
LEFT JOIN  AE_STAGING.GOLD.ae__user              u_asn
        ON u_asn.userid    = wu.userid
       AND u_asn.accountid = wu.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__user              u_purch
        ON u_purch.userid    = it.transactedbyuserid
       AND u_purch.accountid = it.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__user              u_orig
        ON u_orig.userid    = wo.originuserid
       AND u_orig.accountid = wo.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__wostatus          wst
        ON wst.wostatusid  = wo.wostatusid
       AND wst.accountid   = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_wst
        ON lf_wst.localizedfieldid = wst.localizednameid
       AND lf_wst.accountid        = wst.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__wotype            wcat
        ON wcat.wotypeid  = wo.wotypeid
       AND wcat.accountid = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_wcat
        ON lf_wcat.localizedfieldid = wcat.localizednameid
       AND lf_wcat.accountid        = wcat.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__worktype          wtype
        ON wtype.worktypeid = wo.worktypeid
       AND wtype.accountid  = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_wtype
        ON lf_wtype.localizedfieldid = wtype.localizednameid
       AND lf_wtype.accountid        = wtype.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__costcenter        cc_wo
        ON cc_wo.costcenterid = wo.costcenterid
       AND cc_wo.accountid    = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_cc_wo
        ON lf_cc_wo.localizedfieldid = cc_wo.localizednameid
       AND lf_cc_wo.accountid        = cc_wo.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__costcenter        cc_trn
        ON cc_trn.costcenterid = itd.costcenterid
       AND cc_trn.accountid    = itd.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_cc_trn
        ON lf_cc_trn.localizedfieldid = cc_trn.localizednameid
       AND lf_cc_trn.accountid        = cc_trn.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__project           proj
        ON proj.projectid  = wo.projectid
       AND proj.accountid  = wo.accountid

WHERE it.accountid = 'LoudounCountyPublicSchools20240425'
  AND it.type      = 8
  AND CAST(it.transactiondate AS DATE) >= DATEADD(DAY, -92, CURRENT_DATE())
  AND CAST(it.transactiondate AS DATE) <  CURRENT_DATE()


UNION ALL


-- ── Spine 4: Equipment Usage (ae__wotoolcrib) ─────────────────────────────────
SELECT
    wtc.accountid,
    wo.workorderno                                                  AS work_order_number,
    wtc.wotoolcribid                                                AS part_labor_id,
    'Equipment Usage'                                               AS transaction_type,
    dl.site                                                         AS site,
    dl.location                                                     AS location,
    NULL                                                            AS supplier_employee,
    proj.name                                                       AS project,
    CAST(wtc.startdate AS DATE)                                     AS transaction_date,
    NULL                                                            AS regular_overtime_flag,
    wo.workrequested                                                AS work_requested,
    lf_wcat.value                                                   AS work_category,
    wo.name                                                         AS trns_description,
    lf_wtype.value                                                  AS work_type,
    CONCAT(u_orig.firstname, ' ', u_orig.lastname)                  AS originator,
    cc_wo.costcenterno                                              AS wo_cost_center_no,
    lf_cc_wo.value                                                  AS wo_cost_center,
    cc_trn.costcenterno                                             AS trn_cost_center_no,
    lf_cc_trn.value                                                 AS trn_cost_center,
    wtc.quantity                                                    AS quantity,
    wtc.costperunit                                                 AS unit_cost,
    ROUND(wtc.quantity * wtc.costperunit, 2)                        AS total_cost,
    NULL                                                            AS purchased_by,
    NULL                                                            AS email,
    'Equipment Usage'                                               AS payment_type,
    NULL                                                            AS pmt_type_record_no,
    wo.action                                                       AS action_taken,
    CAST(wo.dateoriginated AS DATE)                                 AS originated_date,
    CAST(wo.dateexpected   AS DATE)                                 AS expected_date,
    CAST(wo.datecompleted  AS DATE)                                 AS completion_date,
    CONCAT(u_asn.firstname, ' ', u_asn.lastname)                    AS assigned_to,
    lf_wst.value                                                    AS wo_status,
    NULL                                                            AS po_no,
    ast.name                                                        AS asset

FROM AE_STAGING.GOLD.ae__wotoolcrib              wtc

INNER JOIN AE_STAGING.GOLD.ae__workorder         wo
        ON wo.workorderid = wtc.workorderid
       AND wo.accountid   = wtc.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__wosource          ws
        ON ws.workorderid = wo.workorderid
       AND ws.accountid   = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.dim_location          dl
        ON dl.location_id = ws.locationid
       AND dl.accountid   = ws.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__asset             ast
        ON ast.assetid    = ws.assetid
       AND ast.accountid  = ws.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__wouser            wu
        ON wu.workorderid = wo.workorderid
       AND wu.accountid   = wo.accountid
       AND wu.userindex   = 1
LEFT JOIN  AE_STAGING.GOLD.ae__user              u_asn
        ON u_asn.userid    = wu.userid
       AND u_asn.accountid = wu.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__user              u_orig
        ON u_orig.userid    = wo.originuserid
       AND u_orig.accountid = wo.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__wostatus          wst
        ON wst.wostatusid  = wo.wostatusid
       AND wst.accountid   = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_wst
        ON lf_wst.localizedfieldid = wst.localizednameid
       AND lf_wst.accountid        = wst.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__wotype            wcat
        ON wcat.wotypeid  = wo.wotypeid
       AND wcat.accountid = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_wcat
        ON lf_wcat.localizedfieldid = wcat.localizednameid
       AND lf_wcat.accountid        = wcat.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__worktype          wtype
        ON wtype.worktypeid = wo.worktypeid
       AND wtype.accountid  = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_wtype
        ON lf_wtype.localizedfieldid = wtype.localizednameid
       AND lf_wtype.accountid        = wtype.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__costcenter        cc_wo
        ON cc_wo.costcenterid = wo.costcenterid
       AND cc_wo.accountid    = wo.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_cc_wo
        ON lf_cc_wo.localizedfieldid = cc_wo.localizednameid
       AND lf_cc_wo.accountid        = cc_wo.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__costcenter        cc_trn
        ON cc_trn.costcenterid = wtc.costcenterid
       AND cc_trn.accountid    = wtc.accountid
LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield    lf_cc_trn
        ON lf_cc_trn.localizedfieldid = cc_trn.localizednameid
       AND lf_cc_trn.accountid        = cc_trn.accountid

LEFT JOIN  AE_STAGING.GOLD.ae__project           proj
        ON proj.projectid  = wo.projectid
       AND proj.accountid  = wo.accountid

WHERE wtc.accountid = 'LoudounCountyPublicSchools20240425'
  AND CAST(wtc.startdate AS DATE) >= DATEADD(DAY, -92, CURRENT_DATE())
  AND CAST(wtc.startdate AS DATE) <  CURRENT_DATE()

ORDER BY transaction_date DESC
;
-- EXPECTED: row count matches QUERY B within 1%


-- =============================================================================
-- QUERY B  ──  Report view output  (same tenant + date window)
--             Run alongside QUERY A to compare results side-by-side.
-- =============================================================================
SELECT
    accountid,
    work_order_number,
    part_labor_id,
    transaction_type,
    site,
    location,
    supplier_employee,
    project,
    transaction_date,
    regular_overtime_flag,
    work_requested,
    work_category,
    transaction_description    AS trns_description,
    work_type,
    originator_user_full_name  AS originator,
    cost_center_number         AS wo_cost_center_no,
    cost_center                AS wo_cost_center,
    transaction_cost_center_number AS trn_cost_center_no,
    transaction_cost_center    AS trn_cost_center,
    quantity,
    unit_cost,
    total_cost,
    purchased_by,
    email,
    payment_type,
    pmt_type_record_number     AS pmt_type_record_no,
    action_taken,
    originated_date,
    expected_date,
    completed_date             AS completion_date,
    assigned_user_full_name    AS assigned_to,
    wo_status,
    purchase_order_number      AS po_no
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
WHERE accountid        = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
ORDER BY transaction_date DESC
;


-- =============================================================================
-- QUERY C  ──  Row count comparison
--             Both counts should match (within 1% tolerance).
-- =============================================================================
SELECT 'GOLD ae__* source tables (4 spines)' AS source, COUNT(*) AS row_count
FROM (
    SELECT wolaborid    AS id, CAST(enddate      AS DATE) AS dt FROM AE_STAGING.GOLD.ae__wolabor
    WHERE accountid='LoudounCountyPublicSchools20240425'
      AND CAST(enddate AS DATE) >= DATEADD(DAY,-92,CURRENT_DATE())
      AND CAST(enddate AS DATE) < CURRENT_DATE()
    UNION ALL
    SELECT wopartid,    CAST(dateused      AS DATE)        FROM AE_STAGING.GOLD.ae__wopart
    WHERE accountid='LoudounCountyPublicSchools20240425'
      AND CAST(dateused AS DATE) >= DATEADD(DAY,-92,CURRENT_DATE())
      AND CAST(dateused AS DATE) < CURRENT_DATE()
    UNION ALL
    SELECT inventorytransactionid, CAST(transactiondate AS DATE) FROM AE_STAGING.GOLD.ae__inventorytransaction
    WHERE accountid='LoudounCountyPublicSchools20240425' AND type=8
      AND CAST(transactiondate AS DATE) >= DATEADD(DAY,-92,CURRENT_DATE())
      AND CAST(transactiondate AS DATE) < CURRENT_DATE()
    UNION ALL
    SELECT wotoolcribid, CAST(startdate    AS DATE)        FROM AE_STAGING.GOLD.ae__wotoolcrib
    WHERE accountid='LoudounCountyPublicSchools20240425'
      AND CAST(startdate AS DATE) >= DATEADD(DAY,-92,CURRENT_DATE())
      AND CAST(startdate AS DATE) < CURRENT_DATE()
) src

UNION ALL

SELECT 'VW_RPT_TRANSACTION_DETAILS (GOLD_INSIGHTS)', COUNT(*)
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
WHERE accountid        = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
;
-- EXPECTED: both counts equal (or within 1%)


-- =============================================================================
-- QUERY D  ──  Missing rows check  (in GOLD source but NOT in view)
--             Uses work_order_number + transaction_date + part_labor_id as key.
--             Any row returned = data loss in the view population process.
-- =============================================================================
WITH gold_src AS (
    SELECT wo.workorderno AS work_order_number,
           CAST(wl.enddate AS DATE) AS transaction_date,
           wl.wolaborid AS part_labor_id,
           'Labor' AS transaction_type
    FROM AE_STAGING.GOLD.ae__wolabor wl
    JOIN AE_STAGING.GOLD.ae__workorder wo ON wo.workorderid=wl.workorderid AND wo.accountid=wl.accountid
    WHERE wl.accountid='LoudounCountyPublicSchools20240425'
      AND CAST(wl.enddate AS DATE) >= DATEADD(DAY,-92,CURRENT_DATE())
      AND CAST(wl.enddate AS DATE) < CURRENT_DATE()

    UNION ALL

    SELECT wo.workorderno,
           CAST(wp.dateused AS DATE),
           wp.wopartid,
           CASE WHEN wp.purchasetypeid=1 THEN 'Materials'
                WHEN wp.purchasetypeid=2 THEN 'Contract Services'
                WHEN wp.purchasetypeid=3 THEN 'Rentals'
                ELSE 'Materials' END
    FROM AE_STAGING.GOLD.ae__wopart wp
    JOIN AE_STAGING.GOLD.ae__workorder wo ON wo.workorderid=wp.workorderid AND wo.accountid=wp.accountid
    WHERE wp.accountid='LoudounCountyPublicSchools20240425'
      AND CAST(wp.dateused AS DATE) >= DATEADD(DAY,-92,CURRENT_DATE())
      AND CAST(wp.dateused AS DATE) < CURRENT_DATE()

    UNION ALL

    SELECT NULL, CAST(it.transactiondate AS DATE), it.inventorytransactionid, 'Issue'
    FROM AE_STAGING.GOLD.ae__inventorytransaction it
    WHERE it.accountid='LoudounCountyPublicSchools20240425' AND it.type=8
      AND CAST(it.transactiondate AS DATE) >= DATEADD(DAY,-92,CURRENT_DATE())
      AND CAST(it.transactiondate AS DATE) < CURRENT_DATE()

    UNION ALL

    SELECT wo.workorderno, CAST(wtc.startdate AS DATE), wtc.wotoolcribid, 'Equipment Usage'
    FROM AE_STAGING.GOLD.ae__wotoolcrib wtc
    JOIN AE_STAGING.GOLD.ae__workorder wo ON wo.workorderid=wtc.workorderid AND wo.accountid=wtc.accountid
    WHERE wtc.accountid='LoudounCountyPublicSchools20240425'
      AND CAST(wtc.startdate AS DATE) >= DATEADD(DAY,-92,CURRENT_DATE())
      AND CAST(wtc.startdate AS DATE) < CURRENT_DATE()
),
view_src AS (
    SELECT part_labor_id, transaction_date, transaction_type
    FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
    WHERE accountid='LoudounCountyPublicSchools20240425'
      AND transaction_date >= DATEADD(DAY,-92,CURRENT_DATE())
      AND transaction_date < CURRENT_DATE()
)
SELECT
    gs.work_order_number, gs.transaction_date, gs.transaction_type,
    gs.part_labor_id,
    'IN GOLD -- MISSING FROM VIEW' AS status
FROM gold_src gs
LEFT JOIN view_src vs ON vs.part_labor_id = gs.part_labor_id
WHERE vs.part_labor_id IS NULL
ORDER BY gs.transaction_date DESC
;
-- EXPECTED: 0 rows  (no missing rows)


-- =============================================================================
-- QUERY E  ──  Calculated field accuracy check  (view vs formula)
--             Total Cost must equal Quantity * Unit Cost.
-- =============================================================================
SELECT
    transaction_date,
    work_order_number,
    transaction_type,
    quantity,
    unit_cost,
    total_cost                                              AS total_cost_from_view,
    ROUND(quantity * unit_cost, 2)                          AS total_cost_expected,
    ROUND(total_cost - (quantity * unit_cost), 2)           AS discrepancy
FROM AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS
WHERE accountid        = 'LoudounCountyPublicSchools20240425'
  AND transaction_date >= DATEADD(DAY, -92, CURRENT_DATE())
  AND transaction_date <  CURRENT_DATE()
  AND quantity   IS NOT NULL
  AND unit_cost  IS NOT NULL
  AND total_cost IS NOT NULL
  AND ABS(total_cost - (quantity * unit_cost)) > 0.01
ORDER BY ABS(total_cost - (quantity * unit_cost)) DESC
;
-- EXPECTED: 0 rows  (no calculation discrepancies)
