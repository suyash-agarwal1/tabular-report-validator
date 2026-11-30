# Report Automation Suite — Master Guide

> **Single source of truth** for all Superset report validation scripts.  
> Read this first if you are new to the suite.

---

## Table of Contents

1. [What this suite does](#1-what-this-suite-does)
2. [Directory structure](#2-directory-structure)
3. [Reports at a glance](#3-reports-at-a-glance)
4. [One-time prerequisites](#4-one-time-prerequisites)
5. [Shared configuration — `.env` reference](#5-shared-configuration--env-reference)
6. [Running a script](#6-running-a-script)
7. [Understanding the output](#7-understanding-the-output)
8. [Per-report details](#8-per-report-details)
   - [BIDS-5672 — Inventory Update](#bids-5672--inventory-update)
   - [HC-3352 — Transaction Details Analysis](#hc-3352--transaction-details-analysis)
   - [HC-3329 — Meter Reading Activity](#hc-3329--meter-reading-activity)
   - [BIDS-5840 — Asset Hierarchy](#bids-5840--asset-hierarchy)
9. [Adding a new report](#9-adding-a-new-report)
10. [Troubleshooting](#10-troubleshooting)

---

## 1. What this suite does

Each script validates a **Superset embedded report** by comparing three layers of data:

```
FastAPI (JWT + RLS rules)
        │
        ▼
Superset REST API  ──────────────────────────┐
(chart data, tenant-scoped)                  │  Compare → PASS / FAIL / SKIP
        │                                    ▼
Snowflake GOLD_INSIGHTS  ──►  Excel + HTML evidence report
(view backing the report)         (saved to evidances/<story>/)
        │
Snowflake GOLD
(ae__* / ae_insights_* source tables)
```

All checks — column names, row counts, sort order, calculated fields, RLS, HTML-tag
contamination, and more — run automatically and are written to a timestamped `.xlsx`
and `.html` file that can be attached directly to the Jira story as evidence.

---

## 2. Directory structure

```
Report_Automation/
│
├── README.md                              ← YOU ARE HERE (master guide)
│
├── report_automation_script/
│   ├── .env                               ← SHARED config (globals + all reports)
│   │
│   ├── BIDS-5672_InventoryUpdate/
│   │   ├── validate_inventory_update.py
│   │   ├── create_presentation.py
│   │   ├── .env                           ← script-level config (kept for reference)
│   │   └── README.md                      ← script-specific README
│   │
│   ├── HC-3352_TransactionDetails/
│   │   ├── validate_transaction_details.py
│   │   └── .env
│   │
│   ├── HC-3329_MeterReadingActivity/
│   │   ├── validate_meter_reading_activity.py
│   │   └── .env
│   │
│   └── BIDS-5840_AssetHierarchy/
│       ├── validate_asset_hierarchy.py
│       ├── discover_ids.py
│       └── .env
│
├── supporting documents/
│   ├── BIDS-5672_InventoryUpdate/         ← SQL queries + approach deck
│   ├── HC-3352_TransactionDetails/
│   ├── HC-3329_MeterReadingActivity/
│   └── BIDS-5840_AssetHierarchy/
│
└── evidances/
    ├── BIDS-5672_InventoryUpdate/         ← output files auto-saved here
    ├── HC-3352_TransactionDetails/
    ├── HC-3329_MeterReadingActivity/
    └── BIDS-5840_AssetHierarchy/
```

> Output folders are created automatically on first run if they do not exist.

---

## 3. Reports at a glance

| Story | Report name | Script | Key config |
|---|---|---|---|
| BIDS-5672 | Inventory Update | `validate_inventory_update.py` | 15 TCs, 92-day window, 4 RLS date ranges |
| HC-3352 | Transaction Details Analysis | `validate_transaction_details.py` | 14 TCs, 92-day window, 4 RLS date ranges |
| HC-3329 | Meter Reading Activity | `validate_meter_reading_activity.py` | 14 TCs, 92-day window, 4 RLS date ranges |
| BIDS-5840 | Asset Hierarchy | `validate_asset_hierarchy.py` | 19 TCs, no date filter, RLS leakage check |
| HC-3351 | Labor Time vs Cost | `validate_labor_time_cost.py` | 20 dashboard TCs + 14 drill-through TCs, 92-day window, chart data vs Snowflake, 4 RLS date ranges |

---

## 4. One-time prerequisites

### Python

Python **3.9 or later** is required (tested on 3.14).

```bash
python --version
```

### Install dependencies (one command, works for all scripts)

```bash
pip install pandas snowflake-connector-python requests python-dotenv openpyxl urllib3
```

Verified working versions:

| Package | Tested version |
|---|---|
| pandas | 3.0.3 |
| snowflake-connector-python | 4.5.0 |
| requests | 2.34.2 |
| python-dotenv | 1.2.2 |
| openpyxl | 3.1.5 |
| urllib3 | 2.7.0 |

### Network / VPN access

All three endpoints below must be reachable. Connect to **VPN** before running any script.

| Endpoint | Used for |
|---|---|
| `superset-staging.brightlysoftware.dev` | Superset REST API |
| `bi-superset-fastapi.datacloud.staging.us-east.private.brightlysoftware.dev` | FastAPI guest token (RLS) |
| `dudesolutionsuseast.us-east-1.snowflakecomputing.com` | Snowflake queries |

---

## 5. Shared configuration — `.env` reference

The file `report_automation_script/.env` is the **single source of truth** for all
credentials and report settings. It is split into two groups.

### Group 1 — Global credentials *(shared across every report)*

> Change these only when infrastructure or service-account details change.

| Variable | What it controls |
|---|---|
| `SNOWFLAKE_ACCOUNT` | Snowflake account identifier |
| `SNOWFLAKE_USER` | Snowflake service account |
| `SNOWFLAKE_PASSWORD` | Snowflake PAT — **refresh this when expired** (starts with `eyJ`) |
| `SNOWFLAKE_WAREHOUSE` | Compute warehouse |
| `SNOWFLAKE_DATABASE` | Database (`AE_STAGING`) |
| `SNOWFLAKE_SCHEMA` | Schema (`GOLD_INSIGHTS`) |
| `SNOWFLAKE_ROLE` | Query role |
| `SUPERSET_BASE_URL` | Superset staging URL |
| `SUPERSET_USER` | Superset service account for REST API |
| `SUPERSET_PASS` | Superset service account password |
| `FASTAPI_TOKEN_URL` | FastAPI guest-token endpoint |
| `FASTAPI_USER_ID` | User ID for RLS-scoped guest token |
| `FASTAPI_PRODUCT` | Product identifier (`AE`) |

#### How to refresh the Snowflake PAT

The PAT expires periodically. When you see `Invalid OAuth access token`:

1. Open [app.snowflake.com](https://app.snowflake.com) → log in as `SVC_AE_SUPERSET_ST`
2. Top-right → **Profile → Programmatic Access Tokens → Generate new token**
3. Copy the new token (starts with `eyJ…`)
4. Paste it as `SNOWFLAKE_PASSWORD` in the shared `.env`
5. Also update `SNOWFLAKE_PASSWORD` in each script's individual `.env`

---

### Group 2 — Report-specific settings *(one section per report)*

Each report's variables are prefixed with its story number to avoid name collisions.
The individual script `.env` files (inside each script folder) use the same values
without a prefix — they are kept in sync manually.

> **Quick update workflow:** edit the matching section in the shared `.env` → copy the
> changed values into the script's own `.env` → run the script.

#### BIDS-5672 — Inventory Update

| Variable | Value / purpose |
|---|---|
| `BIDS5672_EVIDENCE_DIR` | Output folder for `.xlsx` / `.html` evidence |
| `BIDS5672_TENANT_ID` | `LoudounCountyPublicSchools20240425` |
| `BIDS5672_DAYS_BACK` | `92` — look-back window in days |
| `BIDS5672_SF_VIEW` | `vw_rpt_inventory_update` |
| `BIDS5672_DASHBOARD_ID` | `37` |
| `BIDS5672_CHART_ID` | `71` |
| `BIDS5672_DATASOURCE_ID` | `34` |
| `BIDS5672_FASTAPI_DASHBOARD_ID` | `37565ef6-ddab-4df4-9726-8887673e1139` |
| `BIDS5672_RLS_DATE_RANGES` | JSON array of `{label, from, to}` for TC-14 |

#### HC-3352 — Transaction Details Analysis

| Variable | Value / purpose |
|---|---|
| `HC3352_EVIDENCE_DIR` | Output folder |
| `HC3352_TENANT_ID` | `LoudounCountyPublicSchools20240425` |
| `HC3352_DAYS_BACK` | `92` |
| `HC3352_SF_VIEW` | `VW_RPT_TRANSACTION_DETAILS` |
| `HC3352_DASHBOARD_ID` | `6` |
| `HC3352_CHART_ID` | `4` |
| `HC3352_DATASOURCE_ID` | `5` |
| `HC3352_FASTAPI_DASHBOARD_ID` | `fca90b6c-0376-487e-8f12-f0fe7fb7eb14` |
| `HC3352_RLS_DATE_RANGES` | JSON array of `{label, from, to}` for TC-13 |

#### HC-3329 — Meter Reading Activity

| Variable | Value / purpose |
|---|---|
| `HC3329_EVIDENCE_DIR` | Output folder |
| `HC3329_TENANT_ID` | `LoudounCountyPublicSchools20240425` |
| `HC3329_DAYS_BACK` | `92` |
| `HC3329_SF_VIEW` | `vw_rpt_meter_reading_activity` |
| `HC3329_DASHBOARD_ID` | `50` |
| `HC3329_CHART_ID` | `79` |
| `HC3329_DATASOURCE_ID` | `42` |
| `HC3329_FASTAPI_DASHBOARD_ID` | `c7008732-d1a7-4097-93bd-82d11a1296ed` |
| `HC3329_RLS_DATE_RANGES` | JSON array of `{label, from, to}` for TC-13 |

#### BIDS-5840 — Asset Hierarchy

| Variable | Value / purpose |
|---|---|
| `BIDS5840_EVIDENCE_DIR` | Output folder |
| `BIDS5840_TENANT_ID` | `LoudounCountyPublicSchools20240425` |
| `BIDS5840_SF_VIEW` | `vw_rpt_asset_hierarchy` |
| `BIDS5840_DASHBOARD_ID` | `102` |
| `BIDS5840_CHART_ID` | `203` |
| `BIDS5840_DATASOURCE_ID` | `115` |
| `BIDS5840_FASTAPI_DASHBOARD_ID` | `a8215992-3c50-4a1d-ab70-6ced43dd936c` |
| `BIDS5840_TRENDS_CHART_ID` | `199` (second tab — Trend Analysis) |
| `BIDS5840_TRENDS_DATASOURCE_ID` | `115` |
| `BIDS5840_RLS_DATE_RANGES` | Leave blank; no date filter on hierarchy |

#### RLS_DATE_RANGES format

```env
# Must be on a single line. "from" inclusive, "to" exclusive (< to).
BIDS5672_RLS_DATE_RANGES=[{"label":"Last 7 days","from":"2026-06-19","to":"2026-06-26"},{"label":"Last 30 days","from":"2026-05-27","to":"2026-06-26"},{"label":"Last 60 days","from":"2026-04-27","to":"2026-06-26"},{"label":"Last 92 days","from":"2026-03-26","to":"2026-06-26"}]
```

Each entry produces one RLS comparison sheet in the output. Update dates before each run.

---

## 6. Running a script

### Step 1 — Update the shared `.env`

Open `report_automation_script/.env` and verify:
- `SNOWFLAKE_PASSWORD` is a valid (non-expired) PAT
- `RLS_DATE_RANGES` dates are current for the report you are running

Copy changed global values to the script's own `.env` inside its folder.

### Step 2 — `cd` into the script folder

```bash
# BIDS-5672
cd "C:\Users\z0053xxb\Desktop\Report_Automation\report_automation_script\BIDS-5672_InventoryUpdate"

# HC-3352
cd "C:\Users\z0053xxb\Desktop\Report_Automation\report_automation_script\HC-3352_TransactionDetails"

# HC-3329
cd "C:\Users\z0053xxb\Desktop\Report_Automation\report_automation_script\HC-3329_MeterReadingActivity"

# BIDS-5840
cd "C:\Users\z0053xxb\Desktop\Report_Automation\report_automation_script\BIDS-5840_AssetHierarchy"
```

### Step 3 — Smoke test (connectivity check)

```bash
python validate_<script_name>.py --only TC-00
```

All connectivity checks should show `[PASS]`. If any fail, resolve them before the full run.

### Step 4 — Full validation run

```bash
python validate_<script_name>.py
```

### Step 5 — Open the output

Results are saved to `evidances/<story>/` as a timestamped `.xlsx` and `.html`.
Open either in Excel / any browser to review pass/fail results.

### Run a single test case

```bash
python validate_<script_name>.py --only TC-13
python validate_<script_name>.py --only TC-14
```

---

## 7. Understanding the output

### Output file naming

```
<STORY>_<YYYYMMDD_HHMMSS>.xlsx
<STORY>_<YYYYMMDD_HHMMSS>.html
```

Example: `BIDS-5672_InventoryUpdate_20260630_141311.xlsx`

### Common sheet layout (all scripts)

| Sheet | Contents |
|---|---|
| Run Summary | Run metadata, connection status, overall PASS / FAIL / SKIP counts + duration |
| Test Results | All TCs — colour-coded, one row per test |
| Superset API Data | Raw rows from the chart API |
| Gold Insights | Raw rows from the Snowflake view |
| Gold Schema Data | Raw rows from GOLD `ae__*` / `ae_insights_*` source tables |
| API vs Gold Insights | Side-by-side comparison (EXACT() formulas per cell) |
| GOLD vs Gold Insights | Source tables vs view comparison |
| TC-XX Filter Analysis | Filter value × date-window counts |
| TC-XX RLS Validation | JWT clause + scope + leakage results |
| RLS `<label>` | One sheet per `RLS_DATE_RANGES` entry |
| TC-XX HTML Tag Check | Contaminated cell detail |

### Colour coding

| Colour | Meaning |
|---|---|
| 🟢 Green | PASS |
| 🔴 Red | FAIL |
| 🟡 Amber | SKIP (Snowflake unavailable) or contaminated cells (HTML tag check) |

---

## 8. Per-report details

---

### BIDS-5672 — Inventory Update

- **Script:** `validate_inventory_update.py`
- **Snowflake view:** `vw_rpt_inventory_update`
- **Dashboard ID:** 37 · **Chart ID:** 71
- **Columns validated:** 12
- **Date window:** 92 days

#### Test cases

| TC | Name | What it checks |
|---|---|---|
| TC-00 | FastAPI guest token | JWT obtained; ACCOUNTID + SITE_IDs + USER_ID in RLS clause |
| TC-00b | Superset API auth + data | Login, chart data fetch, row count |
| TC-00c | Chart sort config | `order_by_cols = TRANSACTION_DATE DESC` configured on chart |
| TC-01 | Column names | All 12 expected columns present |
| TC-02 | Column order | Columns in correct display order |
| TC-03 | Row count | API vs Snowflake within 1% tolerance |
| TC-04 | Row-level spot-check | First 200 rows: key field values match source |
| TC-05a | Default sort (API) | Rows ordered by Transaction Date DESC |
| TC-05b | Sort match | Top-20 dates: API == Snowflake (DESC) |
| TC-06 | Required non-null | Transaction Date, Type, Part Name, Qty Before/After |
| TC-07 | Numeric format | Qty, Adjusted, Unit Cost, Total parseable as numbers |
| TC-08 | Adjusted calculation | Adjusted = Qty After − Qty Before |
| TC-09 | Transaction Total calc | Trn. Total = Adjusted × Unit Cost |
| TC-10 | Date filter range | All rows within requested date window |
| TC-11 | Filter values | Distinct Part Names across 7d / 30d / 60d / 92d windows |
| TC-12 | Multi-window counts | Row counts: API vs Snowflake for all 4 date windows |
| TC-13a | Layer-2 row count | GOLD source row count = view row count |
| TC-13b | Layer-2 missing rows | No rows in source absent from view |
| TC-13c | Layer-2 field values | Column values match source tables vs view |
| TC-14a | RLS clause present | ACCOUNTID + SITE_ID IN (…) + USER_ID in JWT |
| TC-14b | RLS in-scope count | RLS-filtered API rows == Snowflake (per date range) |
| TC-14c | RLS no leakage | 0 rows outside JWT-allowed SITE_IDs / USER_ID |
| TC-15a | HTML tags — API | No tags in Note, Description, Part Name, Unit of Measure |
| TC-15b | HTML tags — Gold Insights | Same check on view data |

---

### HC-3352 — Transaction Details Analysis

- **Script:** `validate_transaction_details.py`
- **Snowflake view:** `VW_RPT_TRANSACTION_DETAILS`
- **Dashboard ID:** 6 · **Chart ID:** 4
- **Columns validated:** 32
- **Date window:** 92 days

#### Test cases

| TC | Name | What it checks |
|---|---|---|
| TC-01 | Column names | All 32 expected columns present |
| TC-02 | Column order | Correct display order |
| TC-03 | Row count | API vs Snowflake within 1% |
| TC-04 | Row-level spot-check | First 200 rows: key fields match |
| TC-05a | Default sort (API) | Transaction Date DESC |
| TC-05b | Sort order match | Top-20 Transaction Dates: API == Snowflake |
| TC-06 | Required non-null | Transaction Date, Type, Work Order #, Qty, Total Cost |
| TC-07 | Numeric format | Quantity, Unit Cost, Total Cost parseable |
| TC-08 | Total Cost calc | Total Cost = Quantity × Unit Cost |
| TC-09 | Date filter range | All rows within 92-day window |
| TC-10 | Filter values | Distinct Transaction Types across 4 date windows |
| TC-11 | Date-window counts | Row counts: API vs Snowflake for 7d / 30d / 60d / 92d |
| TC-12 | Layer-2 validation | GOLD source tables vs GOLD_INSIGHTS view |
| TC-13 | RLS validation | JWT clause + data scope + leakage check |
| TC-14 | HTML tag check | No HTML/XML tags in free-text columns |

---

### HC-3329 — Meter Reading Activity

- **Script:** `validate_meter_reading_activity.py`
- **Snowflake view:** `vw_rpt_meter_reading_activity`
- **Dashboard ID:** 50 · **Chart ID:** 79
- **Columns validated:** 9
- **Date window:** 92 days

#### Test cases

| TC | Name | What it checks |
|---|---|---|
| TC-01 | Column names | All 9 expected columns present |
| TC-02 | Column order | Correct display order |
| TC-03 | Row count | API vs Snowflake within 1% |
| TC-04 | Row-level spot-check | First 200 rows: key fields match |
| TC-05a | Default sort (API) | Reading Date/Time DESC |
| TC-05b | Sort order match | Top-20 Reading Dates: API == Snowflake |
| TC-06 | Required non-null | Reading Date, Meter Title, Reading Type, Value, Asset Number |
| TC-07 | Numeric format | Meter Reading Value parseable |
| TC-08 | Rounding check | Meter Reading Value = ROUND(valueread, 2) |
| TC-09 | Date filter range | All rows within 92-day window |
| TC-10 | Filter values | Distinct Meter Title + Reading Type across 4 date windows |
| TC-11 | Date-window counts | Row counts: API vs Snowflake for 7d / 30d / 60d / 92d |
| TC-12 | Layer-2 validation | GOLD source tables vs GOLD_INSIGHTS model |
| TC-13 | RLS validation | JWT clause + data scope + leakage check |
| TC-14 | HTML tag check | No HTML/XML tags in Asset Number, Name, User, Meter Title |

---

### BIDS-5840 — Asset Hierarchy

- **Script:** `validate_asset_hierarchy.py`
- **Snowflake view:** `vw_rpt_asset_hierarchy`
- **Dashboard ID:** 102 · **Chart IDs:** 203 (hierarchy), 199 (Trend Analysis tab)
- **Columns validated:** 31
- **Date window:** None (full hierarchy; cost data spans up to 3 years)

#### Test cases

| TC | Name | What it checks |
|---|---|---|
| TC-01 | Column names | All 31 expected columns present |
| TC-02 | Column order | Correct display order |
| TC-03 | Row count | API vs Snowflake total (1% tolerance, no date filter) |
| TC-04 | Row-level spot-check | First 200 rows: key fields match (sorted multi-set) |
| TC-05 | Default sort | Asset Name A → Z (alphabetical ascending) |
| TC-06 | Required non-null | ASSET_NUMBER, ASSET have no nulls |
| TC-07 | Numeric format | Cost / metric columns parseable |
| TC-08 | Total cost check | TOTAL_COST ≥ LABOR_COST + PART_COST |
| TC-09 | Tenant scoping | All API rows belong to configured ACCOUNTID |
| TC-10 | Filter values | Distinct ASSET_NUMBER, LOCATION, CATEGORY in API match Snowflake |
| TC-11 | Aggregate breakdown | Assets per CATEGORY and LOCATION: API GROUP BY == Snowflake GROUP BY |
| TC-12 | Layer-2 validation | `ae_insights_dim_*` + `ae_insights_rpt_asset_cost` vs hierarchy view |
| TC-13 | RLS validation | JWT clause + data scope + leakage check |
| TC-14 | HTML tag check | No HTML/XML tags in text columns |
| TC-15 | Filter presence | Asset Name, Location, Category filters configured in dashboard |
| TC-16 | Cascading filter | Category selection narrows Location values correctly |
| TC-17 | Dashboard inventory | All expected chart panels present on both pages |
| TC-18 | Hierarchy integrity | Every PARENT_ASSET_NUMBER resolves to an ASSET_NUMBER; no cycles |
| TC-19 | Hierarchy depth | ASSET_HIERARCHY_LEVEL_N columns consistent with parent-child depth |

---

### HC-3351 — Labor Time vs Cost

- **Script:** `validate_labor_time_cost.py`
- **Snowflake view:** `ae_insights_rpt_labor_time_vs_cost`
- **Dashboard:** auto-discovered via title `Labor Time vs Cost` · **Date window:** 92 days
- **Columns validated:** 22 (Required columns from HC-3351 mapping sheet)
- **Structure:** Dashboard (Users / Department / Category tabs) + drill-through tabular report in one script

#### Dashboard test cases (TC-01 to TC-20)

| TC | Name | What it checks |
|---|---|---|
| TC-01 | Column names | All 22 expected columns present |
| TC-02 | Column order | Correct display order from mapping sheet |
| TC-03 | Row count | API vs Snowflake, 1% tolerance |
| TC-04 | Row-level spot-check | First 200 rows: key fields match Snowflake |
| TC-05 | Default sort | END_DATE DESC (most recent first) |
| TC-06 | Required non-null | Labor ID, User, Start Date, End Date, Hours |
| TC-07 | Numeric format | Hours and cost columns parseable |
| TC-08 | Calculated fields | labor_total_cost ≥ 0; total_cost consistency |
| TC-09 | Tenant scoping | All API rows belong to configured ACCOUNTID |
| TC-10 | KPI card values | Total Hours, Total Cost, WO Count, User Count vs Snowflake |
| TC-11 | KPI card links | Each KPI card has a drill-through link configured |
| TC-12 | Chart data vs Snowflake | Bar/pie/line charts: aggregated API values match Snowflake GROUP BY (auto-discovered from chart params) |
| TC-13 | Filter values | Distinct User, Dept, Work Category, Site, WO Status: API vs Snowflake |
| TC-14 | Aggregate breakdown | Labor record counts per Dept / User / Work Category: API vs Snowflake |
| TC-15 | Filter presence | All Jira-required filters present in dashboard metadata (driven by `HC3351_EXPECTED_FILTERS` in .env) |
| TC-16 | Cascading filters | Department filter narrows User values correctly (driven by `HC3351_CASCADE_PAIRS`) |
| TC-17 | Layer-2 validation | GOLD ae__* source reconstruction vs ae_insights_rpt_labor_time_vs_cost |
| TC-18 | Dashboard inventory | Dashboard loads; all charts listed with viz type |
| TC-19 | RLS validation | JWT clause + data scope + leakage check |
| TC-20 | HTML tag check | No HTML/XML tags in Action Taken, Work Requested, Description, User columns |

#### Drill-through test cases (TC-01-DT to TC-14-DT)

| TC | Name |
|---|---|
| TC-01-DT | Column names |
| TC-02-DT | Column order |
| TC-03-DT | Row count vs Snowflake |
| TC-04-DT | Row-level spot-check |
| TC-09-DT | Date filter range |
| TC-10-DT | Filter values per date window |
| TC-11-DT | Date-window row counts (7d/30d/60d/92d) |
| TC-12-DT | Layer-2 validation |
| TC-13-DT | RLS validation |
| TC-14-DT | HTML tag check |

#### Evidence sheets produced

| Sheet | Contents |
|---|---|
| Run Summary | Metadata, connection status, totals |
| Test Results | All TCs colour-coded PASS/FAIL/SKIP |
| API Data | Raw dashboard API rows |
| API Data — DT | Raw drill-through API rows |
| Gold Insights | Snowflake view rows (dashboard) |
| Gold Insights — DT | Snowflake view rows (drill-through) |
| Gold Schema Data | Raw GOLD ae__* source rows (dashboard Layer-2) |
| Gold Schema Data — DT | Raw GOLD ae__* source rows (drill-through Layer-2) |
| API vs GI | Side-by-side EXACT() comparison (dashboard) |
| API vs GI — DT | Side-by-side EXACT() comparison (drill-through) |
| GOLD vs Gold Insights | GOLD source vs view comparison (dashboard) |
| GOLD vs Gold Insights — DT | GOLD source vs view comparison (drill-through) |
| TC-10 KPI Totals | KPI card values vs Snowflake |
| TC-12 Chart Data | Per-chart aggregate comparison vs Snowflake GROUP BY |
| TC-13 Filter Analysis | Distinct filter value counts: API vs Snowflake |
| TC-14 Aggregate Breakdown | GROUP BY counts per tab |
| TC-15 Filter Presence | Expected vs found filters in dashboard metadata |
| TC-16 Cascading Filters | Parent→child filter narrowing detail |
| TC-18 Dashboard Inventory | All charts with viz type and status |
| TC-19 RLS Validation | JWT + scope + leakage |
| RLS `<label>` | One sheet per RLS date range |
| TC-20 HTML Tag Check | Contaminated cells detail |
| TC-10-DT Filter Analysis | Drill-through filter counts per date window |
| TC-13-DT RLS Validation | Drill-through RLS |
| RLS DT `<label>` | Drill-through RLS per date range |
| TC-14-DT HTML Tag Check | Drill-through HTML tag check |

---

## 9. Adding a new report

Follow these steps to add a fifth (or later) report to the suite.

### Step 1 — Create the script folder

```
report_automation_script/<STORY_ID>_<ReportName>/
├── validate_<report_name>.py   ← copy nearest existing script and adapt
└── .env                        ← copy shared .env global section + add REPORT_* vars
```

### Step 2 — Add a section to the shared `.env`

In `report_automation_script/.env`, append a new section:

```env
# ─────────────────────────────────────────────────────────────────────────────
# REPORT: <STORY_ID> — <Report Name>
# ─────────────────────────────────────────────────────────────────────────────
<STORYID>_EVIDENCE_DIR=C:/Users/z0053xxb/Desktop/Report_Automation/evidances/<STORY_ID>_<ReportName>
<STORYID>_TENANT_ID=LoudounCountyPublicSchools20240425
<STORYID>_DAYS_BACK=92
<STORYID>_SF_VIEW=<snowflake_view_name>
<STORYID>_DASHBOARD_ID=<id>
<STORYID>_CHART_ID=<id>
<STORYID>_DATASOURCE_ID=<id>
<STORYID>_FASTAPI_DASHBOARD_ID=<uuid>
<STORYID>_RLS_DATE_RANGES=[{"label":"Last 7 days","from":"YYYY-MM-DD","to":"YYYY-MM-DD"},...]
```

Prefix convention: strip the `-` from the story ID → `HC3352`, `BIDS5672`, etc.

### Step 3 — Create the output folder

The script creates it automatically on first run, but you can also create it manually:
```
evidances/<STORY_ID>_<ReportName>/
```

### Step 4 — Create the supporting documents folder

```
supporting documents/<STORY_ID>_<ReportName>/
├── <STORY_ID>_<ReportName>_sql.sql
└── <STORY_ID>_<ReportName>_view_test_sql.sql
```

### Step 5 — Update this README

Add a row to the [Reports at a glance](#3-reports-at-a-glance) table and a section
under [Per-report details](#8-per-report-details).

---

## 10. Troubleshooting

### `Invalid OAuth access token`
**Cause:** `SNOWFLAKE_PASSWORD` (PAT) has expired.  
**Fix:** Generate a new PAT (see [Refresh the Snowflake PAT](#how-to-refresh-the-snowflake-pat)) and update both the shared `.env` and the script's `.env`.

---

### `Incoming request with IP … is not allowed to access Snowflake`
**Cause:** Your machine's IP is not whitelisted in Snowflake's network policy.  
**Fix:** Connect to VPN, or ask your Snowflake admin to whitelist your IP.

---

### `EmbeddedDashboard not found` (FastAPI 400)
**Cause:** `REPORT_FASTAPI_DASHBOARD_ID` UUID is wrong for the current environment.  
**Fix:** Confirm the correct UUID with the team. Run `discover_ids.py` if available.

---

### `Chart data fetch failed 400` or `422 Signature verification failed`
**Cause:** `SUPERSET_USER` / `SUPERSET_PASS` are wrong or expired.  
**Fix:** Confirm credentials with the team and update both `.env` files.

---

### `SUPERSET_USER / SUPERSET_PASS not set`
**Cause:** These values are missing or blank in the script's `.env`.  
**Fix:** Copy them from the shared `.env` global section into the script's `.env`.

---

### TC-03 / TC-04 show SKIP (not FAIL)
**Cause:** Snowflake connection failed — these TCs require Snowflake.  
**Fix:** Resolve the Snowflake connection first, then re-run.

---

### Output files not appearing in the expected folder
**Cause:** `EVIDENCE_DIR` points to a path that doesn't exist or has a typo.  
**Fix:** Use an absolute path with forward slashes. The folder is created automatically,
but its **parent** directory must already exist.

---

### All checks show SKIP
**Cause:** Running `--only TC-XX` with a TC that requires Snowflake when Snowflake is
unavailable.  
**Fix:** Run `--only TC-00` first to confirm API connectivity, then troubleshoot Snowflake separately.

---

## Quick-start checklist

```
[ ] Python 3.9+ installed
[ ] pip install pandas snowflake-connector-python requests python-dotenv openpyxl urllib3
[ ] VPN connected
[ ] Open report_automation_script/.env
      → SNOWFLAKE_PASSWORD is a valid (non-expired) PAT
      → RLS_DATE_RANGES dates are current
[ ] Copy updated global values to the script's individual .env
[ ] cd into the script folder
[ ] python validate_<script>.py --only TC-00    ← smoke test
[ ] python validate_<script>.py                 ← full run
[ ] Open the .xlsx or .html from evidances/<story>/ to review results
```
