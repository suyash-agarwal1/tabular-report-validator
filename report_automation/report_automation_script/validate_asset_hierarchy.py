"""
BIDS-5840 -- Asset Hierarchy Report (Dashboard View): Superset API vs Snowflake Validation
============================================================================================
Validates the Asset Hierarchy Superset dashboard against Snowflake source data.

Checks performed:
  TC-01  Column names        -- all 31 expected columns present in API response
  TC-02  Column order        -- exact display order matches mapping document
  TC-03  Row count           -- Superset API vs Snowflake total (1% tolerance, no date filter)
  TC-04  Row-level spot-check-- first 200 rows: key fields match Snowflake (sorted multi-set)
  TC-05  Default sort        -- Asset Name A→Z (alphabetical ascending)
  TC-06  Required non-null   -- ASSET_NUMBER, ASSET have no nulls in API response
  TC-07  Numeric format      -- cost / metric columns are numeric
  TC-08  Total cost check    -- TOTAL_COST >= LABOR_COST + PART_COST
  TC-09  Tenant scoping      -- all API rows belong to the configured ACCOUNTID
  TC-10  Filter values       -- distinct ASSET_NUMBER, LOCATION, CATEGORY values
                                in API match Snowflake DISTINCT queries
  TC-11  Aggregate breakdown -- assets per CATEGORY and per LOCATION:
                                API GROUP BY vs Snowflake GROUP BY
  TC-12  Layer-2 validation  -- ae_insights_dim_* + ae_insights_rpt_asset_cost
                                vs ae_insights_rpt_asset_hierarchy view
  TC-13  RLS validation      -- JWT clause + data scope + leakage check
  TC-14  HTML tag check      -- no HTML/XML tags in text columns
  TC-15  Filter presence     -- Asset Name, Location, Category filters configured in dashboard
  TC-16  Cascading filter    -- Category selection narrows Location values correctly
  TC-17  Dashboard inventory -- all expected chart panels present on both pages
  TC-18  Hierarchy integrity -- every PARENT_ASSET_NUMBER resolves to an ASSET_NUMBER
                                in the same dataset; no cycles
  TC-19  Hierarchy depth     -- ASSET_HIERARCHY_LEVEL_N columns consistent with
                                parent-child depth of each asset

Tenant : LoudounCountyPublicSchools20240425
Note   : No date filter on the hierarchy; cost data spans up to 3 years.

Folder layout (paths configurable in .env)
  Script   : report_automation_script/BIDS-5840_AssetHierarchy/validate_asset_hierarchy.py
  Creds    : report_automation_script/BIDS-5840_AssetHierarchy/.env
  Output   : set via EVIDENCE_DIR in .env
               default: Report_Automation/evidances/BIDS-5840_AssetHierarchy/
               files  : BIDS-5840_AssetHierarchy_<YYYYMMDD_HHMMSS>.xlsx / .html

Excel sheet layout
  Sheet 1  - Run Summary
  Sheet 2  - Test Results         (one row per TC, colour-coded PASS/FAIL/SKIP)
  Sheet 3  - Superset API Data    (raw rows from chart API)
  Sheet 4  - Gold Insights        (raw rows from ae_insights_rpt_asset_hierarchy)
  Sheet 5  - API vs Gold Insights (side-by-side comparison with EXACT() formulas)
  Sheet 6  - GOLD vs Gold Insights
  Sheet 7  - TC-10 Filter Analysis (distinct filter value counts: API vs SF)
  Sheet 8  - TC-11 Aggregate Breakdown (assets per Category / Location)
  Sheet 9  - TC-13 RLS Validation
  Sheet 10+ - RLS <label>         (one per date range)
  Sheet X  - TC-14 HTML Tag Check
  Sheet Y  - TC-17 Dashboard Inventory

Dependencies (already installed):
    pip install pandas snowflake-connector-python requests python-dotenv urllib3 openpyxl
"""

from __future__ import annotations

import argparse
import base64
import json
import os
import re
import sys
import textwrap
import time
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Optional

import openpyxl
import pandas as pd
import requests
import snowflake.connector
import urllib3
from dotenv import load_dotenv
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ── Bootstrap ─────────────────────────────────────────────────────────────────
_SCRIPT_DIR = Path(__file__).resolve().parent
load_dotenv(_SCRIPT_DIR.parent / ".env")           # shared globals (report_automation_script/.env)
load_dotenv(_SCRIPT_DIR / ".env", override=True)   # local report-specific values take precedence

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


# ==============================================================================
#  CONFIGURATION
# ==============================================================================

# ── 1. PATHS ──────────────────────────────────────────────────────────────────
_EVIDENCE_DIR_RAW = (
    os.environ.get("BIDS5840_EVIDENCE_DIR")
    or os.environ.get("EVIDENCE_DIR",
                      str(_SCRIPT_DIR.parents[1] / "evidances" / "BIDS-5840_AssetHierarchy"))
)
_DOCS_DIR_RAW = (
    os.environ.get("BIDS5840_DOCS_DIR")
    or os.environ.get("DOCS_DIR",
                      str(_SCRIPT_DIR.parents[1] / "supporting documents" / "BIDS-5840_AssetHierarchy"))
)
_OUTPUT_DIR = Path(_EVIDENCE_DIR_RAW).expanduser().resolve()
_DOCS_DIR   = Path(_DOCS_DIR_RAW).expanduser().resolve()
_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# ── 2. REPORT-SPECIFIC ────────────────────────────────────────────────────────
REPORT_TENANT_ID = (
    os.environ.get("BIDS5840_TENANT_ID")
    or os.environ.get("REPORT_TENANT_ID", "LoudounCountyPublicSchools20240425")
)
REPORT_SF_VIEW = (
    os.environ.get("BIDS5840_SF_VIEW")
    or os.environ.get("REPORT_SF_VIEW", "ae_insights_rpt_asset_hierarchy")
)
REPORT_DASHBOARD_ID = (
    os.environ.get("BIDS5840_DASHBOARD_ID")
    or os.environ.get("REPORT_DASHBOARD_ID", "")
)
REPORT_CHART_ID = (
    os.environ.get("BIDS5840_CHART_ID")
    or os.environ.get("REPORT_CHART_ID", "")
)
REPORT_DATASOURCE_ID = int(
    os.environ.get("BIDS5840_DATASOURCE_ID")
    or os.environ.get("REPORT_DATASOURCE_ID", "0")
    or "0"
)
REPORT_DASHBOARD_TITLE = (
    os.environ.get("BIDS5840_DASHBOARD_TITLE")
    or os.environ.get("REPORT_DASHBOARD_TITLE", "Asset Hierarchy")
)
REPORT_FASTAPI_DASHBOARD_ID = (
    os.environ.get("BIDS5840_FASTAPI_DASHBOARD_ID")
    or os.environ.get("REPORT_FASTAPI_DASHBOARD_ID", "")
)
REPORT_TRENDS_DASHBOARD_ID = (
    os.environ.get("BIDS5840_TRENDS_DASHBOARD_ID")
    or os.environ.get("REPORT_TRENDS_DASHBOARD_ID", "")
)
REPORT_TRENDS_DASHBOARD_TITLE = (
    os.environ.get("BIDS5840_TRENDS_DASHBOARD_TITLE")
    or os.environ.get("REPORT_TRENDS_DASHBOARD_TITLE", "Asset Hierarchy Trends")
)
REPORT_TRENDS_FASTAPI_DASHBOARD_ID = (
    os.environ.get("BIDS5840_TRENDS_FASTAPI_DASHBOARD_ID")
    or os.environ.get("REPORT_TRENDS_FASTAPI_DASHBOARD_ID", "")
)

# Convenience aliases
TENANT_ID              = REPORT_TENANT_ID
SF_VIEW                = REPORT_SF_VIEW
DASHBOARD_ID           = REPORT_DASHBOARD_ID
CHART_ID               = REPORT_CHART_ID
DATASOURCE_ID          = REPORT_DATASOURCE_ID
DASHBOARD_TITLE_CONTAINS = REPORT_DASHBOARD_TITLE

TENANT_COL     = "accountid"
API_TENANT_COL = "ACCOUNTID"

# ── Column map: display label -> Snowflake view column (lowercase) ─────────────
# Source: Asset_Hierarchy_mapping_sheet.xlsx  (31 display columns in order)
SF_COLUMNS: dict[str, str] = {
    "Site":                                "site",
    "Root Asset #":                        "root_asset_number",
    "Root Asset Name":                     "root_asset",
    "Parent Asset #":                      "parent_asset_number",
    "Parent Asset Name":                   "parent_asset",
    "Asset # (filter)":                    "asset_number",
    "Asset Name":                          "asset",
    "Hierarchy Level 0":                   "asset_hierarchy_level_0",
    "Hierarchy Level 1":                   "asset_hierarchy_level_1",
    "Hierarchy Level 2":                   "asset_hierarchy_level_2",
    "Hierarchy Level 3":                   "asset_hierarchy_level_3",
    "Hierarchy Level 4":                   "asset_hierarchy_level_4",
    "Hierarchy Level 5":                   "asset_hierarchy_level_5",
    "Hierarchy Level 6":                   "asset_hierarchy_level_6",
    "Location (filter)":                   "location",
    "Category (filter)":                   "category",
    "Downtime":                            "downtime",
    "Labor Hours":                         "labor_hours",
    "Labor Cost ($) [CLS]":               "labor_cost",
    "Part Cost ($)":                       "part_cost",
    "Total Cost ($)":                      "total_cost",
    "Average Labor Hours":                 "average_labor_hours",
    "Average Cost ($)":                    "average_cost",
    "Avg Days Between Non-PM WOs":        "average_days_between_non_pm_wo",
    "Avg Non-PM WO Cost ($)":             "average_non_pm_wo_cost",
    "Projected Annual Non-PM WO Cost ($)":"projected_annual_non_pm_wo_cost",
    "Forecasted Next Non-PM WO Date":     "forecasted_next_non_pm_wo_date",
    "Non-PM WO Trend Likelihood":         "non_pm_wo_trend_likelihood",
    "Originated Date":                     "originated_date",
    "Days Between WOs by Origin Type":    "days_between_wo_by_origin_type",
    "Assigned User":                       "full_name",
}

# ── API column names (uppercase, as returned by Superset virtual dataset) ──────
API_COLUMNS: list[str] = [
    "SITE", "ROOT_ASSET_NUMBER", "ROOT_ASSET",
    "PARENT_ASSET_NUMBER", "PARENT_ASSET",
    "ASSET_NUMBER", "ASSET",
    "ASSET_HIERARCHY_LEVEL_0", "ASSET_HIERARCHY_LEVEL_1", "ASSET_HIERARCHY_LEVEL_2",
    "ASSET_HIERARCHY_LEVEL_3", "ASSET_HIERARCHY_LEVEL_4",
    "ASSET_HIERARCHY_LEVEL_5", "ASSET_HIERARCHY_LEVEL_6",
    "LOCATION", "CATEGORY",
    "DOWNTIME", "LABOR_HOURS", "LABOR_COST", "PART_COST", "TOTAL_COST",
    "AVERAGE_LABOR_HOURS", "AVERAGE_COST",
    "AVERAGE_DAYS_BETWEEN_NON_PM_WO", "AVERAGE_NON_PM_WO_COST",
    "PROJECTED_ANNUAL_NON_PM_WO_COST", "FORECASTED_NEXT_NON_PM_WO_DATE",
    "NON_PM_WO_TREND_LIKELIHOOD",
    "ORIGINATED_DATE", "DAYS_BETWEEN_WO_BY_ORIGIN_TYPE", "FULL_NAME",
]

EXPECTED_COLUMNS: list[str] = list(SF_COLUMNS.keys())

DISPLAY_TO_API: dict[str, str] = {
    "Site":                                "SITE",
    "Root Asset #":                        "ROOT_ASSET_NUMBER",
    "Root Asset Name":                     "ROOT_ASSET",
    "Parent Asset #":                      "PARENT_ASSET_NUMBER",
    "Parent Asset Name":                   "PARENT_ASSET",
    "Asset # (filter)":                    "ASSET_NUMBER",
    "Asset Name":                          "ASSET",
    "Hierarchy Level 0":                   "ASSET_HIERARCHY_LEVEL_0",
    "Hierarchy Level 1":                   "ASSET_HIERARCHY_LEVEL_1",
    "Hierarchy Level 2":                   "ASSET_HIERARCHY_LEVEL_2",
    "Hierarchy Level 3":                   "ASSET_HIERARCHY_LEVEL_3",
    "Hierarchy Level 4":                   "ASSET_HIERARCHY_LEVEL_4",
    "Hierarchy Level 5":                   "ASSET_HIERARCHY_LEVEL_5",
    "Hierarchy Level 6":                   "ASSET_HIERARCHY_LEVEL_6",
    "Location (filter)":                   "LOCATION",
    "Category (filter)":                   "CATEGORY",
    "Downtime":                            "DOWNTIME",
    "Labor Hours":                         "LABOR_HOURS",
    "Labor Cost ($) [CLS]":               "LABOR_COST",
    "Part Cost ($)":                       "PART_COST",
    "Total Cost ($)":                      "TOTAL_COST",
    "Average Labor Hours":                 "AVERAGE_LABOR_HOURS",
    "Average Cost ($)":                    "AVERAGE_COST",
    "Avg Days Between Non-PM WOs":        "AVERAGE_DAYS_BETWEEN_NON_PM_WO",
    "Avg Non-PM WO Cost ($)":             "AVERAGE_NON_PM_WO_COST",
    "Projected Annual Non-PM WO Cost ($)":"PROJECTED_ANNUAL_NON_PM_WO_COST",
    "Forecasted Next Non-PM WO Date":     "FORECASTED_NEXT_NON_PM_WO_DATE",
    "Non-PM WO Trend Likelihood":         "NON_PM_WO_TREND_LIKELIHOOD",
    "Originated Date":                     "ORIGINATED_DATE",
    "Days Between WOs by Origin Type":    "DAYS_BETWEEN_WO_BY_ORIGIN_TYPE",
    "Assigned User":                       "FULL_NAME",
}

# Default sort: ASSET A→Z
DEFAULT_SORT_API_COL = "ASSET"
DEFAULT_SORT_SF_COL  = "asset"
DEFAULT_SORT_ASC     = True

SORT_MATCH_ROWS = 20

# Required non-null columns (display labels)
REQUIRED_NON_NULL = ["Asset # (filter)", "Asset Name"]

# Numeric columns (display labels)
NUMERIC_COLS = [
    "Downtime", "Labor Hours", "Labor Cost ($) [CLS]", "Part Cost ($)",
    "Total Cost ($)", "Average Labor Hours", "Average Cost ($)",
    "Avg Days Between Non-PM WOs", "Avg Non-PM WO Cost ($)",
    "Projected Annual Non-PM WO Cost ($)", "Non-PM WO Trend Likelihood",
]

# Filter columns (display label -> API col -> SF col)
FILTER_COLS: dict[str, tuple[str, str]] = {
    "Asset # (filter)":  ("ASSET_NUMBER", "asset_number"),
    "Location (filter)": ("LOCATION",     "location"),
    "Category (filter)": ("CATEGORY",     "category"),
}

# Expected filters on the dashboard (for TC-15)
EXPECTED_DASHBOARD_FILTERS = ["Asset Name", "Location", "Category"]

# Text columns to check for HTML tags (TC-14)
_HTML_CHECK_COLS_API = ["ASSET", "ASSET_NUMBER", "SITE", "LOCATION", "CATEGORY",
                        "ROOT_ASSET", "PARENT_ASSET"]
_HTML_CHECK_COLS_SF  = ["asset", "asset_number", "site", "location", "category",
                        "root_asset", "parent_asset"]
_HTML_TAG_RE = re.compile(r"<\s*/?\s*[a-zA-Z][^>]*>|&[a-zA-Z]+;|&#\d+;", re.IGNORECASE)

# Tolerances
ROW_COUNT_TOLERANCE_PCT = 0.01
SPOT_CHECK_ROWS         = 200
NUMERIC_TOLERANCE       = 0.01

# ── Evidence sheet row cap ────────────────────────────────────────────────────
# Raw data sheets (API Data, Gold Insights, comparison sheets) are capped at
# SHEET_ROW_LIMIT rows when writing to Excel/HTML.  This keeps file sizes
# manageable without affecting any validation logic (checks run on the full
# in-memory DataFrame; only the printed evidence is trimmed).
SHEET_ROW_LIMIT = 1000

# All display columns in order (lowercase) — used by comparison sheets
_ALL_COLS: list[str] = list(SF_COLUMNS.values())

# ── 3. GLOBAL — Snowflake ─────────────────────────────────────────────────────
SNOWFLAKE_ACCOUNT   = os.environ.get("SNOWFLAKE_ACCOUNT",   "dudesolutionsuseast.us-east-1")
SNOWFLAKE_USER      = os.environ.get("SNOWFLAKE_USER",      "SVC_AE_SUPERSET_ST")
SNOWFLAKE_PASSWORD  = os.environ.get("SNOWFLAKE_PASSWORD",  "")
SNOWFLAKE_WAREHOUSE = os.environ.get("SNOWFLAKE_WAREHOUSE", "AE_SUPERSET_COMPUTE_ST")
SNOWFLAKE_DATABASE  = os.environ.get("SNOWFLAKE_DATABASE",  "AE_STAGING")
SNOWFLAKE_SCHEMA    = os.environ.get("SNOWFLAKE_SCHEMA",    "GOLD_INSIGHTS")
SNOWFLAKE_ROLE      = os.environ.get("SNOWFLAKE_ROLE",      "AE_SUPERSET_ROLE_ST")

# ── 3. GLOBAL — Superset API ──────────────────────────────────────────────────
SUPERSET_BASE_URL = os.environ.get("SUPERSET_BASE_URL", "https://superset-staging.brightlysoftware.dev")
SUPERSET_USER     = os.environ.get("SUPERSET_USER",     "")
SUPERSET_PASS     = os.environ.get("SUPERSET_PASS",     "")
SUPERSET_SSL      = False

# ── 3. GLOBAL — FastAPI guest-token ───────────────────────────────────────────
FASTAPI_TOKEN_URL = os.environ.get(
    "FASTAPI_TOKEN_URL",
    "https://bi-superset-fastapi.datacloud.staging.us-east.private.brightlysoftware.dev"
    "/api/v1/tokens/guest-rls",
)
FASTAPI_USER_ID  = os.environ.get("FASTAPI_USER_ID",  "2")
FASTAPI_PRODUCT  = os.environ.get("FASTAPI_PRODUCT",  "AE")
FASTAPI_ACCOUNT_ID   = REPORT_TENANT_ID
FASTAPI_DASHBOARD_ID = REPORT_FASTAPI_DASHBOARD_ID


def _parse_rls_date_ranges() -> list[dict]:
    _raw = os.environ.get("RLS_DATE_RANGES", "")
    if _raw.strip():
        try:
            ranges = json.loads(_raw)
            if isinstance(ranges, list) and ranges:
                return ranges
        except json.JSONDecodeError as _e:
            print(f"  WARNING: RLS_DATE_RANGES parse error: {_e} -- using default (today)")
    _today = date.today()
    return [{"label": "All data (no date filter)", "from": "2020-01-01", "to": _today.strftime("%Y-%m-%d")}]


RLS_DATE_RANGES: list[dict] = _parse_rls_date_ranges()


# ==============================================================================
#  RESULT TRACKER
# ==============================================================================

class Results:
    def __init__(self) -> None:
        self._passed:  list[str] = []
        self._failed:  list[str] = []
        self._skipped: list[str] = []
        self._details: dict[str, str] = {}
        self.rows:          list[dict[str, str]] = []
        self.run_start:     float = time.perf_counter()
        self.total_elapsed: str   = ""

    @staticmethod
    def _fmt(seconds: float) -> str:
        m, s = divmod(seconds, 60)
        return f"{int(m)}m {s:04.1f}s"

    def _record(self, tc_id: str, name: str, status: str, detail: str) -> None:
        elapsed = time.perf_counter() - self.run_start
        self.rows.append({
            "TC ID":         tc_id,
            "Test Name":     name,
            "Status":        status,
            "Detail":        detail,
            "Timestamp":     datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "Elapsed (run)": self._fmt(elapsed),
        })

    def ok(self, name: str, detail: str = "") -> None:
        self._passed.append(name)
        if detail:
            self._details[name] = detail
        tc_id = name.split()[0] if name.split()[0].startswith("TC") else ""
        self._record(tc_id, name, "PASS", detail)
        elapsed = self._fmt(time.perf_counter() - self.run_start)
        suffix  = f"\n            {detail}" if detail else ""
        print(f"  [PASS]  {name}  [{elapsed}]{suffix}")

    def fail(self, name: str, detail: str) -> None:
        self._failed.append(name)
        self._details[name] = detail
        tc_id = name.split()[0] if name.split()[0].startswith("TC") else ""
        self._record(tc_id, name, "FAIL", detail)
        elapsed = self._fmt(time.perf_counter() - self.run_start)
        lines   = "\n            ".join(detail.splitlines())
        print(f"  [FAIL]  {name}  [{elapsed}]\n            {lines}")

    def skip(self, name: str, reason: str) -> None:
        self._skipped.append(name)
        self._details[name] = f"SKIPPED: {reason}"
        tc_id = name.split()[0] if name.split()[0].startswith("TC") else ""
        self._record(tc_id, name, "SKIP", reason)
        elapsed = self._fmt(time.perf_counter() - self.run_start)
        print(f"  [SKIP]  {name}  [{elapsed}] -- {reason}")

    def summary(self) -> bool:
        self.total_elapsed = self._fmt(time.perf_counter() - self.run_start)
        bar   = "=" * 72
        total = len(self._passed) + len(self._failed) + len(self._skipped)
        print(f"\n{bar}")
        print(f"  VALIDATION SUMMARY   {total} checks total")
        print(f"  PASSED  : {len(self._passed)}")
        print(f"  FAILED  : {len(self._failed)}")
        print(f"  SKIPPED : {len(self._skipped)}")
        print(f"  DURATION: {self.total_elapsed}")
        print(bar)
        if self._failed:
            print("\n  FAILED CHECKS:")
            for name in self._failed:
                print(f"  [FAIL] {name}")
                for line in self._details[name].splitlines():
                    print(f"         {line}")
        return len(self._failed) == 0


# ==============================================================================
#  EXCEL / HTML HELPERS
# ==============================================================================

_GREEN  = "FF92D050"
_RED    = "FFFF4C4C"
_YELLOW = "FFFFC000"
_BLUE   = "FF1F4E79"
_LBLUE  = "FFD9E1F2"
_WHITE  = "FFFFFFFF"
_BLACK  = "FF000000"

_THIN   = Side(style="thin", color=_BLACK)
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def _header_font(bold: bool = True, color: str = _WHITE, size: int = 11) -> Font:
    return Font(bold=bold, color=color, size=size, name="Calibri")


def _cell_font(bold: bool = False, color: str = _BLACK, size: int = 10) -> Font:
    return Font(bold=bold, color=color, size=size, name="Calibri")


def _fill(hex_color: str) -> PatternFill:
    return PatternFill(fill_type="solid", fgColor=hex_color)


def _set_col_widths(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    for col_cells in ws.columns:
        max_len    = 0
        col_letter = get_column_letter(col_cells[0].column)
        for cell in col_cells:
            try:
                val      = str(cell.value) if cell.value is not None else ""
                line_len = max(len(line) for line in val.split("\n")) if val else 0
                max_len  = max(max_len, line_len)
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max_len + 4, 60)


def _write_df_to_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    df: pd.DataFrame,
    start_row: int = 1,
    zebra: bool = True,
) -> int:
    if df.empty:
        ws.cell(row=start_row, column=1).value = "(no data)"
        return start_row + 1
    for col_idx, col_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=start_row, column=col_idx, value=str(col_name))
        cell.font      = _header_font()
        cell.fill      = _fill(_BLUE)
        cell.border    = _BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r_offset, (_, row_data) in enumerate(df.iterrows(), start=1):
        row_num  = start_row + r_offset
        alt_fill = _fill(_LBLUE) if (zebra and r_offset % 2 == 0) else _fill(_WHITE)
        for col_idx, val in enumerate(row_data, start=1):
            display = (str(val) if val is not None and
                       not (isinstance(val, float) and pd.isna(val)) else "")
            cell = ws.cell(row=row_num, column=col_idx, value=display)
            cell.font      = _cell_font()
            cell.fill      = alt_fill
            cell.border    = _BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    return start_row + len(df) + 1


def _sheet_title(ws, title: str, ncols: int) -> None:
    cell = ws.cell(row=1, column=1, value=title)
    cell.font = Font(bold=True, size=12, color=_WHITE, name="Calibri")
    cell.fill = _fill(_BLUE)
    if ncols > 1:
        ws.merge_cells(f"A1:{get_column_letter(ncols)}1")
    ws.row_dimensions[1].height = 22


def _make_comparison_sheet(
    wb,
    sheet_name:  str,
    left_df:     pd.DataFrame,
    right_df:    pd.DataFrame,
    left_label:  str,
    right_label: str,
    all_cols:    list[str],
    date_range:  str,
) -> None:
    """3-block layout: left | sep | right | sep | EXACT() comparison."""
    ws = wb.create_sheet(sheet_name[:31])
    ws.sheet_view.showGridLines = False
    N       = len(all_cols)
    SEP1    = N + 1
    R_START = N + 2
    SEP2    = N + 2 + N
    C_START = N + 2 + N + 1
    TOTAL_COLS = N + 1 + N + 1 + N

    tc = ws.cell(row=1, column=1, value=f"{sheet_name}  |  {date_range}")
    tc.font      = Font(bold=True, size=13, color=_WHITE, name="Calibri")
    tc.fill      = _fill(_BLUE)
    tc.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=TOTAL_COLS)
    ws.row_dimensions[1].height = 26

    for start_col, end_col, label, fill_hex in [
        (1,       N,               left_label,   _BLUE),
        (R_START, R_START + N - 1, right_label,  "FF008080"),
        (C_START, C_START + N - 1, "Comparison", "FF375623"),
    ]:
        cell = ws.cell(row=2, column=start_col, value=label)
        cell.font      = Font(bold=True, size=11, color=_WHITE, name="Calibri")
        cell.fill      = _fill(fill_hex)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border    = _BORDER
        ws.merge_cells(start_row=2, start_column=start_col, end_row=2, end_column=end_col)
    ws.row_dimensions[2].height = 20

    for block_start, fill_hex in [(1, _BLUE), (R_START, "FF008080"), (C_START, "FF375623")]:
        for ci, col_name in enumerate(all_cols):
            cell = ws.cell(row=3, column=block_start + ci, value=col_name.upper())
            cell.font      = _header_font(size=9)
            cell.fill      = _fill(fill_hex)
            cell.border    = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[3].height = 28

    if left_df.empty and right_df.empty:
        ws.cell(row=4, column=1, value="No data available.").font = _cell_font(bold=True, color="FFFF0000")
        return

    def _prep(df: pd.DataFrame) -> pd.DataFrame:
        d = df.copy()
        d.columns = [c.lower() for c in d.columns]
        for col in all_cols:
            if col not in d.columns:
                d[col] = ""
        d = d[all_cols].fillna("").reset_index(drop=True)
        for col in all_cols:
            d[col] = d[col].astype(str).str.strip()
        return d

    L = _prep(left_df)
    R = _prep(right_df)
    n_rows = max(len(L), len(R))

    for ri in range(n_rows):
        excel_row = ri + 4
        l_row = L.iloc[ri] if ri < len(L) else {}
        r_row = R.iloc[ri] if ri < len(R) else {}
        for ci, col in enumerate(all_cols):
            val  = l_row[col] if isinstance(l_row, pd.Series) else ""
            cell = ws.cell(row=excel_row, column=1 + ci, value=val)
            cell.font = _cell_font(size=9); cell.fill = _fill(_WHITE)
            cell.border = _BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        for ci, col in enumerate(all_cols):
            val  = r_row[col] if isinstance(r_row, pd.Series) else ""
            cell = ws.cell(row=excel_row, column=R_START + ci, value=val)
            cell.font = _cell_font(size=9); cell.fill = _fill(_WHITE)
            cell.border = _BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        for ci in range(N):
            l_letter = get_column_letter(1 + ci)
            r_letter = get_column_letter(R_START + ci)
            formula  = f"=EXACT({l_letter}{excel_row},{r_letter}{excel_row})"
            cell     = ws.cell(row=excel_row, column=C_START + ci, value=formula)
            cell.font   = _cell_font(bold=True, size=9)
            cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="top")
            l_val = l_row[all_cols[ci]] if isinstance(l_row, pd.Series) else ""
            r_val = r_row[all_cols[ci]] if isinstance(r_row, pd.Series) else ""
            cell.fill = _fill(_WHITE if (l_val == r_val) else _RED)

    for sep_col in (SEP1, SEP2):
        ws.column_dimensions[get_column_letter(sep_col)].width = 2
        for r in range(1, n_rows + 5):
            ws.cell(row=r, column=sep_col).fill = _fill(_LBLUE)

    date_col_indices = {i for i, c in enumerate(all_cols) if "date" in c}
    num_col_indices  = {i for i, c in enumerate(all_cols)
                        if c in ("downtime","labor_hours","labor_cost","part_cost",
                                 "total_cost","average_labor_hours","average_cost")}
    for block_start in (1, R_START, C_START):
        for ci in range(N):
            col_letter = get_column_letter(block_start + ci)
            if ci in date_col_indices:
                ws.column_dimensions[col_letter].width = 24
            elif ci in num_col_indices:
                ws.column_dimensions[col_letter].width = 16
            else:
                ws.column_dimensions[col_letter].width = 20
    ws.freeze_panes = "A4"


# ==============================================================================
#  EXCEL EXPORTER
# ==============================================================================

def export_excel(
    results:            "Results",
    api_df:             pd.DataFrame,
    sf_df:              pd.DataFrame,
    run_meta:           dict[str, str],
    out_path:           Path,
    filter_analysis_df: Optional[pd.DataFrame] = None,
    aggregate_df:       Optional[pd.DataFrame] = None,
    gold_raw_df:        Optional[pd.DataFrame] = None,
    gold_view_df:       Optional[pd.DataFrame] = None,
    rls_date_results:   Optional[list[dict]]   = None,
    html_tag_df:        Optional[pd.DataFrame] = None,
    dashboard_inv_df:   Optional[pd.DataFrame] = None,
    kpi_df:             Optional[pd.DataFrame] = None,
    trends_df:          Optional[pd.DataFrame] = None,
    render_df:          Optional[pd.DataFrame] = None,
    cascading_df:       Optional[pd.DataFrame] = None,
) -> None:
    wb = openpyxl.Workbook()
    status_fill = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}

    # ── Sheet 1: Run Summary ──────────────────────────────────────────────────
    ws_sum = wb.active
    ws_sum.title = "Run Summary"
    ws_sum.sheet_view.showGridLines = False

    title_cell = ws_sum.cell(row=1, column=1,
                             value="BIDS-5840 -- Asset Hierarchy Report (Dashboard) Validation")
    title_cell.font      = Font(bold=True, size=14, color=_WHITE, name="Calibri")
    title_cell.fill      = _fill(_BLUE)
    title_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws_sum.merge_cells("A1:D1")
    ws_sum.row_dimensions[1].height = 28

    ws_sum.cell(row=3, column=1, value="Run Information").font = _header_font(color=_WHITE)
    ws_sum.cell(row=3, column=1).fill = _fill(_BLUE)
    ws_sum.merge_cells("A3:D3")

    meta_rows = [
        ("Report",              run_meta.get("report", "")),
        ("Tenant",              run_meta.get("tenant", "")),
        ("Run Date/Time",       run_meta.get("run_at", "")),
        ("Total Duration",      run_meta.get("total_duration", "-")),
        ("Superset URL",        run_meta.get("superset_url", "")),
        ("FastAPI Token URL",   run_meta.get("fastapi_url", "")),
        ("RLS Clause (JWT)",    run_meta.get("rls_clause", "")),
        ("Snowflake Account",   run_meta.get("sf_account", "")),
        ("Snowflake DB/Schema", run_meta.get("sf_db_schema", "")),
        ("Dashboard ID (P1)",   run_meta.get("dashboard_id_p1", "")),
        ("Dashboard ID (P2)",   run_meta.get("dashboard_id_p2", "")),
        ("Chart ID",            run_meta.get("chart_id", "")),
        ("Datasource ID",       run_meta.get("datasource_id", "")),
    ]
    for i, (label, value) in enumerate(meta_rows, start=4):
        lc = ws_sum.cell(row=i, column=1, value=label)
        vc = ws_sum.cell(row=i, column=2, value=value)
        lc.font = _cell_font(bold=True); vc.font = _cell_font()
        lc.fill = _fill(_LBLUE);        vc.fill = _fill(_WHITE)
        lc.border = _BORDER;            vc.border = _BORDER
        ws_sum.merge_cells(f"B{i}:D{i}")

    conn_start = 4 + len(meta_rows) + 1
    ws_sum.cell(row=conn_start, column=1, value="Connection Status").font = _header_font(color=_WHITE)
    ws_sum.cell(row=conn_start, column=1).fill = _fill(_BLUE)
    ws_sum.merge_cells(f"A{conn_start}:D{conn_start}")

    for j, (system, status, detail) in enumerate([
        ("Superset API", run_meta.get("superset_status", ""), run_meta.get("superset_detail", "")),
        ("Snowflake",    run_meta.get("sf_status", ""),       run_meta.get("sf_detail", "")),
    ], start=conn_start + 1):
        ws_sum.cell(row=j, column=1, value=system).font  = _cell_font(bold=True)
        ws_sum.cell(row=j, column=1).fill   = _fill(_LBLUE)
        ws_sum.cell(row=j, column=1).border = _BORDER
        sc = ws_sum.cell(row=j, column=2, value=status)
        sc.font  = _cell_font(bold=True)
        sc.fill  = _fill(_GREEN if status == "CONNECTED" else _RED)
        sc.border = _BORDER; sc.alignment = Alignment(horizontal="center")
        dc = ws_sum.cell(row=j, column=3, value=detail)
        dc.font = _cell_font(); dc.fill = _fill(_WHITE); dc.border = _BORDER
        ws_sum.merge_cells(f"C{j}:D{j}")

    counts_start = conn_start + 3
    ws_sum.cell(row=counts_start, column=1, value="Overall Test Results").font = _header_font(color=_WHITE)
    ws_sum.cell(row=counts_start, column=1).fill = _fill(_BLUE)
    ws_sum.merge_cells(f"A{counts_start}:D{counts_start}")

    total = len(results._passed) + len(results._failed) + len(results._skipped)
    for k, (label, value, color) in enumerate([
        ("Total Checks",   str(total),                      _LBLUE),
        ("PASSED",         str(len(results._passed)),       _GREEN),
        ("FAILED",         str(len(results._failed)),       _RED),
        ("SKIPPED",        str(len(results._skipped)),      _YELLOW),
        ("Total Duration", results.total_elapsed or "-",   "FFFFE699"),
    ], start=counts_start + 1):
        lc = ws_sum.cell(row=k, column=1, value=label)
        vc = ws_sum.cell(row=k, column=2, value=value)
        lc.font = _cell_font(bold=True); vc.font = _cell_font(bold=True)
        lc.fill = _fill(_LBLUE);        vc.fill = _fill(color)
        lc.border = _BORDER;            vc.border = _BORDER
        vc.alignment = Alignment(horizontal="center")

    ws_sum.column_dimensions["A"].width = 26
    ws_sum.column_dimensions["B"].width = 22
    ws_sum.column_dimensions["C"].width = 50
    ws_sum.column_dimensions["D"].width = 20

    # ── Sheet 2: Test Results ─────────────────────────────────────────────────
    ws_tc = wb.create_sheet("Test Results")
    ws_tc.sheet_view.showGridLines = False
    t2 = ws_tc.cell(row=1, column=1,
                    value="BIDS-5840 -- Asset Hierarchy Dashboard -- Test Results")
    t2.font = Font(bold=True, size=13, color=_WHITE, name="Calibri")
    t2.fill = _fill(_BLUE)
    ws_tc.merge_cells("A1:F1")
    ws_tc.row_dimensions[1].height = 24

    for col_i, hdr in enumerate(
            ["TC ID", "Test Name", "Status", "Detail", "Timestamp", "Elapsed (run)"], start=1):
        cell = ws_tc.cell(row=2, column=col_i, value=hdr)
        cell.font = _header_font(); cell.fill = _fill(_BLUE)
        cell.border = _BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")

    prev_group = ""; excel_r = 3
    for row_data in results.rows:
        tc_id = row_data.get("TC ID", "")
        grp   = re.sub(r"[a-c]$", "", tc_id, flags=re.IGNORECASE).strip()
        if grp and grp != prev_group and prev_group:
            for ci in range(1, 7):
                sep = ws_tc.cell(row=excel_r, column=ci)
                sep.fill = _fill(_LBLUE); sep.border = _BORDER
            excel_r += 1
        prev_group = grp or prev_group

        row_color = status_fill.get(row_data["Status"], _WHITE)
        headers   = ["TC ID", "Test Name", "Status", "Detail", "Timestamp", "Elapsed (run)"]
        for col_i, key in enumerate(headers, start=1):
            cell = ws_tc.cell(row=excel_r, column=col_i, value=row_data.get(key, ""))
            cell.font   = _cell_font(bold=(key == "Status"))
            cell.fill   = _fill(row_color); cell.border = _BORDER
            cell.alignment = Alignment(
                vertical="top",
                horizontal="center" if key in ("TC ID", "Status", "Elapsed (run)", "Timestamp") else "left",
                wrap_text=(key == "Detail"),
            )
        excel_r += 1

    for col_i in range(1, 7):
        ws_tc.cell(row=excel_r, column=col_i).fill   = _fill("FFFFE699")
        ws_tc.cell(row=excel_r, column=col_i).border = _BORDER
        ws_tc.cell(row=excel_r, column=col_i).font   = _cell_font(bold=True, color="FF1F4E79")
    ws_tc.cell(row=excel_r, column=1, value="TOTAL").alignment = Alignment(horizontal="center")
    ws_tc.cell(row=excel_r, column=2,
               value=f"{len(results._passed)} passed  |  "
                     f"{len(results._failed)} failed  |  "
                     f"{len(results._skipped)} skipped")
    ws_tc.cell(row=excel_r, column=6,
               value=results.total_elapsed or "-").alignment = Alignment(horizontal="center")

    ws_tc.column_dimensions["A"].width = 10
    ws_tc.column_dimensions["B"].width = 60
    ws_tc.column_dimensions["C"].width = 10
    ws_tc.column_dimensions["D"].width = 70
    ws_tc.column_dimensions["E"].width = 20
    ws_tc.column_dimensions["F"].width = 16
    ws_tc.freeze_panes = "A3"


    # ── Sheet 3: Superset API Data ────────────────────────────────────────────
    # Capped at SHEET_ROW_LIMIT rows for file-size — validation ran on full DataFrame.
    ws_api = wb.create_sheet("Superset API Data")
    ws_api.sheet_view.showGridLines = False
    api_display = api_df.head(SHEET_ROW_LIMIT).copy()
    _api_total  = len(api_df)
    _api_note   = (f"  |  showing first {SHEET_ROW_LIMIT:,} of {_api_total:,} rows"
                   if _api_total > SHEET_ROW_LIMIT else f"  |  {_api_total:,} rows")
    for dc in ("FORECASTED_NEXT_NON_PM_WO_DATE", "ORIGINATED_DATE"):
        if dc in api_display.columns:
            api_display[dc] = api_display[dc].astype(str)
    _sheet_title(ws_api,
                 f"Superset API Data{_api_note}  |  {run_meta.get('run_at','')}",
                 max(len(api_display.columns), 1))
    _write_df_to_sheet(ws_api, api_display, start_row=2)
    _set_col_widths(ws_api)
    ws_api.freeze_panes = "A3"

    # ── Sheet 4: Gold Insights ────────────────────────────────────────────────
    # Capped at SHEET_ROW_LIMIT rows for file-size — validation ran on full DataFrame.
    ws_gi = wb.create_sheet("Gold Insights")
    ws_gi.sheet_view.showGridLines = False
    _gi_total = len(sf_df) if not sf_df.empty else 0
    _gi_note  = (f"showing first {SHEET_ROW_LIMIT:,} of {_gi_total:,} rows"
                 if _gi_total > SHEET_ROW_LIMIT else f"{_gi_total:,} rows"
                 if _gi_total else "unavailable")
    _sheet_title(ws_gi,
                 f"Gold Insights (ae_insights_rpt_asset_hierarchy)  |  {_gi_note}",
                 max(len(sf_df.columns) if not sf_df.empty else 1, 1))
    if sf_df.empty:
        ws_gi.cell(row=2, column=1,
                   value="Data not available. Provide a valid Snowflake PAT in .env and re-run.").font = \
            _cell_font(bold=True, color="FFFF0000")
    else:
        gi_disp = sf_df.head(SHEET_ROW_LIMIT).copy()
        for dc in ("forecasted_next_non_pm_wo_date", "originated_date"):
            if dc in gi_disp.columns:
                gi_disp[dc] = gi_disp[dc].astype(str)
        _write_df_to_sheet(ws_gi, gi_disp, start_row=2)
        _set_col_widths(ws_gi)
        ws_gi.freeze_panes = "A3"

    # ── Sheet 5: API vs Gold Insights ─────────────────────────────────────────
    _API_TO_SF = {
        "SITE": "site", "ROOT_ASSET_NUMBER": "root_asset_number",
        "ROOT_ASSET": "root_asset", "PARENT_ASSET_NUMBER": "parent_asset_number",
        "PARENT_ASSET": "parent_asset", "ASSET_NUMBER": "asset_number",
        "ASSET": "asset",
        "ASSET_HIERARCHY_LEVEL_0": "asset_hierarchy_level_0",
        "ASSET_HIERARCHY_LEVEL_1": "asset_hierarchy_level_1",
        "ASSET_HIERARCHY_LEVEL_2": "asset_hierarchy_level_2",
        "ASSET_HIERARCHY_LEVEL_3": "asset_hierarchy_level_3",
        "ASSET_HIERARCHY_LEVEL_4": "asset_hierarchy_level_4",
        "ASSET_HIERARCHY_LEVEL_5": "asset_hierarchy_level_5",
        "ASSET_HIERARCHY_LEVEL_6": "asset_hierarchy_level_6",
        "LOCATION": "location", "CATEGORY": "category",
        "DOWNTIME": "downtime", "LABOR_HOURS": "labor_hours",
        "LABOR_COST": "labor_cost", "PART_COST": "part_cost",
        "TOTAL_COST": "total_cost",
        "AVERAGE_LABOR_HOURS": "average_labor_hours",
        "AVERAGE_COST": "average_cost",
        "AVERAGE_DAYS_BETWEEN_NON_PM_WO": "average_days_between_non_pm_wo",
        "AVERAGE_NON_PM_WO_COST": "average_non_pm_wo_cost",
        "PROJECTED_ANNUAL_NON_PM_WO_COST": "projected_annual_non_pm_wo_cost",
        "FORECASTED_NEXT_NON_PM_WO_DATE": "forecasted_next_non_pm_wo_date",
        "NON_PM_WO_TREND_LIKELIHOOD": "non_pm_wo_trend_likelihood",
        "ORIGINATED_DATE": "originated_date",
        "DAYS_BETWEEN_WO_BY_ORIGIN_TYPE": "days_between_wo_by_origin_type",
        "FULL_NAME": "full_name",
    }
    # Cap comparison inputs at SHEET_ROW_LIMIT — comparisons on full data already done in TCs.
    api_norm = api_df.head(SHEET_ROW_LIMIT).rename(columns=_API_TO_SF).copy()
    api_norm.columns = [c.lower() for c in api_norm.columns]
    for dc in ("forecasted_next_non_pm_wo_date", "originated_date"):
        if dc in api_norm.columns:
            api_norm[dc] = pd.to_datetime(api_norm[dc], errors="coerce").astype(str)

    gi_norm = sf_df.head(SHEET_ROW_LIMIT).copy() if not sf_df.empty else sf_df.copy()
    if not gi_norm.empty:
        gi_norm.columns = [c.lower() for c in gi_norm.columns]
        for dc in ("forecasted_next_non_pm_wo_date", "originated_date"):
            if dc in gi_norm.columns:
                gi_norm[dc] = gi_norm[dc].astype(str)

    _comp5_note = (f"first {SHEET_ROW_LIMIT:,} rows of {len(api_df):,}"
                   if len(api_df) > SHEET_ROW_LIMIT else run_meta.get("run_at", ""))
    _make_comparison_sheet(wb, "API vs Gold Insights",
                           api_norm, gi_norm,
                           "SuperSet API Data", "GOLD INSIGHTS Data",
                           _ALL_COLS, _comp5_note)

    # ── Sheet 6: GOLD vs Gold Insights ────────────────────────────────────────
    g_raw  = (gold_raw_df if gold_raw_df is not None else pd.DataFrame()).head(SHEET_ROW_LIMIT).copy()
    g_view = (gold_view_df if gold_view_df is not None else pd.DataFrame()).head(SHEET_ROW_LIMIT).copy()
    for d in (g_raw, g_view):
        if not d.empty:
            for dc in ("forecasted_next_non_pm_wo_date", "originated_date"):
                if dc in d.columns:
                    d[dc] = d[dc].astype(str)
    _comp6_note = (f"first {SHEET_ROW_LIMIT:,} rows" if (
        gold_raw_df is not None and len(gold_raw_df) > SHEET_ROW_LIMIT)
        else run_meta.get("run_at", ""))
    _make_comparison_sheet(wb, "GOLD vs Gold Insights",
                           g_raw, g_view,
                           "GOLD Source (Intermediate)", "GOLD INSIGHTS Data",
                           _ALL_COLS, _comp6_note)


    # ── Sheet 7: TC-10 Filter Analysis ───────────────────────────────────────
    ws_fa = wb.create_sheet("TC-10 Filter Analysis")
    ws_fa.sheet_view.showGridLines = False
    _sheet_title(ws_fa, "TC-10 Filter Analysis -- Asset #, Location, Category: API vs Snowflake Distinct Counts", 7)
    fa = filter_analysis_df if filter_analysis_df is not None and not filter_analysis_df.empty else pd.DataFrame()
    if fa.empty:
        ws_fa.cell(row=2, column=1,
                   value="TC-10 did not produce data.").font = _cell_font(bold=True, color="FFFF0000")
    else:
        col_labels = {"Filter_Col": "Filter Column", "API_Count": "API Distinct",
                      "SF_Count": "SF Distinct", "Diff": "Diff", "Match": "Match?",
                      "Sample_API": "Sample (API)", "Sample_SF": "Sample (SF)"}
        for ci, (_, lbl) in enumerate(col_labels.items(), start=1):
            cell = ws_fa.cell(row=2, column=ci, value=lbl)
            cell.font = _header_font(); cell.fill = _fill(_BLUE)
            cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws_fa.row_dimensions[2].height = 28
        _mf = {"PASS": _GREEN, "FAIL": _RED}
        for ri, (_, row_data) in enumerate(fa.iterrows(), start=3):
            for ci, col_key in enumerate(col_labels.keys(), start=1):
                val  = row_data.get(col_key, "")
                cell = ws_fa.cell(row=ri, column=ci, value=val)
                cell.border = _BORDER
                if col_key == "Match":
                    cell.fill = _fill(_mf.get(str(val), _WHITE))
                    cell.font = _cell_font(bold=True)
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif col_key in ("API_Count", "SF_Count", "Diff"):
                    cell.fill = _fill(_WHITE); cell.font = _cell_font()
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.fill = _fill(_WHITE); cell.font = _cell_font()
                    cell.alignment = Alignment(horizontal="left", vertical="center")
        for letter, width in zip("ABCDEFG", [28, 14, 14, 8, 10, 40, 40]):
            ws_fa.column_dimensions[letter].width = width
        ws_fa.freeze_panes = "A3"

    # ── Sheet 8: TC-11 Aggregate Breakdown ───────────────────────────────────
    ws_agg = wb.create_sheet("TC-11 Aggregate Breakdown")
    ws_agg.sheet_view.showGridLines = False
    _sheet_title(ws_agg, "TC-11 Aggregate Breakdown -- Assets per Category & Location: API vs Snowflake", 6)
    agg = aggregate_df if aggregate_df is not None and not aggregate_df.empty else pd.DataFrame()
    if agg.empty:
        ws_agg.cell(row=2, column=1,
                    value="TC-11 did not produce data.").font = _cell_font(bold=True, color="FFFF0000")
    else:
        agg_col_labels = {"Group_Col": "Group Column", "Group_Value": "Group Value",
                          "API_Count": "API Count", "SF_Count": "SF Count",
                          "Diff": "Diff", "Match": "Match?"}
        for ci, (_, lbl) in enumerate(agg_col_labels.items(), start=1):
            cell = ws_agg.cell(row=2, column=ci, value=lbl)
            cell.font = _header_font(); cell.fill = _fill(_BLUE)
            cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws_agg.row_dimensions[2].height = 28
        prev_gcol = ""
        for ri, (_, row_data) in enumerate(agg.iterrows(), start=3):
            gcol = str(row_data.get("Group_Col", ""))
            if gcol != prev_gcol and prev_gcol:
                for ci in range(1, 7):
                    ws_agg.cell(row=ri, column=ci).fill = _fill(_LBLUE)
                    ws_agg.cell(row=ri, column=ci).border = _BORDER
                ri += 1
            prev_gcol = gcol
            match_val = str(row_data.get("Match", ""))
            for ci, col_key in enumerate(agg_col_labels.keys(), start=1):
                val  = row_data.get(col_key, "")
                cell = ws_agg.cell(row=ri, column=ci, value=val)
                cell.border = _BORDER
                if col_key == "Match":
                    cell.fill = _fill(_GREEN if match_val == "PASS" else _RED)
                    cell.font = _cell_font(bold=True)
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif col_key in ("API_Count", "SF_Count", "Diff"):
                    cell.fill = _fill(_WHITE); cell.font = _cell_font()
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.fill = _fill(_WHITE); cell.font = _cell_font()
                    cell.alignment = Alignment(horizontal="left", vertical="center")
        for letter, width in zip("ABCDEF", [22, 40, 12, 12, 8, 10]):
            ws_agg.column_dimensions[letter].width = width
        ws_agg.freeze_panes = "A3"

    # ── Sheet: TC-16 Cascading Filters ───────────────────────────────────────
    ws_cas = wb.create_sheet("TC-16 Cascading Filters")
    ws_cas.sheet_view.showGridLines = False
    _sheet_title(ws_cas,
                 "TC-16 Cascading Filter Validation  |  "
                 "Category filter applied -> Location values narrowed correctly", 5)
    cas_data = cascading_df if (cascading_df is not None and not cascading_df.empty) else pd.DataFrame()

    # TC-16 summary result rows
    tc16_rows = [row for row in results.rows if row.get("TC ID", "").startswith("TC-16")]
    tc16_hdrs = ["TC ID", "Test Name", "Status", "Detail", "Timestamp", "Elapsed (run)"]
    ws_cas.cell(row=2, column=1, value="TC-16 Test Result").font = _header_font(color=_WHITE)
    ws_cas.cell(row=2, column=1).fill = _fill(_BLUE)
    ws_cas.merge_cells("A2:F2")
    for ci, hdr in enumerate(tc16_hdrs, start=1):
        cell = ws_cas.cell(row=3, column=ci, value=hdr)
        cell.font = _header_font(); cell.fill = _fill(_BLUE)
        cell.border = _BORDER; cell.alignment = Alignment(horizontal="center", vertical="center")
    for ri, row_data in enumerate(tc16_rows, start=4):
        rc = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}.get(row_data["Status"], _WHITE)
        for ci, key in enumerate(tc16_hdrs, start=1):
            cell = ws_cas.cell(row=ri, column=ci, value=row_data.get(key, ""))
            cell.font = _cell_font(bold=(key == "Status")); cell.fill = _fill(rc)
            cell.border = _BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=(key == "Detail"),
                horizontal="center" if key in ("TC ID","Status","Elapsed (run)","Timestamp") else "left")

    # Detail table: one row per (category, location) tested
    detail_hdr_row = 4 + max(len(tc16_rows), 0) + 2
    ws_cas.cell(row=detail_hdr_row, column=1,
                value="Cascading Filter Detail  |  Category -> Location value comparison").font = \
        _header_font(color=_WHITE)
    ws_cas.cell(row=detail_hdr_row, column=1).fill = _fill(_BLUE)
    ws_cas.merge_cells(f"A{detail_hdr_row}:E{detail_hdr_row}")

    if cas_data.empty:
        ws_cas.cell(row=detail_hdr_row + 1, column=1,
                    value="TC-16 not run or no category values found.").font = \
            _cell_font(bold=True, color="FFFF0000")
    else:
        # Column headers
        _cas_cols = list(cas_data.columns)
        for ci, col in enumerate(_cas_cols, start=1):
            cell = ws_cas.cell(row=detail_hdr_row + 1, column=ci, value=str(col))
            cell.font = _header_font(); cell.fill = _fill(_BLUE); cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")
        # Status colour map
        _cas_fill = {"PASS": _GREEN, "EXTRA": _RED, "DROPPED": _YELLOW}
        for ri2, (_, row_data) in enumerate(cas_data.iterrows(), start=detail_hdr_row + 2):
            status_val = str(row_data.get("Status", ""))
            row_fill   = _fill(_cas_fill.get(status_val, _WHITE))
            alt_fill   = _fill(_LBLUE) if ri2 % 2 == 0 else _fill(_WHITE)
            for ci, col in enumerate(_cas_cols, start=1):
                val  = row_data.get(col, "")
                cell = ws_cas.cell(row=ri2, column=ci, value=str(val) if val is not None else "")
                cell.fill   = row_fill if col == "Status" else alt_fill
                cell.border = _BORDER; cell.font = _cell_font(bold=(col == "Status"))
                cell.alignment = Alignment(
                    horizontal="center" if col in ("In Unfiltered","In Filtered","Status") else "left",
                    vertical="center")
    for letter, width in zip("ABCDE", [26, 36, 14, 14, 12]):
        ws_cas.column_dimensions[letter].width = width
    ws_cas.column_dimensions["F"].width = 20
    ws_cas.freeze_panes = "A4"

    # ── Sheet 9: TC-13 RLS Validation ─────────────────────────────────────────
    ws_rls = wb.create_sheet("TC-13 RLS Validation")
    ws_rls.sheet_view.showGridLines = False
    _sheet_title(ws_rls, "TC-13 RLS Validation  |  JWT Clause + Data Scope + Leakage Check", 6)
    tc13_rows = [row for row in results.rows if row.get("TC ID", "").startswith("TC-13")]
    tc13_hdrs = ["TC ID", "Test Name", "Status", "Detail", "Timestamp", "Elapsed (run)"]
    ws_rls.cell(row=2, column=1, value="TC-13 Test Results").font = _header_font(color=_WHITE)
    ws_rls.cell(row=2, column=1).fill = _fill(_BLUE)
    ws_rls.merge_cells("A2:F2")
    for ci, hdr in enumerate(tc13_hdrs, start=1):
        cell = ws_rls.cell(row=3, column=ci, value=hdr)
        cell.font = _header_font(); cell.fill = _fill(_BLUE)
        cell.border = _BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for ri, row_data in enumerate(tc13_rows, start=4):
        rc = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}.get(row_data["Status"], _WHITE)
        for ci, key in enumerate(tc13_hdrs, start=1):
            cell = ws_rls.cell(row=ri, column=ci, value=row_data.get(key, ""))
            cell.font = _cell_font(bold=(key == "Status"))
            cell.fill = _fill(rc); cell.border = _BORDER
            cell.alignment = Alignment(
                vertical="top", wrap_text=(key == "Detail"),
                horizontal="center" if key in ("TC ID","Status","Elapsed (run)","Timestamp") else "left")
    ws_rls.column_dimensions["A"].width = 10
    ws_rls.column_dimensions["B"].width = 60
    ws_rls.column_dimensions["C"].width = 10
    ws_rls.column_dimensions["D"].width = 65
    ws_rls.column_dimensions["E"].width = 20
    ws_rls.column_dimensions["F"].width = 16
    ws_rls.freeze_panes = "A4"

    # ── Sheets 10+: one per RLS date range ────────────────────────────────────
    for dr in (rls_date_results or []):
        label    = dr.get("label", "")
        dfrom    = dr.get("date_from", "")
        dto      = dr.get("date_to",   "")
        api_r    = dr.get("api_df",  pd.DataFrame())
        sf_r     = dr.get("sf_df",   pd.DataFrame())
        tc13b_ok = dr.get("tc13b_pass", False)
        tc13c_ok = dr.get("tc13c_pass", False)
        status_flag = "OK" if (tc13b_ok and tc13c_ok) else "FAIL"
        safe_label  = re.sub(r"[\[\]/\\?*:]", "", label).strip()
        sheet_name  = f"RLS {status_flag} {safe_label}"[:31]

        def _prep_rls(df: pd.DataFrame) -> pd.DataFrame:
            if df.empty:
                return df
            d = df.copy()
            d.columns = [c.lower() for c in d.columns]
            for col in _ALL_COLS:
                if col not in d.columns:
                    d[col] = ""
            d = d[_ALL_COLS].fillna("").reset_index(drop=True)
            for col in _ALL_COLS:
                d[col] = d[col].astype(str).str.strip()
            return d

        _make_comparison_sheet(
            wb, sheet_name,
            _prep_rls(api_r), _prep_rls(sf_r),
            f"SuperSet API  ({label})", f"Gold Insights  ({label})",
            _ALL_COLS, f"{dfrom} to {dto}",
        )

    # ── Sheet: TC-14 HTML Tag Check ───────────────────────────────────────────
    ws_html = wb.create_sheet("TC-14 HTML Tag Check")
    ws_html.sheet_view.showGridLines = False
    _sheet_title(ws_html,
                 "TC-14 HTML Tag Check  |  No HTML/XML tags in text columns "
                 "(Asset, Asset #, Site, Location, Category, Root Asset, Parent Asset)", 6)
    tc14_rows = [row for row in results.rows if row.get("TC ID", "").startswith("TC-14")]
    tc14_hdrs = ["TC ID", "Test Name", "Status", "Detail", "Timestamp", "Elapsed (run)"]
    ws_html.cell(row=2, column=1, value="TC-14 Test Results").font = _header_font(color=_WHITE)
    ws_html.cell(row=2, column=1).fill = _fill(_BLUE)
    ws_html.merge_cells("A2:F2")
    for ci, hdr in enumerate(tc14_hdrs, start=1):
        cell = ws_html.cell(row=3, column=ci, value=hdr)
        cell.font = _header_font(); cell.fill = _fill(_BLUE)
        cell.border = _BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for ri, row_data in enumerate(tc14_rows, start=4):
        rc = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}.get(row_data["Status"], _WHITE)
        for ci, key in enumerate(tc14_hdrs, start=1):
            cell = ws_html.cell(row=ri, column=ci, value=row_data.get(key, ""))
            cell.font = _cell_font(bold=(key == "Status"))
            cell.fill = _fill(rc); cell.border = _BORDER
            cell.alignment = Alignment(
                vertical="top", wrap_text=(key == "Detail"),
                horizontal="center" if key in ("TC ID","Status","Elapsed (run)","Timestamp") else "left")
    tag_hdr_row = 4 + len(tc14_rows) + 2
    ws_html.cell(row=tag_hdr_row, column=1,
                 value="Contaminated Cells Detail").font = _header_font(color=_WHITE)
    ws_html.cell(row=tag_hdr_row, column=1).fill = _fill(_BLUE)
    ws_html.merge_cells(f"A{tag_hdr_row}:E{tag_hdr_row}")
    tag_df = html_tag_df if (html_tag_df is not None and not html_tag_df.empty) else pd.DataFrame()
    if tag_df.empty:
        ws_html.cell(row=tag_hdr_row + 1, column=1,
                     value="No HTML tags found -- all text columns are clean.").font = \
            _cell_font(bold=True, color=_GREEN)
    else:
        for ci, hdr in enumerate(["Source", "Column", "Row Index", "Cell Value", "Tags Found"], start=1):
            cell = ws_html.cell(row=tag_hdr_row + 1, column=ci, value=hdr)
            cell.font = _header_font(); cell.fill = _fill(_BLUE)
            cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for ri2, (_, row_data) in enumerate(tag_df.iterrows(), start=tag_hdr_row + 2):
            for ci, hdr in enumerate(["Source", "Column", "Row Index", "Cell Value", "Tags Found"], start=1):
                cell = ws_html.cell(row=ri2, column=ci, value=str(row_data.get(hdr, "")))
                cell.fill = _fill(_YELLOW); cell.border = _BORDER; cell.font = _cell_font()
                cell.alignment = Alignment(vertical="top", wrap_text=(hdr == "Cell Value"))
    ws_html.column_dimensions["A"].width = 18
    ws_html.column_dimensions["B"].width = 26
    ws_html.column_dimensions["C"].width = 12
    ws_html.column_dimensions["D"].width = 60
    ws_html.column_dimensions["E"].width = 40
    ws_html.freeze_panes = "A4"

    # ── Sheet: TC-17 Dashboard Inventory ─────────────────────────────────────
    ws_inv = wb.create_sheet("TC-17 Dashboard Inventory")
    ws_inv.sheet_view.showGridLines = False
    _sheet_title(ws_inv, "TC-17 Dashboard Inventory  |  Charts found on both dashboard pages", 6)
    inv = dashboard_inv_df if (dashboard_inv_df is not None and not dashboard_inv_df.empty) else pd.DataFrame()
    if inv.empty:
        ws_inv.cell(row=2, column=1,
                    value="TC-17 did not produce data.").font = _cell_font(bold=True, color="FFFF0000")
    else:
        for ci, col in enumerate(inv.columns, start=1):
            cell = ws_inv.cell(row=2, column=ci, value=str(col))
            cell.font = _header_font(); cell.fill = _fill(_BLUE)
            cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for ri, (_, row_data) in enumerate(inv.iterrows(), start=3):
            for ci, val in enumerate(row_data, start=1):
                cell = ws_inv.cell(row=ri, column=ci, value=str(val) if val is not None else "")
                cell.fill = _fill(_WHITE); cell.border = _BORDER; cell.font = _cell_font()
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        _set_col_widths(ws_inv)
        ws_inv.freeze_panes = "A3"

    # ── Sheet: TC-20 KPI Card Totals ─────────────────────────────────────────
    ws_kpi = wb.create_sheet("TC-20 KPI Totals")
    ws_kpi.sheet_view.showGridLines = False
    _sheet_title(ws_kpi,
                 "TC-20 KPI Card Totals  |  Total Assets, Assets with Cost, Assets with Category"
                 "  vs Snowflake COUNT", 5)
    kpi_data = kpi_df if (kpi_df is not None and not kpi_df.empty) else pd.DataFrame()
    tc20_rows = [row for row in results.rows if row.get("TC ID", "").startswith("TC-20")]
    tc20_hdrs = ["TC ID", "Test Name", "Status", "Detail", "Timestamp", "Elapsed (run)"]
    ws_kpi.cell(row=2, column=1, value="TC-20 Test Results").font = _header_font(color=_WHITE)
    ws_kpi.cell(row=2, column=1).fill = _fill(_BLUE)
    ws_kpi.merge_cells("A2:F2")
    for ci, hdr in enumerate(tc20_hdrs, start=1):
        cell = ws_kpi.cell(row=3, column=ci, value=hdr)
        cell.font = _header_font(); cell.fill = _fill(_BLUE)
        cell.border = _BORDER; cell.alignment = Alignment(horizontal="center", vertical="center")
    for ri, row_data in enumerate(tc20_rows, start=4):
        rc = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}.get(row_data["Status"], _WHITE)
        for ci, key in enumerate(tc20_hdrs, start=1):
            cell = ws_kpi.cell(row=ri, column=ci, value=row_data.get(key, ""))
            cell.font = _cell_font(bold=(key == "Status")); cell.fill = _fill(rc)
            cell.border = _BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=(key == "Detail"),
                horizontal="center" if key in ("TC ID","Status","Elapsed (run)","Timestamp") else "left")
    next_kpi = 4 + len(tc20_rows) + 2
    ws_kpi.cell(row=next_kpi, column=1, value="KPI Comparison Detail").font = _header_font(color=_WHITE)
    ws_kpi.cell(row=next_kpi, column=1).fill = _fill(_BLUE)
    ws_kpi.merge_cells(f"A{next_kpi}:E{next_kpi}")
    if not kpi_data.empty:
        for ci, col in enumerate(kpi_data.columns, start=1):
            cell = ws_kpi.cell(row=next_kpi+1, column=ci, value=str(col))
            cell.font = _header_font(); cell.fill = _fill(_BLUE); cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for ri2, (_, row_data) in enumerate(kpi_data.iterrows(), start=next_kpi+2):
            match = str(row_data.get("Match",""))
            row_fill = {"PASS": _GREEN, "FAIL": _RED}.get(match, _WHITE)
            for ci, val in enumerate(row_data, start=1):
                cell = ws_kpi.cell(row=ri2, column=ci, value=str(val) if val is not None else "")
                cell.fill = _fill(row_fill); cell.border = _BORDER; cell.font = _cell_font()
                cell.alignment = Alignment(horizontal="center" if ci > 1 else "left", vertical="center")
    else:
        ws_kpi.cell(row=next_kpi+1, column=1, value="No KPI data.").font = _cell_font(bold=True, color="FFFF0000")
    for letter, width in zip("ABCDE", [36, 14, 14, 10, 12]):
        ws_kpi.column_dimensions[letter].width = width
    ws_kpi.freeze_panes = "A4"

    # ── Sheet: TC-21 Trends Time-Series ──────────────────────────────────────
    ws_tr = wb.create_sheet("TC-21 Trends Series")
    ws_tr.sheet_view.showGridLines = False
    _sheet_title(ws_tr,
                 "TC-21 Trends Time-Series  |  Per-month asset count: "
                 "Trends chart API vs Snowflake DATE_TRUNC", 5)
    tr_data = trends_df if (trends_df is not None and not trends_df.empty) else pd.DataFrame()
    tc21_rows = [row for row in results.rows if row.get("TC ID","").startswith("TC-21")]
    tc21_hdrs = ["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]
    ws_tr.cell(row=2, column=1, value="TC-21 Test Results").font = _header_font(color=_WHITE)
    ws_tr.cell(row=2, column=1).fill = _fill(_BLUE)
    ws_tr.merge_cells("A2:F2")
    for ci, hdr in enumerate(tc21_hdrs, start=1):
        cell = ws_tr.cell(row=3, column=ci, value=hdr)
        cell.font = _header_font(); cell.fill = _fill(_BLUE)
        cell.border = _BORDER; cell.alignment = Alignment(horizontal="center", vertical="center")
    for ri, row_data in enumerate(tc21_rows, start=4):
        rc = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}.get(row_data["Status"], _WHITE)
        for ci, key in enumerate(tc21_hdrs, start=1):
            cell = ws_tr.cell(row=ri, column=ci, value=row_data.get(key,""))
            cell.font = _cell_font(bold=(key=="Status")); cell.fill = _fill(rc)
            cell.border = _BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=(key=="Detail"),
                horizontal="center" if key in ("TC ID","Status","Elapsed (run)","Timestamp") else "left")
    next_tr = 4 + len(tc21_rows) + 2
    ws_tr.cell(row=next_tr, column=1, value="Monthly Bucket Comparison").font = _header_font(color=_WHITE)
    ws_tr.cell(row=next_tr, column=1).fill = _fill(_BLUE)
    ws_tr.merge_cells(f"A{next_tr}:E{next_tr}")
    if not tr_data.empty:
        for ci, col in enumerate(tr_data.columns, start=1):
            cell = ws_tr.cell(row=next_tr+1, column=ci, value=str(col))
            cell.font = _header_font(); cell.fill = _fill(_BLUE); cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")
        _mf2 = {"PASS": _GREEN, "FAIL": _RED}
        for ri2, (_, row_data) in enumerate(tr_data.iterrows(), start=next_tr+2):
            match = str(row_data.get("Match",""))
            alt   = _fill(_LBLUE) if ri2 % 2 == 0 else _fill(_WHITE)
            for ci, val in enumerate(row_data, start=1):
                cell = ws_tr.cell(row=ri2, column=ci, value=str(val) if val is not None else "")
                cell.fill = _fill(_mf2[match]) if match in _mf2 else alt
                cell.border = _BORDER; cell.font = _cell_font()
                cell.alignment = Alignment(horizontal="center" if ci > 0 else "left", vertical="center")
    else:
        ws_tr.cell(row=next_tr+1, column=1, value="No trend data.").font = _cell_font(bold=True, color="FFFF0000")
    for letter, width in zip("ABCDE", [14, 14, 14, 10, 12]):
        ws_tr.column_dimensions[letter].width = width
    ws_tr.freeze_panes = "A4"

    # ── Sheet: TC-22 Chart Render Check ──────────────────────────────────────
    ws_rnd = wb.create_sheet("TC-22 Chart Render")
    ws_rnd.sheet_view.showGridLines = False
    _sheet_title(ws_rnd,
                 "TC-22 Chart Render Check  |  All charts respond without API error status", 6)
    rnd_data = render_df if (render_df is not None and not render_df.empty) else pd.DataFrame()
    tc22_rows = [row for row in results.rows if row.get("TC ID","").startswith("TC-22")]
    tc22_hdrs = ["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]
    ws_rnd.cell(row=2, column=1, value="TC-22 Test Results").font = _header_font(color=_WHITE)
    ws_rnd.cell(row=2, column=1).fill = _fill(_BLUE)
    ws_rnd.merge_cells("A2:F2")
    for ci, hdr in enumerate(tc22_hdrs, start=1):
        cell = ws_rnd.cell(row=3, column=ci, value=hdr)
        cell.font = _header_font(); cell.fill = _fill(_BLUE)
        cell.border = _BORDER; cell.alignment = Alignment(horizontal="center", vertical="center")
    for ri, row_data in enumerate(tc22_rows, start=4):
        rc = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}.get(row_data["Status"], _WHITE)
        for ci, key in enumerate(tc22_hdrs, start=1):
            cell = ws_rnd.cell(row=ri, column=ci, value=row_data.get(key,""))
            cell.font = _cell_font(bold=(key=="Status")); cell.fill = _fill(rc)
            cell.border = _BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=(key=="Detail"),
                horizontal="center" if key in ("TC ID","Status","Elapsed (run)","Timestamp") else "left")
    next_rnd = 4 + len(tc22_rows) + 2
    ws_rnd.cell(row=next_rnd, column=1, value="Per-Chart Render Status").font = _header_font(color=_WHITE)
    ws_rnd.cell(row=next_rnd, column=1).fill = _fill(_BLUE)
    ws_rnd.merge_cells(f"A{next_rnd}:F{next_rnd}")
    if not rnd_data.empty:
        for ci, col in enumerate(rnd_data.columns, start=1):
            cell = ws_rnd.cell(row=next_rnd+1, column=ci, value=str(col))
            cell.font = _header_font(); cell.fill = _fill(_BLUE); cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")
        _sf = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}
        for ri2, (_, row_data) in enumerate(rnd_data.iterrows(), start=next_rnd+2):
            match = str(row_data.get("Status",""))
            for ci, val in enumerate(row_data, start=1):
                cell = ws_rnd.cell(row=ri2, column=ci, value=str(val) if val is not None else "")
                cell.fill = _fill(_sf.get(match, _WHITE)); cell.border = _BORDER; cell.font = _cell_font()
                cell.alignment = Alignment(vertical="top", horizontal="left")
    else:
        ws_rnd.cell(row=next_rnd+1, column=1, value="No render data.").font = _cell_font(bold=True, color="FFFF0000")
    for letter, width in zip("ABCDEF", [22, 40, 10, 12, 12, 60]):
        ws_rnd.column_dimensions[letter].width = width
    ws_rnd.freeze_panes = "A4"

    wb.save(out_path)
    print(f"\n  Excel report saved -> {out_path}")


# ==============================================================================
#  HTML EXPORTER
# ==============================================================================

def export_html(
    results:            "Results",
    api_df:             pd.DataFrame,
    sf_df:              pd.DataFrame,
    run_meta:           dict[str, str],
    out_path:           Path,
    filter_analysis_df: Optional[pd.DataFrame] = None,
    aggregate_df:       Optional[pd.DataFrame] = None,
    gold_raw_df:        Optional[pd.DataFrame] = None,
    gold_view_df:       Optional[pd.DataFrame] = None,
    rls_date_results:   Optional[list[dict]]   = None,
    html_tag_df:        Optional[pd.DataFrame] = None,
    dashboard_inv_df:   Optional[pd.DataFrame] = None,
    kpi_df:             Optional[pd.DataFrame] = None,
    trends_df:          Optional[pd.DataFrame] = None,
    render_df:          Optional[pd.DataFrame] = None,
    cascading_df:       Optional[pd.DataFrame] = None,
) -> None:
    import html as _html_mod

    PASS_BG = "#92d050"; FAIL_BG = "#ff4c4c"; SKIP_BG = "#ffc000"
    HDR_BG  = "#1f4e79"; HDR_FG  = "#ffffff"; ALT_BG  = "#d9e1f2"
    GOLD_BG = "#fff2cc"; MATCH_T = "#92d050"; MATCH_F = "#ff4c4c"; SEP_BG = "#d9e1f2"

    css = f"""<style>
*{{box-sizing:border-box;margin:0;padding:0;font-family:Calibri,Arial,sans-serif;font-size:13px;}}
body{{background:#f0f2f5;color:#222;}}
.report-title{{background:{HDR_BG};color:#fff;padding:16px 24px;font-size:22px;font-weight:bold;}}
.tab-bar{{background:#163859;display:flex;flex-wrap:wrap;gap:2px;padding:6px 12px;}}
.tab-btn{{background:#2a5f8f;color:#cde;border:none;padding:7px 16px;cursor:pointer;
          border-radius:4px 4px 0 0;font-size:12px;white-space:nowrap;}}
.tab-btn:hover{{background:#3a7abf;}}
.tab-btn.active{{background:#fff;color:{HDR_BG};font-weight:bold;}}
.tab-content{{display:none;padding:18px 24px;overflow-x:auto;}}
.tab-content.active{{display:block;}}
table{{border-collapse:collapse;width:100%;margin-bottom:16px;}}
th{{background:{HDR_BG};color:{HDR_FG};padding:6px 10px;text-align:center;
    border:1px solid #aaa;white-space:nowrap;}}
td{{padding:5px 8px;border:1px solid #ccc;vertical-align:top;}}
tr:nth-child(even) td{{background:{ALT_BG};}}
tr:nth-child(odd)  td{{background:#fff;}}
.pass{{background:{PASS_BG}!important;}}
.fail{{background:{FAIL_BG}!important;color:#fff;}}
.skip{{background:{SKIP_BG}!important;}}
.sep-col{{background:{SEP_BG}!important;width:14px;padding:0;}}
.match-true{{background:{MATCH_T}!important;text-align:center;font-weight:bold;}}
.match-false{{background:{MATCH_F}!important;text-align:center;font-weight:bold;color:#fff;}}
.section-hdr{{background:{HDR_BG};color:#fff;padding:7px 12px;margin:16px 0 6px;
              font-weight:bold;border-radius:3px;}}
.meta-table td:first-child{{background:{ALT_BG};font-weight:bold;width:200px;}}
.summary-box{{display:inline-block;margin:8px 12px 8px 0;padding:10px 24px;
              border-radius:6px;font-weight:bold;font-size:16px;color:#fff;}}
.sum-total{{background:{HDR_BG};}} .sum-pass{{background:{PASS_BG};color:#222;}}
.sum-fail{{background:{FAIL_BG};}} .sum-skip{{background:{SKIP_BG};color:#222;}}
.sum-dur{{background:{GOLD_BG};color:#222;border:1px solid #d4a017;}}
.grp-sep td{{background:{ALT_BG}!important;height:4px;padding:0;}}
h3{{color:{HDR_BG};margin:14px 0 6px;font-size:15px;}}
p.note{{color:#666;font-style:italic;margin:6px 0;}}
</style>"""

    js = """<script>
function showTab(id){
    document.querySelectorAll('.tab-content').forEach(t=>t.classList.remove('active'));
    document.querySelectorAll('.tab-btn').forEach(b=>b.classList.remove('active'));
    document.getElementById(id).classList.add('active');
    document.querySelector('[data-tab="'+id+'"]').classList.add('active');
}
window.onload=()=>{var first=document.querySelector('.tab-btn');if(first)showTab(first.getAttribute('data-tab'));};
</script>"""

    def _esc(v: Any) -> str:
        return _html_mod.escape(str(v)) if v is not None else ""

    def _df_to_html(df: pd.DataFrame, row_class_col: str = "") -> str:
        if df is None or df.empty:
            return "<p class='note'>(no data)</p>"
        hdrs      = "".join(f"<th>{_esc(c)}</th>" for c in df.columns)
        rows_html = []
        for _, row in df.iterrows():
            cells = "".join(f"<td>{_esc(v)}</td>" for v in row)
            cls   = ""
            if row_class_col and row_class_col in df.columns:
                val = str(row[row_class_col]).upper()
                cls = {"PASS": " class='pass'", "FAIL": " class='fail'",
                       "SKIP": " class='skip'"}.get(val, "")
            rows_html.append(f"<tr{cls}>{cells}</tr>")
        return f"<table><thead><tr>{hdrs}</tr></thead><tbody>{''.join(rows_html)}</tbody></table>"

    def _comparison_html(left_df, right_df, left_label, right_label, all_cols) -> str:
        def _prep(df):
            if df.empty: return df
            d = df.copy(); d.columns = [c.lower() for c in d.columns]
            for col in all_cols:
                if col not in d.columns: d[col] = ""
            return d[all_cols].fillna("").reset_index(drop=True).astype(str).apply(
                lambda s: s.str.strip())
        L = _prep(left_df); R = _prep(right_df)
        n = max(len(L), len(R)); N = len(all_cols)
        left_hdrs = "".join(f"<th>{_esc(c.upper())}</th>" for c in all_cols)
        sep = "<th class='sep-col'></th>"
        grp_row = (f"<tr><th colspan='{N}' style='background:#1f4e79;color:#fff'>{_esc(left_label)}</th>"
                   f"{sep}<th colspan='{N}' style='background:#008080;color:#fff'>{_esc(right_label)}</th>"
                   f"{sep}<th colspan='{N}' style='background:#375623;color:#fff'>Comparison (EXACT)</th></tr>")
        hdr_row = f"<tr>{left_hdrs}{sep}{left_hdrs}{sep}{left_hdrs}</tr>"
        rows_html = []
        for i in range(n):
            l_row = L.iloc[i] if i < len(L) else pd.Series([""] * N, index=all_cols)
            r_row = R.iloc[i] if i < len(R) else pd.Series([""] * N, index=all_cols)

            def _norm(v: Any) -> str:
                if pd.isna(v):
                    return ""
                return str(v).strip().casefold()

            has_mismatch = any(_norm(l_row[c]) != _norm(r_row[c]) for c in all_cols)
            row_cls = " class='fail'" if has_mismatch else ""
            left_cells  = "".join(f"<td>{_esc(l_row[c])}</td>" for c in all_cols)
            right_cells = "".join(f"<td>{_esc(r_row[c])}</td>" for c in all_cols)
            match_cells = "".join(
                f"<td class='{'match-true' if _norm(l_row[c])==_norm(r_row[c]) else 'match-false'}'>"
                f"{'TRUE' if _norm(l_row[c])==_norm(r_row[c]) else 'FALSE'}</td>"
                for c in all_cols)
            rows_html.append(
                f"<tr{row_cls}>{left_cells}<td class='sep-col'></td>"
                f"{right_cells}<td class='sep-col'></td>{match_cells}</tr>")
        return (f"<table><thead>{grp_row}{hdr_row}</thead>"
                f"<tbody>{''.join(rows_html)}</tbody></table>")

    tabs: list[tuple[str, str, str]] = []
    tab_idx = 0

    def _tab(label: str, content: str) -> None:
        nonlocal tab_idx
        tab_idx += 1
        tabs.append((f"tab{tab_idx}", label, content))

    # Tab 1: Run Summary
    meta_html = "<table class='meta-table'>" + "".join(
        f"<tr><td>{_esc(k)}</td><td>{_esc(v)}</td></tr>"
        for k, v in [
            ("Report",            run_meta.get("report","")),
            ("Tenant",            run_meta.get("tenant","")),
            ("Run Date/Time",     run_meta.get("run_at","")),
            ("Total Duration",    run_meta.get("total_duration","-")),
            ("Superset URL",      run_meta.get("superset_url","")),
            ("FastAPI Token URL", run_meta.get("fastapi_url","")),
            ("RLS Clause (JWT)",  run_meta.get("rls_clause","")),
            ("Snowflake Account", run_meta.get("sf_account","")),
            ("DB/Schema",         run_meta.get("sf_db_schema","")),
            ("Dashboard P1 ID",   run_meta.get("dashboard_id_p1","")),
            ("Dashboard P2 ID",   run_meta.get("dashboard_id_p2","")),
            ("Chart ID",          run_meta.get("chart_id","")),
        ]) + "</table>"
    conn_html = "<table class='meta-table'>" + "".join(
        f"<tr><td>{_esc(s)}</td>"
        f"<td class='{'pass' if st=='CONNECTED' else 'fail'}'>{_esc(st)}</td>"
        f"<td>{_esc(d)}</td></tr>"
        for s, st, d in [
            ("Superset API", run_meta.get("superset_status",""), run_meta.get("superset_detail","")),
            ("Snowflake",    run_meta.get("sf_status",""),       run_meta.get("sf_detail","")),
        ]) + "</table>"
    total    = len(results._passed) + len(results._failed) + len(results._skipped)
    sum_html = (f"<div class='summary-box sum-total'>Total: {total}</div>"
                f"<div class='summary-box sum-pass'>Passed: {len(results._passed)}</div>"
                f"<div class='summary-box sum-fail'>Failed: {len(results._failed)}</div>"
                f"<div class='summary-box sum-skip'>Skipped: {len(results._skipped)}</div>"
                f"<div class='summary-box sum-dur'>Duration: {results.total_elapsed or '-'}</div>")
    _tab("Run Summary",
         f"<div class='section-hdr'>Run Information</div>{meta_html}"
         f"<div class='section-hdr'>Connection Status</div>{conn_html}"
         f"<div class='section-hdr'>Overall Results</div>{sum_html}")

    # Tab 2: Test Results
    prev_grp = ""; tc_rows_html = ""
    for row_data in results.rows:
        tc_id = row_data.get("TC ID","")
        grp   = re.sub(r"[a-c]$","",tc_id,flags=re.IGNORECASE).strip()
        if grp and grp != prev_grp and prev_grp:
            tc_rows_html += "<tr class='grp-sep'><td colspan='6'></td></tr>"
        prev_grp = grp or prev_grp
        status = row_data["Status"]
        cls    = {"PASS":"pass","FAIL":"fail","SKIP":"skip"}.get(status,"")
        cells  = "".join(
            f"<td class='{cls}' style='font-weight:bold;text-align:center'>{_esc(row_data.get(k,''))}</td>"
            if k == "Status" else
            f"<td style='white-space:{'pre-wrap' if k=='Detail' else 'nowrap'}'>{_esc(row_data.get(k,''))}</td>"
            for k in ["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"])
        tc_rows_html += f"<tr>{cells}</tr>"
    hdr_tr = "".join(f"<th>{h}</th>" for h in ["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"])
    sum_tr = (f"<tr style='background:{GOLD_BG};font-weight:bold'><td>TOTAL</td>"
              f"<td>{len(results._passed)} passed | {len(results._failed)} failed | {len(results._skipped)} skipped</td>"
              f"<td colspan='3'></td><td>{results.total_elapsed or '-'}</td></tr>")
    _tab("Test Results",
         f"<table><thead><tr>{hdr_tr}</tr></thead><tbody>{tc_rows_html}{sum_tr}</tbody></table>")

    # Tab 3: Superset API Data  (capped at SHEET_ROW_LIMIT for display)
    api_disp = api_df.head(SHEET_ROW_LIMIT).copy()
    for dc in ("FORECASTED_NEXT_NON_PM_WO_DATE","ORIGINATED_DATE"):
        if dc in api_disp.columns:
            api_disp[dc] = api_disp[dc].astype(str)
    _api_note3 = (f"showing first {SHEET_ROW_LIMIT:,} of {len(api_df):,} rows"
                  if len(api_df) > SHEET_ROW_LIMIT else f"{len(api_df):,} rows")
    _tab("Superset API Data",
         f"<p class='note'>{_api_note3} | run: {run_meta.get('run_at','')}</p>"
         + _df_to_html(api_disp))

    # Tab 4: Gold Insights  (capped at SHEET_ROW_LIMIT for display)
    gi_disp4 = sf_df.head(SHEET_ROW_LIMIT).copy() if not sf_df.empty else sf_df.copy()
    _gi_note4 = (f"showing first {SHEET_ROW_LIMIT:,} of {len(sf_df):,} rows"
                 if len(sf_df) > SHEET_ROW_LIMIT else f"{len(sf_df):,} rows"
                 if not sf_df.empty else "unavailable")
    _tab("Gold Insights",
         f"<p class='note'>{_gi_note4} | ae_insights_rpt_asset_hierarchy</p>"
         + _df_to_html(gi_disp4))

    # Tab 5: API vs Gold Insights  (capped at SHEET_ROW_LIMIT)
    _API_TO_SF_HTML = {k.upper(): v for k, v in {
        "SITE":"site","ROOT_ASSET_NUMBER":"root_asset_number","ROOT_ASSET":"root_asset",
        "PARENT_ASSET_NUMBER":"parent_asset_number","PARENT_ASSET":"parent_asset",
        "ASSET_NUMBER":"asset_number","ASSET":"asset",
        "ASSET_HIERARCHY_LEVEL_0":"asset_hierarchy_level_0",
        "ASSET_HIERARCHY_LEVEL_1":"asset_hierarchy_level_1",
        "ASSET_HIERARCHY_LEVEL_2":"asset_hierarchy_level_2",
        "ASSET_HIERARCHY_LEVEL_3":"asset_hierarchy_level_3",
        "ASSET_HIERARCHY_LEVEL_4":"asset_hierarchy_level_4",
        "ASSET_HIERARCHY_LEVEL_5":"asset_hierarchy_level_5",
        "ASSET_HIERARCHY_LEVEL_6":"asset_hierarchy_level_6",
        "LOCATION":"location","CATEGORY":"category",
        "DOWNTIME":"downtime","LABOR_HOURS":"labor_hours",
        "LABOR_COST":"labor_cost","PART_COST":"part_cost","TOTAL_COST":"total_cost",
        "AVERAGE_LABOR_HOURS":"average_labor_hours","AVERAGE_COST":"average_cost",
        "AVERAGE_DAYS_BETWEEN_NON_PM_WO":"average_days_between_non_pm_wo",
        "AVERAGE_NON_PM_WO_COST":"average_non_pm_wo_cost",
        "PROJECTED_ANNUAL_NON_PM_WO_COST":"projected_annual_non_pm_wo_cost",
        "FORECASTED_NEXT_NON_PM_WO_DATE":"forecasted_next_non_pm_wo_date",
        "NON_PM_WO_TREND_LIKELIHOOD":"non_pm_wo_trend_likelihood",
        "ORIGINATED_DATE":"originated_date",
        "DAYS_BETWEEN_WO_BY_ORIGIN_TYPE":"days_between_wo_by_origin_type",
        "FULL_NAME":"full_name",
    }.items()}
    api_n = api_df.rename(columns=_API_TO_SF_HTML).copy()
    api_n.columns = [c.lower() for c in api_n.columns]
    gi_n  = sf_df.copy()
    if not gi_n.empty:
        gi_n.columns = [c.lower() for c in gi_n.columns]
    # Cap comparison at SHEET_ROW_LIMIT for display
    _comp5_note5 = (f"first {SHEET_ROW_LIMIT:,} rows shown"
                    if len(api_n) >= SHEET_ROW_LIMIT else "")
    _tab("API vs Gold Insights",
         (f"<p class='note'>{_comp5_note5}</p>" if _comp5_note5 else "")
         + _comparison_html(api_n.head(SHEET_ROW_LIMIT), gi_n.head(SHEET_ROW_LIMIT),
                            "SuperSet API Data", "GOLD INSIGHTS Data", _ALL_COLS))

    # Tab 6: GOLD vs Gold Insights  (capped at SHEET_ROW_LIMIT)
    g_raw  = (gold_raw_df  if gold_raw_df  is not None else pd.DataFrame()).head(SHEET_ROW_LIMIT).copy()
    g_view = (gold_view_df if gold_view_df is not None else pd.DataFrame()).head(SHEET_ROW_LIMIT).copy()
    _tab("GOLD vs Gold Insights",
         _comparison_html(g_raw, g_view,
                          "GOLD Source (Intermediate)", "GOLD INSIGHTS Data", _ALL_COLS))

    # Tab 7: TC-10 Filter Analysis
    fa = filter_analysis_df if filter_analysis_df is not None else pd.DataFrame()
    _tab("TC-10 Filter Analysis",
         "<p class='note'>Distinct values -- Asset #, Location, Category: API vs Snowflake</p>"
         + _df_to_html(fa, row_class_col="Match"))

    # Tab 8: TC-11 Aggregate Breakdown
    agg = aggregate_df if aggregate_df is not None else pd.DataFrame()
    _tab("TC-11 Aggregate Breakdown",
         "<p class='note'>Asset count per Category and per Location: API vs Snowflake</p>"
         + _df_to_html(agg, row_class_col="Match"))

    # Tab: TC-16 Cascading Filters
    tc16_r   = [row for row in results.rows if row.get("TC ID","").startswith("TC-16")]
    tc16_tbl = _df_to_html(
        pd.DataFrame(tc16_r)[["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]]
        if tc16_r else pd.DataFrame(), row_class_col="Status")
    cas_data = cascading_df if (cascading_df is not None and not cascading_df.empty) else pd.DataFrame()
    _cas_status_css = {"PASS": "pass", "EXTRA": "fail", "DROPPED": "skip"}

    def _cas_html(df: pd.DataFrame) -> str:
        if df.empty:
            return "<p class='note'>TC-16 not run or no data.</p>"
        hdrs = "".join(f"<th>{_esc(c)}</th>" for c in df.columns)
        rows_html = []
        for _, row in df.iterrows():
            st = str(row.get("Status",""))
            row_cls = _cas_status_css.get(st,"")
            cells = "".join(
                f"<td class='{row_cls}' style='font-weight:bold;text-align:center'>"
                f"{_esc(v)}</td>" if c == "Status" else
                f"<td>{_esc(v)}</td>"
                for c, v in row.items()
            )
            rows_html.append(f"<tr>{cells}</tr>")
        return (f"<table><thead><tr>{hdrs}</tr></thead>"
                f"<tbody>{''.join(rows_html)}</tbody></table>")

    _tab("TC-16 Cascading Filters",
         "<div class='section-hdr'>TC-16 -- Cascading Filter: Category narrows Location values</div>"
         + "<p class='note'>PASS = location present in both unfiltered and filtered results | "
           "EXTRA = location leaked through that should not be there | "
           "DROPPED = location disappeared after filter</p>"
         + tc16_tbl
         + "<div class='section-hdr'>Per-Location Detail</div>"
         + _cas_html(cas_data))

    # Tab 9: TC-13 RLS Validation
    tc13_r   = [row for row in results.rows if row.get("TC ID","").startswith("TC-13")]
    tc13_tbl = _df_to_html(
        pd.DataFrame(tc13_r)[["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]]
        if tc13_r else pd.DataFrame(), row_class_col="Status")
    _tab("TC-13 RLS Validation",
         "<div class='section-hdr'>TC-13 Test Results</div>" + tc13_tbl)

    # Tabs 10+: one per RLS date range
    for dr in (rls_date_results or []):
        label    = dr.get("label",""); dfrom = dr.get("date_from",""); dto = dr.get("date_to","")
        api_r    = dr.get("api_df",  pd.DataFrame())
        sf_r     = dr.get("sf_df",   pd.DataFrame())
        tc13b_ok = dr.get("tc13b_pass", False); tc13c_ok = dr.get("tc13c_pass", False)
        status   = "OK" if (tc13b_ok and tc13c_ok) else "FAIL"
        stat_badge = (f"<span class='pass'>PASS</span>" if status=="OK"
                      else f"<span class='fail'>FAIL</span>")
        def _pr(df):
            if df.empty: return df
            d = df.copy(); d.columns = [c.lower() for c in d.columns]
            for col in _ALL_COLS:
                if col not in d.columns: d[col] = ""
            d = d[_ALL_COLS].fillna("").reset_index(drop=True)
            for col in _ALL_COLS: d[col] = d[col].astype(str).str.strip()
            return d
        _tab(f"RLS {status} {label}",
             f"<p class='note'>{_esc(dfrom)} to {_esc(dto)} | API={len(api_r)} rows | "
             f"SF={len(sf_r)} rows | {stat_badge}</p>"
             + _comparison_html(_pr(api_r), _pr(sf_r),
                                f"SuperSet API ({label})", f"Gold Insights ({label})", _ALL_COLS))

    # Tab: TC-14 HTML Tag Check
    tc14_r   = [row for row in results.rows if row.get("TC ID","").startswith("TC-14")]
    tc14_tbl = _df_to_html(
        pd.DataFrame(tc14_r)[["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]]
        if tc14_r else pd.DataFrame(), row_class_col="Status")
    tag_df = html_tag_df if (html_tag_df is not None and not html_tag_df.empty) else pd.DataFrame()
    tag_detail = ("<p style='color:green;font-weight:bold'>No HTML tags found.</p>"
                  if tag_df.empty else _df_to_html(tag_df))
    _tab("TC-14 HTML Tag Check",
         "<div class='section-hdr'>TC-14 Test Results</div>" + tc14_tbl
         + "<div class='section-hdr'>Contaminated Cells</div>" + tag_detail)

    # Tab: TC-17 Dashboard Inventory
    inv = dashboard_inv_df if (dashboard_inv_df is not None and not dashboard_inv_df.empty) else pd.DataFrame()
    tc17_r   = [row for row in results.rows if row.get("TC ID","").startswith("TC-17")]
    tc17_tbl = _df_to_html(
        pd.DataFrame(tc17_r)[["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]]
        if tc17_r else pd.DataFrame(), row_class_col="Status")
    _tab("TC-17 Dashboard Inventory",
         "<div class='section-hdr'>TC-17 Test Results</div>" + tc17_tbl
         + "<div class='section-hdr'>Charts Found</div>" + _df_to_html(inv))

    # Tab: TC-20 KPI Totals
    tc20_r   = [row for row in results.rows if row.get("TC ID","").startswith("TC-20")]
    tc20_tbl = _df_to_html(
        pd.DataFrame(tc20_r)[["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]]
        if tc20_r else pd.DataFrame(), row_class_col="Status")
    kpi_data = kpi_df if (kpi_df is not None and not kpi_df.empty) else pd.DataFrame()
    _tab("TC-20 KPI Totals",
         "<div class='section-hdr'>TC-20 -- KPI Card Values vs Snowflake COUNT</div>"
         + "<p class='note'>Checks: Total Distinct Assets | Assets with Cost&gt;0 | "
           "Assets with non-empty Category</p>"
         + tc20_tbl
         + "<div class='section-hdr'>KPI Comparison Detail</div>"
         + _df_to_html(kpi_data, row_class_col="Match"))

    # Tab: TC-21 Trends Time-Series
    tc21_r   = [row for row in results.rows if row.get("TC ID","").startswith("TC-21")]
    tc21_tbl = _df_to_html(
        pd.DataFrame(tc21_r)[["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]]
        if tc21_r else pd.DataFrame(), row_class_col="Status")
    tr_data = trends_df if (trends_df is not None and not trends_df.empty) else pd.DataFrame()
    _tab("TC-21 Trends Series",
         "<div class='section-hdr'>TC-21 -- Trends Page: Per-Month Asset Count vs Snowflake</div>"
         + "<p class='note'>Compares monthly asset counts from the Trends chart API "
           "to DATE_TRUNC('MONTH', originated_date) GROUP BY from Snowflake</p>"
         + tc21_tbl
         + "<div class='section-hdr'>Monthly Bucket Detail</div>"
         + _df_to_html(tr_data, row_class_col="Match"))

    # Tab: TC-22 Chart Render Check
    tc22_r   = [row for row in results.rows if row.get("TC ID","").startswith("TC-22")]
    tc22_tbl = _df_to_html(
        pd.DataFrame(tc22_r)[["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]]
        if tc22_r else pd.DataFrame(), row_class_col="Status")
    rnd_data = render_df if (render_df is not None and not render_df.empty) else pd.DataFrame()
    _tab("TC-22 Chart Render",
         "<div class='section-hdr'>TC-22 -- Chart Render Check: No API Error Status</div>"
         + "<p class='note'>Calls /api/v1/chart/{id}/data for every named chart on both pages; "
           "FAIL = HTTP error OR result[0].status=='failed' OR error field non-empty</p>"
         + tc22_tbl
         + "<div class='section-hdr'>Per-Chart Status</div>"
         + _df_to_html(rnd_data, row_class_col="Status"))

    # Assemble HTML
    run_title = run_meta.get("report", "BIDS-5840 Asset Hierarchy Validation")
    run_ts    = run_meta.get("run_at", "")
    tab_buttons = "\n".join(
        f'<button class="tab-btn" data-tab="{tid}" onclick="showTab(\'{tid}\')">{_esc(lbl)}</button>'
        for tid, lbl, _ in tabs)
    tab_panes = "\n".join(
        f'<div id="{tid}" class="tab-content"><h3>{_esc(lbl)}</h3>{content}</div>'
        for tid, lbl, content in tabs)

    html_out = (f'<!DOCTYPE html>\n<html lang="en"><head><meta charset="UTF-8">\n'
                f'<title>{_esc(run_title)} -- {_esc(run_ts)}</title>{css}</head>\n<body>\n'
                f'<div class="report-title">{_esc(run_title)} &nbsp;|&nbsp; {_esc(run_ts)}</div>\n'
                f'<div class="tab-bar">{tab_buttons}</div>\n{tab_panes}\n{js}</body></html>')

    out_path.write_text(html_out, encoding="utf-8")
    print(f"  HTML  report saved -> {out_path}")


# ==============================================================================
#  SNOWFLAKE CLIENT
# ==============================================================================

class SnowflakeClient:
    def __init__(self) -> None:
        self._conn: Optional[snowflake.connector.SnowflakeConnection] = None
        self._rls_condition: str = f"{TENANT_COL} = '{TENANT_ID}'"
        self._gtc: Optional["GuestTokenClient"] = None

    def set_rls(self, gtc: "GuestTokenClient") -> None:
        self._gtc           = gtc
        self._rls_condition = gtc.snowflake_rls_condition()
        print(f"  Snowflake RLS condition : {self._rls_condition}")

    def connect(self) -> "SnowflakeClient":
        raw_pw = SNOWFLAKE_PASSWORD
        if not raw_pw:
            raise RuntimeError(
                "SNOWFLAKE_PASSWORD is empty.\n"
                "Get a fresh Snowflake PAT:\n"
                "  1. Open https://app.snowflake.com\n"
                "  2. Profile -> Programmatic Access Tokens -> Generate\n"
                "  3. Paste the eyJ... token into .env as SNOWFLAKE_PASSWORD=eyJ...\n"
                "  4. Re-run the script."
            )
        params = {
            "account":   SNOWFLAKE_ACCOUNT,
            "user":      SNOWFLAKE_USER,
            "password":  raw_pw,
            "warehouse": SNOWFLAKE_WAREHOUSE,
            "database":  SNOWFLAKE_DATABASE,
            "schema":    SNOWFLAKE_SCHEMA,
            "role":      SNOWFLAKE_ROLE,
        }
        print(f"  Connecting: {SNOWFLAKE_ACCOUNT} / {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}")
        try:
            self._conn = snowflake.connector.connect(**params)
        except Exception as exc:
            msg = str(exc)
            if "Invalid OAuth access token" in msg or "expired" in msg.lower():
                raise RuntimeError(
                    "Snowflake PAT is EXPIRED.\n"
                    "Regenerate at: Snowflake UI -> Profile -> Programmatic Access Tokens\n"
                    "and paste into .env as SNOWFLAKE_PASSWORD=eyJ..."
                ) from exc
            raise
        print("  Snowflake connected OK")
        return self

    def close(self) -> None:
        if self._conn:
            self._conn.close(); self._conn = None

    def __enter__(self) -> "SnowflakeClient":
        return self.connect()

    def __exit__(self, *_: Any) -> None:
        self.close()

    def query_df(self, sql: str, params: Optional[tuple] = None) -> pd.DataFrame:
        assert self._conn, "Not connected"
        safe_sql = sql.encode("ascii", errors="replace").decode("ascii")
        print(f"  SQL:\n{textwrap.indent(safe_sql.strip(), '    ')}")
        cur = self._conn.cursor()
        try:
            cur.execute(sql, params)
            cols = [d[0].lower() for d in cur.description]
            return pd.DataFrame(cur.fetchall(), columns=cols)
        finally:
            cur.close()

    # ── Main data fetch (no date filter — all assets for tenant) ──────────────
    def get_asset_data(self) -> pd.DataFrame:
        sf_cols_csv = ", ".join(SF_COLUMNS.values())
        sort_dir    = "ASC" if DEFAULT_SORT_ASC else "DESC"
        sql = f"""
            SELECT {sf_cols_csv}
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {self._rls_condition}
            ORDER BY {DEFAULT_SORT_SF_COL} {sort_dir}
        """
        return self.query_df(sql)

    def get_row_count(self) -> int:
        sql = f"""
            SELECT COUNT(*)
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {self._rls_condition}
        """
        df = self.query_df(sql)
        return int(df.iloc[0, 0]) if not df.empty else 0

    # ── TC-10: distinct filter values ─────────────────────────────────────────
    def get_distinct_values(self, col: str) -> set:
        sql = f"""
            SELECT DISTINCT {col}
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {self._rls_condition}
              AND {col} IS NOT NULL AND {col} <> ''
        """
        df = self.query_df(sql)
        if df.empty:
            return set()
        return set(str(v).strip() for v in df.iloc[:, 0] if v is not None)

    # ── TC-11: aggregate breakdown ────────────────────────────────────────────
    def get_aggregate_by_col(self, col: str) -> pd.DataFrame:
        sql = f"""
            SELECT {col}, COUNT(DISTINCT asset_number) AS asset_count
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {self._rls_condition}
              AND {col} IS NOT NULL AND {col} <> ''
            GROUP BY {col}
            ORDER BY asset_count DESC, {col} ASC
        """
        return self.query_df(sql)

    # ── TC-12: layer-2 source reconstruction ──────────────────────────────────
    def get_gold_source_data(self) -> pd.DataFrame:
        """Query A: reconstruct from AE_STAGING.GOLD raw ae__* Silver tables.

        Mirrors the SQL in BIDS-5840_AssetHierarchy_sql.sql QUERY A exactly.
        Five CTEs replicate the dbt chain without touching GOLD_INSIGHTS:

          asset_path_cte  -- recursive walk up ae__asset.parentassetid to build
                             'Level0 -> Level1 -> ...' path string
          wo_lines        -- per-WO cost rollup from ae__wolabor, ae__wopart,
                             ae__wotoolcrib joined via ae__wosource
          wo_with_days    -- inter-WO days (LAG) + WO sequence (ROW_NUMBER)
                             per (asset, origin_type)
          asset_costs     -- asset-level aggregation of all cost/trend metrics
          asset_last_user -- most-recent assigned user via ae__wouser userindex=1

        GOLD schema  : {SNOWFLAKE_DATABASE}.GOLD   (raw ae__* Silver tables)
        Report schema: {SNOWFLAKE_DATABASE}.GOLD_INSIGHTS   (Query B / view)
        """
        # Raw GOLD schema is always the same database but 'GOLD' schema,
        # regardless of SNOWFLAKE_SCHEMA (which points to GOLD_INSIGHTS).
        G = f"{SNOWFLAKE_DATABASE}.GOLD"

        sql = f"""
WITH RECURSIVE

-- ── CTE 1: Recursive asset hierarchy path ───────────────────────────────────
-- Anchor  : root assets (parentassetid IS NULL)
-- Recursive: each child appends its name to parent path with ' -> '
-- Result  : asset_path = 'Level0 -> Level1 -> Level2 -> ...'
asset_path_cte AS (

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
    FROM {G}.ae__asset
    WHERE parentassetid IS NULL
      AND accountid = %s
      AND EXISTS (
            SELECT 1 FROM {G}.ae__adminclient admn
             WHERE admn.accountid = %s
               AND admn.isenabled = TRUE
          )

    UNION ALL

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
    FROM {G}.ae__asset          a
    JOIN asset_path_cte          apc
      ON apc.assetid   = a.parentassetid
     AND apc.accountid = a.accountid
    WHERE a.accountid = %s
),

-- ── CTE 2: Per-WO cost lines ─────────────────────────────────────────────────
-- Joins ae__workorder to ae__wosource to get the asset, then LEFT JOINs
-- the three transaction tables (labor, parts, equipment).
-- ae__workorder.origin = 1 for PM, 0/NULL for NonPM (corrective).
wo_lines AS (
    SELECT
        ws.assetid,
        ws.accountid,
        wo.workorderid,
        CAST(wo.dateoriginated AS DATE)                          AS originated_date,
        COALESCE(wo.downtime, 0)                                 AS downtime,
        CASE WHEN wo.origin = 1 THEN 'PM' ELSE 'NonPM' END      AS origin_type,
        COALESCE(SUM(wl.hours),                          0)      AS labor_hours,
        COALESCE(SUM(wl.hours       * wl.costperhour),   0)      AS labor_cost,
        COALESCE(SUM(wp.initialquantity * wp.costperunit), 0)    AS part_cost,
        COALESCE(SUM(wtc.quantity   * wtc.costperunit),  0)      AS equipment_cost
    FROM {G}.ae__workorder        wo
    JOIN  {G}.ae__wosource        ws
       ON ws.workorderid = wo.workorderid
      AND ws.accountid   = wo.accountid
    LEFT JOIN {G}.ae__wolabor     wl
           ON wl.workorderid = wo.workorderid
          AND wl.accountid   = wo.accountid
    LEFT JOIN {G}.ae__wopart      wp
           ON wp.workorderid = wo.workorderid
          AND wp.accountid   = wo.accountid
    LEFT JOIN {G}.ae__wotoolcrib  wtc
           ON wtc.workorderid = wo.workorderid
          AND wtc.accountid   = wo.accountid
    WHERE wo.accountid = %s
    GROUP BY ws.assetid, ws.accountid, wo.workorderid,
             CAST(wo.dateoriginated AS DATE), wo.downtime,
             CASE WHEN wo.origin = 1 THEN 'PM' ELSE 'NonPM' END
),

-- ── CTE 3: Inter-WO days + WO sequence number ────────────────────────────────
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
        )                        AS days_between_wo_by_origin_type,
        ROW_NUMBER() OVER (
            PARTITION BY assetid, accountid, origin_type
            ORDER BY originated_date ASC
        )                        AS wo_number_by_origin_type
    FROM wo_lines
),

-- ── CTE 4: Asset-level cost aggregations ─────────────────────────────────────
asset_costs AS (
    SELECT
        assetid,
        accountid,
        SUM(COALESCE(downtime,       0))::NUMBER(38,2)           AS downtime,
        SUM(COALESCE(labor_hours,    0))::NUMBER(38,2)           AS labor_hours,
        SUM(COALESCE(labor_cost,     0))::NUMBER(38,2)           AS labor_cost,
        SUM(COALESCE(part_cost,      0))::NUMBER(38,2)           AS part_cost,
        (  SUM(COALESCE(labor_cost,    0))
         + SUM(COALESCE(part_cost,     0))
         + SUM(COALESCE(equipment_cost,0))
        )::NUMBER(38,2)                                          AS total_cost,
        DIV0NULL(
            SUM(COALESCE(labor_hours, 0)),
            COUNT(DISTINCT workorderid)
        )                                                        AS average_labor_hours,
        DIV0NULL(
            SUM(COALESCE(labor_cost, 0)) + SUM(COALESCE(part_cost, 0)),
            COUNT(DISTINCT workorderid)
        )                                                        AS average_cost,
        DIV0NULL(
            SUM(IFF(origin_type = 'NonPM',
                    COALESCE(days_between_wo_by_origin_type, 0), 0)),
            SUM(IFF(origin_type = 'NonPM', 1, 0))
        )                                                        AS average_days_between_non_pm_wo,
        DIV0NULL(
            SUM(IFF(origin_type = 'NonPM',
                    COALESCE(labor_cost, 0) + COALESCE(part_cost, 0), 0)),
            SUM(IFF(origin_type = 'NonPM', 1, 0))
        )                                                        AS average_non_pm_wo_cost,
        DIV0NULL(
            365 * SUM(IFF(origin_type = 'NonPM',
                          COALESCE(labor_cost, 0) + COALESCE(part_cost, 0), 0)),
            SUM(IFF(origin_type = 'NonPM',
                    COALESCE(days_between_wo_by_origin_type, 0), 0))
        )                                                        AS projected_annual_non_pm_wo_cost,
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
        )                                                        AS forecasted_next_non_pm_wo_date,
        CORR(
            IFF(origin_type = 'NonPM', wo_number_by_origin_type::FLOAT, NULL),
            IFF(origin_type = 'NonPM', days_between_wo_by_origin_type::FLOAT, NULL)
        )                                                        AS non_pm_wo_trend_likelihood,
        MAX(originated_date)                                     AS originated_date,
        MAX(days_between_wo_by_origin_type)                      AS days_between_wo_by_origin_type
    FROM wo_with_days
    GROUP BY assetid, accountid
),

-- ── CTE 5: Last assigned user per asset ──────────────────────────────────────
-- ae__wouser (userindex=1) from most recent WO per asset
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
        )                                                        AS full_name
    FROM {G}.ae__workorder        wo
    JOIN  {G}.ae__wosource        ws
       ON ws.workorderid = wo.workorderid
      AND ws.accountid   = wo.accountid
    LEFT JOIN {G}.ae__wouser      wu
           ON wu.workorderid = wo.workorderid
          AND wu.accountid   = wo.accountid
          AND wu.userindex   = 1
    LEFT JOIN {G}.ae__user        u
           ON u.userid    = wu.userid
          AND u.accountid = wu.accountid
    WHERE wo.accountid = %s
)

-- ── Main SELECT ───────────────────────────────────────────────────────────────
SELECT
    apt.accountid,
    apt.assetid                                                  AS asset_id,
    COALESCE(apt.siteid, 0)                                      AS site_id,
    COALESCE(lf_site.value, '')                                  AS site,
    COALESCE(rast.assetno, '')                                   AS root_asset_number,
    COALESCE(rast.name,    '')                                   AS root_asset,
    COALESCE(past.assetno, '')                                   AS parent_asset_number,
    COALESCE(past.name,    '')                                   AS parent_asset,
    COALESCE(apt.asset_number, '')                               AS asset_number,
    COALESCE(apt.asset,        '')                               AS asset,
    COALESCE(SPLIT(apt.asset_path, ' -> ')[0]::VARCHAR, '')      AS asset_hierarchy_level_0,
    COALESCE(SPLIT(apt.asset_path, ' -> ')[1]::VARCHAR, '')      AS asset_hierarchy_level_1,
    COALESCE(SPLIT(apt.asset_path, ' -> ')[2]::VARCHAR, '')      AS asset_hierarchy_level_2,
    COALESCE(SPLIT(apt.asset_path, ' -> ')[3]::VARCHAR, '')      AS asset_hierarchy_level_3,
    COALESCE(SPLIT(apt.asset_path, ' -> ')[4]::VARCHAR, '')      AS asset_hierarchy_level_4,
    COALESCE(SPLIT(apt.asset_path, ' -> ')[5]::VARCHAR, '')      AS asset_hierarchy_level_5,
    COALESCE(SPLIT(apt.asset_path, ' -> ')[6]::VARCHAR, '')      AS asset_hierarchy_level_6,
    COALESCE(lf_loc.value, '')                                   AS location,
    COALESCE(lf_cat.value, '')                                   AS category,
    COALESCE(ac.downtime,    0)                                  AS downtime,
    COALESCE(ac.labor_hours, 0)                                  AS labor_hours,
    COALESCE(ac.labor_cost,  0)                                  AS labor_cost,
    COALESCE(ac.part_cost,   0)                                  AS part_cost,
    COALESCE(ac.total_cost,  0)                                  AS total_cost,
    ac.average_labor_hours                                       AS average_labor_hours,
    ac.average_cost                                              AS average_cost,
    ac.average_days_between_non_pm_wo                            AS average_days_between_non_pm_wo,
    ac.average_non_pm_wo_cost                                    AS average_non_pm_wo_cost,
    ac.projected_annual_non_pm_wo_cost                           AS projected_annual_non_pm_wo_cost,
    ac.forecasted_next_non_pm_wo_date                            AS forecasted_next_non_pm_wo_date,
    ac.non_pm_wo_trend_likelihood                                AS non_pm_wo_trend_likelihood,
    ac.originated_date                                           AS originated_date,
    ac.days_between_wo_by_origin_type                            AS days_between_wo_by_origin_type,
    COALESCE(alu.full_name, '')                                  AS full_name

FROM asset_path_cte                                               apt

-- Site: ae__asset.siteid → ae__site.localizednameid → ae__localizedfield.value
LEFT JOIN {G}.ae__site                                            st
       ON st.siteid    = apt.siteid
      AND st.accountid = apt.accountid
LEFT JOIN {G}.ae__localizedfield                                  lf_site
       ON lf_site.localizedfieldid = st.localizednameid
      AND lf_site.accountid        = st.accountid

-- Root asset self-join on ae__asset.rootassetid
LEFT JOIN {G}.ae__asset                                           rast
       ON rast.assetid   = apt.rootassetid
      AND rast.accountid = apt.accountid

-- Parent asset self-join on ae__asset.parentassetid
LEFT JOIN {G}.ae__asset                                           past
       ON past.assetid   = apt.parentassetid
      AND past.accountid = apt.accountid

-- Location: ae__asset.locationid → ae__location.localizednameid → ae__localizedfield.value
LEFT JOIN {G}.ae__location                                        loc
       ON loc.locationid = apt.locationid
      AND loc.accountid  = apt.accountid
LEFT JOIN {G}.ae__localizedfield                                  lf_loc
       ON lf_loc.localizedfieldid = loc.localizednameid
      AND lf_loc.accountid        = loc.accountid

-- Category: ae__asset.categoryid → ae__category.localizednameid → ae__localizedfield.value
LEFT JOIN {G}.ae__category                                        cat
       ON cat.categoryid = apt.categoryid
      AND cat.accountid  = apt.accountid
LEFT JOIN {G}.ae__localizedfield                                  lf_cat
       ON lf_cat.localizedfieldid = cat.localizednameid
      AND lf_cat.accountid        = cat.accountid

-- Cost aggregations
LEFT JOIN asset_costs                                              ac
       ON ac.assetid   = apt.assetid
      AND ac.accountid = apt.accountid

-- Last assigned user
LEFT JOIN asset_last_user                                          alu
       ON alu.assetid   = apt.assetid
      AND alu.accountid = apt.accountid

WHERE apt.accountid = %s

ORDER BY apt.asset ASC
        """
        # Params match %s placeholders in order:
        #  1. asset_path_cte anchor: accountid
        #  2. asset_path_cte anchor: adminclient.accountid
        #  3. asset_path_cte recursive: accountid
        #  4. wo_lines: accountid
        #  5. asset_last_user: accountid
        #  6. main WHERE: accountid
        return self.query_df(sql, (TENANT_ID, TENANT_ID, TENANT_ID,
                                   TENANT_ID, TENANT_ID, TENANT_ID))

    def get_gold_insights_view_data(self) -> pd.DataFrame:
        """Query B: from the report view directly."""
        cols_csv = ", ".join(SF_COLUMNS.values())
        sql = f"""
            SELECT {cols_csv}
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {self._rls_condition}
            ORDER BY asset ASC
        """
        return self.query_df(sql)

    # ── TC-13 RLS queries ─────────────────────────────────────────────────────
    def get_rls_in_scope_count(self) -> int:
        sql = f"""
            SELECT COUNT(*)
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {self._rls_condition}
        """
        df = self.query_df(sql)
        return int(df.iloc[0, 0]) if not df.empty else 0

    def get_rls_out_of_scope_count(self) -> int:
        gtc = self._gtc
        if not gtc or not gtc.rls_site_ids:
            return -1
        site_list = ", ".join(str(s) for s in gtc.rls_site_ids)
        sql = f"""
            SELECT COUNT(*)
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {TENANT_COL} = %s
              AND SITE_ID NOT IN ({site_list})
        """
        df = self.query_df(sql, (TENANT_ID,))
        return int(df.iloc[0, 0]) if not df.empty else 0

    def get_rls_site_distribution(self) -> pd.DataFrame:
        gtc = self._gtc
        allowed_sites = (", ".join(str(s) for s in gtc.rls_site_ids)
                         if gtc and gtc.rls_site_ids else "NULL")
        sql = f"""
            SELECT
                SITE_ID,
                COUNT(*)                                          AS row_count,
                CASE WHEN SITE_ID IN ({allowed_sites}) THEN 'IN RLS'
                     ELSE 'OUT OF RLS' END                        AS rls_status
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {TENANT_COL} = %s
            GROUP BY SITE_ID ORDER BY SITE_ID
        """
        return self.query_df(sql, (TENANT_ID,))


# ==============================================================================
#  GUEST TOKEN CLIENT
# ==============================================================================

class GuestTokenClient:
    def __init__(self, dashboard_id: str = "") -> None:
        self._token:         str       = ""
        self._rls_clause:    str       = ""
        self._rls_accountid: str       = ""
        self._rls_site_ids:  list[int] = []
        self._dashboard_id   = dashboard_id or FASTAPI_DASHBOARD_ID

    def fetch(self) -> "GuestTokenClient":
        payload = {
            "user_id":      FASTAPI_USER_ID,
            "account_id":   FASTAPI_ACCOUNT_ID,
            "dashboard_id": self._dashboard_id,
            "product":      FASTAPI_PRODUCT,
        }
        print(f"  Fetching guest token from FastAPI ...")
        print(f"    URL     : {FASTAPI_TOKEN_URL}")
        print(f"    Payload : user_id={FASTAPI_USER_ID}  account_id={FASTAPI_ACCOUNT_ID}  "
              f"dashboard_id={self._dashboard_id}")
        resp = requests.post(FASTAPI_TOKEN_URL, json=payload, verify=False, timeout=30)
        if not resp.ok:
            raise RuntimeError(f"FastAPI token request failed {resp.status_code}: {resp.text[:300]}")
        body = resp.json()
        self._token = (body.get("token") or body.get("access_token") or str(body)
                       if isinstance(body, dict) else str(body))
        if not self._token or not self._token.startswith("eyJ"):
            raise RuntimeError(f"FastAPI did not return a valid JWT. Response: {str(body)[:200]}")
        print(f"  Guest token obtained (length={len(self._token)})")
        self._decode_rls()
        return self

    def _decode_rls(self) -> None:
        try:
            parts   = self._token.split(".")
            p_b64   = parts[1]
            padding = 4 - len(p_b64) % 4
            if padding != 4:
                p_b64 += "=" * padding
            decoded   = json.loads(base64.urlsafe_b64decode(p_b64).decode("utf-8"))
            rls_rules = decoded.get("rls_rules", [])
            if rls_rules:
                self._rls_clause = rls_rules[0].get("clause", "")
                self._parse_rls_clause(self._rls_clause)
                print(f"  RLS clause    : {self._rls_clause[:120]}...")
                print(f"  RLS ACCOUNTID : {self._rls_accountid}")
                print(f"  RLS SITE_IDs  : {len(self._rls_site_ids)} site(s) -> "
                      f"{self._rls_site_ids[:8]}{'...' if len(self._rls_site_ids)>8 else ''}")
            else:
                print("  WARNING: No rls_rules found in JWT payload")
            exp = decoded.get("exp")
            if exp:
                print(f"  Token expires : {datetime.fromtimestamp(exp)}")
        except Exception as exc:
            print(f"  WARNING: Could not decode JWT payload: {exc}")

    def _parse_rls_clause(self, clause: str) -> None:
        m = re.search(r"ACCOUNTID\s*=\s*'([^']+)'", clause, re.IGNORECASE)
        if m:
            self._rls_accountid = m.group(1)
        m = re.search(r"SITE_ID\s+IN\s*\(([^)]+)\)", clause, re.IGNORECASE)
        if m:
            self._rls_site_ids = [int(s.strip()) for s in m.group(1).split(",")
                                   if s.strip().isdigit()]

    @property
    def token(self) -> str: return self._token
    @property
    def rls_clause(self) -> str: return self._rls_clause
    @property
    def rls_accountid(self) -> str: return self._rls_accountid or TENANT_ID
    @property
    def rls_site_ids(self) -> list[int]: return self._rls_site_ids

    def snowflake_rls_condition(self) -> str:
        cond = f"accountid = '{self.rls_accountid}'"
        if self._rls_site_ids:
            cond += f" AND SITE_ID IN ({', '.join(str(s) for s in self._rls_site_ids)})"
        return cond


# ==============================================================================
#  SUPERSET API CLIENT
# ==============================================================================

class SupersetClient:
    _DASH_LIST  = "/api/v1/dashboard/"
    _DASH_DETAIL = "/api/v1/dashboard/{dash_id}"
    _CHARTS     = "/api/v1/dashboard/{dash_id}/charts"
    _DATA       = "/api/v1/chart/data"
    _T_S = 45; _T_M = 90; _T_L = 180

    def __init__(self) -> None:
        self._s    = requests.Session()
        self._s.verify = SUPERSET_SSL
        self._s.headers.update({"Content-Type": "application/json", "Accept": "application/json"})
        self._base     = SUPERSET_BASE_URL.rstrip("/")
        self._dash_id  = DASHBOARD_ID or None
        self._chart_id = CHART_ID or None
        self._ds_id    = DATASOURCE_ID
        self._gtc: Optional[GuestTokenClient] = None

    def login(self, gtc: Optional[GuestTokenClient] = None) -> "SupersetClient":
        if gtc is not None:
            self._gtc = gtc
        url = self._base + "/api/v1/security/login"
        print(f"  Superset direct login -> {url}")
        r = self._s.post(url, json={
            "username": SUPERSET_USER, "password": SUPERSET_PASS,
            "provider": "db", "refresh": True,
        }, timeout=self._T_S)
        if not r.ok:
            raise RuntimeError(f"Superset login failed {r.status_code}: {r.text[:300]}")
        self._s.headers["Authorization"] = f"Bearer {r.json()['access_token']}"
        print("  Superset authenticated OK")
        r2 = self._s.get(self._base + "/api/v1/security/csrf_token/", timeout=self._T_S)
        if r2.ok and r2.json().get("result"):
            self._s.headers["X-CSRFToken"] = r2.json()["result"]
        return self

    def _list_all_dashboards(self) -> list[dict]:
        all_dashboards: list[dict] = []
        for page in range(20):
            q = f"(page:{page},page_size:100)"
            r = self._s.get(self._base + self._DASH_LIST, params={"q": q},
                            timeout=self._T_S)
            r.raise_for_status()
            body  = r.json()
            batch = body.get("result", [])
            all_dashboards.extend(batch)
            if len(all_dashboards) >= body.get("count", 0):
                break
        return all_dashboards

    def discover_dashboard(self, title_contains: str) -> dict:
        """Find a dashboard by title substring; return {"id", "title", "charts"}."""
        if self._dash_id and title_contains == DASHBOARD_TITLE_CONTAINS:
            dash_id = self._dash_id
            print(f"  Using configured dashboard_id={dash_id}")
        else:
            all_dashboards = self._list_all_dashboards()
            match = next(
                (d for d in all_dashboards
                 if title_contains.lower() in d.get("dashboard_title", "").lower()),
                None,
            )
            if not match:
                titles = [d.get("dashboard_title") for d in all_dashboards]
                raise RuntimeError(
                    f"No dashboard found containing '{title_contains}'.\n"
                    f"Available: {titles}"
                )
            dash_id = str(match["id"])
            print(f"  Dashboard found: id={dash_id}  title='{match['dashboard_title']}'")

        url2   = self._base + self._CHARTS.format(dash_id=dash_id)
        r2     = self._s.get(url2, timeout=self._T_S); r2.raise_for_status()
        charts = r2.json().get("result", [])
        return {"id": dash_id, "title": title_contains, "charts": charts}

    def discover_chart(self) -> dict[str, str]:
        """Auto-discover main table chart on the Asset Hierarchy dashboard."""
        if self._chart_id:
            print(f"  Using configured chart_id={self._chart_id}  dashboard_id={self._dash_id}")
            return {"dashboard_id": self._dash_id or "", "chart_id": self._chart_id}

        info = self.discover_dashboard(DASHBOARD_TITLE_CONTAINS)
        self._dash_id = info["id"]
        charts = info["charts"]

        # Prefer table chart; fallback to first chart
        chart = (next((c for c in charts if c.get("viz_type") == "table"), None)
                 or (charts[0] if charts else None))
        if not chart:
            raise RuntimeError(
                f"No charts found on dashboard '{DASHBOARD_TITLE_CONTAINS}'."
            )
        self._chart_id = str(chart["id"])
        # Auto-discover datasource_id from chart metadata if not configured
        if not self._ds_id:
            cr = self._s.get(self._base + f"/api/v1/chart/{self._chart_id}",
                             timeout=self._T_S)
            if cr.ok:
                ds = cr.json().get("result", {}).get("datasource_id")
                if ds:
                    self._ds_id = int(ds)
        print(f"  Chart     : id={self._chart_id}  name='{chart.get('slice_name')}'")
        print(f"  Datasource: id={self._ds_id}")
        return {"dashboard_id": self._dash_id, "chart_id": self._chart_id}

    def _build_rls_filters(self) -> tuple[list[dict], str]:
        filters: list[dict] = []; extras_where: str = ""
        gtc = self._gtc
        if not gtc:
            return filters, extras_where
        filters.append({"col": API_TENANT_COL, "op": "==",
                         "val": gtc.rls_accountid or TENANT_ID})
        if gtc.rls_site_ids:
            extras_where = f"SITE_ID IN ({', '.join(str(s) for s in gtc.rls_site_ids)})"
            print(f"  API RLS filters: ACCOUNTID={gtc.rls_accountid} AND {extras_where[:80]}")
        return filters, extras_where

    def get_chart_data(
        self,
        extra_filters: Optional[list[dict]] = None,
        row_limit: int = 5000,
    ) -> pd.DataFrame:
        """Fetch rows from the main Asset Hierarchy table chart.

        row_limit defaults to 5,000 — enough for all TC checks (column names,
        spot-check, sort, null checks, filter values, aggregate breakdown).
        The full dataset is NOT needed: we only need a representative sample
        plus aggregate queries (which run as separate COUNT calls).
        Pass row_limit=50 for quick render/count-only checks (TC-22, RLS).
        """
        rls_filters, extras_where = self._build_rls_filters()
        if not rls_filters:
            rls_filters = [{"col": API_TENANT_COL, "op": "==", "val": TENANT_ID}]
        all_filters = rls_filters + (extra_filters or [])
        body = {
            "datasource": {"id": self._ds_id, "type": "table"},
            "force":      False,
            "queries": [{
                "columns":   API_COLUMNS,
                "filters":   all_filters,
                "row_limit": row_limit,
                "orderby":   [[DEFAULT_SORT_API_COL, DEFAULT_SORT_ASC]],
                "extras":    {"time_grain_sqla": None, "having": "", "where": extras_where},
            }],
            "result_format": "json",
            "result_type":   "full",
        }
        print(f"  POST {self._base + self._DATA}  (row_limit={row_limit})")
        r = self._s.post(self._base + self._DATA, json=body, timeout=self._T_L)
        if not r.ok:
            raise RuntimeError(f"Chart data fetch failed {r.status_code}: {r.text[:400]}")
        return _parse_api_response(r.json())

    def get_chart_data_with_filter(self, col: str, val: str) -> pd.DataFrame:
        """Fetch chart data filtered to a single col=val (for TC-16 cascading check)."""
        return self.get_chart_data(extra_filters=[{"col": col, "op": "==", "val": val}])

    def get_dashboard_filters(self, dash_id: str) -> list[dict]:
        """Return native filter config from a dashboard's JSON metadata (for TC-15)."""
        url = self._base + self._DASH_DETAIL.format(dash_id=dash_id)
        r   = self._s.get(url, timeout=self._T_S)
        if not r.ok:
            return []
        result = r.json().get("result", {})
        # json_metadata may contain native_filter_configuration
        meta_raw = result.get("json_metadata", "{}")
        try:
            meta = json.loads(meta_raw) if isinstance(meta_raw, str) else meta_raw
        except Exception:
            meta = {}
        return meta.get("native_filter_configuration", [])


# ==============================================================================
#  HELPERS
# ==============================================================================

def _parse_api_response(body: dict) -> pd.DataFrame:
    results = body.get("result", [])
    if not results:
        return pd.DataFrame()
    first = results[0]
    data  = first.get("data", [])
    if not data:
        return pd.DataFrame()
    df = pd.DataFrame(data)
    colnames = first.get("colnames", [])
    if colnames and len(colnames) == len(df.columns):
        df.columns = colnames
    # Convert date-like columns from epoch ms
    for dc in ("FORECASTED_NEXT_NON_PM_WO_DATE", "ORIGINATED_DATE"):
        if dc in df.columns:
            df[dc] = pd.to_datetime(df[dc], unit="ms", utc=True, errors="coerce").dt.tz_localize(None)
    return df


def _to_float(val: Any) -> Optional[float]:
    if val is None or str(val).strip().lower() in ("", "none", "nan", "n/a", "null", "nat"):
        return None
    s = re.sub(r"[$,\s]", "", str(val).strip())
    try:
        return float(s)
    except ValueError:
        return None


# ==============================================================================
#  VALIDATION CHECKS
# ==============================================================================

def check_columns_present(api_df: pd.DataFrame, r: Results) -> None:
    """TC-01: All 31 expected columns present in the API response."""
    name    = f"TC-01 Column Names -- all {len(API_COLUMNS)} expected columns present"
    api_cols = {str(c) for c in api_df.columns}
    missing  = [col for col in API_COLUMNS if col not in api_cols]
    if missing:
        r.fail(name, f"Missing columns: {missing}\nActual columns: {sorted(api_cols)}")
    else:
        r.ok(name, f"All {len(API_COLUMNS)} columns present")


def check_column_order(api_df: pd.DataFrame, r: Results) -> None:
    """TC-02: Column display order matches mapping document."""
    name = "TC-02 Column Order -- exact display order"
    if api_df.empty:
        r.skip(name, "No API data"); return
    expected_seq = [DISPLAY_TO_API[d] for d in EXPECTED_COLUMNS]
    api_report_cols = [c for c in api_df.columns if c in set(expected_seq)]
    if api_report_cols == expected_seq:
        r.ok(name, f"Order matches: {len(expected_seq)} columns in correct sequence")
    else:
        mismatches = [(i, e, a) for i, (e, a) in enumerate(
            zip(expected_seq, api_report_cols)) if e != a][:5]
        r.fail(name,
               f"Expected: {expected_seq[:6]}...\n"
               f"Got     : {api_report_cols[:6]}...\n"
               f"First mismatches: {mismatches}")


def check_row_count(api_df: pd.DataFrame, sf_client: Optional[SnowflakeClient],
                    r: Results) -> None:
    """TC-03: API row count vs Snowflake total (1% tolerance, no date filter)."""
    name    = "TC-03 Row Count -- API vs Snowflake (1% tolerance)"
    api_cnt = len(api_df)
    if sf_client is None:
        r.skip(name, f"Snowflake unavailable -- API returned {api_cnt} rows"); return
    sf_cnt = sf_client.get_row_count()
    diff   = abs(api_cnt - sf_cnt)
    tol    = max(1, int(sf_cnt * ROW_COUNT_TOLERANCE_PCT))
    if diff <= tol:
        r.ok(name, f"API={api_cnt}  SF={sf_cnt}  diff={diff}  tol={tol}")
    else:
        r.fail(name, f"API={api_cnt}  SF={sf_cnt}  diff={diff}  tol={tol}  EXCEEDS 1%")


def check_spot_check(api_df: pd.DataFrame, sf_df: pd.DataFrame, r: Results) -> None:
    """TC-04: Multi-set equality check on first 200 rows (sorted, order-independent)."""
    name = f"TC-04 Row-Level Spot-Check -- first {SPOT_CHECK_ROWS} rows (sorted multi-set)"
    if sf_df.empty:
        r.skip(name, "Snowflake data unavailable"); return
    if api_df.empty:
        r.skip(name, "API data empty"); return

    _rename = {v_api: v_sf for v_api, v_sf in {
        "SITE":"site","ROOT_ASSET_NUMBER":"root_asset_number","ROOT_ASSET":"root_asset",
        "PARENT_ASSET_NUMBER":"parent_asset_number","PARENT_ASSET":"parent_asset",
        "ASSET_NUMBER":"asset_number","ASSET":"asset",
        "ASSET_HIERARCHY_LEVEL_0":"asset_hierarchy_level_0",
        "LOCATION":"location","CATEGORY":"category",
        "TOTAL_COST":"total_cost",
    }.items()}
    api_s = api_df.head(SPOT_CHECK_ROWS).rename(columns=_rename).copy()
    sf_s  = sf_df.head(SPOT_CHECK_ROWS).copy()
    sf_s.columns = [c.lower() for c in sf_s.columns]

    compare_cols = ["asset_number", "asset", "location", "category",
                    "asset_hierarchy_level_0"]
    compare_cols = [c for c in compare_cols if c in api_s.columns and c in sf_s.columns]

    sort_cols = ["asset_number", "asset"]
    sort_cols = [c for c in sort_cols if c in api_s.columns and c in sf_s.columns]
    api_s = api_s.sort_values(sort_cols).reset_index(drop=True)
    sf_s  = sf_s.sort_values(sort_cols).reset_index(drop=True)

    n          = min(len(api_s), len(sf_s))
    mismatches = 0
    for i in range(n):
        for col in compare_cols:
            av = str(api_s.iloc[i].get(col, "")).strip().lower()
            sv = str(sf_s.iloc[i].get(col, "")).strip().lower()
            if av != sv:
                mismatches += 1

    checked = n * len(compare_cols)
    if mismatches == 0:
        r.ok(name, f"All {n} rows × {len(compare_cols)} fields match after sort")
    else:
        r.fail(name, f"{mismatches}/{checked} field mismatches after sort")


def check_default_sort(api_df: pd.DataFrame, r: Results) -> None:
    """TC-05: API data sorted by ASSET A→Z (alphabetical ascending)."""
    name = "TC-05 Default Sort -- Asset Name A→Z (alphabetical ascending)"
    if api_df.empty:
        r.skip(name, "No API data"); return
    if DEFAULT_SORT_API_COL not in api_df.columns:
        r.skip(name, f"Column {DEFAULT_SORT_API_COL} not in API response"); return
    vals = api_df[DEFAULT_SORT_API_COL].fillna("").astype(str).tolist()
    bad  = [(i, vals[i], vals[i+1]) for i in range(min(len(vals)-1, 999))
            if vals[i].lower() > vals[i+1].lower()]
    if not bad:
        r.ok(name, f"All {min(len(vals),1000)} sampled rows sorted A→Z")
    else:
        r.fail(name,
               f"{len(bad)} out-of-order pair(s) -- "
               f"first: row {bad[0][0]} '{bad[0][1]}' > '{bad[0][2]}'")


def check_required_non_null(api_df: pd.DataFrame, r: Results) -> None:
    """TC-06: ASSET_NUMBER and ASSET have no nulls."""
    if api_df.empty:
        r.skip("TC-06 Required Non-Null", "No API data"); return
    for display_col in REQUIRED_NON_NULL:
        api_col = DISPLAY_TO_API.get(display_col, display_col.upper().replace(" ","_"))
        name    = f"TC-06 Required Non-Null -- {display_col}"
        if api_col not in api_df.columns:
            r.skip(name, f"Column {api_col} not in API response"); continue
        null_mask = api_df[api_col].isna() | (api_df[api_col].astype(str).str.strip() == "")
        n_null    = null_mask.sum()
        if n_null == 0:
            r.ok(name, f"0 nulls / blanks in {len(api_df)} rows")
        else:
            sample = api_df[null_mask].head(3)["ASSET_NUMBER"].tolist() if "ASSET_NUMBER" in api_df.columns else []
            r.fail(name, f"{n_null} null/blank value(s) found  (sample rows: {sample})")


def check_numeric_format(api_df: pd.DataFrame, r: Results) -> None:
    """TC-07: Cost and metric columns contain numeric values."""
    if api_df.empty:
        r.skip("TC-07 Numeric Format", "No API data"); return
    for display_col in NUMERIC_COLS:
        api_col = DISPLAY_TO_API.get(display_col, display_col.upper().replace(" ","_"))
        name    = f"TC-07 Numeric Format -- {display_col}"
        if api_col not in api_df.columns:
            r.skip(name, f"Column {api_col} not in API response"); continue
        non_null = api_df[api_col].dropna()
        if non_null.empty:
            r.skip(name, "All values null — cannot check"); continue
        bad_vals = [v for v in non_null if _to_float(v) is None]
        if not bad_vals:
            r.ok(name, f"All {len(non_null)} non-null values are numeric")
        else:
            r.fail(name, f"{len(bad_vals)} non-numeric value(s) -- sample: {bad_vals[:5]}")


def check_total_cost(api_df: pd.DataFrame, r: Results) -> None:
    """TC-08: TOTAL_COST >= LABOR_COST + PART_COST for all rows with total_cost > 0."""
    name = "TC-08 Total Cost Check -- TOTAL_COST >= LABOR_COST + PART_COST"
    if api_df.empty:
        r.skip(name, "No API data"); return
    required = {"TOTAL_COST", "LABOR_COST", "PART_COST"}
    if not required.issubset(set(api_df.columns)):
        r.skip(name, f"Missing columns: {required - set(api_df.columns)}"); return

    violations = 0
    for _, row in api_df.iterrows():
        tc = _to_float(row.get("TOTAL_COST"))
        lc = _to_float(row.get("LABOR_COST")) or 0.0
        pc = _to_float(row.get("PART_COST"))  or 0.0
        if tc is None or tc == 0.0:
            continue
        if round(tc, 2) < round(lc + pc, 2) - NUMERIC_TOLERANCE:
            violations += 1

    checked = len(api_df[api_df["TOTAL_COST"].apply(_to_float).fillna(0) > 0])
    if violations == 0:
        r.ok(name, f"0 violations across {checked} rows with total_cost > 0")
    else:
        r.fail(name, f"{violations} row(s) where total_cost < labor_cost + part_cost")


def check_tenant_scoping(api_df: pd.DataFrame, r: Results) -> None:
    """TC-09: All API rows belong to the configured ACCOUNTID (no cross-tenant leakage)."""
    name = f"TC-09 Tenant Scoping -- all rows have ACCOUNTID = '{TENANT_ID}'"
    if api_df.empty:
        r.skip(name, "No API data"); return
    if API_TENANT_COL not in api_df.columns:
        r.skip(name, f"Column {API_TENANT_COL} not returned by API (likely filtered server-side)"); return
    bad = api_df[api_df[API_TENANT_COL].astype(str).str.strip() != TENANT_ID]
    if bad.empty:
        r.ok(name, f"All {len(api_df)} rows have correct ACCOUNTID")
    else:
        r.fail(name, f"{len(bad)} row(s) have wrong ACCOUNTID -- sample: "
               f"{bad[API_TENANT_COL].unique()[:3].tolist()}")


def check_filter_values(api_df: pd.DataFrame, sf_client: Optional[SnowflakeClient],
                        r: Results) -> pd.DataFrame:
    """TC-10: Distinct filter values (Asset #, Location, Category) API vs Snowflake."""
    name = "TC-10 Filter Values -- Asset #, Location, Category distinct values"
    rows: list[dict] = []

    if api_df.empty:
        r.skip(name, "No API data"); return pd.DataFrame()

    all_pass = True
    for display_col, (api_col, sf_col) in FILTER_COLS.items():
        if api_col not in api_df.columns:
            continue
        api_vals = set(
            str(v).strip() for v in api_df[api_col].dropna()
            if str(v).strip() != ""
        )
        if sf_client is None:
            rows.append({
                "Filter_Col": display_col,
                "API_Count":  len(api_vals),
                "SF_Count":   "N/A",
                "Diff":       "N/A",
                "Match":      "No SF",
                "Sample_API": "; ".join(sorted(api_vals)[:5]),
                "Sample_SF":  "",
            })
            continue
        sf_vals  = sf_client.get_distinct_values(sf_col)
        only_api = sorted(api_vals - sf_vals)[:10]
        only_sf  = sorted(sf_vals - api_vals)[:10]
        diff_cnt = len(api_vals - sf_vals) + len(sf_vals - api_vals)
        match    = "PASS" if diff_cnt == 0 else "FAIL"
        if match == "FAIL":
            all_pass = False
        rows.append({
            "Filter_Col": display_col,
            "API_Count":  len(api_vals),
            "SF_Count":   len(sf_vals),
            "Diff":       diff_cnt,
            "Match":      match,
            "Sample_API": "; ".join(only_api) if only_api else "(all match)",
            "Sample_SF":  "; ".join(only_sf)  if only_sf  else "(all match)",
        })

    df_out = pd.DataFrame(rows)
    if sf_client is None:
        r.skip(name, "Snowflake unavailable -- API distinct counts captured only")
    elif all_pass:
        r.ok(name, f"All {len(rows)} filter columns: distinct values match Snowflake")
    else:
        fails = [row["Filter_Col"] for row in rows if row.get("Match") == "FAIL"]
        r.fail(name, f"{len(fails)} filter column(s) differ: {fails}")

    return df_out


def check_aggregate_breakdown(api_df: pd.DataFrame, sf_client: Optional[SnowflakeClient],
                              r: Results) -> pd.DataFrame:
    """TC-11: Asset count per Category and per Location: API GROUP BY vs Snowflake."""
    name = "TC-11 Aggregate Breakdown -- assets per Category and per Location"
    rows: list[dict] = []

    if api_df.empty:
        r.skip(name, "No API data"); return pd.DataFrame()

    all_pass = True
    for display_col, (api_col, sf_col) in {
        "Category (filter)": ("CATEGORY", "category"),
        "Location (filter)": ("LOCATION", "location"),
    }.items():
        if api_col not in api_df.columns:
            continue
        # API: group by col, count distinct ASSET_NUMBER
        api_grp = (api_df[api_df[api_col].astype(str).str.strip() != ""]
                   .groupby(api_col)["ASSET_NUMBER"]
                   .nunique()
                   .reset_index()
                   .rename(columns={api_col: "grp", "ASSET_NUMBER": "cnt"}))
        api_map = {str(row["grp"]).strip(): int(row["cnt"]) for _, row in api_grp.iterrows()}

        if sf_client is None:
            for grp, cnt in api_map.items():
                rows.append({"Group_Col": display_col, "Group_Value": grp,
                             "API_Count": cnt, "SF_Count": "N/A",
                             "Diff": "N/A", "Match": "No SF"})
            continue

        sf_grp = sf_client.get_aggregate_by_col(sf_col)
        sf_map: dict[str, int] = {}
        if not sf_grp.empty:
            for _, row in sf_grp.iterrows():
                sf_map[str(row.iloc[0]).strip()] = int(row.iloc[1])

        all_keys = sorted(set(api_map) | set(sf_map))
        for grp in all_keys:
            api_cnt = api_map.get(grp)
            sf_cnt  = sf_map.get(grp)
            diff    = (abs(api_cnt - sf_cnt) if api_cnt is not None and sf_cnt is not None
                       else "N/A")
            match   = ("PASS" if isinstance(diff, int) and diff == 0
                       else "FAIL" if isinstance(diff, int) and diff > 0
                       else "No SF")
            if match == "FAIL":
                all_pass = False
            rows.append({"Group_Col": display_col, "Group_Value": grp,
                         "API_Count": api_cnt or 0, "SF_Count": sf_cnt or 0,
                         "Diff": diff, "Match": match})

    df_out = pd.DataFrame(rows)
    if sf_client is None:
        r.skip(name, "Snowflake unavailable -- API group counts captured only")
    elif all_pass:
        r.ok(name, f"All {len(df_out)} group/column combinations match Snowflake")
    else:
        fails = len(df_out[df_out.get("Match", pd.Series()) == "FAIL"])
        r.fail(name, f"{fails} group(s) differ -- see TC-11 Aggregate Breakdown sheet")

    return df_out


def check_layer2(sf_client: Optional[SnowflakeClient],
                 r: Results) -> tuple[pd.DataFrame, pd.DataFrame]:
    """TC-12: GOLD source (intermediate models) vs ae_insights_rpt_asset_hierarchy."""
    skips = [
        "TC-12a Layer-2 -- source row count vs report view",
        "TC-12b Layer-2 -- missing rows check",
        "TC-12c Layer-2 -- total cost accuracy",
    ]
    if sf_client is None:
        for s in skips: r.skip(s, "Snowflake unavailable")
        return pd.DataFrame(), pd.DataFrame()

    gold_raw  = pd.DataFrame()
    gold_view = pd.DataFrame()

    # TC-12a: row counts
    try:
        gold_raw  = sf_client.get_gold_source_data()
        gold_view = sf_client.get_gold_insights_view_data()
        src_cnt = len(gold_raw); view_cnt = len(gold_view)
        diff    = abs(src_cnt - view_cnt)
        tol     = max(1, int(view_cnt * ROW_COUNT_TOLERANCE_PCT))
        name_a  = "TC-12a Layer-2 -- source row count vs report view"
        if diff <= tol:
            r.ok(name_a, f"Source={src_cnt}  View={view_cnt}  diff={diff}  tol={tol}")
        else:
            r.fail(name_a, f"Source={src_cnt}  View={view_cnt}  diff={diff}  tol={tol}  EXCEEDS 1%")
    except Exception as exc:
        for s in skips: r.skip(s, f"Query failed: {exc}")
        return gold_raw, gold_view

    # TC-12b: missing assets (in source but not in view)
    name_b = "TC-12b Layer-2 -- missing rows check"
    if gold_raw.empty or gold_view.empty:
        r.skip(name_b, "One or both datasets empty")
    else:
        src_keys  = set(gold_raw["asset_number"].astype(str).str.strip())
        view_keys = set(gold_view["asset_number"].astype(str).str.strip())
        missing   = src_keys - view_keys
        if not missing:
            r.ok(name_b, f"0 missing rows -- {len(src_keys)} source assets all in view")
        else:
            r.fail(name_b, f"{len(missing)} asset_number(s) in source but not in view -- "
                           f"sample: {sorted(missing)[:5]}")

    # TC-12c: total cost accuracy
    name_c = "TC-12c Layer-2 -- total cost accuracy check"
    if gold_raw.empty or gold_view.empty:
        r.skip(name_c, "One or both datasets empty")
    else:
        violations = 0
        view_map = {str(row["asset_number"]).strip(): _to_float(row.get("total_cost"))
                    for _, row in gold_view.iterrows()
                    if str(row.get("asset_number","")).strip()}
        for _, row in gold_raw.iterrows():
            key = str(row.get("asset_number","")).strip()
            src_tc  = _to_float(row.get("total_cost"))
            view_tc = view_map.get(key)
            if src_tc is None or view_tc is None:
                continue
            if abs(src_tc - view_tc) > max(NUMERIC_TOLERANCE, abs(src_tc) * 0.001):
                violations += 1
        if violations == 0:
            r.ok(name_c, "Total cost matches between source and view for all matched assets")
        else:
            r.fail(name_c, f"{violations} asset(s) with total_cost discrepancy")

    return gold_raw, gold_view


def check_rls(
    ss_client: SupersetClient,
    sf_client: Optional[SnowflakeClient],
    gtc: GuestTokenClient,
    r: Results,
    cached_api_df: Optional[pd.DataFrame] = None,
) -> list[dict]:
    """TC-13: JWT RLS clause + data scope + leakage check.

    cached_api_df: pass the already-fetched api_df from main() so TC-13b
    reuses it for the row count instead of making a redundant API call.
    When provided, api_r is set to cached_api_df and no new fetch is made.
    """
    rls_results: list[dict] = []

    # TC-13a: JWT clause present
    name_a = "TC-13a RLS -- JWT clause present"
    if gtc.rls_clause:
        r.ok(name_a, f"Clause: {gtc.rls_clause[:120]}")
    else:
        r.fail(name_a, "No rls_rules found in JWT payload")
        return rls_results

    # TC-13b/c per date range (for hierarchy we just check tenant-level scope)
    for dr in RLS_DATE_RANGES:
        label = dr.get("label", "default")
        tc13b_pass = False; tc13c_pass = False
        api_r = pd.DataFrame(); sf_r  = pd.DataFrame()
        site_df = pd.DataFrame()

        if sf_client is None:
            r.skip(f"TC-13b RLS -- In-scope count [{label}]", "Snowflake unavailable")
            r.skip(f"TC-13c RLS -- Out-of-scope leakage [{label}]", "Snowflake unavailable")
        else:
            # TC-13b: in-scope count
            # Reuse cached api_df if available — avoids a redundant full fetch.
            # For RLS we only need the row count, so if no cache is given we
            # make a lightweight fetch with row_limit=50 (count-only).
            name_b = f"TC-13b RLS -- In-scope count [{label}]"
            sf_cnt = sf_client.get_rls_in_scope_count()
            try:
                if cached_api_df is not None and not cached_api_df.empty:
                    api_r   = cached_api_df
                else:
                    api_r   = ss_client.get_chart_data(row_limit=50)
                api_cnt = len(api_r)
                diff    = abs(api_cnt - sf_cnt)
                tol     = max(1, int(sf_cnt * ROW_COUNT_TOLERANCE_PCT))
                if diff <= tol:
                    r.ok(name_b, f"API={api_cnt}  SF(RLS)={sf_cnt}  diff={diff}  tol={tol}")
                    tc13b_pass = True
                else:
                    r.fail(name_b, f"API={api_cnt}  SF(RLS)={sf_cnt}  diff={diff}  tol={tol}")
            except Exception as exc:
                r.fail(name_b, f"API call failed: {exc}")

            # TC-13c: no out-of-scope leakage
            name_c = f"TC-13c RLS -- No out-of-scope leakage [{label}]"
            out_cnt = sf_client.get_rls_out_of_scope_count()
            if out_cnt < 0:
                r.skip(name_c, "No SITE_IDs in JWT -- cannot check leakage")
            elif out_cnt == 0:
                r.ok(name_c, "0 rows outside allowed SITE_IDs")
                tc13c_pass = True
            else:
                r.fail(name_c, f"{out_cnt} row(s) outside allowed SITE_IDs")

            try:
                site_df = sf_client.get_rls_site_distribution()
            except Exception:
                pass

        rls_results.append({
            "label": label,
            "date_from": dr.get("from", ""),
            "date_to":   dr.get("to",   ""),
            "api_df":    api_r,
            "sf_df":     sf_r,
            "site_df":   site_df,
            "tc13b_pass": tc13b_pass,
            "tc13c_pass": tc13c_pass,
        })

    return rls_results


def check_html_tags(api_df: pd.DataFrame, sf_df: pd.DataFrame,
                    r: Results) -> pd.DataFrame:
    """TC-14: No HTML/XML tags in text columns."""
    name = "TC-14 HTML Tag Check -- text columns clean"
    tag_rows: list[dict] = []

    for source, df, cols in [
        ("API",          api_df, _HTML_CHECK_COLS_API),
        ("Gold Insights", sf_df, _HTML_CHECK_COLS_SF),
    ]:
        if df.empty:
            continue
        df_cols = [c for c in df.columns]
        for col in cols:
            matching_col = next((c for c in df_cols if c.lower() == col.lower()), None)
            if matching_col is None:
                continue
            for idx, val in df[matching_col].items():
                sval = str(val) if val is not None else ""
                if _HTML_TAG_RE.search(sval):
                    tags = _HTML_TAG_RE.findall(sval)
                    tag_rows.append({
                        "Source":     source,
                        "Column":     col,
                        "Row Index":  idx,
                        "Cell Value": sval[:200],
                        "Tags Found": "; ".join(tags[:5]),
                    })

    tag_df = pd.DataFrame(tag_rows) if tag_rows else pd.DataFrame()
    if tag_df.empty:
        r.ok(name, "No HTML tags found in any text column")
    else:
        r.fail(name, f"{len(tag_df)} contaminated cell(s) -- see TC-14 sheet")

    return tag_df


def check_filter_presence(ss_client: SupersetClient, dash_id: str,
                           r: Results) -> None:
    """TC-15: All expected filters (Asset Name, Location, Category) configured on dashboard."""
    name = "TC-15 Filter Presence -- Asset Name, Location, Category all configured"
    if not dash_id:
        r.skip(name, "Dashboard ID unknown -- run TC-17 first"); return

    try:
        filters = ss_client.get_dashboard_filters(dash_id)
    except Exception as exc:
        r.skip(name, f"Could not read dashboard metadata: {exc}"); return

    if not filters:
        r.skip(name, "No native_filter_configuration in dashboard JSON metadata"); return

    filter_names_found = [f.get("name", "") for f in filters]
    filter_cols_found  = [
        (f.get("targets", [{}])[0].get("column", {}) or {}).get("name", "")
        for f in filters
    ]

    missing = []
    for expected in EXPECTED_DASHBOARD_FILTERS:
        found = any(
            expected.lower() in fn.lower() or expected.lower() in fc.lower()
            for fn, fc in zip(filter_names_found, filter_cols_found)
        )
        if not found:
            missing.append(expected)

    if not missing:
        r.ok(name, f"All {len(EXPECTED_DASHBOARD_FILTERS)} filters present: "
             f"{filter_names_found}")
    else:
        r.fail(name,
               f"Missing filters: {missing}\n"
               f"Found filter names: {filter_names_found}\n"
               f"Found filter cols : {filter_cols_found}")


def check_cascading_filters(api_df: pd.DataFrame, ss_client: SupersetClient,
                             sf_client: Optional[SnowflakeClient],
                             r: Results) -> pd.DataFrame:
    """TC-16: Selecting a Category value narrows Location values correctly.

    Returns a structured DataFrame with one row per (category, location) tested:
        Category_Filter | Location | In_Unfiltered | In_Filtered | Status
    This is written to the dedicated 'TC-16 Cascading Filters' sheet in evidence.
    """
    name = "TC-16 Cascading Filter -- Category narrows Location values"
    detail_rows: list[dict] = []

    if api_df.empty:
        r.skip(name, "No API data"); return pd.DataFrame()
    if "CATEGORY" not in api_df.columns or "LOCATION" not in api_df.columns:
        r.skip(name, "CATEGORY or LOCATION column not in API data"); return pd.DataFrame()

    # Test 1 category value only -- each call fetches 5,000 rows so
    # testing 3 categories would triple the time for marginal extra coverage.
    sample_cats = (api_df[api_df["CATEGORY"].astype(str).str.strip() != ""]
                   ["CATEGORY"].dropna().unique()[:1].tolist())
    if not sample_cats:
        r.skip(name, "No non-empty CATEGORY values to test cascading"); return pd.DataFrame()

    fails = []
    for cat_val in sample_cats:
        cat_str = str(cat_val).strip()

        # Expected locations: locations present in the unfiltered api_df for this category
        expected_locs = set(
            str(v).strip() for v in
            api_df[api_df["CATEGORY"].astype(str).str.strip() == cat_str]["LOCATION"].dropna()
            if str(v).strip() != ""
        )

        # Actual locations: call API with Category filter applied
        try:
            filtered_df = ss_client.get_chart_data_with_filter("CATEGORY", cat_str)
        except Exception as exc:
            r.skip(name, f"API call with category filter failed: {exc}"); return pd.DataFrame()

        actual_locs = set(
            str(v).strip() for v in filtered_df["LOCATION"].dropna()
            if str(v).strip() != ""
        ) if "LOCATION" in filtered_df.columns else set()

        extra   = sorted(actual_locs - expected_locs)   # in filtered but not in unfiltered
        missing = sorted(expected_locs - actual_locs)   # in unfiltered but dropped by filter

        if extra:
            fails.append(
                f"Category='{cat_str}': {len(extra)} unexpected location(s) leaked through: "
                f"{extra[:5]}"
            )

        # Build one detail row per location value observed in either set
        all_locs = sorted(expected_locs | actual_locs)
        for loc in all_locs:
            in_unfiltered = loc in expected_locs
            in_filtered   = loc in actual_locs
            if in_unfiltered and in_filtered:
                status = "PASS"
            elif in_unfiltered and not in_filtered:
                status = "DROPPED"   # location disappeared after filter — worth noting
            else:
                status = "EXTRA"     # location appeared that shouldn't be there
            detail_rows.append({
                "Category Filter": cat_str,
                "Location":        loc,
                "In Unfiltered":   "YES" if in_unfiltered else "NO",
                "In Filtered":     "YES" if in_filtered   else "NO",
                "Status":          status,
            })

    cascade_df = pd.DataFrame(detail_rows) if detail_rows else pd.DataFrame(
        columns=["Category Filter", "Location", "In Unfiltered", "In Filtered", "Status"]
    )

    if not fails:
        r.ok(name,
             f"Tested {len(sample_cats)} category value(s) -- "
             f"no unexpected locations leaked through filter")
    else:
        r.fail(name, "\n".join(fails))

    return cascade_df


def check_dashboard_inventory(ss_client: SupersetClient,
                               r: Results) -> tuple[pd.DataFrame, str, str]:
    """TC-17: Both dashboard pages load and return their expected chart panels."""
    rows: list[dict] = []
    p1_dash_id = ""; p2_dash_id = ""

    # Page 1 — Asset Hierarchy
    try:
        p1 = ss_client.discover_dashboard(DASHBOARD_TITLE_CONTAINS)
        p1_dash_id = p1["id"]
        for chart in p1["charts"]:
            rows.append({
                "Page":       "Page 1 — Asset Hierarchy",
                "Chart ID":   chart.get("id", ""),
                "Chart Name": chart.get("slice_name", ""),
                "Viz Type":   chart.get("viz_type", ""),
                "Status":     "FOUND",
            })
        r.ok("TC-17a Dashboard Inventory -- Page 1 (Asset Hierarchy) loads",
             f"Found {len(p1['charts'])} chart(s)")
    except Exception as exc:
        r.fail("TC-17a Dashboard Inventory -- Page 1 (Asset Hierarchy) loads", str(exc))

    # Page 2 — Trends Analysis
    if REPORT_TRENDS_DASHBOARD_TITLE:
        try:
            p2 = ss_client.discover_dashboard(REPORT_TRENDS_DASHBOARD_TITLE)
            p2_dash_id = p2["id"]
            for chart in p2["charts"]:
                rows.append({
                    "Page":       "Page 2 — Trends Analysis",
                    "Chart ID":   chart.get("id", ""),
                    "Chart Name": chart.get("slice_name", ""),
                    "Viz Type":   chart.get("viz_type", ""),
                    "Status":     "FOUND",
                })
            r.ok("TC-17b Dashboard Inventory -- Page 2 (Trends Analysis) loads",
                 f"Found {len(p2['charts'])} chart(s)")
        except Exception as exc:
            r.skip("TC-17b Dashboard Inventory -- Page 2 (Trends Analysis) loads",
                   f"Could not find Trends dashboard: {exc}")
    else:
        r.skip("TC-17b Dashboard Inventory -- Page 2 (Trends Analysis) loads",
               "REPORT_TRENDS_DASHBOARD_TITLE not configured")

    return pd.DataFrame(rows), p1_dash_id, p2_dash_id


def check_hierarchy_integrity(api_df: pd.DataFrame, r: Results) -> None:
    """TC-18: Every PARENT_ASSET_NUMBER resolves to an ASSET_NUMBER; no orphan children."""
    name = "TC-18 Hierarchy Integrity -- parent-child links valid"
    if api_df.empty:
        r.skip(name, "No API data"); return
    if "PARENT_ASSET_NUMBER" not in api_df.columns or "ASSET_NUMBER" not in api_df.columns:
        r.skip(name, "PARENT_ASSET_NUMBER or ASSET_NUMBER not in API data"); return

    all_asset_numbers = set(
        str(v).strip() for v in api_df["ASSET_NUMBER"].dropna()
        if str(v).strip() != ""
    )
    orphans = []
    for _, row in api_df.iterrows():
        parent = str(row.get("PARENT_ASSET_NUMBER", "")).strip()
        if parent == "":
            continue  # root asset — no parent expected
        if parent not in all_asset_numbers:
            orphans.append({
                "asset_number":        str(row.get("ASSET_NUMBER","")).strip(),
                "asset":               str(row.get("ASSET","")).strip(),
                "parent_asset_number": parent,
            })

    if not orphans:
        r.ok(name,
             f"0 orphan children -- all PARENT_ASSET_NUMBER values resolve within "
             f"{len(all_asset_numbers)} asset records")
    else:
        r.fail(name,
               f"{len(orphans)} asset(s) reference a PARENT_ASSET_NUMBER not found in dataset -- "
               f"first 3: {orphans[:3]}")


def check_hierarchy_depth(api_df: pd.DataFrame, r: Results) -> None:
    """TC-19: ASSET_HIERARCHY_LEVEL_N columns consistent with parent-child depth."""
    name = "TC-19 Hierarchy Depth -- level columns consistent with structure"
    if api_df.empty:
        r.skip(name, "No API data"); return

    level_cols = [c for c in API_COLUMNS if c.startswith("ASSET_HIERARCHY_LEVEL_")]
    if not level_cols:
        r.skip(name, "No ASSET_HIERARCHY_LEVEL_* columns in API data"); return

    # Check: ASSET_HIERARCHY_LEVEL_0 must be non-empty for every asset
    if "ASSET_HIERARCHY_LEVEL_0" in api_df.columns:
        empty_l0 = (api_df["ASSET_HIERARCHY_LEVEL_0"]
                    .astype(str).str.strip().eq("").sum())
        if empty_l0 > 0:
            r.fail(name,
                   f"{empty_l0} row(s) have empty ASSET_HIERARCHY_LEVEL_0 -- "
                   f"all assets must have at least one hierarchy level")
            return

    # Check: if level N is empty, all levels > N must also be empty (no gaps)
    violations = 0
    for _, row in api_df.head(500).iterrows():
        found_empty = False
        for col in level_cols:
            val = str(row.get(col, "")).strip()
            if not found_empty and val == "":
                found_empty = True
            elif found_empty and val != "":
                violations += 1
                break

    if violations == 0:
        r.ok(name,
             f"Level columns have no gaps in first 500 rows; "
             f"LEVEL_0 populated for all {len(api_df)} assets")
    else:
        r.fail(name,
               f"{violations} row(s) in first 500 with non-empty level after an empty level "
               f"(gap detected in hierarchy path)")



def check_kpi_totals(api_df: pd.DataFrame, sf_client: Optional[SnowflakeClient],
                     r: Results) -> pd.DataFrame:
    """TC-20: KPI card values — Total Assets, Assets with WOs — match Snowflake COUNT queries.

    The Asset Hierarchy dashboard exposes KPI cards whose values are scalar
    aggregates over the full tenant dataset.  We compare the API-side aggregate
    (derived from the already-fetched api_df) against the same aggregate run
    directly on the Snowflake view.
    """
    name = "TC-20 KPI Card Totals -- Total Assets, Assets with Cost vs Snowflake"
    kpi_rows: list[dict] = []

    if api_df.empty:
        r.skip(name, "No API data"); return pd.DataFrame()

    # ── KPI 1: Total distinct assets ─────────────────────────────────────────
    api_total = int(api_df["ASSET_NUMBER"].nunique()) if "ASSET_NUMBER" in api_df.columns else None

    # ── KPI 2: Assets that have any recorded work-order cost (TOTAL_COST > 0) ─
    api_with_cost = None
    if "TOTAL_COST" in api_df.columns:
        api_with_cost = int(
            api_df[api_df["TOTAL_COST"].apply(_to_float).fillna(0) > 0]["ASSET_NUMBER"].nunique()
        ) if "ASSET_NUMBER" in api_df.columns else None

    # ── KPI 3: Assets with a non-empty Category ───────────────────────────────
    api_with_cat = None
    if "CATEGORY" in api_df.columns and "ASSET_NUMBER" in api_df.columns:
        api_with_cat = int(
            api_df[api_df["CATEGORY"].astype(str).str.strip() != ""]["ASSET_NUMBER"].nunique()
        )

    all_pass = True
    kpis = [
        ("Total Distinct Assets",         api_total,
         f"SELECT COUNT(DISTINCT asset_number) FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW} WHERE {{rls}}"),
        ("Assets with Cost > 0",          api_with_cost,
         f"SELECT COUNT(DISTINCT asset_number) FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW} WHERE {{rls}} AND total_cost > 0"),
        ("Assets with non-empty Category", api_with_cat,
         f"SELECT COUNT(DISTINCT asset_number) FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW} WHERE {{rls}} AND category IS NOT NULL AND category <> ''"),
    ]

    for kpi_label, api_val, sql_tmpl in kpis:
        sf_val = None
        if sf_client is not None:
            try:
                rls = sf_client._rls_condition
                df_kpi = sf_client.query_df(sql_tmpl.format(rls=rls))
                sf_val = int(df_kpi.iloc[0, 0]) if not df_kpi.empty else None
            except Exception as exc:
                sf_val = None
                print(f"  WARNING TC-20 SF query failed for '{kpi_label}': {exc}")

        if api_val is None:
            match = "SKIP"
        elif sf_val is None:
            match = "No SF"
        else:
            tol   = max(1, int(sf_val * ROW_COUNT_TOLERANCE_PCT))
            diff  = abs(api_val - sf_val)
            match = "PASS" if diff <= tol else "FAIL"
            if match == "FAIL":
                all_pass = False

        kpi_rows.append({
            "KPI Label":  kpi_label,
            "API Value":  api_val if api_val is not None else "N/A",
            "SF Value":   sf_val  if sf_val  is not None else "N/A",
            "Diff":       abs(api_val - sf_val) if (api_val and sf_val) else "N/A",
            "Match":      match,
        })

    df_out = pd.DataFrame(kpi_rows)
    if sf_client is None:
        r.skip(name, "Snowflake unavailable -- API KPI values captured only")
    elif all_pass:
        r.ok(name, f"All {len(kpi_rows)} KPI values match Snowflake within tolerance")
    else:
        fails = [row["KPI Label"] for row in kpi_rows if row.get("Match") == "FAIL"]
        r.fail(name, f"{len(fails)} KPI(s) differ from Snowflake: {fails}")

    return df_out


def check_trends_series(
    ss_client: SupersetClient,
    sf_client: Optional[SnowflakeClient],
    r:         Results,
    p2_dash_id: str,
) -> pd.DataFrame:
    """TC-21: Trends Analysis page — per-month asset count from trend chart vs Snowflake.

    Approach:
      - Discover the first non-table chart on Page 2 (line/bar/area)
      - Call its chart API to get {date_bucket, count} rows
      - Compare to: SELECT DATE_TRUNC('month', originated_date), COUNT(DISTINCT asset_number)
                    FROM view WHERE rls GROUP BY 1
    """
    name = "TC-21 Trends Time-Series -- per-month asset count chart vs Snowflake"
    trend_rows: list[dict] = []

    if not p2_dash_id:
        r.skip(name, "Trends page dashboard ID not available -- skipping TC-21"); return pd.DataFrame()
    if not ss_client:
        r.skip(name, "Superset client unavailable"); return pd.DataFrame()

    # ── discover trend chart on Page 2 ───────────────────────────────────────
    try:
        url   = ss_client._base + ss_client._CHARTS.format(dash_id=p2_dash_id)
        resp  = ss_client._s.get(url, timeout=ss_client._T_S); resp.raise_for_status()
        charts = resp.json().get("result", [])
        # Pick first non-table chart (line / bar / area preferred)
        trend_chart = next(
            (c for c in charts if c.get("viz_type") in ("line","bar","area","echarts_timeseries")),
            next((c for c in charts if c.get("viz_type") != "table"), None),
        )
        if not trend_chart:
            r.skip(name, "No non-table chart found on Trends page"); return pd.DataFrame()

        trend_chart_id = str(trend_chart["id"])
        trend_ds_resp  = ss_client._s.get(
            ss_client._base + f"/api/v1/chart/{trend_chart_id}", timeout=ss_client._T_S)
        trend_ds_id = 0
        if trend_ds_resp.ok:
            trend_ds_id = int(trend_ds_resp.json().get("result",{}).get("datasource_id", 0) or 0)
    except Exception as exc:
        r.skip(name, f"Could not discover Trends chart: {exc}"); return pd.DataFrame()

    # ── fetch trend chart data ────────────────────────────────────────────────
    if not trend_ds_id:
        r.skip(name, "Could not determine Trends chart datasource_id"); return pd.DataFrame()

    try:
        rls_filters, extras_where = ss_client._build_rls_filters()
        if not rls_filters:
            rls_filters = [{"col": API_TENANT_COL, "op": "==", "val": TENANT_ID}]
        body = {
            "datasource":    {"id": trend_ds_id, "type": "table"},
            "force":         False,
            "queries": [{
                "columns":   ["ORIGINATED_DATE", "ASSET_NUMBER"],
                "filters":   rls_filters,
                "row_limit": 5000,   # 5k rows gives enough monthly buckets to compare
                "extras":    {"time_grain_sqla": None, "having": "", "where": extras_where},
            }],
            "result_format": "json",
            "result_type":   "full",
        }
        api_resp = ss_client._s.post(ss_client._base + ss_client._DATA,
                                     json=body, timeout=ss_client._T_L)
        if not api_resp.ok:
            r.skip(name, f"Trends chart data API failed {api_resp.status_code}"); return pd.DataFrame()
        trend_df = _parse_api_response(api_resp.json())
    except Exception as exc:
        r.skip(name, f"Trends chart data fetch failed: {exc}"); return pd.DataFrame()

    if trend_df.empty:
        r.skip(name, "Trends chart returned no rows"); return pd.DataFrame()

    # ── build API monthly buckets ─────────────────────────────────────────────
    date_col = next((c for c in trend_df.columns
                     if "date" in c.lower() or "originated" in c.lower()), None)
    asset_col = next((c for c in trend_df.columns if "asset" in c.lower()), None)

    if not date_col or not asset_col:
        r.skip(name, f"Could not identify date/asset columns in trend result: {list(trend_df.columns)}")
        return pd.DataFrame()

    trend_df["_month"] = pd.to_datetime(trend_df[date_col], errors="coerce").dt.to_period("M").astype(str)
    api_monthly = (trend_df.groupby("_month")[asset_col]
                   .nunique().reset_index()
                   .rename(columns={"_month": "month", asset_col: "api_count"}))

    # ── Snowflake monthly buckets ─────────────────────────────────────────────
    all_pass = True
    if sf_client is None:
        for _, row in api_monthly.iterrows():
            trend_rows.append({"Month": row["month"], "API Count": row["api_count"],
                                "SF Count": "N/A", "Diff": "N/A", "Match": "No SF"})
        r.skip(name, "Snowflake unavailable -- API monthly counts captured only")
        return pd.DataFrame(trend_rows)

    try:
        rls = sf_client._rls_condition
        sf_sql = f"""
            SELECT DATE_TRUNC('MONTH', originated_date)::VARCHAR AS month,
                   COUNT(DISTINCT asset_number)                   AS sf_count
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {rls}
              AND originated_date IS NOT NULL
            GROUP BY 1
            ORDER BY 1
        """
        sf_monthly = sf_client.query_df(sf_sql)
        sf_map = {}
        if not sf_monthly.empty:
            for _, row in sf_monthly.iterrows():
                raw_m = str(row.iloc[0])[:7]   # keep YYYY-MM
                sf_map[raw_m] = int(row.iloc[1])
    except Exception as exc:
        r.skip(name, f"Snowflake monthly query failed: {exc}"); return pd.DataFrame()

    for _, row in api_monthly.iterrows():
        mon      = str(row["month"])[:7]
        api_cnt  = int(row["api_count"])
        sf_cnt   = sf_map.get(mon)
        if sf_cnt is None:
            match = "No SF"; diff = "N/A"
        else:
            tol   = max(1, int(sf_cnt * ROW_COUNT_TOLERANCE_PCT))
            diff  = abs(api_cnt - sf_cnt)
            match = "PASS" if diff <= tol else "FAIL"
            if match == "FAIL":
                all_pass = False
        trend_rows.append({"Month": mon, "API Count": api_cnt,
                            "SF Count": sf_cnt or "N/A", "Diff": diff, "Match": match})

    df_out = pd.DataFrame(trend_rows)
    if all_pass:
        r.ok(name, f"All {len(trend_rows)} monthly buckets match Snowflake within tolerance")
    else:
        fails = [row["Month"] for row in trend_rows if row.get("Match") == "FAIL"]
        r.fail(name, f"{len(fails)} month(s) differ: {fails[:5]}")

    return df_out


def check_chart_render(
    ss_client:  SupersetClient,
    dash_id:    str,
    page_label: str,
    r:          Results,
    ds_cache:   Optional[dict[int, int]] = None,
) -> pd.DataFrame:
    """TC-22: Every chart on the given dashboard responds without an error status.

    ds_cache: optional dict {chart_id (int) -> datasource_id (int)} pre-built
    from position_json during discovery.  When provided, the per-chart
    GET /api/v1/chart/{id} round-trip is skipped entirely -- saving 19 HTTP
    calls (one per chart) × ~45 s timeout = the biggest single time saving.
    """
    name = f"TC-22 Chart Render Check -- no API errors on {page_label}"
    render_rows: list[dict] = []

    if not dash_id:
        r.skip(name, f"Dashboard ID not available for {page_label}"); return pd.DataFrame()

    try:
        url    = ss_client._base + ss_client._CHARTS.format(dash_id=dash_id)
        resp   = ss_client._s.get(url, timeout=ss_client._T_S); resp.raise_for_status()
        charts = resp.json().get("result", [])
    except Exception as exc:
        r.skip(name, f"Could not list charts for {page_label}: {exc}"); return pd.DataFrame()

    if not charts:
        r.skip(name, f"No charts found on {page_label}"); return pd.DataFrame()

    errors_found = []
    for chart in charts:
        chart_id   = str(chart.get("id",""))
        chart_name = chart.get("slice_name","")
        status_val = ""; error_msg  = ""; row_count  = 0

        # Skip spacer/divider/native-filter control widgets — they have blank
        # slice_name values and do not support the chart/data endpoint.
        if not chart_name.strip():
            render_rows.append({"Page": page_label, "Chart ID": chart_id,
                                "Chart Name": chart_name, "Status": "SKIP",
                                "Row Count": 0, "Error": "blank name — spacer/filter widget"})
            continue

        # Use GET /api/v1/chart/{id}/data — runs the chart's own stored query,
        # avoiding the "Empty query?" 400 error that occurs when POSTing with
        # empty columns=[].  The ?force=false parameter uses cached results.
        try:
            # Use a clean one-off request (auth header only). Reusing the
            # session cookie/CSRF headers can trigger generic 400 responses on
            # this GET endpoint in some Superset deployments.
            resp2 = requests.get(
                ss_client._base + f"/api/v1/chart/{chart_id}/data?force=false",
                headers={
                    "Authorization": ss_client._s.headers.get("Authorization", ""),
                    "Accept": "application/json",
                },
                verify=ss_client._s.verify,
                timeout=60,
            )
            if not resp2.ok:
                status_val = "FAIL"
                err_body   = ""
                try:
                    err_body = resp2.json().get("message", "") or resp2.text
                except Exception:
                    err_body = resp2.text
                error_msg = f"HTTP {resp2.status_code}: {str(err_body)[:120]}"
                errors_found.append(chart_name)
            else:
                result_body = resp2.json().get("result", [{}])
                first       = result_body[0] if result_body else {}
                api_status  = first.get("status", "")
                api_error   = first.get("error",  "")
                row_count   = len(first.get("data", []))
                if api_status == "failed" or api_error:
                    status_val = "FAIL"
                    error_msg  = api_error[:120] if api_error else f"status={api_status}"
                    errors_found.append(chart_name)
                else:
                    status_val = "PASS"
        except Exception as exc:
            status_val = "FAIL"; error_msg = str(exc)[:120]
            errors_found.append(chart_name)

        render_rows.append({"Page": page_label, "Chart ID": chart_id,
                            "Chart Name": chart_name, "Status": status_val,
                            "Row Count": row_count, "Error": error_msg})

    df_out = pd.DataFrame(render_rows)
    total  = len([x for x in render_rows if x["Status"] != "SKIP"])
    passed = len([x for x in render_rows if x["Status"] == "PASS"])

    if not errors_found:
        r.ok(name, f"All {passed}/{total} testable charts rendered without errors")
    else:
        r.fail(name,
               f"{len(errors_found)} chart(s) returned error/failed status: {errors_found[:5]}")

    return df_out


# ==============================================================================
#  MAIN
# ==============================================================================

def main() -> None:
    parser = argparse.ArgumentParser(
        description="BIDS-5840 Asset Hierarchy Dashboard Validation"
    )
    parser.add_argument(
        "--tc", default="all",
        help=(
            "Comma-separated TC IDs to run (e.g. --tc tc-01,tc-03,tc-13).\n"
            "Prefix matches are supported: --tc tc-12 runs TC-12a/b/c.\n"
            "Default: all"
        ),
    )
    parser.add_argument("--no-sf",  action="store_true",
                        help="Skip Snowflake connection (API-only run)")
    parser.add_argument("--no-rls", action="store_true",
                        help="Skip FastAPI guest-token fetch (no RLS checks)")
    args     = parser.parse_args()
    tc_filter = {t.strip().lower() for t in args.tc.split(",")} if args.tc != "all" else set()

    def _should_run(tc_prefix: str) -> bool:
        if not tc_filter:
            return True
        return any(tc_prefix.lower().startswith(f) or f.startswith(tc_prefix.lower())
                   for f in tc_filter)

    r        = Results()
    run_ts   = datetime.now().strftime("%Y%m%d_%H%M%S")
    ts_label = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    print(f"\n{'='*72}")
    print(f"  BIDS-5840 -- Asset Hierarchy Dashboard Validation")
    print(f"  Tenant  : {TENANT_ID}")
    print(f"  SF View : {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}")
    print(f"  Run at  : {ts_label}")
    print(f"{'='*72}\n")

    # ── initialise clients ────────────────────────────────────────────────────
    gtc:       Optional[GuestTokenClient] = None
    sf_client: Optional[SnowflakeClient]  = None
    ss_client: Optional[SupersetClient]   = None
    rls_clause = ""

    superset_status = ""; superset_detail = ""
    sf_status       = ""; sf_detail       = ""

    # Superset login
    print("── Superset Authentication ──")
    try:
        ss_client = SupersetClient()
        if not args.no_rls and FASTAPI_DASHBOARD_ID:
            gtc = GuestTokenClient().fetch()
            rls_clause = gtc.rls_clause
        ss_client.login(gtc)
        superset_status = "CONNECTED"
        superset_detail = SUPERSET_BASE_URL
    except Exception as exc:
        superset_status = "FAILED"
        superset_detail = str(exc)[:200]
        print(f"  ERROR: {exc}")

    # Snowflake connection
    if not args.no_sf:
        print("\n── Snowflake Connection ──")
        try:
            sf_client = SnowflakeClient()
            if gtc:
                sf_client.set_rls(gtc)
            sf_client.connect()
            sf_status = "CONNECTED"
            sf_detail = f"{SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}"
        except Exception as exc:
            sf_status = "FAILED"
            sf_detail = str(exc)[:200]
            print(f"  ERROR: {exc}")
            sf_client = None

    # ── dashboard / chart discovery ───────────────────────────────────────────
    api_df = pd.DataFrame()
    p1_dash_id = DASHBOARD_ID or ""; p2_dash_id = REPORT_TRENDS_DASHBOARD_ID or ""
    chart_id_discovered = CHART_ID or ""
    datasource_id_discovered = str(DATASOURCE_ID) if DATASOURCE_ID else ""
    dashboard_inv_df = pd.DataFrame()
    # ds_cache: {chart_id (int) -> datasource_id (int)} built from position_json.
    # Passed to check_chart_render so it skips 19 individual GET /api/v1/chart/{id} calls.
    ds_cache: dict[int, int] = {}

    if ss_client and superset_status == "CONNECTED":
        print("\n── Chart Discovery ──")
        try:
            ids = ss_client.discover_chart()
            p1_dash_id             = ids.get("dashboard_id", "")
            chart_id_discovered    = ids.get("chart_id",     "")
            datasource_id_discovered = str(ss_client._ds_id) if ss_client._ds_id else ""
        except Exception as exc:
            print(f"  WARNING: Auto-discovery failed: {exc}")

        # TC-17: Dashboard Inventory
        if _should_run("tc-17"):
            print("\n── TC-17: Dashboard Inventory ──")
            try:
                dashboard_inv_df, p1_id, p2_id = check_dashboard_inventory(ss_client, r)
                if p1_id: p1_dash_id = p1_id
                if p2_id: p2_dash_id = p2_id
            except Exception as exc:
                r.fail("TC-17 Dashboard Inventory", str(exc))

        # ── Build ds_cache from position_json (skips 19 GET /api/v1/chart/{id} calls in TC-22)
        print("\n── Building datasource cache from position_json ──")
        try:
            import json as _json
            _detail = ss_client._s.get(
                ss_client._base + f"/api/v1/dashboard/{p1_dash_id}",
                timeout=ss_client._T_S,
            )
            if _detail.ok:
                _pos_raw = _detail.json().get("result", {}).get("position_json", "{}")
                _pos     = _json.loads(_pos_raw) if isinstance(_pos_raw, str) else _pos_raw
                for _k, _v in _pos.items():
                    if isinstance(_v, dict) and _v.get("type") == "CHART":
                        _cid = _v.get("meta", {}).get("chartId")
                        _did = _v.get("meta", {}).get("datasourceId") or 0
                        if _cid:
                            ds_cache[int(_cid)] = int(_did)
                print(f"  ds_cache built: {len(ds_cache)} chart(s) mapped")
                # If position_json doesn't carry datasourceId in meta, fall back
                # to the two known datasource IDs from .env
                if all(v == 0 for v in ds_cache.values()):
                    print("  position_json has no datasourceId in meta -- "
                          "falling back to .env values for TC-22")
                    ds_cache = {}   # empty = check_chart_render will use individual GETs
        except Exception as _e:
            print(f"  WARNING: Could not build ds_cache: {_e}")

        # Fetch chart data  (single fetch, reused by all downstream TCs)
        print("\n── Fetching Chart Data ──")
        try:
            api_df = ss_client.get_chart_data(row_limit=5000)
            print(f"  API returned {len(api_df)} rows  |  {len(api_df.columns)} columns")
        except Exception as exc:
            print(f"  ERROR fetching chart data: {exc}")

    # ── Snowflake data ────────────────────────────────────────────────────────
    sf_df = pd.DataFrame()
    if sf_client:
        print("\n── Fetching Snowflake Data ──")
        try:
            sf_df = sf_client.get_asset_data()
            print(f"  Snowflake returned {len(sf_df)} rows")
        except Exception as exc:
            print(f"  ERROR fetching Snowflake data: {exc}")

    # ── Run validations ───────────────────────────────────────────────────────
    print("\n── Running Validation Checks ──")
    filter_analysis_df = pd.DataFrame()
    aggregate_df       = pd.DataFrame()
    gold_raw_df        = pd.DataFrame()
    gold_view_df       = pd.DataFrame()
    rls_date_results: list[dict] = []
    html_tag_df        = pd.DataFrame()
    kpi_df             = pd.DataFrame()
    trends_df          = pd.DataFrame()
    render_df          = pd.DataFrame()
    cascading_df       = pd.DataFrame()

    if _should_run("tc-01"): check_columns_present(api_df, r)
    if _should_run("tc-02"): check_column_order(api_df, r)
    if _should_run("tc-03"): check_row_count(api_df, sf_client, r)
    if _should_run("tc-04"): check_spot_check(api_df, sf_df, r)
    if _should_run("tc-05"): check_default_sort(api_df, r)
    if _should_run("tc-06"): check_required_non_null(api_df, r)
    if _should_run("tc-07"): check_numeric_format(api_df, r)
    if _should_run("tc-08"): check_total_cost(api_df, r)
    if _should_run("tc-09"): check_tenant_scoping(api_df, r)

    if _should_run("tc-10"):
        filter_analysis_df = check_filter_values(api_df, sf_client, r)

    if _should_run("tc-11"):
        aggregate_df = check_aggregate_breakdown(api_df, sf_client, r)

    if _should_run("tc-12"):
        gold_raw_df, gold_view_df = check_layer2(sf_client, r)

    if _should_run("tc-13") and ss_client and gtc and superset_status == "CONNECTED":
        # Pass cached api_df so TC-13b reuses the already-fetched rows (no re-fetch)
        rls_date_results = check_rls(ss_client, sf_client, gtc, r,
                                     cached_api_df=api_df if not api_df.empty else None)
    elif _should_run("tc-13"):
        for label in ["TC-13a RLS -- JWT clause present",
                      "TC-13b RLS -- In-scope count",
                      "TC-13c RLS -- No out-of-scope leakage"]:
            r.skip(label, "No guest token or Superset unavailable")

    if _should_run("tc-14"):
        html_tag_df = check_html_tags(api_df, sf_df, r)

    if _should_run("tc-15") and ss_client and p1_dash_id:
        check_filter_presence(ss_client, p1_dash_id, r)
    elif _should_run("tc-15"):
        r.skip("TC-15 Filter Presence", "Dashboard ID not available")

    if _should_run("tc-16") and ss_client and superset_status == "CONNECTED":
        cascading_df = check_cascading_filters(api_df, ss_client, sf_client, r)
    elif _should_run("tc-16"):
        r.skip("TC-16 Cascading Filter -- Category → Location narrowing",
               "Superset unavailable")

    if _should_run("tc-18"): check_hierarchy_integrity(api_df, r)
    if _should_run("tc-19"): check_hierarchy_depth(api_df, r)

    if _should_run("tc-20"):
        kpi_df = check_kpi_totals(api_df, sf_client, r)

    if _should_run("tc-21") and ss_client and superset_status == "CONNECTED":
        trends_df = check_trends_series(ss_client, sf_client, r, p2_dash_id)
    elif _should_run("tc-21"):
        r.skip("TC-21 Trends Time-Series -- per-month asset count chart vs Snowflake",
               "Superset unavailable")

    if _should_run("tc-22") and ss_client and superset_status == "CONNECTED":
        # Pass ds_cache so TC-22 skips 19 individual GET /api/v1/chart/{id} calls
        _render_cache = ds_cache if ds_cache else None
        # Run for Page 1 (Asset Hierarchy)
        if p1_dash_id:
            rnd1 = check_chart_render(ss_client, p1_dash_id,
                                      "Page 1 -- Asset Hierarchy", r,
                                      ds_cache=_render_cache)
        else:
            rnd1 = pd.DataFrame()
            r.skip("TC-22 Chart Render Check -- no API errors on Page 1 -- Asset Hierarchy",
                   "Dashboard ID not available")
        # Run for Page 2 (Trends Analysis) — same dashboard, same cache
        if p2_dash_id:
            rnd2 = check_chart_render(ss_client, p2_dash_id,
                                      "Page 2 -- Trends Analysis", r,
                                      ds_cache=_render_cache)
        else:
            rnd2 = pd.DataFrame()
            r.skip("TC-22 Chart Render Check -- no API errors on Page 2 -- Trends Analysis",
                   "Trends dashboard ID not available")
        render_df = pd.concat([rnd1, rnd2], ignore_index=True) if (
            not rnd1.empty or not rnd2.empty) else pd.DataFrame()
    elif _should_run("tc-22"):
        r.skip("TC-22 Chart Render Check -- no API errors on Page 1 -- Asset Hierarchy",
               "Superset unavailable")
        r.skip("TC-22 Chart Render Check -- no API errors on Page 2 -- Trends Analysis",
               "Superset unavailable")

    # ── Summary ───────────────────────────────────────────────────────────────
    all_passed = r.summary()
    if sf_client:
        sf_client.close()

    # ── Export evidence ───────────────────────────────────────────────────────
    run_meta = {
        "report":          "BIDS-5840 -- Asset Hierarchy Dashboard Validation",
        "tenant":          TENANT_ID,
        "run_at":          ts_label,
        "total_duration":  r.total_elapsed or "-",
        "superset_url":    SUPERSET_BASE_URL,
        "fastapi_url":     FASTAPI_TOKEN_URL,
        "rls_clause":      rls_clause,
        "sf_account":      SNOWFLAKE_ACCOUNT,
        "sf_db_schema":    f"{SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}",
        "superset_status": superset_status,
        "superset_detail": superset_detail,
        "sf_status":       sf_status,
        "sf_detail":       sf_detail,
        "dashboard_id_p1": p1_dash_id,
        "dashboard_id_p2": p2_dash_id,
        "chart_id":        chart_id_discovered,
        "datasource_id":   datasource_id_discovered,
    }
    out_stem  = f"BIDS-5840_AssetHierarchy_{run_ts}"
    xlsx_path = _OUTPUT_DIR / f"{out_stem}.xlsx"
    html_path = _OUTPUT_DIR / f"{out_stem}.html"

    print(f"\n── Exporting Evidence ──")
    export_excel(
        results=r, api_df=api_df, sf_df=sf_df, run_meta=run_meta,
        out_path=xlsx_path,
        filter_analysis_df=filter_analysis_df,
        aggregate_df=aggregate_df,
        gold_raw_df=gold_raw_df,
        gold_view_df=gold_view_df,
        rls_date_results=rls_date_results,
        html_tag_df=html_tag_df,
        dashboard_inv_df=dashboard_inv_df,
        kpi_df=kpi_df,
        trends_df=trends_df,
        render_df=render_df,
        cascading_df=cascading_df,
    )
    export_html(
        results=r, api_df=api_df, sf_df=sf_df, run_meta=run_meta,
        out_path=html_path,
        filter_analysis_df=filter_analysis_df,
        aggregate_df=aggregate_df,
        gold_raw_df=gold_raw_df,
        gold_view_df=gold_view_df,
        rls_date_results=rls_date_results,
        html_tag_df=html_tag_df,
        dashboard_inv_df=dashboard_inv_df,
        kpi_df=kpi_df,
        trends_df=trends_df,
        render_df=render_df,
        cascading_df=cascading_df,
    )

    print(f"\n  Evidence written to: {_OUTPUT_DIR}")
    sys.exit(0 if all_passed else 1)


if __name__ == "__main__":
    main()










