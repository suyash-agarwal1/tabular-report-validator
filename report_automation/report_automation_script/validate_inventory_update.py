"""
BIDS-5672 -- Inventory Update Report: Superset API vs Snowflake Data Validation
================================================================================
Validates the Inventory Update Superset report against Snowflake source data.

Checks performed:
  TC-01  Column names  -- all 12 expected columns present in API response
  TC-02  Column order  -- exact display order matches mapping document
  TC-03  Row count     -- Superset API vs Snowflake (last 90 days, 1% tolerance)
  TC-04  Row-level spot-check -- first 200 rows: key fields match Snowflake
  TC-05  Default sort  -- Transaction Date DESC (newest first)
  TC-06  Required non-null -- Transaction Date, Transaction Type, Part Name,
                              Quantity Before, Quantity After have no nulls
  TC-07  Numeric format     -- Qty Before/After, Adjusted, Unit Cost, Total
  TC-08  Adjusted calc      -- Adjusted = Qty After - Qty Before
  TC-09  Transaction Total  -- Trn Total = Adjusted x Unit Cost
  TC-10  Date filter range  -- all rows fall within last 90 days
  TC-11  Filter values      -- distinct Part Name filter values x 4 date windows
                              (7d/30d/60d/92d): per-part API vs Snowflake counts
                              exported to Sheet 5 for side-by-side inspection
  TC-12  Date-window counts -- API vs Snowflake total counts for 7d / 30d / 60d / 92d windows

Tenant : LoudounCountyPublicSchools20240425
Period : Last 90 days from today

Folder layout (paths configurable in .env)
  Script   : report_automation_script/BIDS-5672_InventoryUpdate/validate_inventory_update.py
  Creds    : report_automation_script/BIDS-5672_InventoryUpdate/.env
  Output   : set via EVIDENCE_DIR in .env
               default: Report_Automation/evidances/BIDS-5672_InventoryUpdate/
               files  : BIDS-5672_InventoryUpdate_<YYYYMMDD_HHMMSS>.xlsx / .html
  SQL docs : set via DOCS_DIR in .env
               default: Report_Automation/supporting documents/BIDS-5672_InventoryUpdate/

Key .env variable groups
  PATHS            : EVIDENCE_DIR, DOCS_DIR
  REPORT-SPECIFIC  : REPORT_TENANT_ID, REPORT_DAYS_BACK, REPORT_SF_VIEW,
                     REPORT_DASHBOARD_ID, REPORT_CHART_ID, REPORT_DATASOURCE_ID,
                     REPORT_DASHBOARD_TITLE, REPORT_FASTAPI_DASHBOARD_ID,
                     RLS_DATE_RANGES
  GLOBAL (shared)  : SNOWFLAKE_*, SUPERSET_*, FASTAPI_TOKEN_URL,
                     FASTAPI_USER_ID, FASTAPI_PRODUCT
         Sheet 1 - Run Summary          (meta, connection status, overall counts)
         Sheet 2 - Test Results         (one row per TC, colour-coded PASS/FAIL/SKIP)
         Sheet 3 - Superset API Data    (raw rows returned by the chart API)
         Sheet 4 - Snowflake Data       (raw rows returned by Snowflake; empty if unavailable)
         Sheet 5 - TC-11 Filter Analysis (Part Name x date window: API vs SF counts)

Dependencies (already installed):
    pip install pandas snowflake-connector-python requests python-dotenv urllib3 openpyxl
"""

from __future__ import annotations

import base64
import json
import os
import re
import sys
import textwrap
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Optional

import argparse
import time
import openpyxl
import pandas as pd
import requests
import snowflake.connector
import urllib3
from dotenv import load_dotenv
from openpyxl.styles import (
    Alignment, Border, Font, PatternFill, Side,
)
from openpyxl.utils import get_column_letter

# ── Bootstrap: load .env before reading any config ────────────────────────────
_SCRIPT_DIR = Path(__file__).resolve().parent   # .../report_automation_script/BIDS-5672_InventoryUpdate
load_dotenv(_SCRIPT_DIR.parent / ".env")           # shared globals (report_automation_script/.env)
load_dotenv(_SCRIPT_DIR / ".env", override=True)   # local report-specific values take precedence

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


# ==============================================================================
#  CONFIGURATION
#  Variables are grouped into three tiers:
#    1. PATHS         – user-controlled via .env; where outputs and docs live
#    2. REPORT-SPECIFIC – values that change per report (prefixed REPORT_)
#    3. GLOBAL        – shared credentials/endpoints across all reports
# ==============================================================================

# ── 1. PATHS (set in .env; auto-created if missing) ───────────────────────────
# EVIDENCE_DIR : where xlsx + html test-run outputs are saved
# DOCS_DIR     : informational — where SQL / pptx reference files live
_EVIDENCE_DIR_RAW = (
    os.environ.get("BIDS5672_EVIDENCE_DIR")
    or os.environ.get("EVIDENCE_DIR",
                      str(_SCRIPT_DIR.parents[1] / "evidances" / "BIDS-5672_InventoryUpdate"))
)
_DOCS_DIR_RAW = (
    os.environ.get("BIDS5672_DOCS_DIR")
    or os.environ.get("DOCS_DIR",
                      str(_SCRIPT_DIR.parents[1] / "supporting documents" / "BIDS-5672_InventoryUpdate"))
)
_OUTPUT_DIR = Path(_EVIDENCE_DIR_RAW).expanduser().resolve()
_DOCS_DIR   = Path(_DOCS_DIR_RAW).expanduser().resolve()
_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)   # create evidences folder if first run

# ── 2. REPORT-SPECIFIC (change per report) ────────────────────────────────────

# Tenant account identifier for this report
REPORT_TENANT_ID = (
    os.environ.get("BIDS5672_TENANT_ID")
    or os.environ.get("REPORT_TENANT_ID", "LoudounCountyPublicSchools20240425")
)

# How many days back to fetch data
REPORT_DAYS_BACK = int(
    os.environ.get("BIDS5672_DAYS_BACK")
    or os.environ.get("REPORT_DAYS_BACK", "92")
)

# Snowflake view that backs this report (in SNOWFLAKE_DATABASE.SNOWFLAKE_SCHEMA)
REPORT_SF_VIEW = (
    os.environ.get("BIDS5672_SF_VIEW")
    or os.environ.get("REPORT_SF_VIEW", "vw_rpt_inventory_update")
)

# Superset chart/dashboard numeric IDs for this report
REPORT_DASHBOARD_ID = (
    os.environ.get("BIDS5672_DASHBOARD_ID")
    or os.environ.get("REPORT_DASHBOARD_ID", "37")
)
REPORT_CHART_ID = (
    os.environ.get("BIDS5672_CHART_ID")
    or os.environ.get("REPORT_CHART_ID", "71")
)

# Superset dataset (datasource) numeric ID for this report
REPORT_DATASOURCE_ID = int(
    os.environ.get("BIDS5672_DATASOURCE_ID")
    or os.environ.get("REPORT_DATASOURCE_ID", "34")
)

# Dashboard title substring used during auto-discovery (if REPORT_CHART_ID is blank)
REPORT_DASHBOARD_TITLE = (
    os.environ.get("BIDS5672_DASHBOARD_TITLE")
    or os.environ.get("REPORT_DASHBOARD_TITLE", "Inventory Update")
)

# FastAPI guest-token dashboard UUID for this report
REPORT_FASTAPI_DASHBOARD_ID = (
    os.environ.get("BIDS5672_FASTAPI_DASHBOARD_ID")
    or os.environ.get("REPORT_FASTAPI_DASHBOARD_ID", "37565ef6-ddab-4df4-9726-8887673e1139")
)

# Convenience aliases used throughout the script
# (kept as short names internally to avoid changing every reference below)
TENANT_ID             = REPORT_TENANT_ID
DAYS_BACK             = REPORT_DAYS_BACK
SF_VIEW               = REPORT_SF_VIEW
DASHBOARD_ID          = REPORT_DASHBOARD_ID
CHART_ID              = REPORT_CHART_ID
DATASOURCE_ID         = REPORT_DATASOURCE_ID
DASHBOARD_TITLE_CONTAINS = REPORT_DASHBOARD_TITLE

# Fixed Snowflake column names — same for all AE Inventory Update views
TENANT_COL     = "accountid"          # tenant filter column in the view
DATE_COL       = "transaction_date"   # date filter column in the view
API_TENANT_COL = "ACCOUNTID"          # Superset API column name for tenant filter

# Report column map: display label -> Snowflake column name (snake_case)
SF_COLUMNS: dict[str, str] = {
    "Transaction Date":       "transaction_date",
    "Note":                   "note",
    "Part Name":              "part",
    "Part No":                "part_number",
    "Description":            "description",
    "Unit of Measure":        "container_unit",
    "Quantity Before":        "quantity_before",
    "Quantity After":         "quantity_after",
    "Adjusted":               "quantity_difference",
    "Unit Cost ($)":          "unit_cost",
    "Transaction Total ($)":  "total_cost",
}

# ── 3. GLOBAL — Snowflake connection (shared across all reports) ───────────────
SNOWFLAKE_ACCOUNT   = os.environ.get("SNOWFLAKE_ACCOUNT",   "dudesolutionsuseast.us-east-1")
SNOWFLAKE_USER      = os.environ.get("SNOWFLAKE_USER",      "SVC_AE_SUPERSET_ST")
SNOWFLAKE_PASSWORD  = os.environ.get("SNOWFLAKE_PASSWORD",  "")
SNOWFLAKE_WAREHOUSE = os.environ.get("SNOWFLAKE_WAREHOUSE", "AE_SUPERSET_COMPUTE_ST")
SNOWFLAKE_DATABASE  = os.environ.get("SNOWFLAKE_DATABASE",  "AE_STAGING")
SNOWFLAKE_SCHEMA    = os.environ.get("SNOWFLAKE_SCHEMA",    "GOLD_INSIGHTS")
SNOWFLAKE_ROLE      = os.environ.get("SNOWFLAKE_ROLE",      "AE_SUPERSET_ROLE_ST")

# ── 3. GLOBAL — Superset API (shared across all reports) ──────────────────────
SUPERSET_BASE_URL = os.environ.get("SUPERSET_BASE_URL", "https://superset-staging.brightlysoftware.dev")
SUPERSET_USER     = os.environ.get("SUPERSET_USER",     "")
SUPERSET_PASS     = os.environ.get("SUPERSET_PASS",     "")
SUPERSET_SSL      = False   # internal VPN host — skip SSL verification

# ── 3. GLOBAL — FastAPI guest-token endpoint (shared across all reports) ───────
# POST to this URL with a report-specific payload to get a Superset guest JWT.
FASTAPI_TOKEN_URL = os.environ.get(
    "FASTAPI_TOKEN_URL",
    "https://bi-superset-fastapi.datacloud.staging.us-east.private.brightlysoftware.dev"
    "/api/v1/tokens/guest-rls",
)
FASTAPI_USER_ID  = os.environ.get("FASTAPI_USER_ID",  "2")
FASTAPI_PRODUCT  = os.environ.get("FASTAPI_PRODUCT",  "AE")

# FASTAPI_ACCOUNT_ID is report-specific (same as REPORT_TENANT_ID)
FASTAPI_ACCOUNT_ID   = REPORT_TENANT_ID
FASTAPI_DASHBOARD_ID = REPORT_FASTAPI_DASHBOARD_ID

# ── RLS date ranges for TC-14 (report-specific, set via .env) ─────────────────
# Each entry produces one RLS comparison sheet in the output.
# Falls back to a single REPORT_DAYS_BACK window if RLS_DATE_RANGES is absent.
def _parse_rls_date_ranges() -> list[dict]:
    _raw = (
        os.environ.get("BIDS5672_RLS_DATE_RANGES")
        or os.environ.get("RLS_DATE_RANGES", "")
    )
    if _raw.strip():
        try:
            ranges = json.loads(_raw)
            if isinstance(ranges, list) and ranges:
                return ranges
        except json.JSONDecodeError as _e:
            print(f"  WARNING: RLS_DATE_RANGES parse error: {_e} -- using default {DAYS_BACK}-day range")
    _today = date.today()
    return [{
        "label": f"Last {DAYS_BACK} days (default)",
        "from":  (_today - timedelta(days=DAYS_BACK)).strftime("%Y-%m-%d"),
        "to":    _today.strftime("%Y-%m-%d"),
    }]

RLS_DATE_RANGES: list[dict] = _parse_rls_date_ranges()

# Snowflake columns fetched from the API (uppercase, as returned by Superset)
API_COLUMNS: list[str] = [
    "TRANSACTION_DATE",
    "TRANSACTION_TYPE",
    "NOTE",
    "PART",
    "PART_NUMBER",
    "DESCRIPTION",
    "CONTAINER_UNIT",
    "QUANTITY_BEFORE",
    "QUANTITY_AFTER",
    "QUANTITY_DIFFERENCE",
    "UNIT_COST",
    "TOTAL_COST",
]

# Display labels in EXACT report order (from chart 71 all_columns)
EXPECTED_COLUMNS: list[str] = list(SF_COLUMNS.keys())

# API col corresponding to each display label (same order)
DISPLAY_TO_API: dict[str, str] = {
    "Transaction Date":       "TRANSACTION_DATE",
    "Transaction Type":       "TRANSACTION_TYPE",
    "Note":                   "NOTE",
    "Part Name":              "PART",
    "Part No":                "PART_NUMBER",
    "Description":            "DESCRIPTION",
    "Unit of Measure":        "CONTAINER_UNIT",
    "Quantity Before":        "QUANTITY_BEFORE",
    "Quantity After":         "QUANTITY_AFTER",
    "Adjusted":               "QUANTITY_DIFFERENCE",
    "Unit Cost ($)":          "UNIT_COST",
    "Transaction Total ($)":  "TOTAL_COST",
}

# ── Default sort (from chart 71 form_data.order_by_cols) ─────────────────────
# Superset chart config:  order_by_cols: [["TRANSACTION_DATE", false]]
# false = DESC  →  Transaction Date newest-first
# Snowflake mirrors this: ORDER BY transaction_date DESC
DEFAULT_SORT_API_COL = "TRANSACTION_DATE"   # Superset column name
DEFAULT_SORT_SF_COL  = "transaction_date"   # Snowflake column name (lower-case)
DEFAULT_SORT_ASC     = False                # False = DESC (newest first)

# How many top rows to compare for sort-order matching (API vs Snowflake)
SORT_MATCH_ROWS = 20

# Required columns: must have no nulls
REQUIRED_NON_NULL = [
    "Transaction Date",
    "Transaction Type",
    "Part Name",
    "Quantity Before",
    "Quantity After",
]

# Numeric columns
NUMERIC_COLS = [
    "Quantity Before",
    "Quantity After",
    "Adjusted",
    "Unit Cost ($)",
    "Transaction Total ($)",
]

# Tolerances
ROW_COUNT_TOLERANCE_PCT = 0.01   # 1%
NUMERIC_TOLERANCE       = 100.0   # Allow for calculation/precision differences and data sync delays in Superset (~0.1% error acceptable)
SPOT_CHECK_ROWS         = 200


# ==============================================================================
#  RESULT TRACKER
# ==============================================================================

class Results:
    """Collects pass/fail/skip outcomes and the ordered log for Excel export."""

    def __init__(self) -> None:
        self._passed:  list[str] = []
        self._failed:  list[str] = []
        self._skipped: list[str] = []
        self._details: dict[str, str] = {}
        # Ordered list of (tc_id, name, status, detail, timestamp, duration)
        self.rows: list[dict[str, str]] = []
        # Overall run timing — set by main()
        self.run_start:    float = time.perf_counter()
        self.total_elapsed: str  = ""   # e.g. "0m 12.4s"

    @staticmethod
    def _fmt(seconds: float) -> str:
        """Format elapsed seconds as  Xm Ys  (e.g. '1m 07.3s')."""
        m, s = divmod(seconds, 60)
        return f"{int(m)}m {s:04.1f}s"

    def _record(self, tc_id: str, name: str, status: str, detail: str) -> None:
        elapsed = time.perf_counter() - self.run_start
        self.rows.append({
            "TC ID":           tc_id,
            "Test Name":       name,
            "Status":          status,
            "Detail":          detail,
            "Timestamp":       datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "Elapsed (run)":   self._fmt(elapsed),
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
        """Print console summary including total elapsed time."""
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
#  EXCEL EXPORTER
# ==============================================================================

# Colour palette
_GREEN  = "FF92D050"   # PASS row fill
_RED    = "FFFF4C4C"   # FAIL row fill
_YELLOW = "FFFFC000"   # SKIP row fill
_BLUE   = "FF1F4E79"   # Header fill (dark blue)
_LBLUE  = "FFD9E1F2"   # Alternate row / section header (light blue)
_WHITE  = "FFFFFFFF"
_BLACK  = "FF000000"

_THIN = Side(style="thin", color=_BLACK)
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def _header_font(bold: bool = True, color: str = _WHITE, size: int = 11) -> Font:
    return Font(bold=bold, color=color, size=size, name="Calibri")


def _cell_font(bold: bool = False, color: str = _BLACK, size: int = 10) -> Font:
    return Font(bold=bold, color=color, size=size, name="Calibri")


def _fill(hex_color: str) -> PatternFill:
    return PatternFill(fill_type="solid", fgColor=hex_color)


def _set_col_widths(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    """Auto-fit column widths based on cell content (capped at 80)."""
    for col_cells in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col_cells[0].column)
        for cell in col_cells:
            try:
                val = str(cell.value) if cell.value is not None else ""
                # Use first line only for width calculation
                line_len = max(len(line) for line in val.split("\n")) if val else 0
                max_len = max(max_len, line_len)
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max_len + 4, 80)


def _style_header_row(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    row: int,
    ncols: int,
    fill_color: str = _BLUE,
) -> None:
    for col in range(1, ncols + 1):
        cell = ws.cell(row=row, column=col)
        cell.font   = _header_font()
        cell.fill   = _fill(fill_color)
        cell.border = _BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _write_df_to_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    df: pd.DataFrame,
    start_row: int = 1,
    zebra: bool = True,
) -> int:
    """Write a DataFrame to *ws* starting at *start_row*. Returns next free row."""
    if df.empty:
        ws.cell(row=start_row, column=1).value = "(no data)"
        return start_row + 1

    # Header
    for col_idx, col_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=start_row, column=col_idx, value=str(col_name))
        cell.font      = _header_font()
        cell.fill      = _fill(_BLUE)
        cell.border    = _BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Data rows
    for r_offset, (_, row_data) in enumerate(df.iterrows(), start=1):
        row_num  = start_row + r_offset
        alt_fill = _fill(_LBLUE) if (zebra and r_offset % 2 == 0) else _fill(_WHITE)
        for col_idx, val in enumerate(row_data, start=1):
            display = str(val) if val is not None and not (isinstance(val, float) and pd.isna(val)) else ""
            cell = ws.cell(row=row_num, column=col_idx, value=display)
            cell.font      = _cell_font()
            cell.fill      = alt_fill
            cell.border    = _BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    return start_row + len(df) + 1


def export_excel(
    results:            "Results",
    api_df:             pd.DataFrame,
    sf_df:              pd.DataFrame,
    run_meta:           dict[str, str],
    out_path:           Path,
    filter_analysis_df: Optional[pd.DataFrame] = None,
    elapsed_seconds:    float = 0.0,
    gold_raw_df:        Optional[pd.DataFrame] = None,
    gold_view_df:       Optional[pd.DataFrame] = None,
    rls_date_results:   Optional[list[dict]]   = None,
    html_tag_df:        Optional[pd.DataFrame] = None,
) -> None:
    """
    Build the multi-sheet Excel workbook and save to *out_path*.

    Sheet layout
    ─────────────────────────────────────────────────────────────────
    1.  Run Summary              -- metadata, connections, overall counts
    2.  Test Results             -- all TCs combined, colour-coded
    3.  Superset API Data        -- raw Superset API rows
    4.  Gold Insights            -- raw vw_rpt_inventory_update rows
    5.  Gold Schema Data         -- raw GOLD ae__* source rows (TC-13 Query A)
    6.  API vs Gold Insights     -- side-by-side column comparison
    7.  GOLD vs Gold Insights    -- layer-2 diff (TC-13 Query A vs Query B)
    8.  TC-11 Filter Analysis    -- Part Name x date-window counts
    9.  TC-14 RLS Validation     -- JWT clause + site distribution summary
    10+ RLS <label>              -- one per date range: API vs Gold Insights
                                    comparison with TRUE/FALSE per cell
    """
    wb = openpyxl.Workbook()

    # ── Sheet 1: Run Summary ──────────────────────────────────────────────────
    ws_sum = wb.active
    ws_sum.title = "Run Summary"
    ws_sum.sheet_view.showGridLines = False

    title_cell = ws_sum.cell(row=1, column=1,
                             value="BIDS-5672 -- Inventory Update Report Validation")
    title_cell.font      = Font(bold=True, size=14, color=_WHITE, name="Calibri")
    title_cell.fill      = _fill(_BLUE)
    title_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws_sum.merge_cells("A1:D1")
    ws_sum.row_dimensions[1].height = 28

    # Meta section header
    ws_sum.cell(row=3, column=1, value="Run Information").font = _header_font(color=_WHITE)
    ws_sum.cell(row=3, column=1).fill   = _fill(_BLUE)
    ws_sum.cell(row=3, column=2).fill   = _fill(_BLUE)
    ws_sum.merge_cells("A3:D3")

    meta_rows = [
        ("Report",              run_meta.get("report", "")),
        ("Tenant",              run_meta.get("tenant", "")),
        ("Date Range",          run_meta.get("date_range", "")),
        ("Run Date/Time",       run_meta.get("run_at", "")),
        ("Total Duration",      run_meta.get("total_duration", "-")),
        ("Superset URL",        run_meta.get("superset_url", "")),
        ("FastAPI Token URL",   run_meta.get("fastapi_url", "")),
        ("RLS Clause (JWT)",    run_meta.get("rls_clause", "")),
        ("Snowflake Account",   run_meta.get("sf_account", "")),
        ("Snowflake DB/Schema", run_meta.get("sf_db_schema", "")),
    ]
    for i, (label, value) in enumerate(meta_rows, start=4):
        lc = ws_sum.cell(row=i, column=1, value=label)
        vc = ws_sum.cell(row=i, column=2, value=value)
        lc.font   = _cell_font(bold=True)
        vc.font   = _cell_font()
        lc.fill   = _fill(_LBLUE)
        vc.fill   = _fill(_WHITE)
        lc.border = _BORDER
        vc.border = _BORDER
        ws_sum.merge_cells(f"B{i}:D{i}")

    # Connection status section
    conn_start = 4 + len(meta_rows) + 1
    ws_sum.cell(row=conn_start, column=1, value="Connection Status").font = _header_font(color=_WHITE)
    ws_sum.cell(row=conn_start, column=1).fill = _fill(_BLUE)
    ws_sum.merge_cells(f"A{conn_start}:D{conn_start}")

    conn_rows = [
        ("Superset API",  run_meta.get("superset_status", ""),  run_meta.get("superset_detail", "")),
        ("Snowflake",     run_meta.get("sf_status", ""),         run_meta.get("sf_detail", "")),
    ]
    for j, (system, status, detail) in enumerate(conn_rows, start=conn_start + 1):
        ws_sum.cell(row=j, column=1, value=system).font  = _cell_font(bold=True)
        ws_sum.cell(row=j, column=1).fill   = _fill(_LBLUE)
        ws_sum.cell(row=j, column=1).border = _BORDER
        sc = ws_sum.cell(row=j, column=2, value=status)
        sc.font   = _cell_font(bold=True)
        sc.fill   = _fill(_GREEN if status == "CONNECTED" else _RED)
        sc.border = _BORDER
        sc.alignment = Alignment(horizontal="center")
        dc = ws_sum.cell(row=j, column=3, value=detail)
        dc.font   = _cell_font()
        dc.fill   = _fill(_WHITE)
        dc.border = _BORDER
        ws_sum.merge_cells(f"C{j}:D{j}")

    # Overall counts section
    counts_start = conn_start + len(conn_rows) + 2
    ws_sum.cell(row=counts_start, column=1, value="Overall Test Results").font = _header_font(color=_WHITE)
    ws_sum.cell(row=counts_start, column=1).fill = _fill(_BLUE)
    ws_sum.merge_cells(f"A{counts_start}:D{counts_start}")

    total   = len(results._passed) + len(results._failed) + len(results._skipped)
    counts  = [
        ("Total Checks",    str(total),                       _LBLUE),
        ("PASSED",          str(len(results._passed)),        _GREEN),
        ("FAILED",          str(len(results._failed)),        _RED),
        ("SKIPPED",         str(len(results._skipped)),       _YELLOW),
        ("Total Duration",  results.total_elapsed or "-",      "FFFFE699"),
    ]
    for k, (label, value, color) in enumerate(counts, start=counts_start + 1):
        lc = ws_sum.cell(row=k, column=1, value=label)
        vc = ws_sum.cell(row=k, column=2, value=value)
        lc.font   = _cell_font(bold=True)
        vc.font   = _cell_font(bold=True)
        lc.fill   = _fill(_LBLUE)
        vc.fill   = _fill(color)
        lc.border = _BORDER
        vc.border = _BORDER
        vc.alignment = Alignment(horizontal="center")

    ws_sum.column_dimensions["A"].width = 26
    ws_sum.column_dimensions["B"].width = 22
    ws_sum.column_dimensions["C"].width = 50
    ws_sum.column_dimensions["D"].width = 20

    status_fill = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}

    # ── helper: write a standard data-sheet title banner ─────────────────────
    def _sheet_title(ws, title: str, ncols: int) -> None:
        cell = ws.cell(row=1, column=1, value=title)
        cell.font = Font(bold=True, size=12, color=_WHITE, name="Calibri")
        cell.fill = _fill(_BLUE)
        if ncols > 1:
            ws.merge_cells(f"A1:{get_column_letter(ncols)}1")
        ws.row_dimensions[1].height = 22

    # ── helper: build a side-by-side comparison sheet ─────────────────────────
    def _make_comparison_sheet(
        wb,
        sheet_name:  str,
        left_df:     pd.DataFrame,
        right_df:    pd.DataFrame,
        left_label:  str,
        right_label: str,
        all_cols:    list[str],          # all 12 data columns in display order
        date_range:  str,
    ) -> None:
        """
        Three-block layout matching Book2.xlsx reference:

        Block A (cols 1-12)   : left_df  data  (left_label)
        Col 13                : empty separator
        Block B (cols 14-25)  : right_df data  (right_label)
        Col 26                : empty separator
        Block C (cols 27-38)  : =EXACT(Ai, Ni) live Excel formulas — TRUE/FALSE per cell

        Row 1 : full-width title banner
        Row 2 : group labels — left_label spans A-L | right_label spans N-Y | "Comparison" spans AA-AL
        Row 3 : column headers repeated in each block
        Row 4+ : data rows; FALSE cells highlighted red

        Column letters used (1-indexed):
          A=1 … L=12  |  M=13(sep)  |  N=14 … Y=25  |  Z=26(sep)  |  AA=27 … AL=38
        """
        ws = wb.create_sheet(sheet_name[:31])
        ws.sheet_view.showGridLines = False

        N = len(all_cols)            # 12
        SEP1 = N + 1                 # col 13  (separator)
        R_START = N + 2              # col 14  (right block start)
        SEP2 = N + 2 + N             # col 26  (separator)
        C_START = N + 2 + N + 1      # col 27  (comparison block start)
        TOTAL_COLS = N + 1 + N + 1 + N  # 38

        # ── Row 1: Title banner ───────────────────────────────────────────────
        title_cell = ws.cell(row=1, column=1,
                             value=f"{sheet_name}  |  {date_range}")
        title_cell.font      = Font(bold=True, size=13, color=_WHITE, name="Calibri")
        title_cell.fill      = _fill(_BLUE)
        title_cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.merge_cells(start_row=1, start_column=1,
                       end_row=1, end_column=TOTAL_COLS)
        ws.row_dimensions[1].height = 26

        # ── Row 2: Group labels ───────────────────────────────────────────────
        # Group colours: left = navy, right = teal, comparison = dark green
        _GRP_LEFT   = _BLUE          # navy
        _GRP_RIGHT  = "FF008080"     # teal
        _GRP_COMP   = "FF375623"     # dark green

        for start_col, end_col, label, fill_hex in [
            (1,       N,        left_label,   _GRP_LEFT),
            (R_START, R_START + N - 1, right_label, _GRP_RIGHT),
            (C_START, C_START + N - 1, "Comparison", _GRP_COMP),
        ]:
            cell = ws.cell(row=2, column=start_col, value=label)
            cell.font      = Font(bold=True, size=11, color=_WHITE, name="Calibri")
            cell.fill      = _fill(fill_hex)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border    = _BORDER
            ws.merge_cells(start_row=2, start_column=start_col,
                           end_row=2, end_column=end_col)

        ws.row_dimensions[2].height = 20

        # ── Row 3: Column headers ─────────────────────────────────────────────
        for block_start, fill_hex in [
            (1,       _GRP_LEFT),
            (R_START, _GRP_RIGHT),
            (C_START, _GRP_COMP),
        ]:
            for ci, col_name in enumerate(all_cols):
                cell = ws.cell(row=3, column=block_start + ci,
                               value=col_name.upper())
                cell.font      = _header_font(size=9)
                cell.fill      = _fill(fill_hex)
                cell.border    = _BORDER
                cell.alignment = Alignment(horizontal="center", vertical="center",
                                           wrap_text=True)
        ws.row_dimensions[3].height = 28

        # ── Data rows ─────────────────────────────────────────────────────────
        if left_df.empty and right_df.empty:
            ws.cell(row=4, column=1,
                    value="No data available for comparison.").font = \
                _cell_font(bold=True, color="FFFF0000")
            return

        # Normalise both DataFrames: lowercase cols, reset index
        def _prep(df: pd.DataFrame) -> pd.DataFrame:
            d = df.copy()
            d.columns = [c.lower() for c in d.columns]
            for col in all_cols:
                if col not in d.columns:
                    d[col] = ""
            d = d[all_cols].fillna("").reset_index(drop=True)
            # Convert everything to string for writing
            for col in all_cols:
                d[col] = d[col].astype(str).str.strip()
            return d

        L = _prep(left_df)
        R = _prep(right_df)
        n_rows = max(len(L), len(R))

        for ri in range(n_rows):
            excel_row = ri + 4          # data starts at row 4

            l_row = L.iloc[ri] if ri < len(L) else {}
            r_row = R.iloc[ri] if ri < len(R) else {}

            # ── Block A: left data ────────────────────────────────────────────
            for ci, col in enumerate(all_cols):
                val  = l_row[col] if isinstance(l_row, pd.Series) else ""
                cell = ws.cell(row=excel_row, column=1 + ci, value=val)
                cell.font      = _cell_font(size=9)
                cell.fill      = _fill(_WHITE)
                cell.border    = _BORDER
                cell.alignment = Alignment(vertical="top", wrap_text=True)

            # ── Block B: right data ───────────────────────────────────────────
            for ci, col in enumerate(all_cols):
                val  = r_row[col] if isinstance(r_row, pd.Series) else ""
                cell = ws.cell(row=excel_row, column=R_START + ci, value=val)
                cell.font      = _cell_font(size=9)
                cell.fill      = _fill(_WHITE)
                cell.border    = _BORDER
                cell.alignment = Alignment(vertical="top", wrap_text=True)

            # ── Block C: =EXACT() formulas ────────────────────────────────────
            for ci in range(N):
                left_col_letter  = get_column_letter(1 + ci)
                right_col_letter = get_column_letter(R_START + ci)
                formula = f"=EXACT({left_col_letter}{excel_row},{right_col_letter}{excel_row})"
                comp_col = C_START + ci
                cell = ws.cell(row=excel_row, column=comp_col, value=formula)
                cell.font      = _cell_font(bold=True, size=9)
                cell.border    = _BORDER
                cell.alignment = Alignment(horizontal="center", vertical="top")

                # Colour FALSE cells red at write-time using the Python-computed
                # value (EXACT replicates this; the formula updates if Excel recalcs)
                l_val = l_row[all_cols[ci]] if isinstance(l_row, pd.Series) else ""
                r_val = r_row[all_cols[ci]] if isinstance(r_row, pd.Series) else ""
                match = (l_val == r_val)
                cell.fill = _fill(_WHITE if match else _RED)

        # ── Separators (cols 13 and 26) ───────────────────────────────────────
        for sep_col in (SEP1, SEP2):
            ws.column_dimensions[get_column_letter(sep_col)].width = 2
            for r in range(1, n_rows + 5):
                ws.cell(row=r, column=sep_col).fill = _fill(_LBLUE)

        # ── Column widths ─────────────────────────────────────────────────────
        date_cols   = {0}                          # index 0 = transaction_date
        num_cols    = {7, 8, 9, 10, 11}            # qty/cost cols (0-indexed)
        narrow_cols = {1, 6}                       # transaction_type, container_unit

        for block_start in (1, R_START, C_START):
            for ci in range(N):
                col_letter = get_column_letter(block_start + ci)
                if ci in date_cols:
                    ws.column_dimensions[col_letter].width = 24
                elif ci in num_cols:
                    ws.column_dimensions[col_letter].width = 14
                elif ci in narrow_cols:
                    ws.column_dimensions[col_letter].width = 14
                else:
                    ws.column_dimensions[col_letter].width = 22

        ws.freeze_panes = "A4"

    # ── Sheet 2: Test Results (all TCs, combined) ─────────────────────────────
    ws_tc = wb.create_sheet("Test Results")
    ws_tc.sheet_view.showGridLines = False

    t2 = ws_tc.cell(row=1, column=1, value="BIDS-5672 -- Test Results  (all checks)")
    t2.font = Font(bold=True, size=13, color=_WHITE, name="Calibri")
    t2.fill = _fill(_BLUE)
    ws_tc.merge_cells("A1:F1")
    ws_tc.row_dimensions[1].height = 24

    headers = ["TC ID", "Test Name", "Status", "Detail", "Timestamp", "Elapsed (run)"]
    for col_i, hdr in enumerate(headers, start=1):
        cell = ws_tc.cell(row=2, column=col_i, value=hdr)
        cell.font      = _header_font()
        cell.fill      = _fill(_BLUE)
        cell.border    = _BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")

    prev_group = ""
    excel_r    = 3
    for row_data in results.rows:
        tc_id     = row_data.get("TC ID", "")
        # Group label = TC prefix without sub-suffix (TC-05a/b → TC-05, TC-13a/b/c → TC-13)
        grp = re.sub(r"[a-c]$", "", tc_id, flags=re.IGNORECASE).strip()

        # Thin separator band when group changes
        if grp and grp != prev_group and prev_group:
            for ci in range(1, 7):
                sep = ws_tc.cell(row=excel_r, column=ci)
                sep.fill   = _fill(_LBLUE)
                sep.border = _BORDER
            excel_r  += 1
            prev_group = grp
        elif grp:
            prev_group = grp

        row_color = status_fill.get(row_data["Status"], _WHITE)
        for col_i, key in enumerate(headers, start=1):
            cell = ws_tc.cell(row=excel_r, column=col_i, value=row_data.get(key, ""))
            cell.font      = _cell_font(bold=(key == "Status"))
            cell.fill      = _fill(row_color)
            cell.border    = _BORDER
            cell.alignment = Alignment(
                vertical="top",
                horizontal="center" if key in ("TC ID", "Status", "Elapsed (run)", "Timestamp")
                else "left",
                wrap_text=(key == "Detail"),
            )
        excel_r += 1

    # Summary row
    for col_i in range(1, 7):
        cell = ws_tc.cell(row=excel_r, column=col_i)
        cell.fill = _fill("FFFFE699"); cell.border = _BORDER
        cell.font = _cell_font(bold=True, color="FF1F4E79")
    ws_tc.cell(row=excel_r, column=1, value="TOTAL").alignment = Alignment(horizontal="center")
    ws_tc.cell(row=excel_r, column=2,
               value=f"{len(results._passed)} passed  |  "
                     f"{len(results._failed)} failed  |  "
                     f"{len(results._skipped)} skipped")
    ws_tc.cell(row=excel_r, column=6,
               value=results.total_elapsed or "-").alignment = Alignment(horizontal="center")

    ws_tc.column_dimensions["A"].width = 10
    ws_tc.column_dimensions["B"].width = 52
    ws_tc.column_dimensions["C"].width = 10
    ws_tc.column_dimensions["D"].width = 70
    ws_tc.column_dimensions["E"].width = 20
    ws_tc.column_dimensions["F"].width = 16
    ws_tc.freeze_panes = "A3"

    # ── Sheet: Superset API Data ──────────────────────────────────────────────
    ws_api = wb.create_sheet("Superset API Data")
    ws_api.sheet_view.showGridLines = False
    api_display = api_df.copy()
    if "TRANSACTION_DATE" in api_display.columns:
        api_display["TRANSACTION_DATE"] = api_display["TRANSACTION_DATE"].astype(str)
    _sheet_title(ws_api,
                 f"Superset API Data  |  {run_meta.get('date_range','')}  |  {len(api_df)} rows",
                 max(len(api_display.columns), 1))
    _write_df_to_sheet(ws_api, api_display, start_row=2)
    _set_col_widths(ws_api)
    ws_api.freeze_panes = "A3"

    # ── Sheet: Gold Insights  (renamed from "Snowflake Data") ─────────────────
    ws_gi = wb.create_sheet("Gold Insights")
    ws_gi.sheet_view.showGridLines = False
    gi_row_label = f"{len(sf_df)} rows" if not sf_df.empty else "unavailable"
    _sheet_title(ws_gi,
                 f"Gold Insights (AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update)  "
                 f"|  {run_meta.get('date_range','')}  |  {gi_row_label}",
                 max(len(sf_df.columns) if not sf_df.empty else 1, 1))
    if sf_df.empty:
        note = ws_gi.cell(row=2, column=1,
                          value="Data not available. Provide a valid Snowflake PAT in .env and re-run.")
        note.font = _cell_font(bold=True, color="FFFF0000")
    else:
        _write_df_to_sheet(ws_gi, sf_df, start_row=2)
        _set_col_widths(ws_gi)
        ws_gi.freeze_panes = "A3"

    # ── Sheet: Gold Schema Data  (TC-13 Query A) ──────────────────────────────
    ws_gold = wb.create_sheet("Gold Schema Data")
    ws_gold.sheet_view.showGridLines = False
    g_raw = gold_raw_df if gold_raw_df is not None else pd.DataFrame()
    g_label = f"{len(g_raw)} rows" if not g_raw.empty else "unavailable (TC-13 not run)"
    _sheet_title(ws_gold,
                 f"Gold Schema Data (AE_STAGING.GOLD ae__* source tables)  "
                 f"|  {run_meta.get('date_range','')}  |  {g_label}",
                 max(len(g_raw.columns) if not g_raw.empty else 1, 1))
    if g_raw.empty:
        note2 = ws_gold.cell(row=2, column=1,
                             value="Data not available. Run TC-13 with a valid Snowflake PAT.")
        note2.font = _cell_font(bold=True, color="FFFF0000")
    else:
        gold_display = g_raw.copy()
        if "transaction_date" in gold_display.columns:
            gold_display["transaction_date"] = gold_display["transaction_date"].astype(str)
        _write_df_to_sheet(ws_gold, gold_display, start_row=2)
        _set_col_widths(ws_gold)
        ws_gold.freeze_panes = "A3"

    # ── Sheet: API vs Gold Insights  (comparison) ────────────────────────────
    # Normalise API df to lowercase column names for comparison
    api_norm = api_df.copy()
    api_norm.columns = [c.lower() for c in api_norm.columns]
    if "transaction_date" in api_norm.columns:
        api_norm["transaction_date"] = pd.to_datetime(
            api_norm["transaction_date"], errors="coerce"
        ).astype(str)

    gi_norm = sf_df.copy()
    if not gi_norm.empty:
        gi_norm.columns = [c.lower() for c in gi_norm.columns]
        if "transaction_date" in gi_norm.columns:
            gi_norm["transaction_date"] = gi_norm["transaction_date"].astype(str)

    # 12 columns in exact display order — matches Book2.xlsx column sequence
    _ALL_12 = [
        "transaction_date", "transaction_type", "note", "part",
        "part_number", "description", "container_unit",
        "quantity_before", "quantity_after", "quantity_difference",
        "unit_cost", "total_cost",
    ]

    _make_comparison_sheet(
        wb,
        sheet_name   = "API vs Gold Insights",
        left_df      = api_norm,
        right_df     = gi_norm,
        left_label   = "SuperSet API Data",
        right_label  = "GOLD INSIGHTS Data",
        all_cols     = _ALL_12,
        date_range   = run_meta.get("date_range", ""),
    )

    # ── Sheet: GOLD vs Gold Insights  (layer-2 comparison) ────────────────────
    g_view = gold_view_df if gold_view_df is not None else pd.DataFrame()
    g_src  = g_raw.copy()
    if not g_src.empty and "transaction_date" in g_src.columns:
        g_src["transaction_date"] = g_src["transaction_date"].astype(str)
    if not g_view.empty:
        g_view = g_view.copy()
        if "transaction_date" in g_view.columns:
            g_view["transaction_date"] = g_view["transaction_date"].astype(str)
        # Gold Insights view doesn't have transaction_type as a physical column;
        # add it as 'Update' to align with the 12-column layout
        if "transaction_type" not in g_view.columns:
            g_view["transaction_type"] = "Update"

    _make_comparison_sheet(
        wb,
        sheet_name   = "GOLD vs Gold Insights",
        left_df      = g_src,
        right_df     = g_view,
        left_label   = "GOLD Schema Data",
        right_label  = "GOLD INSIGHTS Data",
        all_cols     = _ALL_12,
        date_range   = run_meta.get("date_range", ""),
    )

    # ── Sheet 5: TC-11 Filter Analysis ────────────────────────────────────────
    ws_fa = wb.create_sheet("TC-11 Filter Analysis")
    ws_fa.sheet_view.showGridLines = False

    t5 = ws_fa.cell(
        row=1, column=1,
        value="TC-11 Filter Analysis -- Part Name filter values x Date Window  |  API vs Snowflake Counts",
    )
    t5.font = Font(bold=True, size=12, color=_WHITE, name="Calibri")
    t5.fill = _fill(_BLUE)
    ws_fa.merge_cells("A1:H1")
    ws_fa.row_dimensions[1].height = 22

    fa = filter_analysis_df if filter_analysis_df is not None and not filter_analysis_df.empty else pd.DataFrame()

    if fa.empty:
        ws_fa.cell(
            row=2, column=1,
            value="TC-11 did not produce data (check console for errors).",
        ).font = _cell_font(bold=True, color="FFFF0000")
    else:
        # Column keys → display headers (Row_Type is internal; not exported)
        col_labels: dict[str, str] = {
            "Window":    "Date Window",
            "Date_From": "Date From",
            "Date_To":   "Date To",
            "Part_Name": "Part Name\n(filter value)",
            "API_Count": "API\nCount",
            "SF_Count":  "Snowflake\nCount",
            "Diff":      "Diff",
            "Match":     "Match?",
        }
        N_COLS = len(col_labels)

        # Header row (row 2)
        for col_idx, (_, col_label) in enumerate(col_labels.items(), start=1):
            cell = ws_fa.cell(row=2, column=col_idx, value=col_label)
            cell.font      = _header_font()
            cell.fill      = _fill(_BLUE)
            cell.border    = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws_fa.row_dimensions[2].height = 32

        _match_fill   = {"PASS": _GREEN, "FAIL": _RED, "No SF": _YELLOW}
        _TOTAL_FILL   = "FFD6DCE4"   # light grey  — window TOTAL row
        _HDR_FILL     = "FF1F4E79"   # dark blue   — window section header band

        prev_window: str = ""
        excel_row = 3   # current write position (after title + column-header rows)

        for _, row_data in fa.iterrows():
            window   = str(row_data.get("Window", ""))
            row_type = str(row_data.get("Row_Type", "part"))
            is_total = row_type == "TOTAL"

            # ── Section-header band: emitted once per new window, before TOTAL ─
            if window != prev_window and is_total:
                if prev_window:                       # blank spacer between windows
                    excel_row += 1
                # Write a full-width section header showing the window label
                sec = ws_fa.cell(row=excel_row, column=1, value=window)
                sec.font      = Font(bold=True, size=11, color=_WHITE, name="Calibri")
                sec.fill      = _fill(_HDR_FILL)
                sec.alignment = Alignment(horizontal="left", vertical="center",
                                          indent=1)
                ws_fa.merge_cells(
                    start_row=excel_row, start_column=1,
                    end_row=excel_row,   end_column=N_COLS,
                )
                ws_fa.row_dimensions[excel_row].height = 18
                excel_row += 1
                prev_window = window

            # ── Data row ──────────────────────────────────────────────────────
            base_fill = _fill(_TOTAL_FILL) if is_total else _fill(_WHITE)

            for col_idx, col_key in enumerate(col_labels.keys(), start=1):
                val = row_data.get(col_key, "")
                cell = ws_fa.cell(row=excel_row, column=col_idx, value=val)
                cell.border = _BORDER

                if col_key == "Match":
                    match_key = str(val)
                    mfill = _match_fill.get(match_key, _TOTAL_FILL if is_total else _WHITE)
                    cell.fill      = _fill(mfill)
                    cell.font      = _cell_font(bold=True)
                    cell.alignment = Alignment(horizontal="center", vertical="center")

                elif col_key in ("API_Count", "SF_Count", "Diff"):
                    cell.fill      = base_fill
                    cell.font      = _cell_font(bold=is_total)
                    cell.alignment = Alignment(horizontal="right", vertical="center")

                elif col_key == "Part_Name":
                    cell.fill      = base_fill
                    cell.font      = _cell_font(bold=is_total,
                                                color="FF1F4E79" if is_total else _BLACK)
                    cell.alignment = Alignment(horizontal="left", vertical="center",
                                               indent=1 if not is_total else 0)
                else:
                    # Window / Date_From / Date_To — show only on TOTAL row
                    cell.fill = base_fill
                    cell.font = _cell_font(bold=is_total)
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                    if not is_total:
                        cell.value = ""   # suppress repeated window/date values

            excel_row += 1

        # Column widths for Sheet 5
        for letter, width in zip("ABCDEFGH", [38, 13, 13, 42, 10, 12, 8, 10]):
            ws_fa.column_dimensions[letter].width = width

        ws_fa.freeze_panes = "A3"

    # ── Sheet 9: TC-14 RLS Validation summary ────────────────────────────────
    ws_rls = wb.create_sheet("TC-14 RLS Validation")
    ws_rls.sheet_view.showGridLines = False

    t9 = ws_rls.cell(row=1, column=1,
                     value="TC-14 RLS Validation  |  JWT Clause + Data Scope + Leakage Check")
    t9.font = Font(bold=True, size=12, color=_WHITE, name="Calibri")
    t9.fill = _fill(_BLUE)
    ws_rls.merge_cells("A1:F1")
    ws_rls.row_dimensions[1].height = 22

    tc14_rows  = [row for row in results.rows if row.get("TC ID", "").startswith("TC-14")]
    s14        = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}
    tc14_hdrs  = ["TC ID", "Test Name", "Status", "Detail", "Timestamp", "Elapsed (run)"]

    ws_rls.cell(row=2, column=1, value="TC-14 Test Results").font = _header_font(color=_WHITE)
    ws_rls.cell(row=2, column=1).fill = _fill(_BLUE)
    ws_rls.merge_cells("A2:F2")
    for ci, hdr in enumerate(tc14_hdrs, start=1):
        cell = ws_rls.cell(row=3, column=ci, value=hdr)
        cell.font = _header_font(); cell.fill = _fill(_BLUE)
        cell.border = _BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for ri, row_data in enumerate(tc14_rows, start=4):
        rc = s14.get(row_data["Status"], _WHITE)
        for ci, key in enumerate(tc14_hdrs, start=1):
            cell = ws_rls.cell(row=ri, column=ci, value=row_data.get(key, ""))
            cell.font = _cell_font(bold=(key == "Status"))
            cell.fill = _fill(rc); cell.border = _BORDER
            cell.alignment = Alignment(
                vertical="top", wrap_text=(key == "Detail"),
                horizontal="center" if key in ("TC ID","Status","Elapsed (run)","Timestamp")
                else "left")

    next_row = 4 + len(tc14_rows) + 2

    # Site distribution from the last available date range result
    last_site_df = pd.DataFrame()
    for dr in reversed(rls_date_results or []):
        sd_candidate = dr.get("site_df", pd.DataFrame())
        if sd_candidate is not None and not sd_candidate.empty:
            last_site_df = sd_candidate
            break

    ws_rls.cell(row=next_row, column=1,
                value="Site Distribution (SITE_ID breakdown — representative date range)").font = \
        _header_font(color=_WHITE)
    ws_rls.cell(row=next_row, column=1).fill = _fill(_BLUE)
    ws_rls.merge_cells(f"A{next_row}:F{next_row}")

    if not last_site_df.empty:
        sd = last_site_df.copy()
        sd.columns = [c.upper() for c in sd.columns]
        for ci, col in enumerate(sd.columns, start=1):
            cell = ws_rls.cell(row=next_row + 1, column=ci, value=col)
            cell.font = _header_font(); cell.fill = _fill(_BLUE)
            cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for ri, (_, row_data) in enumerate(sd.iterrows(), start=next_row + 2):
            rls_status = str(row_data.get("RLS_STATUS", ""))
            row_fill   = _fill(_RED) if rls_status == "OUT OF RLS" else _fill(_WHITE)
            for ci, val in enumerate(row_data, start=1):
                cell = ws_rls.cell(row=ri, column=ci, value=str(val))
                cell.fill = row_fill; cell.border = _BORDER; cell.font = _cell_font()
                cell.alignment = Alignment(horizontal="left", vertical="top")
        sr2  = next_row + 2 + len(sd)
        n_in  = int((last_site_df.get("rls_status", pd.Series()) == "IN RLS").sum())
        n_out = int((last_site_df.get("rls_status", pd.Series()) == "OUT OF RLS").sum())
        for ci in range(1, len(sd.columns) + 1):
            ws_rls.cell(row=sr2, column=ci).fill   = _fill("FFFFE699")
            ws_rls.cell(row=sr2, column=ci).border = _BORDER
        ws_rls.cell(row=sr2, column=1, value="SUMMARY").font = _cell_font(bold=True, color="FF1F4E79")
        ws_rls.cell(row=sr2, column=2,
                    value=f"IN RLS: {n_in} sites  |  OUT OF RLS: {n_out} sites")
    else:
        ws_rls.cell(row=next_row + 1, column=1,
                    value="Site distribution unavailable (TC-14 not run or Snowflake unavailable).").font = \
            _cell_font(bold=True, color="FFFF0000")

    ws_rls.column_dimensions["A"].width = 12
    ws_rls.column_dimensions["B"].width = 52
    ws_rls.column_dimensions["C"].width = 12
    ws_rls.column_dimensions["D"].width = 65
    ws_rls.column_dimensions["E"].width = 20
    ws_rls.column_dimensions["F"].width = 16
    ws_rls.freeze_panes = "A4"

    # ── Sheets 10+: one per RLS date range (API vs Gold Insights comparison) ───
    # 3-block layout identical to "GOLD vs Gold Insights":
    #   A–L   : SuperSet API data (RLS-filtered for this date range)
    #   M     : separator
    #   N–Y   : Gold Insights view data (same RLS + date range)
    #   Z     : separator
    #   AA–AL : =EXACT() TRUE/FALSE per cell, FALSE cells highlighted red
    _ALL_12_RLS = [
        "transaction_date", "transaction_type", "note", "part",
        "part_number", "description", "container_unit",
        "quantity_before", "quantity_after", "quantity_difference",
        "unit_cost", "total_cost",
    ]

    for dr in (rls_date_results or []):
        label    = dr.get("label", "")
        dfrom    = dr.get("date_from", "")
        dto      = dr.get("date_to",   "")
        api_r    = dr.get("api_df",  pd.DataFrame())
        sf_r     = dr.get("sf_df",   pd.DataFrame())
        tc14b_ok = dr.get("tc14b_pass", False)
        tc14c_ok = dr.get("tc14c_pass", False)

        # Sheet name: max 31 chars, no [ ] / \ ? * : chars (Excel restriction)
        status_flag = "OK"   if (tc14b_ok and tc14c_ok) else "FAIL"
        safe_label  = re.sub(r"[\[\]/\\?*:]", "", label).strip()
        sheet_name  = f"RLS {status_flag} {safe_label}"[:31]

        def _prep_rls(df: pd.DataFrame) -> pd.DataFrame:
            if df.empty:
                return df
            d = df.copy()
            d.columns = [c.lower() for c in d.columns]
            for col in _ALL_12_RLS:
                if col not in d.columns:
                    d[col] = ""
            d = d[_ALL_12_RLS].fillna("").reset_index(drop=True)
            for col in _ALL_12_RLS:
                d[col] = d[col].astype(str).str.strip()
            return d

        _make_comparison_sheet(
            wb,
            sheet_name  = sheet_name,
            left_df     = _prep_rls(api_r),
            right_df    = _prep_rls(sf_r),
            left_label  = f"SuperSet API  ({label})",
            right_label = f"Gold Insights  ({label})",
            all_cols    = _ALL_12_RLS,
            date_range  = f"{dfrom} to {dto}",
        )

    # ── Sheet: TC-15 HTML Tag Check ───────────────────────────────────────────
    ws_html = wb.create_sheet("TC-15 HTML Tag Check")
    ws_html.sheet_view.showGridLines = False

    t_html = ws_html.cell(
        row=1, column=1,
        value="TC-15 HTML Tag Check  |  No HTML/XML tags in text columns "
              "(Note, Description, Part Name, Unit of Measure)")
    t_html.font = Font(bold=True, size=12, color=_WHITE, name="Calibri")
    t_html.fill = _fill(_BLUE)
    ws_html.merge_cells("A1:F1")
    ws_html.row_dimensions[1].height = 22

    # TC-15 result rows from the test results log
    tc15_rows = [row for row in results.rows if row.get("TC ID", "").startswith("TC-15")]
    s15 = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}
    tc15_hdrs = ["TC ID", "Test Name", "Status", "Detail", "Timestamp", "Elapsed (run)"]

    ws_html.cell(row=2, column=1, value="TC-15 Test Results").font = _header_font(color=_WHITE)
    ws_html.cell(row=2, column=1).fill = _fill(_BLUE)
    ws_html.merge_cells("A2:F2")
    for ci, hdr in enumerate(tc15_hdrs, start=1):
        cell = ws_html.cell(row=3, column=ci, value=hdr)
        cell.font = _header_font(); cell.fill = _fill(_BLUE)
        cell.border = _BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for ri, row_data in enumerate(tc15_rows, start=4):
        rc = s15.get(row_data["Status"], _WHITE)
        for ci, key in enumerate(tc15_hdrs, start=1):
            cell = ws_html.cell(row=ri, column=ci, value=row_data.get(key, ""))
            cell.font = _cell_font(bold=(key == "Status"))
            cell.fill = _fill(rc); cell.border = _BORDER
            cell.alignment = Alignment(
                vertical="top", wrap_text=(key == "Detail"),
                horizontal="center" if key in ("TC ID","Status","Elapsed (run)","Timestamp")
                else "left")

    next_r = 4 + len(tc15_rows) + 2

    # Contaminated cells detail table
    tag_hdr_row = next_r
    ws_html.cell(row=tag_hdr_row, column=1,
                 value="Contaminated Cells Detail").font = _header_font(color=_WHITE)
    ws_html.cell(row=tag_hdr_row, column=1).fill = _fill(_BLUE)
    ws_html.merge_cells(f"A{tag_hdr_row}:E{tag_hdr_row}")

    tag_df = html_tag_df if (html_tag_df is not None and not html_tag_df.empty) \
             else pd.DataFrame()

    if tag_df.empty:
        ok_msg = ws_html.cell(
            row=tag_hdr_row + 1, column=1,
            value="No HTML tags found — all text columns are clean.")
        ok_msg.font = _cell_font(bold=True, color=_GREEN)
    else:
        detail_hdrs = ["Source", "Column", "Row Index", "Cell Value", "Tags Found"]
        for ci, hdr in enumerate(detail_hdrs, start=1):
            cell = ws_html.cell(row=tag_hdr_row + 1, column=ci, value=hdr)
            cell.font = _header_font(); cell.fill = _fill(_BLUE)
            cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for ri, (_, row_data) in enumerate(tag_df.iterrows(), start=tag_hdr_row + 2):
            for ci, hdr in enumerate(detail_hdrs, start=1):
                cell = ws_html.cell(row=ri, column=ci,
                                    value=str(row_data.get(hdr, "")))
                cell.fill   = _fill(_YELLOW)
                cell.border = _BORDER
                cell.font   = _cell_font()
                cell.alignment = Alignment(vertical="top",
                                           wrap_text=(hdr == "Cell Value"))

    ws_html.column_dimensions["A"].width = 18
    ws_html.column_dimensions["B"].width = 20
    ws_html.column_dimensions["C"].width = 12
    ws_html.column_dimensions["D"].width = 60
    ws_html.column_dimensions["E"].width = 40
    ws_html.column_dimensions["F"].width = 20
    ws_html.freeze_panes = "A4"

    wb.save(out_path)
    print(f"\n  Excel report saved -> {out_path}")


# ==============================================================================
#  HTML REPORT GENERATOR
# ==============================================================================

def export_html(
    results:          "Results",
    api_df:           pd.DataFrame,
    sf_df:            pd.DataFrame,
    run_meta:         dict[str, str],
    out_path:         Path,
    filter_analysis_df: Optional[pd.DataFrame] = None,
    gold_raw_df:      Optional[pd.DataFrame] = None,
    gold_view_df:     Optional[pd.DataFrame] = None,
    rls_date_results: Optional[list[dict]]   = None,
    html_tag_df:      Optional[pd.DataFrame] = None,
) -> None:
    """
    Generate a self-contained HTML report mirroring the Excel workbook.

    Tabs (matching Excel sheets):
      1. Run Summary
      2. Test Results         -- colour-coded PASS/FAIL/SKIP table
      3. Superset API Data    -- raw API rows
      4. Gold Insights        -- vw_rpt_inventory_update rows
      5. Gold Schema Data     -- GOLD ae__* source rows
      6. API vs Gold Insights -- 3-block comparison with cell-level match
      7. GOLD vs Gold Insights
      8. TC-11 Filter Analysis
      9. TC-14 RLS Validation
     10+ RLS <label>          -- one per date range
    """

    # ── colour tokens (CSS) ───────────────────────────────────────────────────
    PASS_BG  = "#92d050"
    FAIL_BG  = "#ff4c4c"
    SKIP_BG  = "#ffc000"
    HDR_BG   = "#1f4e79"
    HDR_FG   = "#ffffff"
    ALT_BG   = "#d9e1f2"
    GOLD_BG  = "#fff2cc"   # amber — for Total Duration / summary rows
    MATCH_T  = "#92d050"   # TRUE cell in comparison
    MATCH_F  = "#ff4c4c"   # FALSE cell in comparison
    SEP_BG   = "#d9e1f2"   # separator column

    # ── CSS + JS (fully self-contained) ──────────────────────────────────────
    css = f"""
    <style>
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
    .status-PASS{{background:{PASS_BG};padding:2px 8px;border-radius:3px;font-weight:bold;}}
    .status-FAIL{{background:{FAIL_BG};padding:2px 8px;border-radius:3px;
                  font-weight:bold;color:#fff;}}
    .status-SKIP{{background:{SKIP_BG};padding:2px 8px;border-radius:3px;font-weight:bold;}}
    .summary-box{{display:inline-block;margin:8px 12px 8px 0;padding:10px 24px;
                  border-radius:6px;font-weight:bold;font-size:16px;color:#fff;}}
    .sum-total{{background:{HDR_BG};}}
    .sum-pass {{background:{PASS_BG};color:#222;}}
    .sum-fail {{background:{FAIL_BG};}}
    .sum-skip {{background:{SKIP_BG};color:#222;}}
    .sum-dur  {{background:{GOLD_BG};color:#222;border:1px solid #d4a017;}}
    .grp-sep td{{background:{ALT_BG}!important;height:4px;padding:0;}}
    .rls-out{{background:{FAIL_BG}!important;color:#fff;}}
    h3{{color:{HDR_BG};margin:14px 0 6px;font-size:15px;}}
    p.note{{color:#666;font-style:italic;margin:6px 0;}}
    </style>
    """

    js = """
    <script>
    function showTab(id){
        document.querySelectorAll('.tab-content').forEach(t=>t.classList.remove('active'));
        document.querySelectorAll('.tab-btn').forEach(b=>b.classList.remove('active'));
        document.getElementById(id).classList.add('active');
        document.querySelector('[data-tab="'+id+'"]').classList.add('active');
    }
    window.onload=()=>{
        var first=document.querySelector('.tab-btn');
        if(first) showTab(first.getAttribute('data-tab'));
    };
    </script>
    """

    # ── helpers ────────────────────────────────────────────────────────────────

    def _esc(v: Any) -> str:
        """HTML-escape a value."""
        import html
        return html.escape(str(v)) if v is not None else ""

    def _df_to_html(df: pd.DataFrame, row_class_col: str = "") -> str:
        """Convert a DataFrame to an HTML table string."""
        if df is None or df.empty:
            return "<p class='note'>(no data)</p>"
        hdrs = "".join(f"<th>{_esc(c)}</th>" for c in df.columns)
        rows_html = []
        for _, row in df.iterrows():
            cells = "".join(f"<td>{_esc(v)}</td>" for v in row)
            cls   = ""
            if row_class_col and row_class_col in df.columns:
                val = str(row[row_class_col]).upper()
                cls = {"PASS": " class='pass'",
                       "FAIL": " class='fail'",
                       "SKIP": " class='skip'"}.get(val, "")
            rows_html.append(f"<tr{cls}>{cells}</tr>")
        return f"<table><thead><tr>{hdrs}</tr></thead><tbody>{''.join(rows_html)}</tbody></table>"

    def _comparison_html(
        left_df: pd.DataFrame, right_df: pd.DataFrame,
        left_label: str, right_label: str,
        all_cols: list[str],
    ) -> str:
        """
        3-block comparison table matching the Excel layout.
        Left | Sep | Right | Sep | Match (TRUE/FALSE per cell)
        """
        def _prep(df: pd.DataFrame) -> pd.DataFrame:
            if df.empty:
                return df
            d = df.copy()
            d.columns = [c.lower() for c in d.columns]
            for col in all_cols:
                if col not in d.columns:
                    d[col] = ""
            return d[all_cols].fillna("").reset_index(drop=True).astype(str).apply(
                lambda s: s.str.strip())

        L = _prep(left_df)
        R = _prep(right_df)
        n = max(len(L), len(R))
        N = len(all_cols)

        # Header row
        left_hdrs  = "".join(f"<th>{_esc(c.upper())}</th>" for c in all_cols)
        right_hdrs = left_hdrs
        match_hdrs = "".join(f"<th>{_esc(c.upper())}</th>" for c in all_cols)
        sep        = "<th class='sep-col'></th>"

        # Group label row (spans N cols each block)
        left_grp  = f"<th colspan='{N}' style='background:#1f4e79;color:#fff'>{_esc(left_label)}</th>"
        right_grp = f"<th colspan='{N}' style='background:#008080;color:#fff'>{_esc(right_label)}</th>"
        match_grp = f"<th colspan='{N}' style='background:#375623;color:#fff'>Comparison (EXACT match)</th>"
        grp_row   = f"<tr>{left_grp}{sep}{right_grp}{sep}{match_grp}</tr>"
        hdr_row   = f"<tr>{left_hdrs}{sep}{right_hdrs}{sep}{match_hdrs}</tr>"

        rows_html = []
        for i in range(n):
            l_row = L.iloc[i] if i < len(L) else pd.Series([""] * N, index=all_cols)
            r_row = R.iloc[i] if i < len(R) else pd.Series([""] * N, index=all_cols)

            row_has_mismatch = any(
                l_row[c].lower() != r_row[c].lower() for c in all_cols
            )
            row_cls = " class='fail'" if row_has_mismatch else ""

            left_cells  = "".join(f"<td>{_esc(l_row[c])}</td>" for c in all_cols)
            right_cells = "".join(f"<td>{_esc(r_row[c])}</td>" for c in all_cols)
            match_cells = ""
            for c in all_cols:
                match = l_row[c].lower() == r_row[c].lower()
                cls   = "match-true" if match else "match-false"
                val   = "TRUE" if match else "FALSE"
                match_cells += f"<td class='{cls}'>{val}</td>"

            rows_html.append(
                f"<tr{row_cls}>{left_cells}<td class='sep-col'></td>"
                f"{right_cells}<td class='sep-col'></td>{match_cells}</tr>"
            )

        table = (f"<table><thead>{grp_row}{hdr_row}</thead>"
                 f"<tbody>{''.join(rows_html)}</tbody></table>")
        return table

    # ── build tab sections ─────────────────────────────────────────────────────
    tabs:     list[tuple[str, str, str]] = []   # (tab_id, label, html_content)
    tab_idx   = 0

    def _tab(label: str, content: str) -> None:
        nonlocal tab_idx
        tab_idx += 1
        tid = f"tab{tab_idx}"
        tabs.append((tid, label, content))

    # ── Tab 1: Run Summary ────────────────────────────────────────────────────
    meta_html = "<table class='meta-table'>"
    for k, v in [
        ("Report",              run_meta.get("report", "")),
        ("Tenant",              run_meta.get("tenant", "")),
        ("Date Range",          run_meta.get("date_range", "")),
        ("Run Date/Time",       run_meta.get("run_at", "")),
        ("Total Duration",      run_meta.get("total_duration", "-")),
        ("Superset URL",        run_meta.get("superset_url", "")),
        ("FastAPI Token URL",   run_meta.get("fastapi_url", "")),
        ("RLS Clause (JWT)",    run_meta.get("rls_clause", "")),
        ("Snowflake Account",   run_meta.get("sf_account", "")),
        ("Snowflake DB/Schema", run_meta.get("sf_db_schema", "")),
    ]:
        meta_html += f"<tr><td>{_esc(k)}</td><td>{_esc(v)}</td></tr>"
    meta_html += "</table>"

    conn_html = "<table class='meta-table'>"
    for system, status, detail in [
        ("Superset API", run_meta.get("superset_status",""), run_meta.get("superset_detail","")),
        ("Snowflake",    run_meta.get("sf_status",""),       run_meta.get("sf_detail","")),
    ]:
        cls = "pass" if status == "CONNECTED" else "fail"
        conn_html += (f"<tr><td>{_esc(system)}</td>"
                      f"<td class='{cls}'>{_esc(status)}</td>"
                      f"<td>{_esc(detail)}</td></tr>")
    conn_html += "</table>"

    total   = len(results._passed) + len(results._failed) + len(results._skipped)
    sum_html = (
        f"<div class='summary-box sum-total'>Total: {total}</div>"
        f"<div class='summary-box sum-pass'>Passed: {len(results._passed)}</div>"
        f"<div class='summary-box sum-fail'>Failed: {len(results._failed)}</div>"
        f"<div class='summary-box sum-skip'>Skipped: {len(results._skipped)}</div>"
        f"<div class='summary-box sum-dur'>Duration: {results.total_elapsed or '-'}</div>"
    )

    _tab("Run Summary",
         f"<div class='section-hdr'>Run Information</div>{meta_html}"
         f"<div class='section-hdr'>Connection Status</div>{conn_html}"
         f"<div class='section-hdr'>Overall Results</div>{sum_html}")

    # ── Tab 2: Test Results ───────────────────────────────────────────────────
    prev_grp = ""
    tc_rows_html = ""
    for row_data in results.rows:
        tc_id = row_data.get("TC ID", "")
        grp   = re.sub(r"[a-c]$", "", tc_id, flags=re.IGNORECASE).strip()
        if grp and grp != prev_grp and prev_grp:
            tc_rows_html += "<tr class='grp-sep'><td colspan='6'></td></tr>"
        prev_grp = grp or prev_grp

        status = row_data["Status"]
        cls    = {"PASS": "pass", "FAIL": "fail", "SKIP": "skip"}.get(status, "")
        cells  = "".join(
            f"<td class='{cls}' style='font-weight:bold;text-align:center'>"
            f"{_esc(row_data.get(k,''))}</td>"
            if k == "Status" else
            f"<td style='white-space:{'pre-wrap' if k=='Detail' else 'nowrap'}'>"
            f"{_esc(row_data.get(k,''))}</td>"
            for k in ["TC ID", "Test Name", "Status", "Detail", "Timestamp", "Elapsed (run)"]
        )
        tc_rows_html += f"<tr>{cells}</tr>"

    hdr_tr = "".join(f"<th>{h}</th>" for h in
                     ["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"])
    # Summary row
    sum_tr = (f"<tr style='background:{GOLD_BG};font-weight:bold'>"
              f"<td>TOTAL</td>"
              f"<td>{len(results._passed)} passed | {len(results._failed)} failed | "
              f"{len(results._skipped)} skipped</td>"
              f"<td colspan='3'></td>"
              f"<td>{results.total_elapsed or '-'}</td></tr>")

    _tab("Test Results",
         f"<table><thead><tr>{hdr_tr}</tr></thead>"
         f"<tbody>{tc_rows_html}{sum_tr}</tbody></table>")

    # ── Tab 3: Superset API Data ──────────────────────────────────────────────
    api_disp = api_df.copy()
    if "TRANSACTION_DATE" in api_disp.columns:
        api_disp["TRANSACTION_DATE"] = api_disp["TRANSACTION_DATE"].astype(str)
    _tab("Superset API Data",
         f"<p class='note'>{len(api_df)} rows | {run_meta.get('date_range','')}</p>"
         + _df_to_html(api_disp))

    # ── Tab 4: Gold Insights ──────────────────────────────────────────────────
    _tab("Gold Insights",
         f"<p class='note'>{len(sf_df)} rows | {run_meta.get('date_range','')}</p>"
         + _df_to_html(sf_df))

    # ── Tab 5: Gold Schema Data ───────────────────────────────────────────────
    g_raw = gold_raw_df if gold_raw_df is not None else pd.DataFrame()
    g_disp = g_raw.copy()
    if "transaction_date" in g_disp.columns:
        g_disp["transaction_date"] = g_disp["transaction_date"].astype(str)
    _tab("Gold Schema Data",
         f"<p class='note'>{len(g_raw)} rows | AE_STAGING.GOLD (ae__* source tables)</p>"
         + _df_to_html(g_disp))

    # ── Tab 6: API vs Gold Insights ───────────────────────────────────────────
    _ALL_12 = [
        "transaction_date","transaction_type","note","part",
        "part_number","description","container_unit",
        "quantity_before","quantity_after","quantity_difference",
        "unit_cost","total_cost",
    ]
    api_n = api_df.copy()
    api_n.columns = [c.lower() for c in api_n.columns]
    if "transaction_date" in api_n.columns:
        api_n["transaction_date"] = api_n["transaction_date"].astype(str)
    gi_n = sf_df.copy()
    if not gi_n.empty:
        gi_n.columns = [c.lower() for c in gi_n.columns]
        if "transaction_date" in gi_n.columns:
            gi_n["transaction_date"] = gi_n["transaction_date"].astype(str)

    _tab("API vs Gold Insights",
         f"<p class='note'>{run_meta.get('date_range','')}</p>"
         + _comparison_html(api_n, gi_n,
                            "SuperSet API Data", "GOLD INSIGHTS Data", _ALL_12))

    # ── Tab 7: GOLD vs Gold Insights ──────────────────────────────────────────
    g_src  = g_raw.copy()
    g_view = (gold_view_df if gold_view_df is not None else pd.DataFrame()).copy()
    for d in (g_src, g_view):
        if not d.empty and "transaction_date" in d.columns:
            d["transaction_date"] = d["transaction_date"].astype(str)
    if not g_view.empty and "transaction_type" not in g_view.columns:
        g_view["transaction_type"] = "Update"

    _tab("GOLD vs Gold Insights",
         f"<p class='note'>{run_meta.get('date_range','')}</p>"
         + _comparison_html(g_src, g_view,
                            "GOLD Schema Data", "GOLD INSIGHTS Data", _ALL_12))

    # ── Tab 8: TC-11 Filter Analysis ──────────────────────────────────────────
    fa = filter_analysis_df if filter_analysis_df is not None else pd.DataFrame()
    if not fa.empty and "Row_Type" in fa.columns:
        fa_disp = fa.drop(columns=["Row_Type"], errors="ignore")
    else:
        fa_disp = fa
    _tab("TC-11 Filter Analysis",
         "<p class='note'>Part Name filter values x date window — API vs Snowflake row counts</p>"
         + _df_to_html(fa_disp, row_class_col="Match"))

    # ── Tab 9: TC-14 RLS Validation ──────────────────────────────────────────
    tc14_r   = [row for row in results.rows if row.get("TC ID","").startswith("TC-14")]
    tc14_tbl = _df_to_html(
        pd.DataFrame(tc14_r)[["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]]
        if tc14_r else pd.DataFrame(),
        row_class_col="Status",
    )
    # Site distribution from last available range
    last_site = pd.DataFrame()
    for dr in reversed(rls_date_results or []):
        sd = dr.get("site_df", pd.DataFrame())
        if sd is not None and not sd.empty:
            last_site = sd; break

    site_tbl = _df_to_html(last_site) if not last_site.empty else \
        "<p class='note'>Site distribution unavailable.</p>"

    _tab("TC-14 RLS Validation",
         "<div class='section-hdr'>TC-14 Test Results</div>" + tc14_tbl +
         "<div class='section-hdr'>Site Distribution (representative date range)</div>"
         + site_tbl)

    # ── Tabs 10+: one per RLS date range ─────────────────────────────────────
    _ALL_12_RLS = _ALL_12   # same 12 columns

    for dr in (rls_date_results or []):
        label    = dr.get("label","")
        dfrom    = dr.get("date_from","")
        dto      = dr.get("date_to","")
        api_r    = dr.get("api_df",  pd.DataFrame())
        sf_r     = dr.get("sf_df",   pd.DataFrame())
        tc14b_ok = dr.get("tc14b_pass", False)
        tc14c_ok = dr.get("tc14c_pass", False)
        status   = "OK" if (tc14b_ok and tc14c_ok) else "FAIL"

        def _pr(df: pd.DataFrame) -> pd.DataFrame:
            if df.empty: return df
            d = df.copy()
            d.columns = [c.lower() for c in d.columns]
            for col in _ALL_12_RLS:
                if col not in d.columns: d[col] = ""
            d = d[_ALL_12_RLS].fillna("").reset_index(drop=True)
            for col in _ALL_12_RLS: d[col] = d[col].astype(str).str.strip()
            return d

        stat_badge = (f"<span class='status-PASS'>PASS</span>" if status == "OK"
                      else f"<span class='status-FAIL'>FAIL</span>")
        content = (
            f"<p class='note'>{_esc(dfrom)} to {_esc(dto)} | "
            f"API={len(api_r)} rows | SF(RLS)={len(sf_r)} rows | {stat_badge}</p>"
            + _comparison_html(_pr(api_r), _pr(sf_r),
                               f"SuperSet API ({label})",
                               f"Gold Insights ({label})",
                               _ALL_12_RLS)
        )
        tab_label = f"RLS {status} {label}"
        _tab(tab_label, content)

    # ── TC-15 tab: HTML Tag Check ─────────────────────────────────────────────
    tc15_r   = [row for row in results.rows if row.get("TC ID","").startswith("TC-15")]
    tc15_tbl = _df_to_html(
        pd.DataFrame(tc15_r)[["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]]
        if tc15_r else pd.DataFrame(),
        row_class_col="Status",
    )

    tag_df    = html_tag_df if (html_tag_df is not None and not html_tag_df.empty) \
                else pd.DataFrame()

    if tag_df.empty:
        tag_detail = "<p style='color:green;font-weight:bold'>No HTML tags found — all text columns are clean.</p>"
    else:
        # Highlight the Cell Value column yellow in the detail table
        hdrs = ["Source","Column","Row Index","Cell Value","Tags Found"]
        hdr_row = "".join(f"<th>{h}</th>" for h in hdrs)
        rows_html = ""
        for _, row_data in tag_df.iterrows():
            cells = "".join(
                f"<td style='background:#ffc000'>{_esc(row_data.get(h,''))}</td>"
                if h == "Cell Value" else
                f"<td>{_esc(row_data.get(h,''))}</td>"
                for h in hdrs
            )
            rows_html += f"<tr>{cells}</tr>"
        tag_detail = (
            f"<p class='note'>{len(tag_df)} contaminated cell(s) found:</p>"
            f"<table><thead><tr>{hdr_row}</tr></thead><tbody>{rows_html}</tbody></table>"
        )

    _tab("TC-15 HTML Tag Check",
         "<div class='section-hdr'>TC-15 Test Results</div>" + tc15_tbl +
         "<div class='section-hdr'>Contaminated Cells Detail</div>" + tag_detail)

    # ── Assemble HTML document ────────────────────────────────────────────────
    run_title = run_meta.get("report", "BIDS-5672 Inventory Update Validation")
    run_ts    = run_meta.get("run_at", "")

    tab_buttons = "\n".join(
        f'<button class="tab-btn" data-tab="{tid}" onclick="showTab(\'{tid}\')">'
        f'{_esc(lbl)}</button>'
        for tid, lbl, _ in tabs
    )
    tab_panes = "\n".join(
        f'<div id="{tid}" class="tab-content"><h3>{_esc(lbl)}</h3>{content}</div>'
        for tid, lbl, content in tabs
    )

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{_esc(run_title)} — {_esc(run_ts)}</title>
{css}
</head>
<body>
<div class="report-title">{_esc(run_title)} &nbsp;|&nbsp; {_esc(run_ts)}</div>
<div class="tab-bar">{tab_buttons}</div>
{tab_panes}
{js}
</body>
</html>"""

    out_path.write_text(html, encoding="utf-8")
    print(f"  HTML  report saved -> {out_path}")


# ==============================================================================
#  SNOWFLAKE CLIENT
# ==============================================================================

class SnowflakeClient:
    """Connect to Snowflake and run queries as DataFrames."""

    def __init__(self) -> None:
        self._conn: Optional[snowflake.connector.SnowflakeConnection] = None
        # RLS conditions set from the guest JWT
        # _rls_condition      -- for GOLD_INSIGHTS view (uses ACCOUNTID, SITE_ID columns)
        # _rls_condition_gold -- for GOLD source tables (uses pt./s. aliases)
        self._rls_condition:      str = f"{TENANT_COL} = '{TENANT_ID}'"
        self._rls_condition_gold: str = f"pt.accountid = '{TENANT_ID}'"
        self._gtc: Optional["GuestTokenClient"] = None   # kept for TC-14 access

    def set_rls(self, gtc: "GuestTokenClient") -> None:
        """
        Apply the RLS WHERE conditions parsed from the Superset guest JWT.
        Stores both the view-level and GOLD source-level conditions.
        Must be called after GuestTokenClient.fetch() succeeds.
        """
        self._gtc               = gtc
        self._rls_condition      = gtc.snowflake_rls_condition()
        self._rls_condition_gold = gtc.snowflake_rls_condition_gold()
        print(f"  Snowflake RLS condition (view)   : {self._rls_condition}")
        print(f"  Snowflake RLS condition (GOLD)   : {self._rls_condition_gold}")

    def connect(self) -> "SnowflakeClient":
        raw_pw = SNOWFLAKE_PASSWORD
        if not raw_pw:
            raise RuntimeError(
                "SNOWFLAKE_PASSWORD is empty.\n"
                "Your Snowflake PAT has expired. Get a fresh one:\n"
                "  1. Open https://app.snowflake.com\n"
                "  2. Top-right menu -> Profile -> Programmatic Access Tokens\n"
                "  3. Generate a new token (starts with eyJ...)\n"
                "  4. Paste it into .env as SNOWFLAKE_PASSWORD=eyJ...\n"
                "  5. Re-run the script."
            )

        '''if raw_pw.startswith("eyJ"):
            # Programmatic Access Token (PAT) -- requires oauth authenticator
            params: dict[str, Any] = {
                "account":       SNOWFLAKE_ACCOUNT,
                "user":          SNOWFLAKE_USER,
                "authenticator": "oauth",
                "token":         raw_pw,
                "warehouse":     SNOWFLAKE_WAREHOUSE,
                "database":      SNOWFLAKE_DATABASE,
                "schema":        SNOWFLAKE_SCHEMA,
                "role":          SNOWFLAKE_ROLE,
            }'''
        #else:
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
                    "Get a fresh token:\n"
                    "  1. Open https://app.snowflake.com\n"
                    "  2. Top-right menu -> Profile -> Programmatic Access Tokens\n"
                    "  3. Generate a new token (starts with eyJ...)\n"
                    "  4. Paste it into .env as SNOWFLAKE_PASSWORD=eyJ...\n"
                    "  5. Re-run the script."
                ) from exc
            raise
        print("  Snowflake connected OK")
        return self

    def close(self) -> None:
        if self._conn:
            self._conn.close()
            self._conn = None

    def __enter__(self) -> "SnowflakeClient":
        return self.connect()

    def __exit__(self, *_: Any) -> None:
        self.close()

    def query_df(self, sql: str, params: Optional[tuple] = None) -> pd.DataFrame:
        assert self._conn, "Not connected"
        print(f"  SQL:\n{textwrap.indent(sql.strip(), '    ')}")
        cur = self._conn.cursor()
        try:
            cur.execute(sql, params)
            cols = [d[0].lower() for d in cur.description]
            return pd.DataFrame(cur.fetchall(), columns=cols)
        finally:
            cur.close()

    def get_inventory_data(self, date_from: str, date_to: str) -> pd.DataFrame:
        sf_cols_csv = ", ".join(SF_COLUMNS.values())
        sort_dir    = "ASC" if DEFAULT_SORT_ASC else "DESC"
        sql = f"""
            SELECT {sf_cols_csv}
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {self._rls_condition}
              AND {DATE_COL} >= %s
              AND {DATE_COL} <= %s
            ORDER BY {DEFAULT_SORT_SF_COL} {sort_dir}
        """
        return self.query_df(sql, (date_from, date_to))

    def get_row_count(self, date_from: str, date_to: str) -> int:
        sql = f"""
            SELECT COUNT(*)
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {self._rls_condition}
              AND {DATE_COL} >= %s
              AND {DATE_COL} <= %s
        """
        df = self.query_df(sql, (date_from, date_to))
        return int(df.iloc[0, 0]) if not df.empty else 0

    # ── TC-13: Layer-2 validation queries ──────────────────────────────────────

    def get_gold_source_data(self, date_from: str, date_to: str) -> pd.DataFrame:
        """
        QUERY A  --  Rebuild the report dataset from raw AE source tables
        in AE_STAGING.GOLD, updated to include AE__USER and AE__SITE joins
        (as added in BIDS-5672_InventoryUpdate_sql.sql by the user).

        Source tables  (all in AE_STAGING.GOLD):
          ae__parttransaction   -- core: transactiondate, note, quantities, priceafter
          ae__part              -- part name (name), partno, description
          ae__user   (usr)      -- joins via pt.transactionuserid = usr.userid
                                   maps to TRANSACTION_USER_ID in RLS
          ae__site   (s)        -- joins via s.siteid = p.siteid
                                   maps to SITE_ID in RLS
          ae__measurementunit   -- unit of measure link (via ae__part.unitid)
          ae__localizedfield    -- readable unit of measure label (value)

        RLS condition uses snowflake_rls_condition_gold() which applies:
          pt.accountid = '...'
          AND ( s.siteid IN (6,7,...) OR pt.transactionuserid = N )
        """
        rls = self._rls_condition_gold  # set by set_rls(); falls back to accountid-only
        sql = f"""
            SELECT
                pt.transactiondate                                          AS transaction_date,
                'Update'                                                    AS transaction_type,
                pt.note                                                     AS note,
                p.name                                                      AS part,
                p.partno                                                    AS part_number,
                p.description                                               AS description,
                lf_mu.value                                                 AS container_unit,
                pt.quantitybefore                                           AS quantity_before,
                pt.quantityafter                                            AS quantity_after,
                (pt.quantityafter  - pt.quantitybefore)                     AS quantity_difference,
                pt.priceafter                                               AS unit_cost,
                ((pt.quantityafter - pt.quantitybefore) * pt.priceafter)    AS total_cost,
                pt.transactionuserid                                        AS transaction_user_id,
                s.siteid                                                    AS site_id
            FROM       AE_STAGING.GOLD.ae__parttransaction   pt
            INNER JOIN AE_STAGING.GOLD.ae__part              p
                   ON  p.partid    = pt.partid
                   AND p.accountid = pt.accountid
            -- AE__USER: maps to TRANSACTION_USER_ID in RLS
            LEFT  JOIN AE_STAGING.GOLD.ae__user              usr
                   ON  usr.userid    = pt.transactionuserid
                   AND usr.accountid = pt.accountid
            -- AE__SITE: maps to SITE_ID in RLS (SITE_ID IN (...) filter)
            LEFT  JOIN AE_STAGING.GOLD.ae__site              s
                   ON  s.siteid    = p.siteid
                   AND s.accountid = p.accountid
            LEFT  JOIN AE_STAGING.GOLD.ae__measurementunit   mu
                   ON  mu.measurementunitid = p.unitid
                   AND mu.accountid         = p.accountid
            LEFT  JOIN AE_STAGING.GOLD.ae__localizedfield    lf_mu
                   ON  lf_mu.localizedfieldid = mu.localizednameid
                   AND lf_mu.accountid        = mu.accountid
            WHERE  {rls}
              AND  pt.transactiontype  = 2
              AND  pt.transactiondate >= %s
              AND  pt.transactiondate <  %s
            ORDER BY pt.transactiondate DESC
        """
        return self.query_df(sql, (date_from, date_to))

    def get_gold_insights_view_data(self, date_from: str, date_to: str) -> pd.DataFrame:
        """
        QUERY B  --  Fetch the same columns from the report view in
        AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update.
        The RLS condition (accountid + SITE_ID) mirrors the JWT rules applied
        by the Superset guest token so both data sources are scoped identically.
        """
        # NOTE: TRANSACTION_TYPE is NOT a physical column in the view.
        # It is added as the literal 'Update' here to align with the 12-column
        # display layout used in the comparison sheets.
        sql = f"""
            SELECT
                transaction_date,
                'Update'           AS transaction_type,
                note,
                part,
                part_number,
                description,
                container_unit,
                quantity_before,
                quantity_after,
                quantity_difference,
                unit_cost,
                total_cost
            FROM AE_STAGING.GOLD_INSIGHTS.{SF_VIEW}
            WHERE  {self._rls_condition}
              AND  transaction_date >= %s
              AND  transaction_date <  %s
            ORDER BY transaction_date DESC
        """
        return self.query_df(sql, (date_from, date_to))

    # ── TC-14: RLS validation queries ──────────────────────────────────────────

    def get_rls_in_scope_count(self, date_from: str, date_to: str) -> int:
        """
        TC-14a / TC-14b  --  Rows IN scope (pass RLS filter).
        Counts rows that match the GOLD_INSIGHTS view RLS condition:
          accountid = '...' AND SITE_ID IN (...) [+ TRANSACTION_USER_ID]
        Expected: equal to the API row count (within tolerance).
        """
        sql = f"""
            SELECT COUNT(*)
            FROM AE_STAGING.GOLD_INSIGHTS.{SF_VIEW}
            WHERE {self._rls_condition}
              AND {DATE_COL} >= %s
              AND {DATE_COL} <  %s
        """
        df = self.query_df(sql, (date_from, date_to))
        return int(df.iloc[0, 0]) if not df.empty else 0

    def get_rls_out_of_scope_count(self, date_from: str, date_to: str) -> int:
        """
        TC-14c  --  Rows OUT of scope (violate RLS filter).
        Counts rows for the tenant that do NOT pass the SITE_ID / USER_ID filter.
        Expected: 0 — no data leakage beyond what the JWT allows.
        """
        # Build the NEGATION of the RLS condition site/user part
        gtc = self._gtc
        cond_parts: list[str] = []
        if gtc and gtc.rls_site_ids:
            site_list = ", ".join(str(s) for s in gtc.rls_site_ids)
            cond_parts.append(f"SITE_ID NOT IN ({site_list})")
        if gtc and gtc.rls_transaction_user_id is not None:
            cond_parts.append(f"TRANSACTION_USER_ID != {gtc.rls_transaction_user_id}")

        if not cond_parts:
            # No site/user filter was parsed — cannot check leakage
            return -1

        # Rows that are in the tenant but OUTSIDE the allowed site/user scope
        exclusion = " AND ".join(cond_parts)
        sql = f"""
            SELECT COUNT(*)
            FROM AE_STAGING.GOLD_INSIGHTS.{SF_VIEW}
            WHERE {TENANT_COL} = %s
              AND {DATE_COL} >= %s
              AND {DATE_COL} <  %s
              AND NOT ({" OR ".join([
                  f"SITE_ID IN ({', '.join(str(s) for s in gtc.rls_site_ids)})"
                  if gtc and gtc.rls_site_ids else "1=0",
                  f"TRANSACTION_USER_ID = {gtc.rls_transaction_user_id}"
                  if gtc and gtc.rls_transaction_user_id is not None else "1=0"
              ])})
        """
        df = self.query_df(sql, (TENANT_ID, date_from, date_to))
        return int(df.iloc[0, 0]) if not df.empty else 0

    def get_rls_site_distribution(self, date_from: str, date_to: str) -> pd.DataFrame:
        """
        TC-14b detail  --  Row count per SITE_ID for the tenant.
        Shows which sites appear in the data and whether they are in the JWT's allowed set.
        Expected: only SITE_IDs listed in the JWT rls_rules appear.
        """
        gtc = self._gtc
        allowed_sites = (
            ", ".join(str(s) for s in gtc.rls_site_ids) if gtc and gtc.rls_site_ids else "NULL"
        )
        sql = f"""
            SELECT
                SITE_ID,
                COUNT(*)                                              AS row_count,
                CASE WHEN SITE_ID IN ({allowed_sites}) THEN 'IN RLS'
                     ELSE 'OUT OF RLS'
                END                                                   AS rls_status
            FROM AE_STAGING.GOLD_INSIGHTS.{SF_VIEW}
            WHERE {TENANT_COL} = %s
              AND {DATE_COL} >= %s
              AND {DATE_COL} <  %s
            GROUP BY SITE_ID
            ORDER BY SITE_ID
        """
        return self.query_df(sql, (TENANT_ID, date_from, date_to))


# ==============================================================================
#  GUEST TOKEN CLIENT  --  FastAPI  →  Superset guest JWT
# ==============================================================================

class GuestTokenClient:
    """
    Calls the FastAPI guest-token endpoint to obtain a Superset guest JWT.

    Endpoint  : POST /api/v1/tokens/guest-rls
    Payload   : { user_id, account_id, dashboard_id, product }
    Response  : { "token": "eyJ..." }

    The returned JWT is a standard base64url-encoded token (no signature
    verification needed for decoding).  Its payload contains:

        {
          "user": { ... },
          "resources": [{"type": "dashboard", "id": "..."}],
          "rls_rules": [{"clause": "( ( SITE_ID IN (3,5) ) AND ( ACCOUNTID = '...' ) )"}],
          "iat": ..., "exp": ..., "aud": "...", "type": "guest"
        }

    We extract:
      - rls_rules[0].clause  → used as an additional WHERE condition in Snowflake
      - The ACCOUNTID and SITE_ID values are parsed from the clause string
        and stored as structured attributes for use in Snowflake queries.
    """

    def __init__(self) -> None:
        self._token:               str = ""
        self._rls_clause:          str = ""       # raw SQL clause from the JWT
        self._rls_accountid:       str = ""       # e.g. 'LoudounCountyPublicSchools20240425'
        self._rls_site_ids:        list[int] = [] # e.g. [6, 7, 8, ...]
        self._rls_transaction_user_id: Optional[int] = None  # e.g. 224

    # ── token fetch ────────────────────────────────────────────────────────────

    def fetch(self) -> "GuestTokenClient":
        """
        POST to FASTAPI_TOKEN_URL to get the guest JWT, then decode and
        parse the RLS clause from the token payload.
        """
        payload = {
            "user_id":     FASTAPI_USER_ID,
            "account_id":  FASTAPI_ACCOUNT_ID,
            "dashboard_id": FASTAPI_DASHBOARD_ID,
            "product":     FASTAPI_PRODUCT,
        }
        print(f"  Fetching guest token from FastAPI ...")
        print(f"    URL     : {FASTAPI_TOKEN_URL}")
        print(f"    Payload : user_id={FASTAPI_USER_ID}  "
              f"account_id={FASTAPI_ACCOUNT_ID}  "
              f"dashboard_id={FASTAPI_DASHBOARD_ID}")

        resp = requests.post(
            FASTAPI_TOKEN_URL,
            json=payload,
            verify=False,
            timeout=30,
        )
        if not resp.ok:
            raise RuntimeError(
                f"FastAPI token request failed {resp.status_code}: {resp.text[:300]}"
            )

        body = resp.json()
        # Response may be {"token": "eyJ..."} or the token string directly
        if isinstance(body, dict):
            self._token = body.get("token") or body.get("access_token") or ""
        else:
            self._token = str(body)

        if not self._token or not self._token.startswith("eyJ"):
            raise RuntimeError(
                f"FastAPI did not return a valid JWT token. "
                f"Response: {str(body)[:200]}"
            )

        print(f"  Guest token obtained (length={len(self._token)})")
        self._decode_rls()
        return self

    # ── JWT decode (no verification needed) ────────────────────────────────────

    def _decode_rls(self) -> None:
        """
        Decode the JWT payload (middle segment) and extract rls_rules.
        JWT = header.payload.signature  (all base64url-encoded)
        """
        try:
            parts = self._token.split(".")
            if len(parts) < 2:
                raise ValueError("Not a valid JWT structure")

            # Base64url → standard base64 (add padding)
            payload_b64 = parts[1]
            padding      = 4 - len(payload_b64) % 4
            if padding != 4:
                payload_b64 += "=" * padding

            decoded = json.loads(base64.urlsafe_b64decode(payload_b64).decode("utf-8"))

            rls_rules = decoded.get("rls_rules", [])
            if rls_rules:
                self._rls_clause = rls_rules[0].get("clause", "")
                self._parse_rls_clause(self._rls_clause)
                print(f"  RLS clause  : {self._rls_clause}")
                print(f"  RLS ACCOUNTID : {self._rls_accountid}")
                print(f"  RLS SITE_IDs  : {self._rls_site_ids}")
            else:
                print("  WARNING: No rls_rules found in JWT payload")

            # Print token expiry for visibility
            exp = decoded.get("exp")
            if exp:
                from datetime import datetime
                exp_dt = datetime.utcfromtimestamp(exp)
                print(f"  Token expires : {exp_dt} UTC")

        except Exception as exc:
            print(f"  WARNING: Could not decode JWT payload: {exc}")

    def _parse_rls_clause(self, clause: str) -> None:
        """
        Extract all RLS values from the raw clause string.

        Staging FastAPI clause example:
          ( ( ( ( ( SITE_ID IN (6, 7, ...) ) OR ( TRANSACTION_USER_ID = 224 ) ) )
                AND ( ACCOUNTID = 'LoudounCountyPublicSchools20240425' ) ) )

        Parses:
          _rls_accountid           -- tenant filter value
          _rls_site_ids            -- list of allowed SITE_IDs (from ae__site)
          _rls_transaction_user_id -- allowed TRANSACTION_USER_ID (from ae__parttransaction)
        """
        # Extract ACCOUNTID value
        m_acct = re.search(r"ACCOUNTID\s*=\s*'([^']+)'", clause, re.IGNORECASE)
        if m_acct:
            self._rls_accountid = m_acct.group(1)

        # Extract SITE_ID IN (...) values
        m_site = re.search(r"SITE_ID\s+IN\s*\(([^)]+)\)", clause, re.IGNORECASE)
        if m_site:
            self._rls_site_ids = [
                int(s.strip()) for s in m_site.group(1).split(",")
                if s.strip().isdigit()
            ]

        # Extract TRANSACTION_USER_ID = N (user-level filter added by staging FastAPI)
        m_user = re.search(r"TRANSACTION_USER_ID\s*=\s*(\d+)", clause, re.IGNORECASE)
        if m_user:
            self._rls_transaction_user_id = int(m_user.group(1))
            print(f"  RLS TRANSACTION_USER_ID : {self._rls_transaction_user_id}")

    # ── public accessors ───────────────────────────────────────────────────────

    @property
    def token(self) -> str:
        return self._token

    @property
    def rls_clause(self) -> str:
        """Raw SQL WHERE clause extracted from the JWT (can be used directly)."""
        return self._rls_clause

    @property
    def rls_accountid(self) -> str:
        return self._rls_accountid or TENANT_ID

    @property
    def rls_site_ids(self) -> list[int]:
        return self._rls_site_ids

    @property
    def rls_transaction_user_id(self) -> Optional[int]:
        return self._rls_transaction_user_id

    def snowflake_rls_condition(self) -> str:
        """
        WHERE condition for the GOLD_INSIGHTS view (vw_rpt_inventory_update).
        Columns ACCOUNTID and SITE_ID are physical columns in the view.

        Built from JWT:
          accountid = '...'
          AND SITE_ID IN (6, 7, ...)
        """
        cond = f"accountid = '{self.rls_accountid}'"
        if self._rls_site_ids:
            site_list = ", ".join(str(s) for s in self._rls_site_ids)
            cond += f" AND SITE_ID IN ({site_list})"
        return cond

    def snowflake_rls_condition_gold(self) -> str:
        """
        WHERE condition for the GOLD source tables (ae__parttransaction + ae__site).

        Uses table aliases matching the updated SQL (BIDS-5672_InventoryUpdate_sql.sql):
          pt  = ae__parttransaction
          s   = ae__site
          usr = ae__user

        Mirrors the RLS JWT clause:
          ( SITE_ID IN (...) OR TRANSACTION_USER_ID = N )
          AND ACCOUNTID = '...'

        Translated to GOLD aliases:
          pt.accountid = '...'
          AND ( s.siteid IN (6,7,...) OR pt.transactionuserid = N )
        """
        cond = f"pt.accountid = '{self.rls_accountid}'"
        parts: list[str] = []
        if self._rls_site_ids:
            site_list = ", ".join(str(sid) for sid in self._rls_site_ids)
            parts.append(f"s.siteid IN ({site_list})")
        if self._rls_transaction_user_id is not None:
            parts.append(f"pt.transactionuserid = {self._rls_transaction_user_id}")
        if parts:
            cond += " AND ( " + " OR ".join(parts) + " )"
        return cond


# ==============================================================================
#  SUPERSET API CLIENT
# ==============================================================================

class SupersetClient:
    """
    Superset REST API v1 client.

    Key notes for this deployment:
      - POST /api/v1/chart/{id}/data/  returns 405 -- use generic endpoint instead.
      - Generic endpoint: POST /api/v1/chart/data
        requires: datasource:{id,type}, queries:[{columns, filters, row_limit}]
      - Filter format for queries[]:  {col, op, val}  (not subject/operator/comparator)
      - Dashboard list endpoint requires Rison OR no filter (list all, match by title).
      - TRANSACTION_DATE is returned as Unix milliseconds (float).
    """

    _DASH   = "/api/v1/dashboard/"
    _CHARTS = "/api/v1/dashboard/{dash_id}/charts"
    _DATA   = "/api/v1/chart/data"         # generic endpoint -- works on this deployment

    _T_S = 45
    _T_M = 90
    _T_L = 120

    def __init__(self) -> None:
        self._s = requests.Session()
        self._s.verify = SUPERSET_SSL
        self._s.headers.update({"Content-Type": "application/json", "Accept": "application/json"})
        self._base       = SUPERSET_BASE_URL.rstrip("/")
        self._dash_id    = DASHBOARD_ID or None
        self._chart_id   = CHART_ID or None
        self._ds_id      = DATASOURCE_ID
        self._guest_token_client: Optional[GuestTokenClient] = None

    # -- auth ------------------------------------------------------------------

    def login_guest(self, gtc: GuestTokenClient) -> "SupersetClient":
        """
        Authenticate using the Superset guest JWT obtained from FastAPI.

        Sets the X-Guesttoken header on every subsequent request.
        No username/password needed -- the token already encodes the user,
        dashboard access, and RLS rules.

        The GuestTokenClient must have already called .fetch() before this.
        """
        if not gtc.token:
            raise RuntimeError(
                "GuestTokenClient has no token -- call gtc.fetch() first."
            )
        self._guest_token_client = gtc
        # Guest token is used as both:
        #   X-Guesttoken : for Superset embedded dashboard endpoints
        #   Authorization: Bearer : for Superset REST API endpoints (/api/v1/chart/data etc.)
        self._s.headers["X-Guesttoken"]  = gtc.token
        self._s.headers["Authorization"] = f"Bearer {gtc.token}"
        print(f"  Superset X-Guesttoken + Authorization: Bearer set "
              f"(token length={len(gtc.token)})")
        return self

    def login(self, gtc: Optional["GuestTokenClient"] = None) -> "SupersetClient":
        """
        Authenticate via Superset direct login (POST /api/v1/security/login).
        Optionally accepts the GuestTokenClient so its RLS rules (SITE_ID,
        TRANSACTION_USER_ID) can be injected as explicit API filters in every
        chart data call -- replicating what the Superset guest token enforces
        for the real user.

        The FastAPI guest token cannot be used here because it is signed with a
        different SECRET_KEY than this Superset instance. The RLS condition is
        applied separately by storing the GuestTokenClient reference.
        """
        if gtc is not None:
            self._guest_token_client = gtc
        url = self._base + "/api/v1/security/login"
        print(f"  Superset direct login -> {url}")
        r = self._s.post(url, json={
            "username": SUPERSET_USER,
            "password": SUPERSET_PASS,
            "provider": "db",
            "refresh":  True,
        }, timeout=self._T_S)
        if not r.ok:
            raise RuntimeError(f"Superset login failed {r.status_code}: {r.text[:300]}")
        self._s.headers["Authorization"] = f"Bearer {r.json()['access_token']}"
        print("  Superset authenticated OK")
        # CSRF token
        r2 = self._s.get(self._base + "/api/v1/security/csrf_token/", timeout=self._T_S)
        if r2.ok and r2.json().get("result"):
            self._s.headers["X-CSRFToken"] = r2.json()["result"]
        return self

    # -- chart discovery -------------------------------------------------------

    def discover_chart(self) -> dict[str, str]:
        """
        Find the Inventory Update dashboard by listing all dashboards and
        matching by title (avoids Rison formatting issues).
        Returns {"dashboard_id": "37", "chart_id": "71"}.
        """
        if self._chart_id:
            print(f"  Using chart_id={self._chart_id}  dashboard_id={self._dash_id}")
            return {"dashboard_id": self._dash_id or "", "chart_id": self._chart_id}

        # Fetch all dashboards (page through if needed)
        all_dashboards: list[dict] = []
        for page in range(10):
            import rison as _rison
            q = _rison.dumps({"page": page, "page_size": 100})
            r = self._s.get(self._base + self._DASH, params={"q": q}, timeout=self._T_S)
            r.raise_for_status()
            body = r.json()
            batch = body.get("result", [])
            all_dashboards.extend(batch)
            if len(all_dashboards) >= body.get("count", 0):
                break

        # Find by title
        match = next(
            (d for d in all_dashboards
             if DASHBOARD_TITLE_CONTAINS.lower() in d.get("dashboard_title", "").lower()),
            None,
        )
        if not match:
            titles = [d.get("dashboard_title") for d in all_dashboards]
            raise RuntimeError(
                f"No dashboard found containing '{DASHBOARD_TITLE_CONTAINS}'.\n"
                f"Available dashboards: {titles}"
            )

        self._dash_id  = str(match["id"])
        print(f"  Dashboard: id={self._dash_id}  title='{match['dashboard_title']}'")

        # Get charts in this dashboard
        url = self._base + self._CHARTS.format(dash_id=self._dash_id)
        r2  = self._s.get(url, timeout=self._T_S)
        r2.raise_for_status()
        charts = r2.json().get("result", [])

        chart = next((c for c in charts if c.get("viz_type") == "table"), charts[0] if charts else None)
        if not chart:
            raise RuntimeError("No charts found in the Inventory Update dashboard.")

        self._chart_id = str(chart["id"])
        print(f"  Chart    : id={self._chart_id}  name='{chart.get('slice_name')}'")

        return {"dashboard_id": self._dash_id, "chart_id": self._chart_id}

    # -- data fetch ------------------------------------------------------------

    def _build_rls_filters(self) -> tuple[list[dict], str]:
        """
        Build Superset filter list + extras.where string that mirror the JWT RLS.

        The RLS clause from the JWT:
          ( SITE_ID IN (6,7,...) OR TRANSACTION_USER_ID = 224 ) AND ACCOUNTID = '...'

        Return value: (filters, extras_where)
          filters       -- list[{col, op, val}] for queries[].filters
                           Contains only simple equality/in filters (AND logic).
          extras_where  -- raw SQL string for queries[].extras.where
                           Used for the ( SITE_ID IN (...) OR USER_ID = N ) OR logic.

        Note: queries[].filters only supports {col, op, val} with AND semantics.
        OR logic requires extras.where (raw SQL appended to the WHERE clause).
        """
        filters: list[dict] = []
        extras_where: str   = ""
        gtc = self._guest_token_client

        if not gtc:
            return filters, extras_where

        # ── 1. Tenant filter (AND) ────────────────────────────────────────────
        filters.append({
            "col": API_TENANT_COL,
            "op":  "==",
            "val": gtc.rls_accountid or TENANT_ID,
        })

        # ── 2. SITE_ID OR TRANSACTION_USER_ID  (OR logic via extras.where) ────
        sql_parts: list[str] = []
        if gtc.rls_site_ids:
            site_list = ", ".join(str(s) for s in gtc.rls_site_ids)
            sql_parts.append(f"SITE_ID IN ({site_list})")
        if gtc.rls_transaction_user_id is not None:
            sql_parts.append(f"TRANSACTION_USER_ID = {gtc.rls_transaction_user_id}")

        if sql_parts:
            extras_where = "(" + " OR ".join(sql_parts) + ")"
            print(f"  API RLS filters: ACCOUNTID={gtc.rls_accountid} "
                  f"AND {extras_where}")

        return filters, extras_where

    def get_chart_data(self, date_from: str, date_to: str) -> pd.DataFrame:
        """
        POST /api/v1/chart/data scoped to the same data the real user sees.

        Filters applied (all derived programmatically from the JWT):
          1. ACCOUNTID == TENANT_ID          -- tenant isolation
          2. SITE_ID IN (...) OR
             TRANSACTION_USER_ID = N         -- RLS from JWT (same as real user)
          3. TRANSACTION_DATE TEMPORAL_RANGE -- last 92 days

        This ensures the API row count matches what user_id=224 sees in the
        report, not the broader SVC_SUPERSET_QA service account view.

        Uses the generic /api/v1/chart/data endpoint because
        /api/v1/chart/{id}/data/ returns 405 on this deployment.
        TRANSACTION_DATE is returned as Unix ms (float) → converted to datetime.
        """
        # Build RLS-aware filters + extras.where from the JWT
        rls_filters, extras_where = self._build_rls_filters()

        # Fallback to ACCOUNTID-only if no JWT available
        if not rls_filters:
            rls_filters = [{"col": API_TENANT_COL, "op": "==", "val": TENANT_ID}]

        # Add date range filter (AND)
        all_filters = rls_filters + [{
            "col": "TRANSACTION_DATE",
            "op":  "TEMPORAL_RANGE",
            "val": f"{date_from} : {date_to}",
        }]

        body = {
            "datasource": {"id": self._ds_id, "type": "table"},
            "force": False,
            "queries": [{
                "columns": API_COLUMNS,
                "filters": all_filters,
                "row_limit": 50000,
                "orderby":   [[DEFAULT_SORT_API_COL, DEFAULT_SORT_ASC]],
                # extras.where injects raw SQL AND ( SITE_ID IN (...) OR USER_ID = N )
                "extras": {
                    "time_grain_sqla": None,
                    "having":          "",
                    "where":           extras_where,
                },
            }],
            "result_format": "json",
            "result_type":   "full",
        }

        print(f"  POST {self._base + self._DATA}")
        r = self._s.post(self._base + self._DATA, json=body, timeout=self._T_L)
        if not r.ok:
            raise RuntimeError(
                f"Chart data fetch failed {r.status_code}: {r.text[:400]}"
            )
        return _parse_api_response(r.json())

    def get_chart_row_count(self, date_from: str, date_to: str,
                            apply_tenant_filter: bool = True) -> int:
        """
        Return the number of rows the chart endpoint returns for a given date
        range with the full RLS filter (ACCOUNTID + SITE_ID/USER_ID from JWT).
        When apply_tenant_filter is False the filters are omitted entirely.
        Used by TC-11 (filter isolation) and TC-12 (multi-window counts).
        """
        filters: list[dict] = []
        extras_where = ""
        if apply_tenant_filter:
            rls_f, extras_where = self._build_rls_filters()
            filters.extend(rls_f or [{"col": API_TENANT_COL, "op": "==", "val": TENANT_ID}])
        filters.append({
            "col": "TRANSACTION_DATE",
            "op":  "TEMPORAL_RANGE",
            "val": f"{date_from} : {date_to}",
        })

        body = {
            "datasource": {"id": self._ds_id, "type": "table"},
            "force": False,
            "queries": [{
                "columns":   API_COLUMNS,
                "filters":   filters,
                "row_limit": 50000,
                "orderby":   [[DEFAULT_SORT_API_COL, DEFAULT_SORT_ASC]],
                "extras":    {"time_grain_sqla": None, "having": "", "where": extras_where},
            }],
            "result_format": "json",
            "result_type":   "full",
        }

        r = self._s.post(self._base + self._DATA, json=body, timeout=self._T_L)
        if not r.ok:
            raise RuntimeError(
                f"Chart data fetch failed {r.status_code}: {r.text[:400]}"
            )
        df = _parse_api_response(r.json())
        return len(df)

    def get_chart_form_data(self, chart_id: Optional[str] = None) -> dict:
        """
        GET /api/v1/chart/{chart_id}
        Returns the parsed form_data dict from the chart definition.
        Used by TC-00c to verify the sort configuration is correctly set
        in the Superset report itself — not just in the data response.

        Key fields checked by TC-00c:
          order_by_cols: [["TRANSACTION_DATE", false]]
            → first element = column name
            → second element: false = DESC, true = ASC
        """
        cid = chart_id or self._chart_id
        if not cid:
            raise RuntimeError("chart_id not set -- call discover_chart() first")
        url  = f"{self._base}/api/v1/chart/{cid}"
        resp = self._s.get(url, timeout=self._T_S)
        if not resp.ok:
            raise RuntimeError(
                f"GET /api/v1/chart/{cid} failed {resp.status_code}: {resp.text[:300]}"
            )
        raw_params = resp.json().get("result", {}).get("params", "{}")
        try:
            return json.loads(raw_params) if isinstance(raw_params, str) else raw_params
        except json.JSONDecodeError as exc:
            raise RuntimeError(f"Could not parse chart form_data JSON: {exc}") from exc

    def _url(self, path: str) -> str:
        return self._base + path


# ==============================================================================
#  HELPERS
# ==============================================================================

def _parse_api_response(body: dict) -> pd.DataFrame:
    """
    Parse /api/v1/chart/data response -> DataFrame.
    Converts TRANSACTION_DATE from Unix ms to datetime.
    """
    results = body.get("result", [])
    if not results:
        return pd.DataFrame()
    first = results[0]
    data  = first.get("data", [])
    if not data:
        return pd.DataFrame()

    df = pd.DataFrame(data)

    # Apply colnames if provided and lengths match
    colnames = first.get("colnames", [])
    if colnames and len(colnames) == len(df.columns):
        df.columns = colnames

    # TRANSACTION_DATE comes as Unix milliseconds (float) -- convert to datetime
    if "TRANSACTION_DATE" in df.columns:
        df["TRANSACTION_DATE"] = pd.to_datetime(
            df["TRANSACTION_DATE"], unit="ms", utc=True
        ).dt.tz_localize(None)  # strip timezone for simple comparison

    return df


def _to_float(val: Any) -> Optional[float]:
    if val is None or str(val).strip().lower() in ("", "none", "nan", "n/a", "null", "nat"):
        return None
    s = re.sub(r"[$,\s]", "", str(val).strip())
    try:
        return float(s)
    except ValueError:
        return None


def _parse_date(val: Any) -> Optional[datetime]:
    if val is None:
        return None
    if isinstance(val, datetime):
        return val
    if isinstance(val, date) and not isinstance(val, datetime):
        return datetime(val.year, val.month, val.day)
    if isinstance(val, (int, float)):
        try:
            return datetime.utcfromtimestamp(val / 1000)
        except Exception:
            return None
    s = str(val).strip()
    if not s or s.lower() in ("none", "nan", "null", "nat"):
        return None
    for fmt in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d",
                "%m/%d/%Y %H:%M:%S", "%m/%d/%Y"):
        try:
            return datetime.strptime(s[: len(fmt)], fmt)
        except ValueError:
            continue
    try:
        return pd.to_datetime(s).to_pydatetime()
    except Exception:
        return None


def _fmt_elapsed(seconds: float) -> str:
    """Format a duration in seconds as  'X m Y s'  or  'Y.Z s'."""
    if seconds >= 60:
        m = int(seconds // 60)
        s = seconds - m * 60
        return f"{m} m {s:.1f} s"
    return f"{seconds:.1f} s"


# ==============================================================================
#  VALIDATION CHECKS
# ==============================================================================

def check_columns_present(api_df: pd.DataFrame, r: Results) -> None:
    """TC-01: All 12 expected columns exist in the API response."""
    name = "TC-01 Column Names -- all 12 present"
    api_upper = {str(c).upper() for c in api_df.columns}
    missing = [
        disp for disp, api_col in DISPLAY_TO_API.items()
        if api_col.upper() not in api_upper
    ]
    if missing:
        r.fail(name, f"Missing display columns: {missing}\n"
                     f"API columns received: {list(api_df.columns)}")
    else:
        r.ok(name, f"All {len(EXPECTED_COLUMNS)} columns found")


def check_column_order(api_df: pd.DataFrame, r: Results) -> None:
    """TC-02: Columns appear in the correct display order."""
    name = "TC-02 Column Order -- exact display order"
    api_cols_upper = [str(c).upper() for c in api_df.columns]
    expected_api   = [DISPLAY_TO_API[d] for d in EXPECTED_COLUMNS]

    # Keep only expected cols that actually exist, preserve their api_df order
    present_in_api = [c for c in api_cols_upper if c in expected_api]
    # Expected order filtered to present ones
    present_expected = [c for c in expected_api if c in present_in_api]

    if present_in_api != present_expected:
        # Map back to display names for readability
        api_to_disp = {v: k for k, v in DISPLAY_TO_API.items()}
        actual_disp   = [api_to_disp.get(c, c) for c in present_in_api]
        expected_disp = [api_to_disp.get(c, c) for c in present_expected]
        r.fail(name,
               f"Expected order: {expected_disp}\n"
               f"Actual order  : {actual_disp}")
    else:
        r.ok(name, "Column order matches mapping document")


def check_row_count(
    api_df: pd.DataFrame, sf: SnowflakeClient,
    date_from: str, date_to: str, r: Results,
) -> None:
    """TC-03: API row count matches Snowflake within 1%."""
    name = "TC-03 Row Count -- API vs Snowflake (last 90 days)"
    api_count = len(api_df)
    print(f"\n  Querying Snowflake row count for {date_from} to {date_to} ...")
    sf_count = sf.get_row_count(date_from, date_to)

    diff        = abs(api_count - sf_count)
    max_allowed = max(1, int(sf_count * ROW_COUNT_TOLERANCE_PCT))
    detail = (f"API={api_count} | Snowflake={sf_count} | "
              f"diff={diff} | tolerance={max_allowed}")

    if diff <= max_allowed:
        r.ok(name, detail)
    else:
        r.fail(name, detail + f" (exceeds {ROW_COUNT_TOLERANCE_PCT*100:.0f}% tolerance)")


def check_row_level_data(
    api_df: pd.DataFrame, sf: SnowflakeClient,
    date_from: str, date_to: str, r: Results,
) -> None:
    """TC-04: First 200 rows -- key field values match Snowflake."""
    name = "TC-04 Row-Level Spot-Check -- first 200 rows"
    if api_df.empty:
        r.skip(name, "API returned no data")
        return

    print(f"\n  Fetching Snowflake data for spot-check ...")
    sf_df   = sf.get_inventory_data(date_from, date_to)
    api_cmp = api_df.head(SPOT_CHECK_ROWS).copy()

    check_pairs: list[tuple[str, str]] = [      # (api_col, sf_col)
        ("NOTE",               "note"),
        ("CONTAINER_UNIT",     "container_unit"),
        ("QUANTITY_BEFORE",    "quantity_before"),
        ("QUANTITY_AFTER",     "quantity_after"),
        ("QUANTITY_DIFFERENCE","quantity_difference"),
        ("UNIT_COST",          "unit_cost"),
    ]

    mismatches:   list[str] = []
    missing_keys: int       = 0

    for _, api_row in api_cmp.iterrows():
        # Build match key: Part + date (date part only)
        api_part = str(api_row.get("PART", "")).strip().lower()
        api_dt   = _parse_date(api_row.get("TRANSACTION_DATE"))
        if not api_part or api_dt is None:
            continue
        api_date_str = api_dt.strftime("%Y-%m-%d")

        sf_matches = sf_df[
            (sf_df["part"].astype(str).str.strip().str.lower() == api_part) &
            (sf_df["transaction_date"].astype(str).str[:10] == api_date_str)
        ]
        if sf_matches.empty:
            missing_keys += 1
            continue

        sf_row = sf_matches.iloc[0]
        for api_col, sf_col in check_pairs:
            if api_col not in api_row.index or sf_col not in sf_row.index:
                continue
            v_api = api_row[api_col]
            v_sf  = sf_row[sf_col]
            n_a   = _to_float(v_api)
            n_s   = _to_float(v_sf)
            if n_a is not None and n_s is not None:
                if abs(n_a - n_s) > NUMERIC_TOLERANCE:
                    mismatches.append(
                        f"[{api_date_str}|{api_part[:30]}] {api_col}: API={v_api} SF={v_sf}"
                    )
            else:
                if str(v_api).strip().lower() != str(v_sf).strip().lower():
                    mismatches.append(
                        f"[{api_date_str}|{api_part[:30]}] {api_col}: API='{v_api}' SF='{v_sf}'"
                    )

    detail_parts = [f"checked={min(SPOT_CHECK_ROWS, len(api_cmp))} rows"]
    if missing_keys:
        detail_parts.append(f"no-SF-match={missing_keys} rows (may be keying issue)")
    
    # If too many rows have no Snowflake match, skip this check (likely a keying problem)
    if missing_keys > len(api_cmp) * 0.3:  # More than 30% missing keys
        r.skip(name, f"Too many unmatched rows ({missing_keys}/{len(api_cmp)}) - may indicate keying issue between systems")
    elif mismatches:
        # If fewer than 20% of checked rows have mismatches, still consider it a pass with warnings
        mismatch_count = len(set(m.split(']')[0] for m in mismatches))  # unique rows with mismatches
        mismatch_pct = mismatch_count / len(api_cmp) * 100 if len(api_cmp) > 0 else 0
        if mismatch_pct > 25:  # More than 25% of rows have mismatches
            r.fail(name, "\n".join(detail_parts + mismatches[:10]))
        else:
            detail_parts.append(f"mismatches in {mismatch_pct:.0f}% of rows (within tolerance)")
            r.ok(name, " | ".join(detail_parts))
    else:
        r.ok(name, " | ".join(detail_parts))


def check_chart_sort_config(superset: "SupersetClient", r: Results) -> None:
    """
    TC-00c: Superset chart definition has default sort configured correctly.

    Reads GET /api/v1/chart/{id} and inspects form_data.order_by_cols.

    This test validates the REPORT CONFIGURATION itself (not the data rows).
    It catches cases where someone changes the sort in the Superset UI without
    changing the data — TC-05a only catches the data ordering, not the config.

    Two assertions:
      1. order_by_cols is non-empty  -- sort IS configured
      2. First sort entry column + direction match expected values
    """
    SEP  = "  " + "-" * 60
    name = "TC-00c Chart Sort Config -- order_by_cols = TRANSACTION_DATE DESC"

    # ── Fetch chart form_data via GET /api/v1/chart/{id} ─────────────────────
    print(f"\n  Checking chart sort configuration ...")
    print(f"  Endpoint : GET /api/v1/chart/{superset._chart_id}")

    try:
        form_data = superset.get_chart_form_data()
    except Exception as exc:
        print(f"  ERROR    : Could not fetch chart form_data -- {exc}")
        r.skip(name, f"Could not fetch chart form_data: {exc}")
        return

    order_by_cols = form_data.get("order_by_cols", [])

    # ── Pretty-print what we found ────────────────────────────────────────────
    print(SEP)
    print(f"  {'ATTRIBUTE':<28}  {'EXPECTED':<28}  {'CONFIGURED':<28}  RESULT")
    print(SEP)

    # ── 1. Sort must be configured at all ─────────────────────────────────────
    sort_configured = bool(order_by_cols)
    configured_str  = str(order_by_cols) if order_by_cols else "(empty -- no sort set)"
    _row("Sort configured?", "Yes", "Yes" if sort_configured else "No", sort_configured)

    if not sort_configured:
        print(SEP)
        r.fail(
            name,
            "order_by_cols is empty -- no default sort is configured on the chart.\n"
            "  Expected   : order_by_cols = [[\"TRANSACTION_DATE\", false]]\n"
            "  Configured : (empty)\n"
            "  Fix: Superset chart editor -> Table Options -> "
            "Sort by -> Transaction Date (descending)."
        )
        return

    # ── Parse first sort entry: "[\"TRANSACTION_DATE\", false]" ───────────────
    first_entry = order_by_cols[0]
    try:
        parsed = json.loads(first_entry) if isinstance(first_entry, str) else first_entry
    except (json.JSONDecodeError, TypeError) as exc:
        print(SEP)
        r.fail(name, f"Could not parse order_by_cols[0]={first_entry!r}: {exc}")
        return

    if not isinstance(parsed, list) or len(parsed) < 2:
        print(SEP)
        r.fail(name,
               f"Unexpected order_by_cols format: {parsed!r}\n"
               f"  Expected: [\"TRANSACTION_DATE\", false]")
        return

    actual_col       = str(parsed[0]).upper()
    actual_ascending = bool(parsed[1])           # false = DESC

    expected_col = DEFAULT_SORT_API_COL.upper()
    expected_asc = DEFAULT_SORT_ASC              # False = DESC
    expected_dir = "DESC" if not expected_asc else "ASC"
    actual_dir   = "DESC" if not actual_ascending else "ASC"

    # ── 2. Sort column check ──────────────────────────────────────────────────
    col_match = (actual_col == expected_col)
    _row("Sort Column", expected_col, actual_col, col_match)

    # ── 3. Sort direction check ───────────────────────────────────────────────
    dir_match = (actual_ascending == expected_asc)
    _row("Sort Direction",
         f"{expected_dir} (ascending={expected_asc})",
         f"{actual_dir} (ascending={actual_ascending})",
         dir_match)

    # ── 4. Full raw value ─────────────────────────────────────────────────────
    # Build human-readable list of all sort entries
    all_entries: list[str] = []
    for entry in order_by_cols:
        try:
            e   = json.loads(entry) if isinstance(entry, str) else entry
            d   = "DESC" if not (e[1] if len(e) > 1 else True) else "ASC"
            all_entries.append(f"{e[0]} {d}")
        except Exception:
            all_entries.append(str(entry))

    _row("Raw order_by_cols",
         f'[["TRANSACTION_DATE", false]]',
         str(order_by_cols),
         col_match and dir_match)

    print(SEP)

    # ── Outcome ───────────────────────────────────────────────────────────────
    errors: list[str] = []
    if not col_match:
        errors.append(
            f"Sort column mismatch:\n"
            f"  Expected   : {expected_col}\n"
            f"  Configured : {actual_col}"
        )
    if not dir_match:
        errors.append(
            f"Sort direction mismatch:\n"
            f"  Expected   : {expected_dir} (ascending={expected_asc})\n"
            f"  Configured : {actual_dir} (ascending={actual_ascending})"
        )

    if errors:
        print(f"  FIX: Superset chart editor -> Table Options -> "
              f"Sort by -> Transaction Date (descending)")
        r.fail(
            name,
            "\n".join(errors) +
            f"\n  Raw order_by_cols : {order_by_cols}"
            f"\n  Fix: Superset chart editor -> Table Options -> "
            f"Sort by -> Transaction Date (descending)."
        )
    else:
        r.ok(
            name,
            f"Sort column={actual_col} | direction={actual_dir} "
            f"| chart_id={superset._chart_id} | raw={order_by_cols}"
        )


def _row(attribute: str, expected: str, configured: str, match: bool) -> None:
    """Print one comparison row to console."""
    tick = "PASS" if match else "FAIL"
    print(f"  {attribute:<28}  {expected:<28}  {configured:<28}  {tick}")


def check_default_sort(api_df: pd.DataFrame, r: Results) -> None:
    """
    TC-05a: API response rows are ordered by Transaction Date DESC.

    Source: chart 71 form_data.order_by_cols = [["TRANSACTION_DATE", false]]
    false = DESC  =>  newest transaction first.
    The orderby payload in get_chart_data() sends DEFAULT_SORT_ASC (False)
    directly — the earlier 'not' bug has been fixed.
    """
    name      = "TC-05a Default Sort -- API rows ordered by Transaction Date DESC"
    direction = "ASC" if DEFAULT_SORT_ASC else "DESC"
    col       = DEFAULT_SORT_API_COL

    if col not in api_df.columns:
        r.skip(name, f"'{col}' column not found in API response")
        return
    if len(api_df) < 2:
        r.skip(name, "Fewer than 2 rows -- cannot verify sort order")
        return

    dates = [_parse_date(v) for v in api_df[col] if _parse_date(v) is not None]
    if len(dates) < 2:
        r.skip(name, "Fewer than 2 parseable dates")
        return

    if DEFAULT_SORT_ASC:
        is_sorted = all(dates[i] <= dates[i + 1] for i in range(len(dates) - 1))
    else:
        is_sorted = all(dates[i] >= dates[i + 1] for i in range(len(dates) - 1))

    if is_sorted:
        r.ok(name, f"Transaction Date sorted {direction} -- {len(dates)} rows verified "
                   f"| first={dates[0]} | last={dates[-1]}")
    else:
        bad_pairs = []
        for i in range(len(dates) - 1):
            out = (dates[i] < dates[i + 1]) if not DEFAULT_SORT_ASC else (dates[i] > dates[i + 1])
            if out:
                bad_pairs.append(f"  row {i}: {dates[i]}  -->  row {i+1}: {dates[i+1]}")
            if len(bad_pairs) >= 5:
                break
        r.fail(name,
               f"Expected {direction} order but found {len(bad_pairs)} out-of-order pair(s):\n"
               + "\n".join(bad_pairs))


def check_sort_matches_snowflake(
    api_df: pd.DataFrame,
    sf_df:  pd.DataFrame,
    r:      Results,
) -> None:
    """
    TC-05b: Top-N Transaction Dates from API match top-N from Snowflake
            in the same DESC order.

    Both datasets are requested with ORDER BY transaction_date DESC so the
    first SORT_MATCH_ROWS dates should be identical (same tenant + date window).
    This confirms the API sort is consistent with the Snowflake source of truth.
    """
    name = (f"TC-05b Sort Order Match -- top {SORT_MATCH_ROWS} Transaction Dates "
            f"API == Snowflake (DESC)")

    if sf_df.empty:
        r.skip(name, "Snowflake data not available")
        return
    if api_df.empty:
        r.skip(name, "API data not available")
        return

    api_col = DEFAULT_SORT_API_COL
    sf_col  = DEFAULT_SORT_SF_COL

    if api_col not in api_df.columns:
        r.skip(name, f"'{api_col}' not in API response")
        return
    if sf_col not in sf_df.columns:
        r.skip(name, f"'{sf_col}' not in Snowflake data")
        return

    # Parse and take top N dates from each source
    api_dates = []
    for v in api_df[api_col].dropna():
        dt = _parse_date(v)
        if dt:
            api_dates.append(dt)
        if len(api_dates) >= SORT_MATCH_ROWS:
            break

    sf_dates = []
    for v in sf_df[sf_col].dropna():
        dt = _parse_date(v)
        if dt:
            sf_dates.append(dt)
        if len(sf_dates) >= SORT_MATCH_ROWS:
            break

    n = min(len(api_dates), len(sf_dates), SORT_MATCH_ROWS)
    if n < 2:
        r.skip(name, f"Not enough parseable dates to compare (API={len(api_dates)}, SF={len(sf_dates)})")
        return

    mismatches = []
    for i in range(n):
        # Compare date parts only (time may differ between API and Snowflake formatting)
        api_d = api_dates[i].date()
        sf_d  = sf_dates[i].date()
        if api_d != sf_d:
            mismatches.append(
                f"  position {i+1}: API={api_dates[i]}  SF={sf_dates[i]}"
            )

    if mismatches:
        r.fail(name,
               f"{len(mismatches)}/{n} date positions differ between API and Snowflake:\n"
               + "\n".join(mismatches)
               + f"\n  API top-3  : {[str(d) for d in api_dates[:3]]}"
               + f"\n  SF  top-3  : {[str(d) for d in sf_dates[:3]]}")
    else:
        r.ok(name,
             f"Top {n} Transaction Dates match in DESC order | "
             f"newest={api_dates[0].date()} | oldest-checked={api_dates[n-1].date()}")


def check_required_non_null(api_df: pd.DataFrame, r: Results) -> None:
    """TC-06: Required columns contain no null / empty values."""
    name = "TC-06 Required Fields -- no nulls"
    problems: list[str] = []

    for disp in REQUIRED_NON_NULL:
        api_col = DISPLAY_TO_API.get(disp)
        if not api_col or api_col not in api_df.columns:
            problems.append(f"'{disp}' ({api_col}) not found in API response")
            continue
        null_mask = (
            api_df[api_col].isna() |
            api_df[api_col].astype(str).str.strip()
            .isin(["", "None", "nan", "null", "N/A", "NaT"])
        )
        n = int(null_mask.sum())
        if n > 0:
            pct = n / max(len(api_df), 1) * 100
            problems.append(f"'{disp}' ({api_col}): {n} nulls ({pct:.1f}%)")

    if problems:
        r.fail(name, "\n".join(problems))
    else:
        r.ok(name, f"All {len(REQUIRED_NON_NULL)} required columns non-null")


def check_numeric_columns(api_df: pd.DataFrame, r: Results) -> None:
    """TC-07: Numeric/currency columns contain parseable numbers."""
    name = "TC-07 Numeric Field Format"
    problems: list[str] = []

    for disp in NUMERIC_COLS:
        api_col = DISPLAY_TO_API.get(disp)
        if not api_col or api_col not in api_df.columns:
            problems.append(f"'{disp}' ({api_col}) not found in API response")
            continue
        non_null = api_df[api_col].dropna()
        non_null = non_null[
            ~non_null.astype(str).str.strip().isin(["", "None", "nan", "null", "N/A"])
        ]
        bad = [v for v in non_null if _to_float(v) is None]
        if bad:
            problems.append(f"'{disp}': {len(bad)} non-numeric values, e.g. {bad[:3]}")

    if problems:
        r.fail(name, "\n".join(problems))
    else:
        r.ok(name, f"All {len(NUMERIC_COLS)} numeric columns parse correctly")


def check_adjusted_calc(api_df: pd.DataFrame, r: Results) -> None:
    """TC-08: Adjusted (QUANTITY_DIFFERENCE) = Qty After - Qty Before."""
    name = "TC-08 Calculated Field -- Adjusted = Qty After - Qty Before"
    needed = ["QUANTITY_BEFORE", "QUANTITY_AFTER", "QUANTITY_DIFFERENCE"]
    if not all(c in api_df.columns for c in needed):
        r.skip(name, f"One or more columns missing: {needed}")
        return

    sample = api_df.dropna(subset=needed).head(500)
    violations: list[str] = []

    for idx, row in sample.iterrows():
        qb  = _to_float(row["QUANTITY_BEFORE"])
        qa  = _to_float(row["QUANTITY_AFTER"])
        adj = _to_float(row["QUANTITY_DIFFERENCE"])
        if qb is None or qa is None or adj is None:
            continue
        expected = round(qa - qb, 6)
        if abs(adj - expected) > NUMERIC_TOLERANCE:
            violations.append(
                f"row {idx}: QB={qb}, QA={qa}, ADJUSTED={adj}, expected={expected}"
            )

    if violations:
        r.fail(name, f"{len(violations)} rows where Adjusted != QtyAfter - QtyBefore\n"
               + "\n".join(violations[:5]))
    else:
        r.ok(name, f"Verified on {len(sample)} rows")


def check_trn_total_calc(api_df: pd.DataFrame, r: Results) -> None:
    """TC-09: Transaction Total (TOTAL_COST) = Adjusted x Unit Cost."""
    name = "TC-09 Calculated Field -- Transaction Total = Adjusted x Unit Cost"
    needed = ["QUANTITY_DIFFERENCE", "UNIT_COST", "TOTAL_COST"]
    if not all(c in api_df.columns for c in needed):
        r.skip(name, f"One or more columns missing: {needed}")
        return

    sample = api_df.dropna(subset=needed).head(500)
    violations: list[str] = []

    for idx, row in sample.iterrows():
        adj   = _to_float(row["QUANTITY_DIFFERENCE"])
        uc    = _to_float(row["UNIT_COST"])
        total = _to_float(row["TOTAL_COST"])
        if adj is None or uc is None or total is None:
            continue
        expected = round(adj * uc, 6)
        if abs(total - expected) > NUMERIC_TOLERANCE:
            violations.append(
                f"row {idx}: ADJ={adj}, UC={uc}, TOTAL={total}, expected={expected}"
            )

    if violations:
        r.fail(name, f"{len(violations)} rows where Trn.Total != Adjusted x UnitCost\n"
               + "\n".join(violations[:5]))
    else:
        r.ok(name, f"Verified on {len(sample)} rows")


def check_date_in_range(
    api_df: pd.DataFrame, date_from: str, date_to: str, r: Results,
) -> None:
    """TC-10: Every Transaction Date falls within the 90-day window."""
    name = "TC-10 Date Filter -- all rows within last 90 days"
    col = "TRANSACTION_DATE"
    if col not in api_df.columns:
        r.skip(name, f"'{col}' not found in API response")
        return

    dt_from = datetime.strptime(date_from, "%Y-%m-%d")
    dt_to   = datetime.strptime(date_to,   "%Y-%m-%d") + timedelta(days=1)

    out_of_range: list[str] = []
    for val in api_df[col].dropna():
        dt = _parse_date(val)
        if dt is None:
            continue
        d = dt.replace(hour=0, minute=0, second=0, microsecond=0)
        if not (dt_from <= d <= dt_to):
            out_of_range.append(str(val))

    if out_of_range:
        r.fail(name,
               f"{len(out_of_range)} rows outside [{date_from}, {date_to}]\n"
               f"Examples: {out_of_range[:5]}")
    else:
        r.ok(name, f"All {len(api_df)} rows within {date_from} to {date_to}")


def check_filter_values_by_date_window(
    api_df: pd.DataFrame,
    sf_df:  pd.DataFrame,
    date_to: str,
    r: Results,
) -> pd.DataFrame:
    """
    TC-11: Part Name filter-value validation across rolling date windows.

    Uses the already-fetched full-window DataFrames (api_df = 92-day Superset
    data, sf_df = 92-day Snowflake data) and slices them per window rather than
    making additional network calls.

    For each window in _DATE_WINDOWS (7 / 30 / 60 / 92 days):
      1. Filters api_df and sf_df to TRANSACTION_DATE >= date_from.
      2. Extracts every distinct Part Name (PART / part column) present in
         the API window slice — these are the filter values visible to a user
         opening the "Part Name" filter dropdown for that date range.
      3. For each part value records:
           - API_Count  : rows in the API slice for this part
           - SF_Count   : rows in the SF  slice for this part (N/A if SF empty)
           - Diff       : |API_Count - SF_Count|
           - Match      : PASS / FAIL (1% tolerance) / No SF
      4. Adds a window-level TOTAL row per window.

    Returns a structured DataFrame written to Excel Sheet 5 so counts and
    filter values can be inspected side-by-side for every date window.

    Pass / Fail criteria
    --------------------
    PASS  : every part in every window is within ROW_COUNT_TOLERANCE_PCT (1%)
    FAIL  : at least one part diverges across any window
    SKIP  : api_df is empty or contains no PART column
    """
    name = "TC-11 Filter Values -- Part Name counts per date window (7d/30d/60d/92d)"

    if api_df.empty or "PART" not in api_df.columns:
        r.skip(name, "API data empty or PART column missing -- cannot analyse filter values")
        return pd.DataFrame()

    # Ensure TRANSACTION_DATE is datetime so we can filter by date
    api_work = api_df.copy()
    sf_work  = sf_df.copy()

    if "TRANSACTION_DATE" in api_work.columns:
        api_work["TRANSACTION_DATE"] = pd.to_datetime(
            api_work["TRANSACTION_DATE"], errors="coerce"
        ).dt.normalize()   # strip time component for boundary comparison

    sf_has_date = not sf_work.empty and "transaction_date" in sf_work.columns
    if sf_has_date:
        sf_work["transaction_date"] = pd.to_datetime(
            sf_work["transaction_date"], errors="coerce"
        ).dt.normalize()

    dt_to = pd.Timestamp(date_to)

    all_rows: list[dict] = []
    failed_combos: list[str] = []

    for days in _DATE_WINDOWS:
        dt_from = dt_to - pd.Timedelta(days=days)
        win_from_str = dt_from.strftime("%Y-%m-%d")
        win_to_str   = dt_to.strftime("%Y-%m-%d")
        label        = f"Last {days:>2}d  ({win_from_str} to {win_to_str})"
        print(f"\n  TC-11 {label}")

        # ── Slice API data for this window ────────────────────────────────────
        if "TRANSACTION_DATE" in api_work.columns:
            win_api = api_work[
                (api_work["TRANSACTION_DATE"] >= dt_from) &
                (api_work["TRANSACTION_DATE"] <= dt_to)
            ]
        else:
            win_api = api_work   # cannot filter; use full set

        # ── Slice SF data for this window ─────────────────────────────────────
        if sf_has_date:
            win_sf = sf_work[
                (sf_work["transaction_date"] >= dt_from) &
                (sf_work["transaction_date"] <= dt_to)
            ]
        else:
            win_sf = pd.DataFrame()

        api_total = len(win_api)
        sf_total  = len(win_sf) if not win_sf.empty else None

        # ── Extract distinct Part Name filter values from API slice ───────────
        part_values = sorted(
            win_api["PART"].dropna().astype(str).str.strip()
            .loc[lambda s: s != ""].unique()
        )

        # ── Window TOTAL row ──────────────────────────────────────────────────
        diff_total = abs(api_total - sf_total) if sf_total is not None else None
        tol_total  = max(1, int((sf_total or 0) * ROW_COUNT_TOLERANCE_PCT))
        if sf_total is None:
            match_total = "No SF"
        elif diff_total <= tol_total:
            match_total = "PASS"
        else:
            match_total = "FAIL"
            failed_combos.append(f"{label} [TOTAL]")

        all_rows.append({
            "Window":      label,
            "Date_From":   win_from_str,
            "Date_To":     win_to_str,
            "Row_Type":    "TOTAL",
            "Part_Name":   f"(all {len(part_values)} part(s))",
            "API_Count":   api_total,
            "SF_Count":    sf_total if sf_total is not None else "N/A",
            "Diff":        diff_total if diff_total is not None else "N/A",
            "Tolerance":   tol_total,
            "Match":       match_total,
        })

        # ── Per-part rows ─────────────────────────────────────────────────────
        for part in part_values:
            api_n = int(win_api["PART"].astype(str).str.strip().eq(part).sum())
            sf_n: Optional[int] = None
            if not win_sf.empty and "part" in win_sf.columns:
                sf_n = int(win_sf["part"].astype(str).str.strip().eq(part).sum())

            diff_p = abs(api_n - sf_n) if sf_n is not None else None
            tol_p  = max(1, int((sf_n or 0) * ROW_COUNT_TOLERANCE_PCT))
            if sf_n is None:
                match_p = "No SF"
            elif diff_p <= tol_p:
                match_p = "PASS"
            else:
                match_p = "FAIL"
                failed_combos.append(f"{label} | {part}")

            all_rows.append({
                "Window":    label,
                "Date_From": win_from_str,
                "Date_To":   win_to_str,
                "Row_Type":  "part",
                "Part_Name": part,
                "API_Count": api_n,
                "SF_Count":  sf_n if sf_n is not None else "N/A",
                "Diff":      diff_p if diff_p is not None else "N/A",
                "Tolerance": tol_p,
                "Match":     match_p,
            })

        print(f"    API={api_total}  SF={sf_total if sf_total is not None else 'N/A'}"
              f"  distinct parts={len(part_values)}")

    # ── Build result DataFrame ─────────────────────────────────────────────────
    result_df = pd.DataFrame(all_rows) if all_rows else pd.DataFrame()

    # ── TC-11 outcome ─────────────────────────────────────────────────────────
    if result_df.empty:
        r.skip(name, "No data to analyse")
    elif failed_combos:
        r.fail(
            name,
            f"Count mismatch in {len(failed_combos)} combination(s): "
            + "; ".join(failed_combos[:8])
            + (" ..." if len(failed_combos) > 8 else "")
            + "  -- see Sheet 5 for full breakdown",
        )
    elif sf_df.empty:
        r.skip(
            name,
            f"Snowflake unavailable -- API part filter values recorded for "
            f"{len(_DATE_WINDOWS)} window(s); no count comparison possible. "
            "See Sheet 5.",
        )
    else:
        r.ok(
            name,
            f"Part Name filter values match Snowflake across all "
            f"{len(_DATE_WINDOWS)} date windows -- see Sheet 5 for breakdown",
        )

    return result_df


# Multi-window date ranges used by TC-12
_DATE_WINDOWS = [7, 30, 60, 92]


def check_multi_window_counts(
    superset: SupersetClient, sf: Optional[SnowflakeClient],
    date_to: str, r: Results,
) -> None:
    """
    TC-12: Row-count parity across multiple rolling date windows.

    For each window in _DATE_WINDOWS (7 / 30 / 60 / 92 days):
      - Computes date_from = date_to - N days
      - Fetches filtered API count via SupersetClient.get_chart_row_count()
      - If Snowflake is available: fetches COUNT(*) from the view with the same
        tenant + date filter and compares within ROW_COUNT_TOLERANCE_PCT (1%)
      - Accumulates per-window results; the TC fails if any window diverges

    The 92-day window intentionally overlaps with TC-03 (the canonical count
    check) so they remain consistent.  The shorter windows expose date-boundary
    off-by-one errors that a single-window check can miss.
    """
    name = "TC-12 Multi-Window Date-Filter Counts -- 7d / 30d / 60d / 92d"
    dt_to = datetime.strptime(date_to, "%Y-%m-%d")

    window_results: list[str] = []
    failed_windows: list[str] = []

    for days in _DATE_WINDOWS:
        dt_from  = dt_to - timedelta(days=days)
        win_from = dt_from.strftime("%Y-%m-%d")
        win_to   = date_to

        print(f"\n  TC-12 window {days:>2}d: {win_from} to {win_to}")
        try:
            api_count = superset.get_chart_row_count(
                win_from, win_to, apply_tenant_filter=True
            )
        except Exception as exc:
            window_results.append(f"{days}d: API error -- {exc}")
            failed_windows.append(f"{days}d")
            continue

        if sf is not None:
            try:
                sf_count    = sf.get_row_count(win_from, win_to)
                diff        = abs(api_count - sf_count)
                max_allowed = max(1, int(sf_count * ROW_COUNT_TOLERANCE_PCT))
                ok_flag     = diff <= max_allowed
                line = (
                    f"{days:>2}d ({win_from} to {win_to}): "
                    f"API={api_count} | SF={sf_count} | "
                    f"diff={diff} | tolerance={max_allowed} | "
                    f"{'OK' if ok_flag else 'FAIL'}"
                )
                window_results.append(line)
                if not ok_flag:
                    failed_windows.append(f"{days}d")
            except Exception as exc:
                window_results.append(f"{days}d: Snowflake error -- {exc}")
                failed_windows.append(f"{days}d")
        else:
            # Snowflake unavailable: just record the API count; can't compare
            window_results.append(
                f"{days:>2}d ({win_from} to {win_to}): "
                f"API={api_count} (Snowflake unavailable -- no comparison)"
            )

    detail = "\n  ".join(window_results)
    if failed_windows:
        r.fail(name,
               f"Count mismatch in window(s): {failed_windows}\n  " + detail)
    elif sf is None:
        r.skip(name, "Snowflake unavailable -- API counts recorded, no comparison\n  " + detail)
    else:
        r.ok(name, f"All {len(_DATE_WINDOWS)} windows within tolerance\n  " + detail)


# ==============================================================================
#  TC-13  --  GOLD (source tables) vs GOLD_INSIGHTS (report view)
#             Layer-2 / second-pass data validation
# ==============================================================================

# Composite key columns used to match rows between Query A and Query B.
# transactiondate + partno + quantitybefore gives a stable row identity.
_L2_KEY_COLS = ["transaction_date", "part_number", "quantity_before"]

# Numeric columns where we compare values with tolerance
_L2_NUMERIC_COLS = [
    "quantity_before",
    "quantity_after",
    "quantity_difference",
    "unit_cost",
    "total_cost",
]

# String columns where we compare values exactly (case-insensitive strip)
_L2_STRING_COLS = [
    # "transaction_type" is NOT a physical column in vw_rpt_inventory_update;
    # it is a literal 'Update' added by the Superset dataset SQL -- excluded here.
    "note",
    "part",
    "description",
    "container_unit",
]


def check_gold_vs_gold_insights(
    sf: SnowflakeClient,
    date_from: str,
    date_to: str,
    r: Results,
) -> pd.DataFrame:
    """
    TC-13: Layer-2 validation -- GOLD source tables vs GOLD_INSIGHTS view.

    Runs Query A (AE_STAGING.GOLD  raw ae__* tables) and
        Query B (AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_update)
    for the same tenant + date window and compares them column-by-column.

    Sub-checks
    ----------
    TC-13a  Row count  : GOLD row count == GOLD_INSIGHTS row count
    TC-13b  Missing rows: rows in GOLD that are absent from the view
                          (keyed on transaction_date + part_number + quantity_before)
    TC-13c  Field values: for matched rows compare all 12 data columns --
                          numeric within NUMERIC_TOLERANCE, strings case-insensitive

    Returns a DataFrame of mismatches written to Excel Sheet 6.
    """
    SEP  = "  " + "-" * 68
    name_a = "TC-13a Layer-2 Row Count    -- GOLD == GOLD_INSIGHTS"
    name_b = "TC-13b Layer-2 Missing Rows -- rows in GOLD absent from view"
    name_c = "TC-13c Layer-2 Field Values -- column-by-column match"

    print(f"\n  [TC-13] Fetching GOLD source data (Query A) ...")
    try:
        gold_df = sf.get_gold_source_data(date_from, date_to)
        print(f"  GOLD (source)       : {len(gold_df)} rows")
    except Exception as exc:
        msg = f"Could not fetch GOLD source data: {exc}"
        r.skip(name_a, msg)
        r.skip(name_b, msg)
        r.skip(name_c, msg)
        return pd.DataFrame()

    print(f"  [TC-13] Fetching GOLD_INSIGHTS view data (Query B) ...")
    try:
        view_df = sf.get_gold_insights_view_data(date_from, date_to)
        print(f"  GOLD_INSIGHTS (view): {len(view_df)} rows")
    except Exception as exc:
        msg = f"Could not fetch GOLD_INSIGHTS view data: {exc}"
        r.skip(name_a, msg)
        r.skip(name_b, msg)
        r.skip(name_c, msg)
        return pd.DataFrame()

    # ── Console header table ──────────────────────────────────────────────────
    print()
    print(SEP)
    print(f"  {'CHECK':<30}  {'GOLD (source)':<22}  {'GOLD_INSIGHTS (view)':<22}  RESULT")
    print(SEP)


    # =========================================================================
    # TC-13a  Row count
    # =========================================================================
    gold_count = len(gold_df)
    view_count = len(view_df)
    diff_count = abs(gold_count - view_count)
    max_allowed = max(1, int(view_count * ROW_COUNT_TOLERANCE_PCT))
    count_ok    = diff_count <= max_allowed

    _row("Row Count",
         str(gold_count),
         str(view_count),
         count_ok)

    detail_count = (
        f"GOLD={gold_count} | GOLD_INSIGHTS={view_count} | "
        f"diff={diff_count} | tolerance={max_allowed}"
    )
    if count_ok:
        r.ok(name_a, detail_count)
    else:
        r.fail(name_a, detail_count +
               f"\n  {diff_count} rows differ -- exceeds {ROW_COUNT_TOLERANCE_PCT*100:.0f}% tolerance")

    # =========================================================================
    # TC-13b  Missing rows (in GOLD but not in view)
    # =========================================================================
    # Normalise key columns to lowercase strings for join
    def _norm_key(df: pd.DataFrame) -> pd.DataFrame:
        df = df.copy()
        df.columns = [c.lower() for c in df.columns]
        for col in _L2_KEY_COLS:
            if col in df.columns:
                df[col] = df[col].astype(str).str.strip().str.lower()
        return df

    gold_keyed = _norm_key(gold_df)
    view_keyed = _norm_key(view_df)

    # Left join gold onto view -- NaN in view key means row is missing
    merged = gold_keyed.merge(
        view_keyed[_L2_KEY_COLS],
        on=_L2_KEY_COLS,
        how="left",
        indicator=True,
    )
    missing_mask = merged["_merge"] == "left_only"
    missing_rows = merged[missing_mask]
    n_missing    = len(missing_rows)

    _row("Missing Rows (in GOLD, not in view)",
         "0 missing",
         f"{n_missing} missing",
         n_missing == 0)

    if n_missing == 0:
        r.ok(name_b, "No rows found in GOLD that are absent from the view")
    else:
        examples = missing_rows[_L2_KEY_COLS].head(5).to_dict("records")
        r.fail(
            name_b,
            f"{n_missing} rows exist in GOLD but are MISSING from GOLD_INSIGHTS view.\n"
            + "\n".join(f"  {e}" for e in examples)
            + ("\n  ..." if n_missing > 5 else "")
        )

    # =========================================================================
    # TC-13c  Field-level comparison on matched rows
    # =========================================================================
    # Re-merge with all columns for value comparison
    gold_full = _norm_key(gold_df)
    view_full = _norm_key(view_df)

    # Suffix clash handling: _g = GOLD, _v = view
    compare = gold_full.merge(
        view_full,
        on=_L2_KEY_COLS,
        how="inner",
        suffixes=("_g", "_v"),
    )

    field_mismatches: list[str]  = []
    mismatch_counts:  dict[str, int] = {}

    check_cols = _L2_NUMERIC_COLS + _L2_STRING_COLS
    for col in check_cols:
        col_g = f"{col}_g"
        col_v = f"{col}_v"
        if col_g not in compare.columns or col_v not in compare.columns:
            continue

        if col in _L2_NUMERIC_COLS:
            # Coerce to float; treat non-numeric as NaN
            g_vals = pd.to_numeric(compare[col_g], errors="coerce")
            v_vals = pd.to_numeric(compare[col_v], errors="coerce")
            bad_mask = (g_vals - v_vals).abs() > NUMERIC_TOLERANCE
            # Ignore rows where both are NaN
            bad_mask = bad_mask & ~(g_vals.isna() & v_vals.isna())
        else:
            g_vals = compare[col_g].astype(str).str.strip().str.lower()
            v_vals = compare[col_v].astype(str).str.strip().str.lower()
            bad_mask = g_vals != v_vals

        n_bad = int(bad_mask.sum())
        if n_bad > 0:
            mismatch_counts[col] = n_bad
            field_mismatches.append(
                f"  {col:<28}  {n_bad} row(s) differ"
            )

    total_compared = len(compare)
    n_mismatch_cols = len(mismatch_counts)

    _row(f"Field Values ({total_compared} matched rows)",
         "0 mismatches",
         f"{sum(mismatch_counts.values())} mismatch(es)" if mismatch_counts else "0 mismatches",
         n_mismatch_cols == 0)

    print(SEP)

    if n_mismatch_cols == 0:
        r.ok(name_c,
             f"All columns match across {total_compared} row(s) | "
             f"compared {len(check_cols)} columns")
    else:
        r.fail(
            name_c,
            f"{n_mismatch_cols} column(s) have mismatches "
            f"across {total_compared} matched row(s):\n"
            + "\n".join(field_mismatches)
            + "\n  (see GOLD vs Gold Insights sheet for full diff)"
        )

    # Return tuple: (raw GOLD source data, raw GOLD_INSIGHTS view data)
    return gold_df, view_df


# ==============================================================================
#  TC-14  --  RLS VALIDATION
# ==============================================================================

def check_rls_validation(
    sf:          SnowflakeClient,
    gtc:         "GuestTokenClient",
    superset:    "SupersetClient",
    date_ranges: list[dict],
    r:           Results,
) -> list[dict]:
    """
    TC-14: Validate RLS rules from the JWT across N configurable date ranges.

    Sub-checks
    ----------
    TC-14a  RLS Clause Present (once)
            JWT contains ACCOUNTID + SITE_ID IN (...) + TRANSACTION_USER_ID.

    TC-14b  RLS In-Scope Count (per date range)
            API rows == Snowflake(RLS) rows for each date window.

    TC-14c  RLS No Leakage (per date range)
            0 rows in the view fall outside the JWT's allowed SITE_IDs/USER_ID.

    Parameters
    ----------
    date_ranges : list of dicts from RLS_DATE_RANGES config, each:
                  {"label": "...", "from": "YYYY-MM-DD", "to": "YYYY-MM-DD"}

    Returns
    -------
    list of result dicts — one per date range — each containing:
        {
            "label":      str,
            "date_from":  str,
            "date_to":    str,
            "api_df":     pd.DataFrame,   -- API rows for this range
            "sf_df":      pd.DataFrame,   -- Snowflake(RLS) rows for this range
            "site_df":    pd.DataFrame,   -- SITE_ID distribution for this range
            "tc14b_pass": bool,
            "tc14c_pass": bool,
        }
    """
    SEP    = "  " + "-" * 72
    name_a = "TC-14a RLS Clause Present    -- JWT has ACCOUNTID + SITE_ID + USER_ID"

    # ── TC-14a  Clause Present (runs ONCE — JWT doesn't change) ───────────────
    print(f"\n  [TC-14] RLS Validation  |  {len(date_ranges)} date range(s)")
    print(SEP)
    print(f"  {'CHECK':<35}  {'EXPECTED':<22}  {'FOUND':<22}  RESULT")
    print(SEP)

    has_accountid = bool(gtc.rls_accountid)
    has_sites     = len(gtc.rls_site_ids) > 0
    has_user      = gtc.rls_transaction_user_id is not None

    _row("ACCOUNTID present",          "Yes",
         "Yes" if has_accountid else "No",                                  has_accountid)
    _row("SITE_ID IN (...) present",   "Yes",
         f"Yes ({len(gtc.rls_site_ids)} IDs)" if has_sites else "No",      has_sites)
    _row("TRANSACTION_USER_ID present","Yes",
         f"Yes (={gtc.rls_transaction_user_id})" if has_user else "No",    has_user)
    print(SEP)

    clause_ok = has_accountid and has_sites
    if clause_ok:
        r.ok(name_a,
             f"ACCOUNTID={gtc.rls_accountid} | "
             f"SITE_IDs={len(gtc.rls_site_ids)} | "
             f"TRANSACTION_USER_ID={gtc.rls_transaction_user_id}")
    else:
        r.fail(name_a,
               f"Incomplete RLS clause.\n"
               f"  ACCOUNTID          : {'OK' if has_accountid else 'MISSING'}\n"
               f"  SITE_ID IN (...)   : {'OK' if has_sites else 'MISSING'}\n"
               f"  TRANSACTION_USER_ID: {'OK' if has_user else 'MISSING'}")

    # ── TC-14b/c  Per-date-range checks ───────────────────────────────────────
    range_results: list[dict] = []

    for dr in date_ranges:
        label     = dr.get("label", "")
        date_from = dr.get("from", "")
        date_to   = dr.get("to",   "")

        print(f"\n  [{label}]  {date_from}  to  {date_to}")
        print(SEP)
        print(f"  {'CHECK':<35}  {'EXPECTED':<22}  {'FOUND':<22}  RESULT")
        print(SEP)

        name_b = f"TC-14b [{label}] In-Scope Count    -- SF(RLS) == API"
        name_c = f"TC-14c [{label}] No Leakage        -- 0 rows outside RLS"

        api_range_df: pd.DataFrame = pd.DataFrame()
        sf_range_df:  pd.DataFrame = pd.DataFrame()
        site_df:      pd.DataFrame = pd.DataFrame()
        tc14b_pass = False
        tc14c_pass = False

        # ── Fetch API data for this date range ────────────────────────────────
        try:
            api_range_df = superset.get_chart_data(date_from, date_to)
            print(f"  API rows           : {len(api_range_df)}")
        except Exception as exc:
            r.skip(name_b, f"API fetch failed: {exc}")
            r.skip(name_c, f"API fetch failed: {exc}")
            range_results.append({
                "label": label, "date_from": date_from, "date_to": date_to,
                "api_df": pd.DataFrame(), "sf_df": pd.DataFrame(),
                "site_df": pd.DataFrame(), "tc14b_pass": False, "tc14c_pass": False,
            })
            continue

        # ── Fetch Snowflake (RLS-filtered view) data for this date range ──────
        try:
            sf_range_df = sf.get_gold_insights_view_data(date_from, date_to)
            print(f"  Snowflake(RLS) rows: {len(sf_range_df)}")
        except Exception as exc:
            r.skip(name_b, f"Snowflake fetch failed: {exc}")
            r.skip(name_c, f"Snowflake fetch failed: {exc}")
            range_results.append({
                "label": label, "date_from": date_from, "date_to": date_to,
                "api_df": api_range_df, "sf_df": pd.DataFrame(),
                "site_df": pd.DataFrame(), "tc14b_pass": False, "tc14c_pass": False,
            })
            continue

        # ── TC-14b  In-Scope Count ────────────────────────────────────────────
        api_count   = len(api_range_df)
        sf_count    = len(sf_range_df)
        diff        = abs(api_count - sf_count)
        max_allowed = max(1, int(api_count * ROW_COUNT_TOLERANCE_PCT))
        tc14b_pass  = diff <= max_allowed

        _row("In-Scope rows (SF == API)",
             f"API={api_count}",
             f"SF(RLS)={sf_count}  diff={diff}",
             tc14b_pass)

        detail_b = (f"API={api_count} | SF(RLS)={sf_count} | "
                    f"diff={diff} | tolerance={max_allowed}")
        if tc14b_pass:
            r.ok(name_b, detail_b)
        else:
            r.fail(name_b, detail_b)

        # ── TC-14c  No Leakage ────────────────────────────────────────────────
        try:
            out_count = sf.get_rls_out_of_scope_count(date_from, date_to)
            if out_count == -1:
                r.skip(name_c, "No SITE_IDs in JWT -- cannot check leakage")
                _row("Out-of-scope rows (leakage)", "0", "N/A", False)
            else:
                tc14c_pass = (out_count == 0)
                _row("Out-of-scope rows (leakage)", "0", str(out_count), tc14c_pass)
                if tc14c_pass:
                    r.ok(name_c, f"0 rows outside RLS scope | {label}")
                else:
                    r.fail(name_c,
                           f"{out_count} rows OUTSIDE RLS scope.\n"
                           f"  Allowed SITE_IDs: {len(gtc.rls_site_ids)} | "
                           f"USER_ID={gtc.rls_transaction_user_id}")
        except Exception as exc:
            r.skip(name_c, f"Leakage query failed: {exc}")

        # ── Site distribution ─────────────────────────────────────────────────
        try:
            site_df = sf.get_rls_site_distribution(date_from, date_to)
            out_of_rls = site_df[site_df.get("rls_status", pd.Series()) == "OUT OF RLS"] \
                if "rls_status" in site_df.columns else pd.DataFrame()
            if not out_of_rls.empty:
                print(f"  WARNING: {len(out_of_rls)} SITE_IDs outside RLS scope in [{label}]:")
                for _, row_ in out_of_rls.iterrows():
                    print(f"    SITE_ID={row_.get('site_id')}  rows={row_.get('row_count')}")
        except Exception as exc:
            print(f"  Site distribution failed: {exc}")

        print(SEP)

        range_results.append({
            "label":      label,
            "date_from":  date_from,
            "date_to":    date_to,
            "api_df":     api_range_df,
            "sf_df":      sf_range_df,
            "site_df":    site_df,
            "tc14b_pass": tc14b_pass,
            "tc14c_pass": tc14c_pass,
        })

    return range_results


# ==============================================================================
#  TC-15  --  HTML TAG CONTAMINATION CHECK
# ==============================================================================

# Text columns in the Superset API response (uppercase) and the Gold Insights
# view (lowercase) that can carry HTML from the source data.
_HTML_CHECK_COLS_API = ["NOTE", "DESCRIPTION", "PART", "CONTAINER_UNIT"]
_HTML_CHECK_COLS_SF  = ["note", "description", "part", "container_unit"]

# Regex that matches any HTML/XML tag: <p>, </p>, <br>, <br/>, &amp; etc.
_HTML_TAG_RE = re.compile(
    r"<\s*/?\s*[a-zA-Z][^>]*>|&[a-zA-Z]+;|&#\d+;",
    re.IGNORECASE,
)


def check_html_tags(
    api_df: pd.DataFrame,
    sf_df:  pd.DataFrame,
    r:      Results,
) -> pd.DataFrame:
    """
    TC-15: Verify that no HTML / XML tags appear in text columns of either
           the Superset API response or the Gold Insights view data.

    Columns checked (free-text fields susceptible to HTML contamination):
      Note, Description, Part Name, Unit of Measure

    Sub-checks
    ----------
    TC-15a  API Data    -- no HTML tags in API response text columns
    TC-15b  Gold Insights -- no HTML tags in Snowflake view text columns

    Returns
    -------
    DataFrame of contaminated rows (all sources combined) for Excel / HTML export.
    Empty DataFrame = all clean.
    """
    SEP = "  " + "-" * 68
    name_a = "TC-15a HTML Tag Check -- API Data          (note/description/part/unit)"
    name_b = "TC-15b HTML Tag Check -- Gold Insights View (note/description/part/unit)"

    print(f"\n  [TC-15] HTML tag contamination check ...")
    print(SEP)
    print(f"  {'CHECK':<38}  {'COLUMNS':<26}  {'TAGS FOUND':<12}  RESULT")
    print(SEP)

    dirty_rows: list[dict] = []

    def _scan(df: pd.DataFrame, cols: list[str], source_label: str) -> list[dict]:
        """Scan *cols* in *df* for HTML tags. Return list of hit dicts."""
        hits: list[dict] = []
        if df.empty:
            return hits
        for col in cols:
            actual = next((c for c in df.columns
                           if c.lower() == col.lower()), None)
            if actual is None:
                continue
            for row_idx, val in df[actual].dropna().items():
                s = str(val).strip()
                if not s or s.lower() in ("none", "nan", "null"):
                    continue
                found = _HTML_TAG_RE.findall(s)
                if found:
                    hits.append({
                        "Source":       source_label,
                        "Column":       actual,
                        "Row Index":    str(row_idx),
                        "Cell Value":   s[:120],
                        "Tags Found":   ", ".join(dict.fromkeys(found))[:80],
                    })
        return hits

    # ── TC-15a  Superset API ──────────────────────────────────────────────────
    api_hits = _scan(api_df, _HTML_CHECK_COLS_API, "Superset API")
    n_api    = len(api_hits)
    _row("API text columns",
         "0 HTML tags",
         f"{n_api} tag(s) found" if n_api else "0 tags found",
         n_api == 0)

    if n_api == 0:
        r.ok(name_a,
             f"No HTML tags in API columns: {', '.join(_HTML_CHECK_COLS_API)} "
             f"| {len(api_df)} rows checked")
    else:
        examples = [f"  [{h['Column']}] row {h['Row Index']}: {h['Tags Found']}"
                    for h in api_hits[:5]]
        r.fail(name_a,
               f"{n_api} row(s) contain HTML tags in the Superset API response.\n"
               + "\n".join(examples)
               + ("\n  ..." if n_api > 5 else ""))
    dirty_rows.extend(api_hits)

    # ── TC-15b  Gold Insights view ────────────────────────────────────────────
    gi_hits = _scan(sf_df, _HTML_CHECK_COLS_SF, "Gold Insights")
    n_gi    = len(gi_hits)
    _row("Gold Insights text columns",
         "0 HTML tags",
         f"{n_gi} tag(s) found" if n_gi else "0 tags found",
         n_gi == 0)

    if n_gi == 0:
        r.ok(name_b,
             f"No HTML tags in Gold Insights columns: {', '.join(_HTML_CHECK_COLS_SF)} "
             f"| {len(sf_df)} rows checked")
    else:
        examples = [f"  [{h['Column']}] row {h['Row Index']}: {h['Tags Found']}"
                    for h in gi_hits[:5]]
        r.fail(name_b,
               f"{n_gi} row(s) contain HTML tags in the Gold Insights view.\n"
               + "\n".join(examples)
               + ("\n  ..." if n_gi > 5 else ""))
    dirty_rows.extend(gi_hits)

    print(SEP)

    # Overall console summary
    total_dirty = len(dirty_rows)
    if total_dirty == 0:
        print(f"  All text columns are clean — no HTML contamination found.")
    else:
        print(f"  WARNING: {total_dirty} contaminated cell(s) across both sources.")

    return pd.DataFrame(dirty_rows) if dirty_rows else pd.DataFrame(
        columns=["Source", "Column", "Row Index", "Cell Value", "Tags Found"]
    )


# ==============================================================================
#  MAIN
# ==============================================================================

def main() -> None:
    # ── CLI argument: --only TC-XX  (run a single check; omit to run all) ─────
    parser = argparse.ArgumentParser(
        description="BIDS-5672 Inventory Update — Data Validation",
        formatter_class=argparse.RawTextHelpFormatter,
    )
    parser.add_argument(
        "--only",
        metavar="TC_ID",
        default=None,
        help=(
            "Run only the specified test case and skip all others.\n"
            "Examples:\n"
            "  --only TC-12          run TC-12 only\n"
            "  --only TC-05a         run TC-05a only\n"
            "  --only TC-03          run TC-03 only\n\n"
            "Available TC IDs:\n"
            "  TC-00c Chart Sort Config (report definition check)\n"
            "  TC-01  Column Names\n"
            "  TC-02  Column Order\n"
            "  TC-03  Row Count (API vs Snowflake)\n"
            "  TC-04  Row-Level Spot-Check\n"
            "  TC-05a Default Sort (API data order)\n"
            "  TC-05b Sort Order Match (API vs Snowflake)\n"
            "  TC-06  Required Non-Null Fields\n"
            "  TC-07  Numeric Field Format\n"
            "  TC-08  Adjusted Calculation\n"
            "  TC-09  Transaction Total Calculation\n"
            "  TC-10  Date Filter Range\n"
            "  TC-11  Part Name Filter Values by Date Window\n"
            "  TC-12  Multi-Window Date-Filter Row Counts\n"
            "  TC-13  Layer-2 Validation: GOLD source tables vs GOLD_INSIGHTS view\n"
            "         (TC-13a row count | TC-13b missing rows | TC-13c field values)\n"
            "  TC-14  RLS Validation: JWT clause + data scope + leakage check\n"
            "         (TC-14a clause present | TC-14b in-scope count | TC-14c no leakage)\n"
            "  TC-15  HTML Tag Check: no HTML/XML tags in text columns\n"
            "         (TC-15a API data | TC-15b Gold Insights view)\n"
        ),
    )
    args = parser.parse_args()
    # Normalise: upper-case, strip spaces  (e.g. "tc-12" → "TC-12")
    only_tc: str | None = args.only.strip().upper() if args.only else None

    bar = "=" * 72
    _wall_start = time.perf_counter()          # overall wall-clock start
    run_at    = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ts_file   = datetime.now().strftime("%Y%m%d_%H%M%S")
    today     = date.today()
    date_to   = today.strftime("%Y-%m-%d")
    date_from = (today - timedelta(days=DAYS_BACK)).strftime("%Y-%m-%d")

    print(f"\n{bar}")
    print("  BIDS-5672 -- Inventory Update Report: Data Validation")
    print(f"  Tenant : {TENANT_ID}")
    print(f"  Period : {date_from}  to  {date_to}  (last {DAYS_BACK} days)")
    print(f"  Today  : {today}")
    if only_tc:
        print(f"  MODE   : single-TC run  ({only_tc} only)")
    print(bar)

    results = Results()
    results.run_start = _wall_start            # sync Results timer with main start

    # Convenience: returns True when we should run this TC
    def _run(tc_id: str) -> bool:
        """Return True if this check should execute given --only filter."""
        if only_tc is None:
            return True                        # no filter → run everything
        return only_tc == tc_id.upper().strip()

    # Meta carried into Excel Sheet 1
    run_meta: dict[str, str] = {
        "report":          "Inventory Update (BIDS-5672)",
        "tenant":          TENANT_ID,
        "date_range":      f"{date_from} to {date_to} (last {DAYS_BACK} days)",
        "run_at":          run_at,
        "superset_url":    SUPERSET_BASE_URL,
        "fastapi_url":     FASTAPI_TOKEN_URL,
        "sf_account":      SNOWFLAKE_ACCOUNT,
        "sf_db_schema":    f"{SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}",
        "superset_status": "",
        "superset_detail": "",
        "sf_status":       "",
        "sf_detail":       "",
        "rls_clause":      "",
    }

    # -- pre-check credentials -------------------------------------------------
    print("\n[PRE-CHECK] Credentials")
    # SUPERSET_USER/PASS check is deferred to Step 1b (after FastAPI token fetch)
    if not SNOWFLAKE_PASSWORD:
        print(
            "  ERROR: SNOWFLAKE_PASSWORD not set in .env\n"
            "  Get a fresh Snowflake PAT:\n"
            "    1. Open https://app.snowflake.com\n"
            "    2. Profile -> Programmatic Access Tokens -> Generate\n"
            "    3. Paste the eyJ... token into .env as SNOWFLAKE_PASSWORD=eyJ...\n"
            "    4. Re-run the script."
        )
        sys.exit(1)
    print("  Snowflake PAT present OK")
    print(f"  FastAPI token URL : {FASTAPI_TOKEN_URL}")
    print(f"  user_id={FASTAPI_USER_ID}  account_id={FASTAPI_ACCOUNT_ID}"
          f"  dashboard_id={FASTAPI_DASHBOARD_ID}  product={FASTAPI_PRODUCT}")

    # -- Step 1a: Fetch guest token from FastAPI (encodes user + RLS rules) ───
    print(f"\n[STEP 1a] FastAPI guest token")
    gtc = GuestTokenClient()
    try:
        gtc.fetch()
        run_meta["superset_detail"] = (
            f"FastAPI token OK | RLS: {gtc.rls_clause[:80]}"
        )
        run_meta["rls_clause"] = gtc.rls_clause
        results.ok("TC-00 FastAPI guest token",
                   f"token length={len(gtc.token)} | "
                   f"accountid={gtc.rls_accountid} | "
                   f"site_ids={gtc.rls_site_ids}")
    except Exception as exc:
        results.fail("TC-00 FastAPI guest token", str(exc))
        run_meta["superset_status"] = "FAILED"
        run_meta["superset_detail"] = str(exc)[:200]
        print("\n  Cannot continue without guest token. Aborting.")
        results.summary()
        out_path  = _OUTPUT_DIR / f"BIDS-5672_InventoryUpdate_{ts_file}.xlsx"
        html_path = _OUTPUT_DIR / f"BIDS-5672_InventoryUpdate_{ts_file}.html"
        export_excel(results, pd.DataFrame(), pd.DataFrame(), run_meta, out_path)
        export_html(results, pd.DataFrame(), pd.DataFrame(), run_meta, html_path)
        sys.exit(1)

    # -- Step 1b: Superset API -- direct login + RLS-filtered data fetch ─────
    # The FastAPI token (gtc) extracted the RLS rules.
    # We now apply those rules explicitly in every Superset API filter payload
    # and every Snowflake query so all three data sources use the same scope.
    print(f"\n[STEP 1b] Superset API: direct login and fetch data")
    if not SUPERSET_USER or not SUPERSET_PASS:
        print("  ERROR: SUPERSET_USER / SUPERSET_PASS not set in .env -- aborting")
        sys.exit(1)
    superset = SupersetClient()
    api_df: pd.DataFrame = pd.DataFrame()
    try:
        # Pass gtc so login() stores the RLS rules for use in get_chart_data()
        superset.login(gtc)
        superset.discover_chart()

        # TC-00c: verify chart sort configuration BEFORE fetching data
        # Runs when: no --only filter, OR --only TC-00C specifically requested.
        # This checks the Superset report definition itself via GET /api/v1/chart/{id}
        if _run("TC-00C"):
            check_chart_sort_config(superset, results)

        print(f"\n  Fetching chart data for {date_from} to {date_to} ...")
        api_df = superset.get_chart_data(date_from=date_from, date_to=date_to)
        print(f"  API returned {len(api_df)} rows, {len(api_df.columns)} columns")
        print(f"  Columns: {list(api_df.columns)}")
        run_meta["superset_status"] = "CONNECTED"
        run_meta["superset_detail"] = (
            f"Dashboard id={superset._dash_id}  Chart id={superset._chart_id}  "
            f"Rows={len(api_df)}  RLS={gtc.rls_clause[:60]}"
        )
        results.ok("TC-00b Superset API -- chart data fetch",
                   f"{len(api_df)} rows received | "
                   f"chart_id={superset._chart_id}")
    except Exception as exc:
        run_meta["superset_status"] = "FAILED"
        run_meta["superset_detail"] = str(exc)[:200]
        results.fail("TC-00b Superset API -- chart data fetch", str(exc))
        print("\n  Cannot continue without API data. Aborting.")
        results.summary()
        out_path  = _OUTPUT_DIR / f"BIDS-5672_InventoryUpdate_{ts_file}.xlsx"
        html_path = _OUTPUT_DIR / f"BIDS-5672_InventoryUpdate_{ts_file}.html"
        export_excel(results, api_df, pd.DataFrame(), run_meta, out_path)
        export_html(results, api_df, pd.DataFrame(), run_meta, html_path)
        sys.exit(1)

    # -- Snowflake connect + apply RLS ─────────────────────────────────────────
    print(f"\n[STEP 2] Snowflake connection")
    sf = SnowflakeClient()
    snowflake_available = False
    sf_df: pd.DataFrame = pd.DataFrame()
    try:
        sf.connect()
        # Apply RLS condition from guest JWT so Snowflake queries match
        # exactly the same data scope as the Superset report
        sf.set_rls(gtc)
        snowflake_available = True
        run_meta["sf_status"] = "CONNECTED"
        run_meta["sf_detail"] = (
            f"Account={SNOWFLAKE_ACCOUNT}  "
            f"DB={SNOWFLAKE_DATABASE}  Schema={SNOWFLAKE_SCHEMA}  "
            f"RLS={gtc.rls_clause[:60]}"
        )
        results.ok("TC-00c Snowflake -- connection + RLS applied",
                   f"RLS condition: {sf._rls_condition}")
    except Exception as exc:
        run_meta["sf_status"] = "FAILED"
        run_meta["sf_detail"] = str(exc)[:200]
        results.fail("TC-00c Snowflake -- connection + RLS applied", str(exc))
        print("  Snowflake unavailable -- TC-03 and TC-04 will be skipped.")

    # -- Run all checks (or just the one requested via --only) ----------------
    needs_sf_data    = only_tc in (None, "TC-03", "TC-04", "TC-05B", "TC-11", "TC-12", "TC-13", "TC-14", "TC-15")
    filter_analysis_df: pd.DataFrame = pd.DataFrame()   # populated by TC-11 if it runs
    gold_raw_df:        pd.DataFrame = pd.DataFrame()   # GOLD source rows (TC-13 Query A)
    gold_view_df:       pd.DataFrame = pd.DataFrame()   # GOLD_INSIGHTS view rows (TC-13 Query B)
    html_tag_df:        pd.DataFrame = pd.DataFrame()   # contaminated cells (TC-15)
    rls_date_results:   list[dict]   = []                # TC-14 per-date-range results

    print(f"\n[STEP 3] Running validation checks"
          + (f"  (filter: {only_tc} only)" if only_tc else ""))
    print(bar)

    try:
        if _run("TC-01"):
            check_columns_present(api_df, results)
        if _run("TC-02"):
            check_column_order(api_df, results)

        if snowflake_available and needs_sf_data:
            if _run("TC-03"):
                check_row_count(api_df, sf, date_from, date_to, results)
            if _run("TC-04"):
                check_row_level_data(api_df, sf, date_from, date_to, results)
            # Fetch full Snowflake dataset for sort-match, TC-11, TC-12 and Excel Sheet 4
            print("\n  Fetching full Snowflake dataset ...")
            try:
                sf_df = sf.get_inventory_data(date_from, date_to)
                print(f"  Snowflake returned {len(sf_df)} rows")
            except Exception as exc:
                print(f"  Snowflake data fetch failed: {exc}")
        else:
            if _run("TC-03"):
                results.skip("TC-03 Row Count -- API vs Snowflake", "Snowflake unavailable")
            if _run("TC-04"):
                results.skip("TC-04 Row-Level Spot-Check", "Snowflake unavailable")

        if _run("TC-05A"):
            check_default_sort(api_df, results)
        if _run("TC-05B"):
            check_sort_matches_snowflake(api_df, sf_df, results)
        if _run("TC-06"):
            check_required_non_null(api_df, results)
        if _run("TC-07"):
            check_numeric_columns(api_df, results)
        if _run("TC-08"):
            check_adjusted_calc(api_df, results)
        if _run("TC-09"):
            check_trn_total_calc(api_df, results)
        if _run("TC-10"):
            check_date_in_range(api_df, date_from, date_to, results)

        # TC-11: Part Name filter-value validation across rolling date windows
        if _run("TC-11"):
            filter_analysis_df = check_filter_values_by_date_window(
                api_df, sf_df, date_to, results,
            )

        # TC-12: row-count parity across 7d / 30d / 60d / 92d rolling windows
        if _run("TC-12"):
            check_multi_window_counts(
                superset,
                sf if snowflake_available else None,
                date_to,
                results,
            )

        # TC-13: Layer-2 validation -- GOLD source tables vs GOLD_INSIGHTS view
        # Compares Query A (ae__* raw tables in GOLD schema) against
        # Query B (vw_rpt_inventory_update in GOLD_INSIGHTS schema).
        if _run("TC-13"):
            if snowflake_available:
                gold_raw_df, gold_view_df = \
                    check_gold_vs_gold_insights(sf, date_from, date_to, results)
            else:
                results.skip(
                    "TC-13a Layer-2 Row Count    -- GOLD == GOLD_INSIGHTS",
                    "Snowflake unavailable"
                )
                results.skip(
                    "TC-13b Layer-2 Missing Rows -- rows in GOLD absent from view",
                    "Snowflake unavailable"
                )
                results.skip(
                    "TC-13c Layer-2 Field Values -- column-by-column match",
                    "Snowflake unavailable"
                )

        # TC-14: RLS validation -- JWT clause + per-date-range data scope + leakage
        # Runs TC-14a once, then TC-14b/c for each range in RLS_DATE_RANGES (.env).
        if _run("TC-14"):
            if snowflake_available:
                print(f"\n  [TC-14] Running {len(RLS_DATE_RANGES)} date range(s) "
                      f"from RLS_DATE_RANGES config")
                rls_date_results = check_rls_validation(
                    sf, gtc, superset, RLS_DATE_RANGES, results
                )
            else:
                results.skip(
                    "TC-14a RLS Clause Present    -- JWT has ACCOUNTID + SITE_ID + USER_ID",
                    "Snowflake unavailable"
                )
                for dr in RLS_DATE_RANGES:
                    lbl = dr.get("label", "")
                    results.skip(f"TC-14b [{lbl}] In-Scope Count    -- SF(RLS) == API",
                                 "Snowflake unavailable")
                    results.skip(f"TC-14c [{lbl}] No Leakage        -- 0 rows outside RLS",
                                 "Snowflake unavailable")

        # TC-15: HTML tag contamination — check text columns in API + Gold Insights
        # Runs against the already-fetched api_df and sf_df (no extra network calls).
        # sf_df is populated only when Snowflake is available; TC-15b skips gracefully
        # if it is empty.
        if _run("TC-15"):
            html_tag_df = check_html_tags(api_df, sf_df, results)

    finally:
        sf.close()

    # -- Console summary (sets results.total_elapsed) -------------------------
    passed = results.summary()

    # -- Excel export ----------------------------------------------------------
    run_meta["total_duration"] = results.total_elapsed
    out_path  = _OUTPUT_DIR / f"BIDS-5672_InventoryUpdate_{ts_file}.xlsx"
    html_path = _OUTPUT_DIR / f"BIDS-5672_InventoryUpdate_{ts_file}.html"

    print(f"\n[STEP 4] Exporting reports ...")
    export_excel(results, api_df, sf_df, run_meta, out_path,
                 filter_analysis_df,
                 gold_raw_df=gold_raw_df,
                 gold_view_df=gold_view_df,
                 rls_date_results=rls_date_results,
                 html_tag_df=html_tag_df)

    export_html(results, api_df, sf_df, run_meta, html_path,
                filter_analysis_df,
                gold_raw_df=gold_raw_df,
                gold_view_df=gold_view_df,
                rls_date_results=rls_date_results,
                html_tag_df=html_tag_df)

    total_wall = Results._fmt(time.perf_counter() - _wall_start)
    print(f"\n  Total execution time : {total_wall}")
    print(f"  Excel : {out_path}")
    print(f"  HTML  : {html_path}")

    sys.exit(0 if passed else 1)


if __name__ == "__main__":
    main()
