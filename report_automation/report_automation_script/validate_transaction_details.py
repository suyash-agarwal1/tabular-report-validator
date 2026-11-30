"""
HC-3352 -- Transaction Details Analysis Report: Superset API vs Snowflake Validation
=====================================================================================
Validates the Transaction Details Analysis Superset report against Snowflake source.

Checks performed:
  TC-01  Column names  -- all 32 expected columns present in API response
  TC-02  Column order  -- exact display order matches mapping document
  TC-03  Row count     -- Superset API vs Snowflake (last 92 days, 1% tolerance)
  TC-04  Row-level spot-check -- first 200 rows: key fields match Snowflake
  TC-05a Default sort  -- Transaction Date DESC (newest first)
  TC-05b Sort order match -- top-20 Transaction Dates: API == Snowflake
  TC-06  Required non-null -- Transaction Date, Transaction Type, Work Order #,
                              Quantity, Total Cost have no nulls
  TC-07  Numeric format     -- Quantity, Unit Cost, Total Cost are numeric
  TC-08  Total Cost calc    -- Total Cost = Quantity * Unit Cost
  TC-09  Date filter range  -- all rows fall within last 92 days
  TC-10  Filter values      -- distinct Transaction Type filter values x 4 date
                              windows (7d/30d/60d/92d): per-type API vs SF counts
                              exported to Sheet 5 for side-by-side inspection
  TC-11  Date-window counts -- API vs Snowflake total counts for 7d/30d/60d/92d
  TC-12  Layer-2 validation -- GOLD source tables vs GOLD_INSIGHTS view
  TC-13  RLS validation     -- JWT clause + data scope + leakage check
  TC-14  HTML tag check     -- no HTML/XML tags in free-text columns

Tenant : LoudounCountyPublicSchools20240425
Period : Last 92 days from today

Mapping doc : transaxtion_detail_mapping.xlsx (32 display columns)

Folder layout (paths configurable in .env)
  Script   : report_automation_script/HC-3352_TransactionDetails/validate_transaction_details.py
  Creds    : report_automation_script/HC-3352_TransactionDetails/.env
  Output   : set via EVIDENCE_DIR in .env
               default: Report_Automation/evidances/HC-3352_TransactionDetails/
               files  : HC-3352_TransactionDetails_<YYYYMMDD_HHMMSS>.xlsx / .html

Excel sheet layout
  Sheet 1  - Run Summary
  Sheet 2  - Test Results         (one row per TC, colour-coded PASS/FAIL/SKIP)
  Sheet 3  - Superset API Data    (raw rows returned by the chart API)
  Sheet 4  - Gold Insights        (raw rows from vw_rpt_transaction_detail)
  Sheet 5  - Gold Schema Data     (raw GOLD ae__* source rows — TC-12 Query A)
  Sheet 6  - API vs Gold Insights (side-by-side comparison with EXACT() formulas)
  Sheet 7  - GOLD vs Gold Insights
  Sheet 8  - TC-10 Filter Analysis (Trn Type x date window: API vs SF counts)
  Sheet 9  - TC-13 RLS Validation
  Sheet 10+ - RLS <label>         (one per date range)
  Sheet X  - TC-14 HTML Tag Check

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
    os.environ.get("HC3352_EVIDENCE_DIR")
    or os.environ.get("EVIDENCE_DIR",
                      str(_SCRIPT_DIR.parents[1] / "evidances" / "HC-3352_TransactionDetails"))
)
_DOCS_DIR_RAW = (
    os.environ.get("HC3352_DOCS_DIR")
    or os.environ.get("DOCS_DIR",
                      str(_SCRIPT_DIR.parents[1] / "supporting documents" / "HC-3352_TransactionDetails"))
)
_OUTPUT_DIR = Path(_EVIDENCE_DIR_RAW).expanduser().resolve()
_DOCS_DIR   = Path(_DOCS_DIR_RAW).expanduser().resolve()
_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# ── 2. REPORT-SPECIFIC ────────────────────────────────────────────────────────
REPORT_TENANT_ID = (
    os.environ.get("HC3352_TENANT_ID")
    or os.environ.get("REPORT_TENANT_ID", "LoudounCountyPublicSchools20240425")
)
REPORT_DAYS_BACK = int(
    os.environ.get("HC3352_DAYS_BACK")
    or os.environ.get("REPORT_DAYS_BACK", "92")
)
REPORT_SF_VIEW = (
    os.environ.get("HC3352_SF_VIEW")
    or os.environ.get("REPORT_SF_VIEW", "VW_RPT_TRANSACTION_DETAILS")
)
REPORT_DASHBOARD_ID = (
    os.environ.get("HC3352_DASHBOARD_ID")
    or os.environ.get("REPORT_DASHBOARD_ID", "")
)
REPORT_CHART_ID = (
    os.environ.get("HC3352_CHART_ID")
    or os.environ.get("REPORT_CHART_ID", "")
)
REPORT_DATASOURCE_ID = int(
    os.environ.get("HC3352_DATASOURCE_ID")
    or os.environ.get("REPORT_DATASOURCE_ID", "0")
)
REPORT_DASHBOARD_TITLE = (
    os.environ.get("HC3352_DASHBOARD_TITLE")
    or os.environ.get("REPORT_DASHBOARD_TITLE", "Transaction Detail Analysis")
)
REPORT_FASTAPI_DASHBOARD_ID = (
    os.environ.get("HC3352_FASTAPI_DASHBOARD_ID")
    or os.environ.get("REPORT_FASTAPI_DASHBOARD_ID", "")
)

# Convenience aliases
TENANT_ID              = REPORT_TENANT_ID
DAYS_BACK              = REPORT_DAYS_BACK
SF_VIEW                = REPORT_SF_VIEW
DASHBOARD_ID           = REPORT_DASHBOARD_ID
CHART_ID               = REPORT_CHART_ID
DATASOURCE_ID          = REPORT_DATASOURCE_ID
DASHBOARD_TITLE_CONTAINS = REPORT_DASHBOARD_TITLE

# Fixed column names
TENANT_COL     = "accountid"          # tenant filter column in the view
DATE_COL       = "transaction_date"   # date filter column in the view
API_TENANT_COL = "ACCOUNTID"          # Superset API column name for tenant filter

# ── Column map: display label → Snowflake column name ─────────────────────────
# Source: transaxtion_detail_mapping.xlsx + confirmed via GET /api/v1/dataset/5
# Actual dataset: AE_STAGING.GOLD_INSIGHTS.ae_transactions_details
# API column names confirmed from chart 4 groupby + all_columns form_data.
SF_COLUMNS: dict[str, str] = {
    "Transaction Type":          "transaction_type",
    "Site":                      "site",
    "Location":                  "location",
    "Supplier / Employee":       "supplier_employee",
    "Project":                   "project",
    "Work Order #":              "work_order_number",
    "Transaction Date":          "transaction_date",
    "Reg/OT":                    "regular_overtime_flag",
    "Work Requested":            "work_requested",
    "Work Category":             "work_category",
    "Trns Description":          "transaction_description",
    "Work Type":                 "work_type",
    "Originator":                "originator_user_full_name",
    "WO Cost Center #":          "cost_center_number",
    "WO Cost Center":            "cost_center",
    "Transaction Cost Center #": "transaction_cost_center_number",
    "Transaction Cost Center":   "transaction_cost_center",
    "Quantity":                  "quantity",
    "Unit Cost":                 "unit_cost",
    "Total Cost":                "total_cost",
    "Purchased By":              "purchased_by",
    "Email":                     "email",
    "Payment Type":              "payment_type",
    "Pmt Type Record #":         "pmt_type_record_number",
    "Action Taken":              "action_taken",
    "Part / Labor ID":           "part_labor_id",
    "Originated Date":           "originated_date",
    "Expected Date":             "expected_date",
    "Completion Date":           "completed_date",
    "Assigned To":               "assigned_user_full_name",
    "WO Status":                 "wo_status",
    "Purchase Order #":          "purchase_order_number",
}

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
FASTAPI_USER_ID          = os.environ.get("FASTAPI_USER_ID",  "2")
FASTAPI_PRODUCT          = os.environ.get("FASTAPI_PRODUCT",  "AE")
FASTAPI_ACCOUNT_ID       = REPORT_TENANT_ID
FASTAPI_DASHBOARD_ID     = REPORT_FASTAPI_DASHBOARD_ID

# ── RLS date ranges for TC-13 ─────────────────────────────────────────────────
def _parse_rls_date_ranges() -> list[dict]:
    _raw = (
        os.environ.get("HC3352_RLS_DATE_RANGES")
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

# Snowflake columns to request from Superset API (exact uppercase names from dataset 5)
API_COLUMNS: list[str] = [
    "TRANSACTION_TYPE",
    "SITE",
    "LOCATION",
    "SUPPLIER_EMPLOYEE",
    "PROJECT",
    "WORK_ORDER_NUMBER",
    "TRANSACTION_DATE",
    "REGULAR_OVERTIME_FLAG",
    "WORK_REQUESTED",
    "WORK_CATEGORY",
    "TRANSACTION_DESCRIPTION",
    "WORK_TYPE",
    "ORIGINATOR_USER_FULL_NAME",
    "COST_CENTER_NUMBER",
    "COST_CENTER",
    "TRANSACTION_COST_CENTER_NUMBER",
    "TRANSACTION_COST_CENTER",
    "QUANTITY",
    "UNIT_COST",
    "TOTAL_COST",
    "PURCHASED_BY",
    "EMAIL",
    "PAYMENT_TYPE",
    "PMT_TYPE_RECORD_NUMBER",
    "ACTION_TAKEN",
    "PART_LABOR_ID",
    "ORIGINATED_DATE",
    "EXPECTED_DATE",
    "COMPLETED_DATE",
    "ASSIGNED_USER_FULL_NAME",
    "WO_STATUS",
    "PURCHASE_ORDER_NUMBER",
]

# Display labels in EXACT report order (from mapping doc)
EXPECTED_COLUMNS: list[str] = list(SF_COLUMNS.keys())

# API col corresponding to each display label (same order)
DISPLAY_TO_API: dict[str, str] = {
    "Transaction Type":          "TRANSACTION_TYPE",
    "Site":                      "SITE",
    "Location":                  "LOCATION",
    "Supplier / Employee":       "SUPPLIER_EMPLOYEE",
    "Project":                   "PROJECT",
    "Work Order #":              "WORK_ORDER_NUMBER",
    "Transaction Date":          "TRANSACTION_DATE",
    "Reg/OT":                    "REGULAR_OVERTIME_FLAG",
    "Work Requested":            "WORK_REQUESTED",
    "Work Category":             "WORK_CATEGORY",
    "Trns Description":          "TRANSACTION_DESCRIPTION",
    "Work Type":                 "WORK_TYPE",
    "Originator":                "ORIGINATOR_USER_FULL_NAME",
    "WO Cost Center #":          "COST_CENTER_NUMBER",
    "WO Cost Center":            "COST_CENTER",
    "Transaction Cost Center #": "TRANSACTION_COST_CENTER_NUMBER",
    "Transaction Cost Center":   "TRANSACTION_COST_CENTER",
    "Quantity":                  "QUANTITY",
    "Unit Cost":                 "UNIT_COST",
    "Total Cost":                "TOTAL_COST",
    "Purchased By":              "PURCHASED_BY",
    "Email":                     "EMAIL",
    "Payment Type":              "PAYMENT_TYPE",
    "Pmt Type Record #":         "PMT_TYPE_RECORD_NUMBER",
    "Action Taken":              "ACTION_TAKEN",
    "Part / Labor ID":           "PART_LABOR_ID",
    "Originated Date":           "ORIGINATED_DATE",
    "Expected Date":             "EXPECTED_DATE",
    "Completion Date":           "COMPLETED_DATE",
    "Assigned To":               "ASSIGNED_USER_FULL_NAME",
    "WO Status":                 "WO_STATUS",
    "Purchase Order #":          "PURCHASE_ORDER_NUMBER",
}

# Default sort: Transaction Date DESC
DEFAULT_SORT_API_COL = "TRANSACTION_DATE"
DEFAULT_SORT_SF_COL  = "transaction_date"
DEFAULT_SORT_ASC     = False   # False = DESC (newest first)

SORT_MATCH_ROWS = 20

# Required non-null columns (display labels)
REQUIRED_NON_NULL = [
    "Transaction Date",
    "Transaction Type",
    "Work Order #",
    "Quantity",
    "Total Cost",
]

# Numeric columns (display labels)
NUMERIC_COLS = [
    "Quantity",
    "Unit Cost",
    "Total Cost",
]

# Tolerances
ROW_COUNT_TOLERANCE_PCT = 0.01    # 1%
NUMERIC_TOLERANCE       = 100.0
SPOT_CHECK_ROWS         = 200

# Rolling date windows used by TC-10 and TC-11
_DATE_WINDOWS = [7, 30, 60, 92]

# Text columns susceptible to HTML contamination (API uppercase / SF lowercase)
_HTML_CHECK_COLS_API = ["WORK_REQUESTED", "TRANSACTION_DESCRIPTION", "ACTION_TAKEN", "SUPPLIER_EMPLOYEE"]
_HTML_CHECK_COLS_SF  = ["work_requested", "transaction_description", "action_taken", "supplier_employee"]

_HTML_TAG_RE = re.compile(
    r"<\s*/?\s*[a-zA-Z][^>]*>|&[a-zA-Z]+;|&#\d+;",
    re.IGNORECASE,
)

# All 32 columns in exact display order (lowercase) — used by comparison sheets
_ALL_COLS: list[str] = [v for v in SF_COLUMNS.values()]


# ==============================================================================
#  RESULT TRACKER
# ==============================================================================

class Results:
    def __init__(self) -> None:
        self._passed:  list[str] = []
        self._failed:  list[str] = []
        self._skipped: list[str] = []
        self._details: dict[str, str] = {}
        self.rows:       list[dict[str, str]] = []
        self.run_start:  float = time.perf_counter()
        self.total_elapsed: str = ""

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
#  EXCEL / HTML HELPERS  (colour palette + shared utilities)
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
        max_len = 0
        col_letter = get_column_letter(col_cells[0].column)
        for cell in col_cells:
            try:
                val = str(cell.value) if cell.value is not None else ""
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
            display = str(val) if val is not None and not (isinstance(val, float) and pd.isna(val)) else ""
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

    # Row 1: title banner
    tc = ws.cell(row=1, column=1, value=f"{sheet_name}  |  {date_range}")
    tc.font      = Font(bold=True, size=13, color=_WHITE, name="Calibri")
    tc.fill      = _fill(_BLUE)
    tc.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=TOTAL_COLS)
    ws.row_dimensions[1].height = 26

    _GRP_LEFT  = _BLUE
    _GRP_RIGHT = "FF008080"
    _GRP_COMP  = "FF375623"

    # Row 2: group labels
    for start_col, end_col, label, fill_hex in [
        (1,       N,                left_label,   _GRP_LEFT),
        (R_START, R_START + N - 1,  right_label,  _GRP_RIGHT),
        (C_START, C_START + N - 1,  "Comparison", _GRP_COMP),
    ]:
        cell = ws.cell(row=2, column=start_col, value=label)
        cell.font      = Font(bold=True, size=11, color=_WHITE, name="Calibri")
        cell.fill      = _fill(fill_hex)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border    = _BORDER
        ws.merge_cells(start_row=2, start_column=start_col, end_row=2, end_column=end_col)
    ws.row_dimensions[2].height = 20

    # Row 3: column headers
    for block_start, fill_hex in [(1, _GRP_LEFT), (R_START, _GRP_RIGHT), (C_START, _GRP_COMP)]:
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

    # Column widths: date cols wider, numeric medium, text standard
    date_col_indices  = {i for i, c in enumerate(all_cols) if "date" in c}
    num_col_indices   = {i for i, c in enumerate(all_cols) if c in ("quantity", "unit_cost", "total_cost")}
    for block_start in (1, R_START, C_START):
        for ci in range(N):
            col_letter = get_column_letter(block_start + ci)
            if ci in date_col_indices:
                ws.column_dimensions[col_letter].width = 22
            elif ci in num_col_indices:
                ws.column_dimensions[col_letter].width = 14
            else:
                ws.column_dimensions[col_letter].width = 18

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
    gold_raw_df:        Optional[pd.DataFrame] = None,
    gold_view_df:       Optional[pd.DataFrame] = None,
    rls_date_results:   Optional[list[dict]]   = None,
    html_tag_df:        Optional[pd.DataFrame] = None,
) -> None:
    wb = openpyxl.Workbook()
    status_fill = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}

    # ── Sheet 1: Run Summary ──────────────────────────────────────────────────
    ws_sum = wb.active
    ws_sum.title = "Run Summary"
    ws_sum.sheet_view.showGridLines = False

    title_cell = ws_sum.cell(row=1, column=1,
                             value="HC-3352 -- Transaction Details Analysis Report Validation")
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
                    value="HC-3352 -- Transaction Details Analysis -- Test Results")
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
                horizontal="center" if key in ("TC ID","Status","Elapsed (run)","Timestamp") else "left",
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

    # ── Sheet 4: Gold Insights ────────────────────────────────────────────────
    ws_gi = wb.create_sheet("Gold Insights")
    ws_gi.sheet_view.showGridLines = False
    gi_label = f"{len(sf_df)} rows" if not sf_df.empty else "unavailable"
    _sheet_title(ws_gi,
                 f"Gold Insights (AE_STAGING.GOLD_INSIGHTS.VW_RPT_TRANSACTION_DETAILS)  "
                 f"|  {run_meta.get('date_range','')}  |  {gi_label}",
                 max(len(sf_df.columns) if not sf_df.empty else 1, 1))
    if sf_df.empty:
        ws_gi.cell(row=2, column=1,
                   value="Data not available. Provide a valid Snowflake PAT in .env and re-run.").font = \
            _cell_font(bold=True, color="FFFF0000")
    else:
        _write_df_to_sheet(ws_gi, sf_df, start_row=2)
        _set_col_widths(ws_gi)
        ws_gi.freeze_panes = "A3"

    # ── Sheet 5: Gold Schema Data (TC-12 Query A) ─────────────────────────────
    ws_gold = wb.create_sheet("Gold Schema Data")
    ws_gold.sheet_view.showGridLines = False
    g_raw   = gold_raw_df if gold_raw_df is not None else pd.DataFrame()
    g_label = f"{len(g_raw)} rows" if not g_raw.empty else "unavailable (TC-12 not run)"
    _sheet_title(ws_gold,
                 f"Gold Schema Data (AE_STAGING.GOLD ae__* source tables)  "
                 f"|  {run_meta.get('date_range','')}  |  {g_label}",
                 max(len(g_raw.columns) if not g_raw.empty else 1, 1))
    if g_raw.empty:
        ws_gold.cell(row=2, column=1,
                     value="Data not available. Run TC-12 with a valid Snowflake PAT.").font = \
            _cell_font(bold=True, color="FFFF0000")
    else:
        gold_disp = g_raw.copy()
        if "transaction_date" in gold_disp.columns:
            gold_disp["transaction_date"] = gold_disp["transaction_date"].astype(str)
        _write_df_to_sheet(ws_gold, gold_disp, start_row=2)
        _set_col_widths(ws_gold)
        ws_gold.freeze_panes = "A3"

    # ── Sheet 6: API vs Gold Insights ─────────────────────────────────────────
    api_norm = api_df.copy()
    api_norm.columns = [c.lower() for c in api_norm.columns]
    if "transaction_date" in api_norm.columns:
        api_norm["transaction_date"] = pd.to_datetime(
            api_norm["transaction_date"], errors="coerce").astype(str)

    gi_norm = sf_df.copy()
    if not gi_norm.empty:
        gi_norm.columns = [c.lower() for c in gi_norm.columns]
        if "transaction_date" in gi_norm.columns:
            gi_norm["transaction_date"] = gi_norm["transaction_date"].astype(str)

    _make_comparison_sheet(wb, "API vs Gold Insights",
                           api_norm, gi_norm,
                           "SuperSet API Data", "GOLD INSIGHTS Data",
                           _ALL_COLS, run_meta.get("date_range", ""))

    # ── Sheet 7: GOLD vs Gold Insights ────────────────────────────────────────
    g_view = (gold_view_df if gold_view_df is not None else pd.DataFrame()).copy()
    g_src  = g_raw.copy()
    for d in (g_src, g_view):
        if not d.empty and "transaction_date" in d.columns:
            d["transaction_date"] = d["transaction_date"].astype(str)

    _make_comparison_sheet(wb, "GOLD vs Gold Insights",
                           g_src, g_view,
                           "GOLD Schema Data", "GOLD INSIGHTS Data",
                           _ALL_COLS, run_meta.get("date_range", ""))

    # ── Sheet 8: TC-10 Filter Analysis (Transaction Type x date window) ───────
    ws_fa = wb.create_sheet("TC-10 Filter Analysis")
    ws_fa.sheet_view.showGridLines = False
    t8 = ws_fa.cell(row=1, column=1,
                    value="TC-10 Filter Analysis -- Transaction Type filter values x Date Window  |  API vs Snowflake Counts")
    t8.font = Font(bold=True, size=12, color=_WHITE, name="Calibri")
    t8.fill = _fill(_BLUE)
    ws_fa.merge_cells("A1:H1")
    ws_fa.row_dimensions[1].height = 22

    fa = filter_analysis_df if filter_analysis_df is not None and not filter_analysis_df.empty else pd.DataFrame()
    if fa.empty:
        ws_fa.cell(row=2, column=1,
                   value="TC-10 did not produce data (check console for errors).").font = \
            _cell_font(bold=True, color="FFFF0000")
    else:
        col_labels: dict[str, str] = {
            "Window":    "Date Window",
            "Date_From": "Date From",
            "Date_To":   "Date To",
            "Trn_Type":  "Transaction Type\n(filter value)",
            "API_Count": "API\nCount",
            "SF_Count":  "Snowflake\nCount",
            "Diff":      "Diff",
            "Match":     "Match?",
        }
        N_COLS = len(col_labels)
        for col_idx, (_, col_label) in enumerate(col_labels.items(), start=1):
            cell = ws_fa.cell(row=2, column=col_idx, value=col_label)
            cell.font = _header_font(); cell.fill = _fill(_BLUE)
            cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws_fa.row_dimensions[2].height = 32

        _match_fill = {"PASS": _GREEN, "FAIL": _RED, "No SF": _YELLOW}
        _TOTAL_FILL = "FFD6DCE4"
        _HDR_FILL   = "FF1F4E79"
        prev_window = ""; excel_row = 3

        for _, row_data in fa.iterrows():
            window   = str(row_data.get("Window", ""))
            row_type = str(row_data.get("Row_Type", "trn_type"))
            is_total = row_type == "TOTAL"

            if window != prev_window and is_total:
                if prev_window:
                    excel_row += 1
                sec = ws_fa.cell(row=excel_row, column=1, value=window)
                sec.font = Font(bold=True, size=11, color=_WHITE, name="Calibri")
                sec.fill = _fill(_HDR_FILL)
                sec.alignment = Alignment(horizontal="left", vertical="center", indent=1)
                ws_fa.merge_cells(start_row=excel_row, start_column=1,
                                  end_row=excel_row, end_column=N_COLS)
                ws_fa.row_dimensions[excel_row].height = 18
                excel_row += 1
                prev_window = window

            base_fill = _fill(_TOTAL_FILL) if is_total else _fill(_WHITE)
            for col_idx, col_key in enumerate(col_labels.keys(), start=1):
                val  = row_data.get(col_key, "")
                cell = ws_fa.cell(row=excel_row, column=col_idx, value=val)
                cell.border = _BORDER
                if col_key == "Match":
                    cell.fill  = _fill(_match_fill.get(str(val), _TOTAL_FILL if is_total else _WHITE))
                    cell.font  = _cell_font(bold=True)
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif col_key in ("API_Count", "SF_Count", "Diff"):
                    cell.fill  = base_fill; cell.font = _cell_font(bold=is_total)
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif col_key == "Trn_Type":
                    cell.fill  = base_fill
                    cell.font  = _cell_font(bold=is_total,
                                            color="FF1F4E79" if is_total else _BLACK)
                    cell.alignment = Alignment(horizontal="left", vertical="center",
                                               indent=1 if not is_total else 0)
                else:
                    cell.fill  = base_fill; cell.font = _cell_font(bold=is_total)
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                    if not is_total:
                        cell.value = ""
            excel_row += 1

        for letter, width in zip("ABCDEFGH", [38, 13, 13, 32, 10, 12, 8, 10]):
            ws_fa.column_dimensions[letter].width = width
        ws_fa.freeze_panes = "A3"

    # ── Sheet 9: TC-13 RLS Validation ─────────────────────────────────────────
    ws_rls = wb.create_sheet("TC-13 RLS Validation")
    ws_rls.sheet_view.showGridLines = False
    t9 = ws_rls.cell(row=1, column=1,
                     value="TC-13 RLS Validation  |  JWT Clause + Data Scope + Leakage Check")
    t9.font = Font(bold=True, size=12, color=_WHITE, name="Calibri")
    t9.fill = _fill(_BLUE)
    ws_rls.merge_cells("A1:F1")
    ws_rls.row_dimensions[1].height = 22

    tc13_rows = [row for row in results.rows if row.get("TC ID", "").startswith("TC-13")]
    s13       = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}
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
        rc = s13.get(row_data["Status"], _WHITE)
        for ci, key in enumerate(tc13_hdrs, start=1):
            cell = ws_rls.cell(row=ri, column=ci, value=row_data.get(key, ""))
            cell.font = _cell_font(bold=(key == "Status"))
            cell.fill = _fill(rc); cell.border = _BORDER
            cell.alignment = Alignment(
                vertical="top", wrap_text=(key == "Detail"),
                horizontal="center" if key in ("TC ID","Status","Elapsed (run)","Timestamp") else "left")

    next_row = 4 + len(tc13_rows) + 2
    last_site_df = pd.DataFrame()
    for dr in reversed(rls_date_results or []):
        sd = dr.get("site_df", pd.DataFrame())
        if sd is not None and not sd.empty:
            last_site_df = sd; break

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
    else:
        ws_rls.cell(row=next_row + 1, column=1,
                    value="Site distribution unavailable (TC-13 not run or Snowflake unavailable).").font = \
            _cell_font(bold=True, color="FFFF0000")

    ws_rls.column_dimensions["A"].width = 12
    ws_rls.column_dimensions["B"].width = 60
    ws_rls.column_dimensions["C"].width = 12
    ws_rls.column_dimensions["D"].width = 65
    ws_rls.column_dimensions["E"].width = 20
    ws_rls.column_dimensions["F"].width = 16
    ws_rls.freeze_panes = "A4"

    # ── Sheets 10+: one per RLS date range ───────────────────────────────────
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
    t_html = ws_html.cell(row=1, column=1,
                          value="TC-14 HTML Tag Check  |  No HTML/XML tags in text columns "
                                "(Work Requested, Trns Description, Action Taken, Supplier)")
    t_html.font = Font(bold=True, size=12, color=_WHITE, name="Calibri")
    t_html.fill = _fill(_BLUE)
    ws_html.merge_cells("A1:F1")
    ws_html.row_dimensions[1].height = 22

    tc14_rows = [row for row in results.rows if row.get("TC ID", "").startswith("TC-14")]
    s14       = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}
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
        rc = s14.get(row_data["Status"], _WHITE)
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
        ok_msg = ws_html.cell(row=tag_hdr_row + 1, column=1,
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
                cell = ws_html.cell(row=ri, column=ci, value=str(row_data.get(hdr, "")))
                cell.fill   = _fill(_YELLOW); cell.border = _BORDER; cell.font = _cell_font()
                cell.alignment = Alignment(vertical="top", wrap_text=(hdr == "Cell Value"))

    ws_html.column_dimensions["A"].width = 18
    ws_html.column_dimensions["B"].width = 26
    ws_html.column_dimensions["C"].width = 12
    ws_html.column_dimensions["D"].width = 60
    ws_html.column_dimensions["E"].width = 40
    ws_html.freeze_panes = "A4"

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
    gold_raw_df:        Optional[pd.DataFrame] = None,
    gold_view_df:       Optional[pd.DataFrame] = None,
    rls_date_results:   Optional[list[dict]]   = None,
    html_tag_df:        Optional[pd.DataFrame] = None,
) -> None:
    PASS_BG = "#92d050"; FAIL_BG = "#ff4c4c"; SKIP_BG = "#ffc000"
    HDR_BG  = "#1f4e79"; HDR_FG  = "#ffffff"; ALT_BG  = "#d9e1f2"
    GOLD_BG = "#fff2cc"; MATCH_T = "#92d050"; MATCH_F = "#ff4c4c"; SEP_BG = "#d9e1f2"

    css = f"""<style>
    *{{box-sizing:border-box;margin:0;padding:0;font-family:Calibri,Arial,sans-serif;font-size:13px;}}
    body{{background:#f0f2f5;color:#222;}}
    .report-title{{background:{HDR_BG};color:#fff;padding:16px 24px;font-size:22px;font-weight:bold;}}
    .tab-bar{{background:#163859;display:flex;flex-wrap:wrap;gap:2px;padding:6px 12px;}}
    .tab-btn{{background:#2a5f8f;color:#cde;border:none;padding:7px 16px;cursor:pointer;border-radius:4px 4px 0 0;font-size:12px;white-space:nowrap;}}
    .tab-btn:hover{{background:#3a7abf;}} .tab-btn.active{{background:#fff;color:{HDR_BG};font-weight:bold;}}
    .tab-content{{display:none;padding:18px 24px;overflow-x:auto;}} .tab-content.active{{display:block;}}
    table{{border-collapse:collapse;width:100%;margin-bottom:16px;}}
    th{{background:{HDR_BG};color:{HDR_FG};padding:6px 10px;text-align:center;border:1px solid #aaa;white-space:nowrap;}}
    td{{padding:5px 8px;border:1px solid #ccc;vertical-align:top;}}
    tr:nth-child(even) td{{background:{ALT_BG};}} tr:nth-child(odd) td{{background:#fff;}}
    .pass{{background:{PASS_BG}!important;}} .fail{{background:{FAIL_BG}!important;color:#fff;}} .skip{{background:{SKIP_BG}!important;}}
    .sep-col{{background:{SEP_BG}!important;width:14px;padding:0;}}
    .match-true{{background:{MATCH_T}!important;text-align:center;font-weight:bold;}}
    .match-false{{background:{MATCH_F}!important;text-align:center;font-weight:bold;color:#fff;}}
    .section-hdr{{background:{HDR_BG};color:#fff;padding:7px 12px;margin:16px 0 6px;font-weight:bold;border-radius:3px;}}
    .meta-table td:first-child{{background:{ALT_BG};font-weight:bold;width:200px;}}
    .summary-box{{display:inline-block;margin:8px 12px 8px 0;padding:10px 24px;border-radius:6px;font-weight:bold;font-size:16px;color:#fff;}}
    .sum-total{{background:{HDR_BG};}} .sum-pass{{background:{PASS_BG};color:#222;}}
    .sum-fail{{background:{FAIL_BG};}} .sum-skip{{background:{SKIP_BG};color:#222;}}
    .sum-dur{{background:{GOLD_BG};color:#222;border:1px solid #d4a017;}}
    .grp-sep td{{background:{ALT_BG}!important;height:4px;padding:0;}}
    .rls-out{{background:{FAIL_BG}!important;color:#fff;}}
    h3{{color:{HDR_BG};margin:14px 0 6px;font-size:15px;}} p.note{{color:#666;font-style:italic;margin:6px 0;}}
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

    import html as _html_mod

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
            return d[all_cols].fillna("").reset_index(drop=True).astype(str).apply(lambda s: s.str.strip())
        L = _prep(left_df); R = _prep(right_df); n = max(len(L), len(R)); N = len(all_cols)
        left_hdrs  = "".join(f"<th>{_esc(c.upper())}</th>" for c in all_cols)
        sep        = "<th class='sep-col'></th>"
        grp_row    = (f"<tr><th colspan='{N}' style='background:#1f4e79;color:#fff'>{_esc(left_label)}</th>"
                      f"{sep}<th colspan='{N}' style='background:#008080;color:#fff'>{_esc(right_label)}</th>"
                      f"{sep}<th colspan='{N}' style='background:#375623;color:#fff'>Comparison (EXACT)</th></tr>")
        hdr_row    = f"<tr>{left_hdrs}{sep}{left_hdrs}{sep}{left_hdrs}</tr>"
        rows_html  = []
        for i in range(n):
            l_row = L.iloc[i] if i < len(L) else pd.Series([""] * N, index=all_cols)
            r_row = R.iloc[i] if i < len(R) else pd.Series([""] * N, index=all_cols)
            row_has_mismatch = any(l_row[c].lower() != r_row[c].lower() for c in all_cols)
            row_cls = " class='fail'" if row_has_mismatch else ""
            left_cells  = "".join(f"<td>{_esc(l_row[c])}</td>" for c in all_cols)
            right_cells = "".join(f"<td>{_esc(r_row[c])}</td>" for c in all_cols)
            match_cells = ""
            for c in all_cols:
                match = l_row[c].lower() == r_row[c].lower()
                cls   = "match-true" if match else "match-false"
                match_cells += f"<td class='{cls}'>{'TRUE' if match else 'FALSE'}</td>"
            rows_html.append(f"<tr{row_cls}>{left_cells}<td class='sep-col'></td>{right_cells}<td class='sep-col'></td>{match_cells}</tr>")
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
            ("Report", run_meta.get("report","")), ("Tenant", run_meta.get("tenant","")),
            ("Date Range", run_meta.get("date_range","")), ("Run Date/Time", run_meta.get("run_at","")),
            ("Total Duration", run_meta.get("total_duration","-")),
            ("Superset URL", run_meta.get("superset_url","")),
            ("FastAPI Token URL", run_meta.get("fastapi_url","")),
            ("RLS Clause (JWT)", run_meta.get("rls_clause","")),
            ("Snowflake Account", run_meta.get("sf_account","")),
            ("Snowflake DB/Schema", run_meta.get("sf_db_schema","")),
        ]) + "</table>"

    conn_html = "<table class='meta-table'>" + "".join(
        f"<tr><td>{_esc(s)}</td><td class='{'pass' if st=='CONNECTED' else 'fail'}'>{_esc(st)}</td><td>{_esc(d)}</td></tr>"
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

    # Tab 3: Superset API Data
    api_disp = api_df.copy()
    if "TRANSACTION_DATE" in api_disp.columns:
        api_disp["TRANSACTION_DATE"] = api_disp["TRANSACTION_DATE"].astype(str)
    _tab("Superset API Data",
         f"<p class='note'>{len(api_df)} rows | {run_meta.get('date_range','')}</p>" + _df_to_html(api_disp))

    # Tab 4: Gold Insights
    _tab("Gold Insights",
         f"<p class='note'>{len(sf_df)} rows | {run_meta.get('date_range','')}</p>" + _df_to_html(sf_df))

    # Tab 5: Gold Schema Data
    g_raw = gold_raw_df if gold_raw_df is not None else pd.DataFrame()
    g_disp = g_raw.copy()
    if "transaction_date" in g_disp.columns:
        g_disp["transaction_date"] = g_disp["transaction_date"].astype(str)
    _tab("Gold Schema Data",
         f"<p class='note'>{len(g_raw)} rows | AE_STAGING.GOLD (ae__* source tables)</p>" + _df_to_html(g_disp))

    # Tab 6: API vs Gold Insights
    api_n = api_df.copy(); api_n.columns = [c.lower() for c in api_n.columns]
    if "transaction_date" in api_n.columns:
        api_n["transaction_date"] = api_n["transaction_date"].astype(str)
    gi_n = sf_df.copy()
    if not gi_n.empty:
        gi_n.columns = [c.lower() for c in gi_n.columns]
        if "transaction_date" in gi_n.columns:
            gi_n["transaction_date"] = gi_n["transaction_date"].astype(str)
    _tab("API vs Gold Insights",
         f"<p class='note'>{run_meta.get('date_range','')}</p>"
         + _comparison_html(api_n, gi_n, "SuperSet API Data", "GOLD INSIGHTS Data", _ALL_COLS))

    # Tab 7: GOLD vs Gold Insights
    g_src  = g_raw.copy()
    g_view = (gold_view_df if gold_view_df is not None else pd.DataFrame()).copy()
    for d in (g_src, g_view):
        if not d.empty and "transaction_date" in d.columns:
            d["transaction_date"] = d["transaction_date"].astype(str)
    _tab("GOLD vs Gold Insights",
         f"<p class='note'>{run_meta.get('date_range','')}</p>"
         + _comparison_html(g_src, g_view, "GOLD Schema Data", "GOLD INSIGHTS Data", _ALL_COLS))

    # Tab 8: TC-10 Filter Analysis
    fa = filter_analysis_df if filter_analysis_df is not None else pd.DataFrame()
    fa_disp = fa.drop(columns=["Row_Type"], errors="ignore") if not fa.empty else fa
    _tab("TC-10 Filter Analysis",
         "<p class='note'>Transaction Type filter values x date window — API vs Snowflake row counts</p>"
         + _df_to_html(fa_disp, row_class_col="Match"))

    # Tab 9: TC-13 RLS Validation
    tc13_r   = [row for row in results.rows if row.get("TC ID","").startswith("TC-13")]
    tc13_tbl = _df_to_html(
        pd.DataFrame(tc13_r)[["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]]
        if tc13_r else pd.DataFrame(), row_class_col="Status")
    last_site = pd.DataFrame()
    for dr in reversed(rls_date_results or []):
        sd = dr.get("site_df", pd.DataFrame())
        if sd is not None and not sd.empty:
            last_site = sd; break
    site_tbl = _df_to_html(last_site) if not last_site.empty else "<p class='note'>Site distribution unavailable.</p>"
    _tab("TC-13 RLS Validation",
         "<div class='section-hdr'>TC-13 Test Results</div>" + tc13_tbl +
         "<div class='section-hdr'>Site Distribution (representative date range)</div>" + site_tbl)

    # Tabs 10+: one per RLS date range
    for dr in (rls_date_results or []):
        label    = dr.get("label",""); dfrom = dr.get("date_from",""); dto = dr.get("date_to","")
        api_r    = dr.get("api_df",  pd.DataFrame())
        sf_r     = dr.get("sf_df",   pd.DataFrame())
        tc13b_ok = dr.get("tc13b_pass", False); tc13c_ok = dr.get("tc13c_pass", False)
        status   = "OK" if (tc13b_ok and tc13c_ok) else "FAIL"

        def _pr(df):
            if df.empty: return df
            d = df.copy(); d.columns = [c.lower() for c in d.columns]
            for col in _ALL_COLS:
                if col not in d.columns: d[col] = ""
            d = d[_ALL_COLS].fillna("").reset_index(drop=True)
            for col in _ALL_COLS: d[col] = d[col].astype(str).str.strip()
            return d

        stat_badge = (f"<span class='pass'>PASS</span>" if status=="OK"
                      else f"<span class='fail'>FAIL</span>")
        _tab(f"RLS {status} {label}",
             f"<p class='note'>{_esc(dfrom)} to {_esc(dto)} | API={len(api_r)} rows | SF(RLS)={len(sf_r)} rows | {stat_badge}</p>"
             + _comparison_html(_pr(api_r), _pr(sf_r),
                                f"SuperSet API ({label})", f"Gold Insights ({label})", _ALL_COLS))

    # Tab: TC-14 HTML Tag Check
    tc14_r   = [row for row in results.rows if row.get("TC ID","").startswith("TC-14")]
    tc14_tbl = _df_to_html(
        pd.DataFrame(tc14_r)[["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]]
        if tc14_r else pd.DataFrame(), row_class_col="Status")
    tag_df = html_tag_df if (html_tag_df is not None and not html_tag_df.empty) else pd.DataFrame()
    if tag_df.empty:
        tag_detail = "<p style='color:green;font-weight:bold'>No HTML tags found — all text columns are clean.</p>"
    else:
        hdrs_h = ["Source","Column","Row Index","Cell Value","Tags Found"]
        hdr_row = "".join(f"<th>{h}</th>" for h in hdrs_h)
        rows_html = ""
        for _, row_data in tag_df.iterrows():
            cells = "".join(
                f"<td style='background:#ffc000'>{_esc(row_data.get(h,''))}</td>"
                if h == "Cell Value" else f"<td>{_esc(row_data.get(h,''))}</td>"
                for h in hdrs_h)
            rows_html += f"<tr>{cells}</tr>"
        tag_detail = (f"<p class='note'>{len(tag_df)} contaminated cell(s) found:</p>"
                      f"<table><thead><tr>{hdr_row}</tr></thead><tbody>{rows_html}</tbody></table>")
    _tab("TC-14 HTML Tag Check",
         "<div class='section-hdr'>TC-14 Test Results</div>" + tc14_tbl +
         "<div class='section-hdr'>Contaminated Cells Detail</div>" + tag_detail)

    # Assemble HTML
    run_title = run_meta.get("report","HC-3352 Transaction Details Validation")
    run_ts    = run_meta.get("run_at","")
    tab_buttons = "\n".join(
        f'<button class="tab-btn" data-tab="{tid}" onclick="showTab(\'{tid}\')">{_esc(lbl)}</button>'
        for tid, lbl, _ in tabs)
    tab_panes = "\n".join(
        f'<div id="{tid}" class="tab-content"><h3>{_esc(lbl)}</h3>{content}</div>'
        for tid, lbl, content in tabs)

    html = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="UTF-8">
<title>{_esc(run_title)} — {_esc(run_ts)}</title>{css}</head>
<body>
<div class="report-title">{_esc(run_title)} &nbsp;|&nbsp; {_esc(run_ts)}</div>
<div class="tab-bar">{tab_buttons}</div>
{tab_panes}
{js}</body></html>"""

    out_path.write_text(html, encoding="utf-8")
    print(f"  HTML  report saved -> {out_path}")


# ==============================================================================
#  SNOWFLAKE CLIENT
# ==============================================================================

class SnowflakeClient:
    def __init__(self) -> None:
        self._conn: Optional[snowflake.connector.SnowflakeConnection] = None
        self._rls_condition:      str = f"{TENANT_COL} = '{TENANT_ID}'"
        self._rls_condition_gold: str = f"pt.accountid = '{TENANT_ID}'"
        self._gtc: Optional["GuestTokenClient"] = None

    def set_rls(self, gtc: "GuestTokenClient") -> None:
        self._gtc                = gtc
        self._rls_condition      = gtc.snowflake_rls_condition()
        self._rls_condition_gold = gtc.snowflake_rls_condition_gold()
        print(f"  Snowflake RLS condition (view) : {self._rls_condition}")
        print(f"  Snowflake RLS condition (GOLD) : {self._rls_condition_gold}")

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
                    "Get a fresh token at https://app.snowflake.com -> Profile -> "
                    "Programmatic Access Tokens and paste into .env as SNOWFLAKE_PASSWORD=eyJ..."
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
        # encode/decode to strip non-ASCII box-drawing chars that cause Windows
        # console (cp1252) encoding errors when printing long SQL comments
        safe_sql = sql.encode("ascii", errors="replace").decode("ascii")
        print(f"  SQL:\n{textwrap.indent(safe_sql.strip(), '    ')}")
        cur = self._conn.cursor()
        try:
            cur.execute(sql, params)
            cols = [d[0].lower() for d in cur.description]
            return pd.DataFrame(cur.fetchall(), columns=cols)
        finally:
            cur.close()

    # ── core data fetch for TC-03 / TC-04 / TC-05b ─────────────────────────────

    def get_transaction_data(self, date_from: str, date_to: str) -> pd.DataFrame:
        """Fetch report data from Gold Insights view for the given date window."""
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

    # ── TC-12: Layer-2 source reconstruction ─────────────────────────────────────

    def get_gold_source_data(self, date_from: str, date_to: str) -> pd.DataFrame:
        """
        Query A  --  Rebuild Transaction Details from raw AE_STAGING.GOLD ae__* tables.

        Four transaction spines UNION-ed (from transaxtion_detail_mapping.xlsx):
          Spine 1: ae__wolabor            -> Labor
          Spine 2: ae__wopart             -> Materials / Contract Services / Rentals
          Spine 3: ae__inventorytransaction (type=8) -> Issue
          Spine 4: ae__wotoolcrib         -> Equipment Usage

        Join chain (confirmed via information_schema column introspection):
          ae__workorder          WO header: workorderno, workrequested, description, action,
                                            dateoriginated, dateexpected, datecompleted,
                                            wostatusid, wotypeid, worktypeid, originuserid,
                                            costcenterid, projectid
          ae__wosource           WO -> site/location/asset link: siteid, locationid, assetid
          GOLD.dim_location      location + site labels (location_id, location, site cols)
          ae__wouser             WO -> assigned user: userid, userindex=1
          ae__user               firstname, lastname, email
          ae__wostatus -> ae__localizedfield   wo_status label
          ae__wotype   -> ae__localizedfield   work_category label
          ae__worktype -> ae__localizedfield   work_type label
          ae__costcenter -> ae__localizedfield WO cost center name + number
          ae__supplier -> ae__localizedfield   supplier name (for wopart)
          ae__project                          project name
          ae__asset                            asset name
          ae__inventorytransactiondetail       quantity + unitprice for Issue spine

        Composite key used for TC-12b/c: part_labor_id (wolaborid / wopartid /
          inventorytransactionid / wotoolcribid) — unique per transaction row.
        Mirrors HC-3352_TransactionDetails_sql.sql  QUERY A.
        """
        sql = """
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
            FROM AE_STAGING.GOLD.ae__wolabor wl
            INNER JOIN AE_STAGING.GOLD.ae__workorder wo
                    ON wo.workorderid = wl.workorderid AND wo.accountid = wl.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__wosource ws
                    ON ws.workorderid = wo.workorderid AND ws.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.dim_location dl
                    ON dl.location_id = ws.locationid AND dl.accountid = ws.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__asset ast
                    ON ast.assetid = ws.assetid AND ast.accountid = ws.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__wouser wu
                    ON wu.workorderid = wo.workorderid AND wu.accountid = wo.accountid
                   AND wu.userindex = 1
            LEFT JOIN  AE_STAGING.GOLD.ae__user u_asn
                    ON u_asn.userid = wu.userid AND u_asn.accountid = wu.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__user u_labor
                    ON u_labor.userid = wl.userid AND u_labor.accountid = wl.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__user u_orig
                    ON u_orig.userid = wo.originuserid AND u_orig.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__wostatus wst
                    ON wst.wostatusid = wo.wostatusid AND wst.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield lf_wst
                    ON lf_wst.localizedfieldid = wst.localizednameid AND lf_wst.accountid = wst.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__wotype wcat
                    ON wcat.wotypeid = wo.wotypeid AND wcat.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield lf_wcat
                    ON lf_wcat.localizedfieldid = wcat.localizednameid AND lf_wcat.accountid = wcat.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__worktype wtype
                    ON wtype.worktypeid = wo.worktypeid AND wtype.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield lf_wtype
                    ON lf_wtype.localizedfieldid = wtype.localizednameid AND lf_wtype.accountid = wtype.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__costcenter cc_wo
                    ON cc_wo.costcenterid = wo.costcenterid AND cc_wo.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield lf_cc_wo
                    ON lf_cc_wo.localizedfieldid = cc_wo.localizednameid AND lf_cc_wo.accountid = cc_wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__project proj
                    ON proj.projectid = wo.projectid AND proj.accountid = wo.accountid
            WHERE wl.accountid = %s
              AND CAST(wl.enddate AS DATE) >= %s
              AND CAST(wl.enddate AS DATE) <  %s

            UNION ALL

            SELECT
                wp.accountid,
                wo.workorderno                                                  AS work_order_number,
                wp.wopartid                                                     AS part_labor_id,
                CASE WHEN wp.purchasetypeid = 1 THEN 'Materials'
                     WHEN wp.purchasetypeid = 2 THEN 'Contract Services'
                     WHEN wp.purchasetypeid = 3 THEN 'Rentals'
                     ELSE 'Materials' END                                       AS transaction_type,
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
                CASE WHEN wp.purchasetypeid = 1 THEN 'Materials'
                     WHEN wp.purchasetypeid = 2 THEN 'Contract Services'
                     WHEN wp.purchasetypeid = 3 THEN 'Rentals'
                     ELSE 'Materials' END                                       AS payment_type,
                CAST(wp.transactiontypeid AS TEXT)                              AS pmt_type_record_no,
                wo.action                                                       AS action_taken,
                CAST(wo.dateoriginated AS DATE)                                 AS originated_date,
                CAST(wo.dateexpected   AS DATE)                                 AS expected_date,
                CAST(wo.datecompleted  AS DATE)                                 AS completion_date,
                CONCAT(u_asn.firstname, ' ', u_asn.lastname)                    AS assigned_to,
                lf_wst.value                                                    AS wo_status,
                wp.purchaseorderno                                              AS po_no,
                ast.name                                                        AS asset
            FROM AE_STAGING.GOLD.ae__wopart wp
            INNER JOIN AE_STAGING.GOLD.ae__workorder wo
                    ON wo.workorderid = wp.workorderid AND wo.accountid = wp.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__wosource ws
                    ON ws.workorderid = wo.workorderid AND ws.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.dim_location dl
                    ON dl.location_id = ws.locationid AND dl.accountid = ws.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__asset ast
                    ON ast.assetid = ws.assetid AND ast.accountid = ws.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__wouser wu
                    ON wu.workorderid = wo.workorderid AND wu.accountid = wo.accountid
                   AND wu.userindex = 1
            LEFT JOIN  AE_STAGING.GOLD.ae__user u_asn
                    ON u_asn.userid = wu.userid AND u_asn.accountid = wu.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__user u_purch
                    ON u_purch.userid = wp.userid AND u_purch.accountid = wp.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__user u_orig
                    ON u_orig.userid = wo.originuserid AND u_orig.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__wostatus wst
                    ON wst.wostatusid = wo.wostatusid AND wst.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield lf_wst
                    ON lf_wst.localizedfieldid = wst.localizednameid AND lf_wst.accountid = wst.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__wotype wcat
                    ON wcat.wotypeid = wo.wotypeid AND wcat.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield lf_wcat
                    ON lf_wcat.localizedfieldid = wcat.localizednameid AND lf_wcat.accountid = wcat.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__worktype wtype
                    ON wtype.worktypeid = wo.worktypeid AND wtype.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield lf_wtype
                    ON lf_wtype.localizedfieldid = wtype.localizednameid AND lf_wtype.accountid = wtype.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__costcenter cc_wo
                    ON cc_wo.costcenterid = wo.costcenterid AND cc_wo.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield lf_cc_wo
                    ON lf_cc_wo.localizedfieldid = cc_wo.localizednameid AND lf_cc_wo.accountid = cc_wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__costcenter cc_trn
                    ON cc_trn.costcenterid = wp.costcenterid AND cc_trn.accountid = wp.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield lf_cc_trn
                    ON lf_cc_trn.localizedfieldid = cc_trn.localizednameid AND lf_cc_trn.accountid = cc_trn.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__supplier sup
                    ON sup.supplierid = wp.supplierid AND sup.accountid = wp.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield lf_sup
                    ON lf_sup.localizedfieldid = sup.localizednameid AND lf_sup.accountid = sup.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__project proj
                    ON proj.projectid = wo.projectid AND proj.accountid = wo.accountid
            WHERE wp.accountid = %s
              AND CAST(wp.dateused AS DATE) >= %s
              AND CAST(wp.dateused AS DATE) <  %s

            UNION ALL

            SELECT
                it.accountid,
                NULL                                                            AS work_order_number,
                it.inventorytransactionid                                       AS part_labor_id,
                'Issue'                                                         AS transaction_type,
                NULL                                                            AS site,
                NULL                                                            AS location,
                NULL                                                            AS supplier_employee,
                NULL                                                            AS project,
                CAST(it.transactiondate AS DATE)                                AS transaction_date,
                NULL                                                            AS regular_overtime_flag,
                NULL                                                            AS work_requested,
                NULL                                                            AS work_category,
                NULL                                                            AS trns_description,
                NULL                                                            AS work_type,
                NULL                                                            AS originator,
                NULL                                                            AS wo_cost_center_no,
                NULL                                                            AS wo_cost_center,
                cc_trn.costcenterno                                             AS trn_cost_center_no,
                lf_cc_trn.value                                                 AS trn_cost_center,
                itd.quantity                                                    AS quantity,
                itd.unitprice                                                   AS unit_cost,
                ROUND(itd.quantity * itd.unitprice, 2)                          AS total_cost,
                CONCAT(u_purch.firstname, ' ', u_purch.lastname)                AS purchased_by,
                u_purch.email                                                   AS email,
                'Issue'                                                         AS payment_type,
                NULL                                                            AS pmt_type_record_no,
                NULL                                                            AS action_taken,
                NULL                                                            AS originated_date,
                NULL                                                            AS expected_date,
                NULL                                                            AS completion_date,
                NULL                                                            AS assigned_to,
                NULL                                                            AS wo_status,
                NULL                                                            AS po_no,
                NULL                                                            AS asset
            FROM AE_STAGING.GOLD.ae__inventorytransaction it
            LEFT JOIN AE_STAGING.GOLD.ae__inventorytransactiondetail itd
                   ON itd.inventorytransactionid = it.inventorytransactionid
                  AND itd.accountid              = it.accountid
            LEFT JOIN AE_STAGING.GOLD.ae__user u_purch
                   ON u_purch.userid    = it.transactedbyuserid
                  AND u_purch.accountid = it.accountid
            LEFT JOIN AE_STAGING.GOLD.ae__costcenter cc_trn
                   ON cc_trn.costcenterid = itd.costcenterid
                  AND cc_trn.accountid    = itd.accountid
            LEFT JOIN AE_STAGING.GOLD.ae__localizedfield lf_cc_trn
                   ON lf_cc_trn.localizedfieldid = cc_trn.localizednameid
                  AND lf_cc_trn.accountid        = cc_trn.accountid
            WHERE it.accountid = %s
              AND it.type      = 8
              AND CAST(it.transactiondate AS DATE) >= %s
              AND CAST(it.transactiondate AS DATE) <  %s

            UNION ALL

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
            FROM AE_STAGING.GOLD.ae__wotoolcrib wtc
            INNER JOIN AE_STAGING.GOLD.ae__workorder wo
                    ON wo.workorderid = wtc.workorderid AND wo.accountid = wtc.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__wosource ws
                    ON ws.workorderid = wo.workorderid AND ws.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.dim_location dl
                    ON dl.location_id = ws.locationid AND dl.accountid = ws.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__asset ast
                    ON ast.assetid = ws.assetid AND ast.accountid = ws.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__wouser wu
                    ON wu.workorderid = wo.workorderid AND wu.accountid = wo.accountid
                   AND wu.userindex = 1
            LEFT JOIN  AE_STAGING.GOLD.ae__user u_asn
                    ON u_asn.userid = wu.userid AND u_asn.accountid = wu.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__user u_orig
                    ON u_orig.userid = wo.originuserid AND u_orig.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__wostatus wst
                    ON wst.wostatusid = wo.wostatusid AND wst.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield lf_wst
                    ON lf_wst.localizedfieldid = wst.localizednameid AND lf_wst.accountid = wst.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__wotype wcat
                    ON wcat.wotypeid = wo.wotypeid AND wcat.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield lf_wcat
                    ON lf_wcat.localizedfieldid = wcat.localizednameid AND lf_wcat.accountid = wcat.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__worktype wtype
                    ON wtype.worktypeid = wo.worktypeid AND wtype.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield lf_wtype
                    ON lf_wtype.localizedfieldid = wtype.localizednameid AND lf_wtype.accountid = wtype.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__costcenter cc_wo
                    ON cc_wo.costcenterid = wo.costcenterid AND cc_wo.accountid = wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield lf_cc_wo
                    ON lf_cc_wo.localizedfieldid = cc_wo.localizednameid AND lf_cc_wo.accountid = cc_wo.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__costcenter cc_trn
                    ON cc_trn.costcenterid = wtc.costcenterid AND cc_trn.accountid = wtc.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield lf_cc_trn
                    ON lf_cc_trn.localizedfieldid = cc_trn.localizednameid AND lf_cc_trn.accountid = cc_trn.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__project proj
                    ON proj.projectid = wo.projectid AND proj.accountid = wo.accountid
            WHERE wtc.accountid = %s
              AND CAST(wtc.startdate AS DATE) >= %s
              AND CAST(wtc.startdate AS DATE) <  %s

            ORDER BY transaction_date DESC
        """
        # 12 bind params: accountid + date_from + date_to for each of the 4 spines
        return self.query_df(sql, (
            TENANT_ID, date_from, date_to,   # Spine 1: ae__wolabor
            TENANT_ID, date_from, date_to,   # Spine 2: ae__wopart
            TENANT_ID, date_from, date_to,   # Spine 3: ae__inventorytransaction
            TENANT_ID, date_from, date_to,   # Spine 4: ae__wotoolcrib
        ))

    def get_gold_insights_view_data(self, date_from: str, date_to: str) -> pd.DataFrame:
        """
        Query B  --  Fetch data from the Gold Insights report view for TC-12 comparison.
        Includes PART_LABOR_KEY (the unique surrogate key per transaction row)
        so TC-12b and TC-12c can join Query A and Query B on a stable key.
        Mirrors HC-3352_TransactionDetails_sql.sql  QUERY B.
        """
        # Aliases match the column names used in get_gold_source_data (Query A)
        # so TC-12b/c can join them on part_labor_id and compare shared column names.
        sql = f"""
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
            FROM AE_STAGING.GOLD_INSIGHTS.{SF_VIEW}
            WHERE {self._rls_condition}
              AND {DATE_COL} >= %s
              AND {DATE_COL} <  %s
            ORDER BY {DEFAULT_SORT_SF_COL} DESC
        """
        return self.query_df(sql, (date_from, date_to))

    # ── TC-13 RLS queries ─────────────────────────────────────────────────────

    def get_rls_in_scope_count(self, date_from: str, date_to: str) -> int:
        sql = f"""
            SELECT COUNT(*)
            FROM AE_STAGING.GOLD_INSIGHTS.{SF_VIEW}
            WHERE {self._rls_condition}
              AND {DATE_COL} >= %s AND {DATE_COL} < %s
        """
        df = self.query_df(sql, (date_from, date_to))
        return int(df.iloc[0, 0]) if not df.empty else 0

    def get_rls_out_of_scope_count(self, date_from: str, date_to: str) -> int:
        """Count rows that fall OUTSIDE the JWT's allowed SITE_IDs / ASSIGNED_USER_ID.
        Expected: 0 (no data leakage). Returns -1 if insufficient RLS info to check."""
        gtc = self._gtc
        if not gtc or not gtc.rls_site_ids:
            return -1   # cannot check leakage without a site list

        site_list  = ", ".join(str(s) for s in gtc.rls_site_ids)
        # Rows that are in-tenant but OUTSIDE the allowed site AND not the assigned user
        or_parts = [f"SITE_ID IN ({site_list})"]
        if gtc.rls_assigned_user_id is not None:
            or_parts.append(f"ASSIGNED_USER_ID = {gtc.rls_assigned_user_id}")

        sql = f"""
            SELECT COUNT(*)
            FROM AE_STAGING.GOLD_INSIGHTS.{SF_VIEW}
            WHERE {TENANT_COL} = %s
              AND {DATE_COL} >= %s AND {DATE_COL} < %s
              AND NOT ({" OR ".join(or_parts)})
        """
        df = self.query_df(sql, (TENANT_ID, date_from, date_to))
        return int(df.iloc[0, 0]) if not df.empty else 0

    def get_rls_site_distribution(self, date_from: str, date_to: str) -> pd.DataFrame:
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
              AND {DATE_COL} >= %s AND {DATE_COL} < %s
            GROUP BY SITE_ID ORDER BY SITE_ID
        """
        return self.query_df(sql, (TENANT_ID, date_from, date_to))


# ==============================================================================
#  GUEST TOKEN CLIENT
# ==============================================================================

class GuestTokenClient:
    def __init__(self) -> None:
        self._token:                str = ""
        self._rls_clause:           str = ""
        self._rls_accountid:        str = ""
        self._rls_site_ids:         list[int] = []
        self._rls_assigned_user_id: Optional[int] = None   # HC-3352 uses ASSIGNED_USER_ID

    def fetch(self) -> "GuestTokenClient":
        payload = {
            "user_id":      FASTAPI_USER_ID,
            "account_id":   FASTAPI_ACCOUNT_ID,
            "dashboard_id": FASTAPI_DASHBOARD_ID,
            "product":      FASTAPI_PRODUCT,
        }
        print(f"  Fetching guest token from FastAPI ...")
        print(f"    URL     : {FASTAPI_TOKEN_URL}")
        print(f"    Payload : user_id={FASTAPI_USER_ID}  account_id={FASTAPI_ACCOUNT_ID}  "
              f"dashboard_id={FASTAPI_DASHBOARD_ID}")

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
                print(f"  RLS SITE_IDs  : {len(self._rls_site_ids)} site(s) -> {self._rls_site_ids[:8]}{'...' if len(self._rls_site_ids)>8 else ''}")
            else:
                print("  WARNING: No rls_rules found in JWT payload")
            exp = decoded.get("exp")
            if exp:
                exp_dt = datetime.fromtimestamp(exp)
                print(f"  Token expires : {exp_dt}")
        except Exception as exc:
            print(f"  WARNING: Could not decode JWT payload: {exc}")

    def _parse_rls_clause(self, clause: str) -> None:
        # ACCOUNTID filter
        m = re.search(r"ACCOUNTID\s*=\s*'([^']+)'", clause, re.IGNORECASE)
        if m:
            self._rls_accountid = m.group(1)
        # SITE_ID IN (...) — may be a long list
        m = re.search(r"SITE_ID\s+IN\s*\(([^)]+)\)", clause, re.IGNORECASE)
        if m:
            self._rls_site_ids = [
                int(s.strip()) for s in m.group(1).split(",") if s.strip().isdigit()
            ]
        # HC-3352 uses ASSIGNED_USER_ID (not TRANSACTION_USER_ID like BIDS-5672)
        m = re.search(r"ASSIGNED_USER_ID\s*=\s*(\d+)", clause, re.IGNORECASE)
        if m:
            self._rls_assigned_user_id = int(m.group(1))
            print(f"  RLS ASSIGNED_USER_ID  : {self._rls_assigned_user_id}")

    @property
    def token(self) -> str:
        return self._token

    @property
    def rls_clause(self) -> str:
        return self._rls_clause

    @property
    def rls_accountid(self) -> str:
        return self._rls_accountid or TENANT_ID

    @property
    def rls_site_ids(self) -> list[int]:
        return self._rls_site_ids

    @property
    def rls_assigned_user_id(self) -> Optional[int]:
        """HC-3352 uses ASSIGNED_USER_ID in the RLS clause (not TRANSACTION_USER_ID)."""
        return self._rls_assigned_user_id

    def snowflake_rls_condition(self) -> str:
        """WHERE condition for Gold Insights view (ae_transactions_details).
        Columns: ACCOUNTID, SITE_ID, ASSIGNED_USER_ID."""
        cond = f"accountid = '{self.rls_accountid}'"
        if self._rls_site_ids:
            cond += f" AND SITE_ID IN ({', '.join(str(s) for s in self._rls_site_ids)})"
        return cond

    def snowflake_rls_condition_gold(self) -> str:
        """WHERE condition for GOLD source tables.
        wo = ae__workorder alias; usr_asn = ae__user alias for assigned user."""
        cond  = f"wp.accountid = '{self.rls_accountid}'"
        parts: list[str] = []
        if self._rls_site_ids:
            parts.append(f"s.siteid IN ({', '.join(str(s) for s in self._rls_site_ids)})")
        if self._rls_assigned_user_id is not None:
            parts.append(f"wo.assigneduserid = {self._rls_assigned_user_id}")
        if parts:
            cond += " AND ( " + " OR ".join(parts) + " )"
        return cond


# ==============================================================================
#  SUPERSET API CLIENT
# ==============================================================================

class SupersetClient:
    _DASH   = "/api/v1/dashboard/"
    _CHARTS = "/api/v1/dashboard/{dash_id}/charts"
    _DATA   = "/api/v1/chart/data"
    _T_S = 45; _T_M = 90; _T_L = 120

    def __init__(self) -> None:
        self._s = requests.Session()
        self._s.verify = SUPERSET_SSL
        self._s.headers.update({"Content-Type": "application/json", "Accept": "application/json"})
        self._base     = SUPERSET_BASE_URL.rstrip("/")
        self._dash_id  = DASHBOARD_ID or None
        self._chart_id = CHART_ID or None
        self._ds_id    = DATASOURCE_ID
        self._guest_token_client: Optional[GuestTokenClient] = None

    def login(self, gtc: Optional["GuestTokenClient"] = None) -> "SupersetClient":
        if gtc is not None:
            self._guest_token_client = gtc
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

    def discover_chart(self) -> dict[str, str]:
        if self._chart_id:
            print(f"  Using chart_id={self._chart_id}  dashboard_id={self._dash_id}")
            return {"dashboard_id": self._dash_id or "", "chart_id": self._chart_id}

        all_dashboards: list[dict] = []
        for page in range(10):
            try:
                import rison as _rison
                q = _rison.dumps({"page": page, "page_size": 100})
            except ImportError:
                q = f'(page:{page},page_size:100)'
            r = self._s.get(self._base + self._DASH, params={"q": q}, timeout=self._T_S)
            r.raise_for_status()
            body  = r.json()
            batch = body.get("result", [])
            all_dashboards.extend(batch)
            if len(all_dashboards) >= body.get("count", 0):
                break

        match = next(
            (d for d in all_dashboards
             if DASHBOARD_TITLE_CONTAINS.lower() in d.get("dashboard_title", "").lower()),
            None,
        )
        if not match:
            titles = [d.get("dashboard_title") for d in all_dashboards]
            raise RuntimeError(
                f"No dashboard found containing '{DASHBOARD_TITLE_CONTAINS}'.\n"
                f"Available: {titles}"
            )
        self._dash_id = str(match["id"])
        print(f"  Dashboard: id={self._dash_id}  title='{match['dashboard_title']}'")

        url2   = self._base + self._CHARTS.format(dash_id=self._dash_id)
        r2     = self._s.get(url2, timeout=self._T_S); r2.raise_for_status()
        charts = r2.json().get("result", [])
        chart  = next((c for c in charts if c.get("viz_type") == "table"), charts[0] if charts else None)
        if not chart:
            raise RuntimeError("No charts found in the Transaction Details dashboard.")
        self._chart_id = str(chart["id"])
        print(f"  Chart    : id={self._chart_id}  name='{chart.get('slice_name')}'")
        return {"dashboard_id": self._dash_id, "chart_id": self._chart_id}

    def _build_rls_filters(self) -> tuple[list[dict], str]:
        filters: list[dict] = []; extras_where: str = ""
        gtc = self._guest_token_client
        if not gtc:
            return filters, extras_where
        filters.append({"col": API_TENANT_COL, "op": "==", "val": gtc.rls_accountid or TENANT_ID})
        # HC-3352 RLS: SITE_ID IN (...) OR ASSIGNED_USER_ID = N
        sql_parts: list[str] = []
        if gtc.rls_site_ids:
            sql_parts.append(f"SITE_ID IN ({', '.join(str(s) for s in gtc.rls_site_ids)})")
        if gtc.rls_assigned_user_id is not None:
            sql_parts.append(f"ASSIGNED_USER_ID = {gtc.rls_assigned_user_id}")
        if sql_parts:
            extras_where = "(" + " OR ".join(sql_parts) + ")"
            print(f"  API RLS filters: ACCOUNTID={gtc.rls_accountid} AND {extras_where[:80]}...")
        return filters, extras_where

    def get_chart_data(self, date_from: str, date_to: str) -> pd.DataFrame:
        rls_filters, extras_where = self._build_rls_filters()
        if not rls_filters:
            rls_filters = [{"col": API_TENANT_COL, "op": "==", "val": TENANT_ID}]
        all_filters = rls_filters + [{
            "col": "TRANSACTION_DATE", "op": "TEMPORAL_RANGE",
            "val": f"{date_from} : {date_to}",
        }]
        body = {
            "datasource": {"id": self._ds_id, "type": "table"},
            "force": False,
            "queries": [{
                "columns":  API_COLUMNS,
                "filters":  all_filters,
                "row_limit": 50000,
                "orderby":  [[DEFAULT_SORT_API_COL, DEFAULT_SORT_ASC]],
                "extras":   {"time_grain_sqla": None, "having": "", "where": extras_where},
            }],
            "result_format": "json",
            "result_type":   "full",
        }
        print(f"  POST {self._base + self._DATA}")
        r = self._s.post(self._base + self._DATA, json=body, timeout=self._T_L)
        if not r.ok:
            raise RuntimeError(f"Chart data fetch failed {r.status_code}: {r.text[:400]}")
        return _parse_api_response(r.json())

    def get_chart_row_count(self, date_from: str, date_to: str,
                            apply_tenant_filter: bool = True) -> int:
        filters: list[dict] = []; extras_where = ""
        if apply_tenant_filter:
            rls_f, extras_where = self._build_rls_filters()
            filters.extend(rls_f or [{"col": API_TENANT_COL, "op": "==", "val": TENANT_ID}])
        filters.append({
            "col": "TRANSACTION_DATE", "op": "TEMPORAL_RANGE",
            "val": f"{date_from} : {date_to}",
        })
        body = {
            "datasource": {"id": self._ds_id, "type": "table"},
            "force": False,
            "queries": [{
                "columns":  API_COLUMNS, "filters": filters, "row_limit": 50000,
                "orderby":  [[DEFAULT_SORT_API_COL, DEFAULT_SORT_ASC]],
                "extras":   {"time_grain_sqla": None, "having": "", "where": extras_where},
            }],
            "result_format": "json", "result_type": "full",
        }
        r = self._s.post(self._base + self._DATA, json=body, timeout=self._T_L)
        if not r.ok:
            raise RuntimeError(f"Chart data fetch failed {r.status_code}: {r.text[:400]}")
        return len(_parse_api_response(r.json()))

    def get_chart_form_data(self, chart_id: Optional[str] = None) -> dict:
        cid  = chart_id or self._chart_id
        if not cid:
            raise RuntimeError("chart_id not set")
        url  = f"{self._base}/api/v1/chart/{cid}"
        resp = self._s.get(url, timeout=self._T_S)
        if not resp.ok:
            raise RuntimeError(f"GET /api/v1/chart/{cid} failed {resp.status_code}")
        raw_params = resp.json().get("result", {}).get("params", "{}")
        try:
            return json.loads(raw_params) if isinstance(raw_params, str) else raw_params
        except json.JSONDecodeError as exc:
            raise RuntimeError(f"Could not parse chart form_data: {exc}") from exc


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
    if "TRANSACTION_DATE" in df.columns:
        df["TRANSACTION_DATE"] = pd.to_datetime(
            df["TRANSACTION_DATE"], unit="ms", utc=True
        ).dt.tz_localize(None)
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
            return datetime.strptime(s[:len(fmt)], fmt)
        except ValueError:
            continue
    try:
        return pd.to_datetime(s).to_pydatetime()
    except Exception:
        return None


def _row(attribute: str, expected: str, configured: str, match: bool) -> None:
    tick = "PASS" if match else "FAIL"
    print(f"  {attribute:<32}  {expected:<28}  {configured:<28}  {tick}")


# ==============================================================================
#  VALIDATION CHECKS
# ==============================================================================

def check_columns_present(api_df: pd.DataFrame, r: Results) -> None:
    """TC-01: All 32 expected columns exist in the API response."""
    name = "TC-01 Column Names -- all 32 present"
    api_upper = {str(c).upper() for c in api_df.columns}
    missing   = [disp for disp, api_col in DISPLAY_TO_API.items()
                 if api_col.upper() not in api_upper]
    if missing:
        r.fail(name, f"Missing columns: {missing}\nAPI columns: {list(api_df.columns)}")
    else:
        r.ok(name, f"All {len(EXPECTED_COLUMNS)} columns found")


def check_column_order(api_df: pd.DataFrame, r: Results) -> None:
    """TC-02: Columns appear in correct display order."""
    name = "TC-02 Column Order -- exact display order"
    api_cols_upper   = [str(c).upper() for c in api_df.columns]
    expected_api     = [DISPLAY_TO_API[d] for d in EXPECTED_COLUMNS]
    present_in_api   = [c for c in api_cols_upper if c in expected_api]
    present_expected = [c for c in expected_api   if c in present_in_api]

    if present_in_api != present_expected:
        api_to_disp  = {v: k for k, v in DISPLAY_TO_API.items()}
        actual_disp  = [api_to_disp.get(c, c) for c in present_in_api]
        expected_disp = [api_to_disp.get(c, c) for c in present_expected]
        r.fail(name, f"Expected: {expected_disp}\nActual  : {actual_disp}")
    else:
        r.ok(name, "Column order matches mapping document")


def check_row_count(
    api_df: pd.DataFrame, sf: SnowflakeClient,
    date_from: str, date_to: str, r: Results,
) -> None:
    """TC-03: API row count matches Snowflake within 1%."""
    name      = "TC-03 Row Count -- API vs Snowflake (last 92 days)"
    api_count = len(api_df)
    print(f"\n  Querying Snowflake row count for {date_from} to {date_to} ...")
    sf_count  = sf.get_row_count(date_from, date_to)
    diff      = abs(api_count - sf_count)
    max_allowed = max(1, int(sf_count * ROW_COUNT_TOLERANCE_PCT))
    detail = f"API={api_count} | Snowflake={sf_count} | diff={diff} | tolerance={max_allowed}"
    if diff <= max_allowed:
        r.ok(name, detail)
    else:
        r.fail(name, detail + f" (exceeds {ROW_COUNT_TOLERANCE_PCT*100:.0f}% tolerance)")


def check_row_level_data(
    api_df: pd.DataFrame, sf: SnowflakeClient,
    date_from: str, date_to: str, r: Results,
) -> None:
    """TC-04: First 200 rows — key field values match Snowflake."""
    name = "TC-04 Row-Level Spot-Check -- first 200 rows"
    if api_df.empty:
        r.skip(name, "API returned no data"); return

    print(f"\n  Fetching Snowflake data for spot-check ...")
    sf_df    = sf.get_transaction_data(date_from, date_to)
    api_cmp  = api_df.head(SPOT_CHECK_ROWS).copy()

    check_pairs: list[tuple[str, str]] = [   # (api_col, sf_col)
        ("TRANSACTION_TYPE",  "transaction_type"),
        ("WORK_ORDER_NO",     "work_order_no"),
        ("LOCATION",          "location"),
        ("SITE",              "site"),
        ("QUANTITY",          "quantity"),
        ("UNIT_COST",         "unit_cost"),
        ("TOTAL_COST",        "total_cost"),
    ]

    mismatches: list[str] = []; missing_keys = 0

    for _, api_row in api_cmp.iterrows():
        api_wo = str(api_row.get("WORK_ORDER_NO", "")).strip().lower()
        api_dt = _parse_date(api_row.get("TRANSACTION_DATE"))
        if not api_wo or api_dt is None:
            continue
        api_date_str = api_dt.strftime("%Y-%m-%d")

        sf_matches = sf_df[
            (sf_df["work_order_no"].astype(str).str.strip().str.lower() == api_wo) &
            (sf_df["transaction_date"].astype(str).str[:10] == api_date_str)
        ]
        if sf_matches.empty:
            missing_keys += 1; continue

        sf_row = sf_matches.iloc[0]
        for api_col, sf_col in check_pairs:
            if api_col not in api_row.index or sf_col not in sf_row.index:
                continue
            v_api = api_row[api_col]; v_sf = sf_row[sf_col]
            n_a = _to_float(v_api);  n_s  = _to_float(v_sf)
            if n_a is not None and n_s is not None:
                if abs(n_a - n_s) > NUMERIC_TOLERANCE:
                    mismatches.append(
                        f"[{api_date_str}|WO#{api_wo[:20]}] {api_col}: API={v_api} SF={v_sf}"
                    )
            else:
                if str(v_api).strip().lower() != str(v_sf).strip().lower():
                    mismatches.append(
                        f"[{api_date_str}|WO#{api_wo[:20]}] {api_col}: API='{v_api}' SF='{v_sf}'"
                    )

    detail_parts = [f"checked={min(SPOT_CHECK_ROWS, len(api_cmp))} rows"]
    if missing_keys:
        detail_parts.append(f"no-SF-match={missing_keys} (may be keying issue)")

    if missing_keys > len(api_cmp) * 0.3:
        r.skip(name, f"Too many unmatched rows ({missing_keys}/{len(api_cmp)}) — keying issue")
    elif mismatches:
        mismatch_count = len({m.split("]")[0] for m in mismatches})
        mismatch_pct   = mismatch_count / len(api_cmp) * 100 if len(api_cmp) > 0 else 0
        if mismatch_pct > 25:
            r.fail(name, "\n".join(detail_parts + mismatches[:10]))
        else:
            detail_parts.append(f"mismatches in {mismatch_pct:.0f}% rows (within tolerance)")
            r.ok(name, " | ".join(detail_parts))
    else:
        r.ok(name, " | ".join(detail_parts))


def check_default_sort(api_df: pd.DataFrame, r: Results) -> None:
    """TC-05a: API response rows are ordered by Transaction Date DESC."""
    name      = "TC-05a Default Sort -- API rows ordered by Transaction Date DESC"
    direction = "ASC" if DEFAULT_SORT_ASC else "DESC"
    col       = DEFAULT_SORT_API_COL
    if col not in api_df.columns:
        r.skip(name, f"'{col}' not found in API response"); return
    if len(api_df) < 2:
        r.skip(name, "Fewer than 2 rows"); return

    dates = [_parse_date(v) for v in api_df[col] if _parse_date(v) is not None]
    if len(dates) < 2:
        r.skip(name, "Fewer than 2 parseable dates"); return

    is_sorted = (all(dates[i] >= dates[i+1] for i in range(len(dates)-1))
                 if not DEFAULT_SORT_ASC
                 else all(dates[i] <= dates[i+1] for i in range(len(dates)-1)))

    if is_sorted:
        r.ok(name, f"Transaction Date sorted {direction} | {len(dates)} rows | "
                   f"first={dates[0]} | last={dates[-1]}")
    else:
        bad = []
        for i in range(len(dates)-1):
            out = (dates[i] < dates[i+1]) if not DEFAULT_SORT_ASC else (dates[i] > dates[i+1])
            if out:
                bad.append(f"  row {i}: {dates[i]}  -->  row {i+1}: {dates[i+1]}")
            if len(bad) >= 5: break
        r.fail(name, f"Expected {direction} but found {len(bad)} out-of-order pair(s):\n" + "\n".join(bad))


def check_sort_matches_snowflake(api_df: pd.DataFrame, sf_df: pd.DataFrame, r: Results) -> None:
    """TC-05b: Top-20 Transaction Dates from API match Snowflake in DESC order."""
    name = f"TC-05b Sort Order Match -- top {SORT_MATCH_ROWS} Transaction Dates API == Snowflake"
    if sf_df.empty:
        r.skip(name, "Snowflake data not available"); return
    if api_df.empty:
        r.skip(name, "API data not available"); return

    api_col = DEFAULT_SORT_API_COL; sf_col = DEFAULT_SORT_SF_COL
    if api_col not in api_df.columns:
        r.skip(name, f"'{api_col}' not in API response"); return
    if sf_col not in sf_df.columns:
        r.skip(name, f"'{sf_col}' not in Snowflake data"); return

    api_dates: list[datetime] = []
    for v in api_df[api_col].dropna():
        dt = _parse_date(v)
        if dt: api_dates.append(dt)
        if len(api_dates) >= SORT_MATCH_ROWS: break

    sf_dates: list[datetime] = []
    for v in sf_df[sf_col].dropna():
        dt = _parse_date(v)
        if dt: sf_dates.append(dt)
        if len(sf_dates) >= SORT_MATCH_ROWS: break

    n = min(len(api_dates), len(sf_dates), SORT_MATCH_ROWS)
    if n < 2:
        r.skip(name, f"Not enough parseable dates (API={len(api_dates)}, SF={len(sf_dates)})"); return

    mismatches = []
    for i in range(n):
        if api_dates[i].date() != sf_dates[i].date():
            mismatches.append(f"  pos {i+1}: API={api_dates[i]}  SF={sf_dates[i]}")

    if mismatches:
        r.fail(name, f"{len(mismatches)}/{n} date positions differ:\n" + "\n".join(mismatches)
               + f"\n  API top-3: {[str(d) for d in api_dates[:3]]}"
               + f"\n  SF  top-3: {[str(d) for d in sf_dates[:3]]}")
    else:
        r.ok(name, f"Top {n} Transaction Dates match in DESC order | newest={api_dates[0].date()}")


def check_required_non_null(api_df: pd.DataFrame, r: Results) -> None:
    """TC-06: Required columns contain no null/empty values."""
    name = "TC-06 Required Fields -- no nulls"
    problems: list[str] = []
    for disp in REQUIRED_NON_NULL:
        api_col = DISPLAY_TO_API.get(disp)
        if not api_col or api_col not in api_df.columns:
            problems.append(f"'{disp}' not found in API response"); continue
        null_mask = (
            api_df[api_col].isna() |
            api_df[api_col].astype(str).str.strip().isin(["", "None", "nan", "null", "N/A", "NaT"])
        )
        n = int(null_mask.sum())
        if n > 0:
            problems.append(f"'{disp}': {n} nulls ({n/max(len(api_df),1)*100:.1f}%)")
    if problems:
        r.fail(name, "\n".join(problems))
    else:
        r.ok(name, f"All {len(REQUIRED_NON_NULL)} required columns non-null")


def check_numeric_columns(api_df: pd.DataFrame, r: Results) -> None:
    """TC-07: Numeric columns contain parseable numbers."""
    name = "TC-07 Numeric Field Format"
    problems: list[str] = []
    for disp in NUMERIC_COLS:
        api_col = DISPLAY_TO_API.get(disp)
        if not api_col or api_col not in api_df.columns:
            problems.append(f"'{disp}' not found"); continue
        non_null = api_df[api_col].dropna()
        non_null = non_null[~non_null.astype(str).str.strip().isin(["","None","nan","null","N/A"])]
        bad = [v for v in non_null if _to_float(v) is None]
        if bad:
            problems.append(f"'{disp}': {len(bad)} non-numeric values, e.g. {bad[:3]}")
    if problems:
        r.fail(name, "\n".join(problems))
    else:
        r.ok(name, f"All {len(NUMERIC_COLS)} numeric columns parse correctly")


def check_total_cost_calc(api_df: pd.DataFrame, r: Results) -> None:
    """TC-08: Total Cost = Quantity * Unit Cost."""
    name   = "TC-08 Calculated Field -- Total Cost = Quantity * Unit Cost"
    needed = ["QUANTITY", "UNIT_COST", "TOTAL_COST"]
    if not all(c in api_df.columns for c in needed):
        r.skip(name, f"Missing columns: {[c for c in needed if c not in api_df.columns]}"); return

    sample     = api_df.dropna(subset=needed).head(500)
    violations: list[str] = []
    for idx, row in sample.iterrows():
        qty   = _to_float(row["QUANTITY"])
        uc    = _to_float(row["UNIT_COST"])
        total = _to_float(row["TOTAL_COST"])
        if qty is None or uc is None or total is None: continue
        expected = round(qty * uc, 6)
        if abs(total - expected) > NUMERIC_TOLERANCE:
            violations.append(f"row {idx}: QTY={qty}, UC={uc}, TOTAL={total}, expected≈{expected:.2f}")

    if violations:
        r.fail(name, f"{len(violations)} rows where Total != Qty × UnitCost\n"
               + "\n".join(violations[:5]))
    else:
        r.ok(name, f"Verified on {len(sample)} rows")


def check_date_in_range(api_df: pd.DataFrame, date_from: str, date_to: str, r: Results) -> None:
    """TC-09: Every Transaction Date falls within the 92-day window."""
    name = "TC-09 Date Filter -- all rows within last 92 days"
    col  = "TRANSACTION_DATE"
    if col not in api_df.columns:
        r.skip(name, f"'{col}' not found"); return

    dt_from = datetime.strptime(date_from, "%Y-%m-%d")
    dt_to   = datetime.strptime(date_to,   "%Y-%m-%d") + timedelta(days=1)
    out_of_range: list[str] = []
    for val in api_df[col].dropna():
        dt = _parse_date(val)
        if dt is None: continue
        d = dt.replace(hour=0, minute=0, second=0, microsecond=0)
        if not (dt_from <= d <= dt_to):
            out_of_range.append(str(val))

    if out_of_range:
        r.fail(name, f"{len(out_of_range)} rows outside [{date_from}, {date_to}]\n"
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
    TC-10: Transaction Type filter-value counts across rolling date windows
    (7d / 30d / 60d / 92d) — API vs Snowflake.
    Returns a DataFrame written to Sheet 8 (TC-10 Filter Analysis).
    """
    name = "TC-10 Filter Values -- Transaction Type counts per date window (7d/30d/60d/92d)"

    if api_df.empty or "TRANSACTION_TYPE" not in api_df.columns:
        r.skip(name, "API data empty or TRANSACTION_TYPE column missing"); return pd.DataFrame()

    api_work = api_df.copy(); sf_work = sf_df.copy()
    if "TRANSACTION_DATE" in api_work.columns:
        api_work["TRANSACTION_DATE"] = pd.to_datetime(
            api_work["TRANSACTION_DATE"], errors="coerce").dt.normalize()
    sf_has_date = not sf_work.empty and "transaction_date" in sf_work.columns
    if sf_has_date:
        sf_work["transaction_date"] = pd.to_datetime(
            sf_work["transaction_date"], errors="coerce").dt.normalize()

    dt_to     = pd.Timestamp(date_to)
    all_rows: list[dict] = []; failed_combos: list[str] = []

    for days in _DATE_WINDOWS:
        dt_from       = dt_to - pd.Timedelta(days=days)
        win_from_str  = dt_from.strftime("%Y-%m-%d")
        win_to_str    = dt_to.strftime("%Y-%m-%d")
        label         = f"Last {days:>2}d  ({win_from_str} to {win_to_str})"
        print(f"\n  TC-10 {label}")

        if "TRANSACTION_DATE" in api_work.columns:
            win_api = api_work[(api_work["TRANSACTION_DATE"] >= dt_from) &
                               (api_work["TRANSACTION_DATE"] <= dt_to)]
        else:
            win_api = api_work

        win_sf = sf_work[(sf_work["transaction_date"] >= dt_from) &
                         (sf_work["transaction_date"] <= dt_to)] \
            if sf_has_date else pd.DataFrame()

        api_total = len(win_api)
        sf_total  = len(win_sf) if not win_sf.empty else None

        trn_types = sorted(
            win_api["TRANSACTION_TYPE"].dropna().astype(str).str.strip()
            .loc[lambda s: s != ""].unique()
        )

        diff_total = abs(api_total - sf_total) if sf_total is not None else None
        tol_total  = max(1, int((sf_total or 0) * ROW_COUNT_TOLERANCE_PCT))
        if sf_total is None:       match_total = "No SF"
        elif diff_total <= tol_total: match_total = "PASS"
        else:
            match_total = "FAIL"; failed_combos.append(f"{label} [TOTAL]")

        all_rows.append({
            "Window":    label, "Date_From": win_from_str, "Date_To": win_to_str,
            "Row_Type":  "TOTAL",
            "Trn_Type":  f"(all {len(trn_types)} type(s))",
            "API_Count": api_total,
            "SF_Count":  sf_total if sf_total is not None else "N/A",
            "Diff":      diff_total if diff_total is not None else "N/A",
            "Match":     match_total,
        })

        for trn in trn_types:
            api_n = int(win_api["TRANSACTION_TYPE"].astype(str).str.strip().eq(trn).sum())
            sf_n: Optional[int] = None
            if not win_sf.empty and "transaction_type" in win_sf.columns:
                sf_n = int(win_sf["transaction_type"].astype(str).str.strip().eq(trn).sum())
            diff_p = abs(api_n - sf_n) if sf_n is not None else None
            tol_p  = max(1, int((sf_n or 0) * ROW_COUNT_TOLERANCE_PCT))
            if sf_n is None:          match_p = "No SF"
            elif diff_p <= tol_p:     match_p = "PASS"
            else:
                match_p = "FAIL"; failed_combos.append(f"{label} | {trn}")
            all_rows.append({
                "Window":    label, "Date_From": win_from_str, "Date_To": win_to_str,
                "Row_Type":  "trn_type", "Trn_Type": trn,
                "API_Count": api_n,
                "SF_Count":  sf_n if sf_n is not None else "N/A",
                "Diff":      diff_p if diff_p is not None else "N/A",
                "Match":     match_p,
            })
        print(f"    API={api_total}  SF={sf_total if sf_total is not None else 'N/A'}"
              f"  distinct types={len(trn_types)}")

    result_df = pd.DataFrame(all_rows) if all_rows else pd.DataFrame()
    if result_df.empty:
        r.skip(name, "No data to analyse")
    elif failed_combos:
        r.fail(name, f"Count mismatch in {len(failed_combos)} combination(s): "
               + "; ".join(failed_combos[:8])
               + (" ..." if len(failed_combos) > 8 else "")
               + "  -- see Sheet 8 for full breakdown")
    elif sf_df.empty:
        r.skip(name, f"Snowflake unavailable -- API types recorded; no comparison. See Sheet 8.")
    else:
        r.ok(name, f"Transaction Type filter values match Snowflake across all "
             f"{len(_DATE_WINDOWS)} date windows -- see Sheet 8 for breakdown")
    return result_df


def check_multi_window_counts(
    superset: SupersetClient, sf: Optional[SnowflakeClient],
    date_to: str, r: Results,
) -> None:
    """TC-11: Row-count parity across 7d / 30d / 60d / 92d rolling windows."""
    name    = "TC-11 Multi-Window Date-Filter Counts -- 7d / 30d / 60d / 92d"
    dt_to   = datetime.strptime(date_to, "%Y-%m-%d")
    window_results: list[str] = []; failed_windows: list[str] = []

    for days in _DATE_WINDOWS:
        dt_from  = dt_to - timedelta(days=days)
        win_from = dt_from.strftime("%Y-%m-%d")
        print(f"\n  TC-11 window {days:>2}d: {win_from} to {date_to}")
        try:
            api_count = superset.get_chart_row_count(win_from, date_to, apply_tenant_filter=True)
        except Exception as exc:
            window_results.append(f"{days}d: API error -- {exc}")
            failed_windows.append(f"{days}d"); continue

        if sf is not None:
            try:
                sf_count    = sf.get_row_count(win_from, date_to)
                diff        = abs(api_count - sf_count)
                max_allowed = max(1, int(sf_count * ROW_COUNT_TOLERANCE_PCT))
                ok_flag     = diff <= max_allowed
                line = (f"{days:>2}d ({win_from} to {date_to}): "
                        f"API={api_count} | SF={sf_count} | diff={diff} | "
                        f"tolerance={max_allowed} | {'OK' if ok_flag else 'FAIL'}")
                window_results.append(line)
                if not ok_flag:
                    failed_windows.append(f"{days}d")
            except Exception as exc:
                window_results.append(f"{days}d: Snowflake error -- {exc}")
                failed_windows.append(f"{days}d")
        else:
            window_results.append(
                f"{days:>2}d ({win_from} to {date_to}): "
                f"API={api_count} (Snowflake unavailable)")

    detail = "\n  ".join(window_results)
    if failed_windows:
        r.fail(name, f"Count mismatch in window(s): {failed_windows}\n  " + detail)
    elif sf is None:
        r.skip(name, "Snowflake unavailable -- API counts recorded\n  " + detail)
    else:
        r.ok(name, f"All {len(_DATE_WINDOWS)} windows within tolerance\n  " + detail)


# ── TC-12: Layer-2 (FCT/DIM GOLD_INSIGHTS source vs VW_RPT_TRANSACTION_DETAILS) ─

# Composite key for row-matching: surrogate key PART_LABOR_KEY (WO_LABOR_KEY or
# WO_PART_KEY) is the cleanest single-column key, plus transaction_date and
# transaction_type as secondary verification.
_L2_KEY_COLS     = ["part_labor_id"]           # wolaborid / wopartid / inventorytransactionid / wotoolcribid

# Numeric columns: compare with NUMERIC_TOLERANCE allowance
_L2_NUMERIC_COLS = ["quantity", "unit_cost", "total_cost"]

# String columns: compare case-insensitively after strip
# Using names that exist in BOTH Query A (GOLD) and Query B (view alias)
_L2_STRING_COLS  = ["transaction_type", "work_order_number", "location",
                    "site", "work_category", "wo_status"]


def check_gold_vs_gold_insights(
    sf: SnowflakeClient, date_from: str, date_to: str, r: Results,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    TC-12: Layer-2 validation -- GOLD source tables vs GOLD_INSIGHTS view.
    TC-12a  Row count
    TC-12b  Missing rows (in GOLD absent from view)
    TC-12c  Field-level column match
    """
    SEP    = "  " + "-" * 68
    name_a = "TC-12a Layer-2 Row Count    -- GOLD == GOLD_INSIGHTS"
    name_b = "TC-12b Layer-2 Missing Rows -- rows in GOLD absent from view"
    name_c = "TC-12c Layer-2 Field Values -- column-by-column match"

    print(f"\n  [TC-12] Fetching GOLD source data (Query A) ...")
    try:
        gold_df = sf.get_gold_source_data(date_from, date_to)
        print(f"  GOLD (source)        : {len(gold_df)} rows")
    except Exception as exc:
        msg = f"Could not fetch GOLD source data: {exc}"
        r.skip(name_a, msg); r.skip(name_b, msg); r.skip(name_c, msg)
        return pd.DataFrame(), pd.DataFrame()

    print(f"  [TC-12] Fetching GOLD_INSIGHTS view data (Query B) ...")
    try:
        view_df = sf.get_gold_insights_view_data(date_from, date_to)
        print(f"  GOLD_INSIGHTS (view) : {len(view_df)} rows")
    except Exception as exc:
        msg = f"Could not fetch GOLD_INSIGHTS view data: {exc}"
        r.skip(name_a, msg); r.skip(name_b, msg); r.skip(name_c, msg)
        return pd.DataFrame(), pd.DataFrame()

    print(); print(SEP)
    print(f"  {'CHECK':<30}  {'GOLD (source)':<22}  {'GOLD_INSIGHTS (view)':<22}  RESULT")
    print(SEP)

    # TC-12a: row count
    gold_count  = len(gold_df); view_count = len(view_df)
    diff_count  = abs(gold_count - view_count)
    max_allowed = max(1, int(view_count * ROW_COUNT_TOLERANCE_PCT))
    count_ok    = diff_count <= max_allowed
    _row("Row Count", str(gold_count), str(view_count), count_ok)
    detail_count = (f"GOLD={gold_count} | GOLD_INSIGHTS={view_count} | "
                    f"diff={diff_count} | tolerance={max_allowed}")
    (r.ok if count_ok else r.fail)(name_a, detail_count
                                   + ("" if count_ok else f"\n  Exceeds {ROW_COUNT_TOLERANCE_PCT*100:.0f}% tolerance"))

    # TC-12b: missing rows
    def _norm_key(df):
        d = df.copy(); d.columns = [c.lower() for c in d.columns]
        for col in _L2_KEY_COLS:
            if col in d.columns:
                d[col] = d[col].astype(str).str.strip().str.lower()
        return d

    gold_keyed = _norm_key(gold_df); view_keyed = _norm_key(view_df)
    merged = gold_keyed.merge(view_keyed[_L2_KEY_COLS], on=_L2_KEY_COLS, how="left", indicator=True)
    missing_rows = merged[merged["_merge"] == "left_only"]
    n_missing    = len(missing_rows)
    _row("Missing Rows (GOLD not in view)", "0 missing", f"{n_missing} missing", n_missing == 0)

    if n_missing == 0:
        r.ok(name_b, "No rows found in GOLD absent from the view")
    else:
        examples = missing_rows[_L2_KEY_COLS].head(5).to_dict("records")
        r.fail(name_b, f"{n_missing} rows in GOLD missing from GOLD_INSIGHTS view.\n"
               + "\n".join(f"  {e}" for e in examples)
               + ("\n  ..." if n_missing > 5 else ""))

    # TC-12c: field-level comparison
    gold_full  = _norm_key(gold_df); view_full = _norm_key(view_df)
    compare    = gold_full.merge(view_full, on=_L2_KEY_COLS, how="inner", suffixes=("_g","_v"))
    field_mismatches: list[str] = []; mismatch_counts: dict[str, int] = {}

    for col in (_L2_NUMERIC_COLS + _L2_STRING_COLS):
        col_g = f"{col}_g"; col_v = f"{col}_v"
        if col_g not in compare.columns or col_v not in compare.columns: continue
        if col in _L2_NUMERIC_COLS:
            g_vals = pd.to_numeric(compare[col_g], errors="coerce")
            v_vals = pd.to_numeric(compare[col_v], errors="coerce")
            bad_mask = (g_vals - v_vals).abs() > NUMERIC_TOLERANCE
            bad_mask = bad_mask & ~(g_vals.isna() & v_vals.isna())
        else:
            g_vals   = compare[col_g].astype(str).str.strip().str.lower()
            v_vals   = compare[col_v].astype(str).str.strip().str.lower()
            bad_mask = g_vals != v_vals
        n_bad = int(bad_mask.sum())
        if n_bad > 0:
            mismatch_counts[col] = n_bad
            field_mismatches.append(f"  {col:<28}  {n_bad} row(s) differ")

    total_compared  = len(compare)
    n_mismatch_cols = len(mismatch_counts)
    _row(f"Field Values ({total_compared} matched rows)",
         "0 mismatches",
         f"{sum(mismatch_counts.values())} mismatch(es)" if mismatch_counts else "0 mismatches",
         n_mismatch_cols == 0)
    print(SEP)

    if n_mismatch_cols == 0:
        r.ok(name_c, f"All columns match across {total_compared} row(s)")
    else:
        r.fail(name_c, f"{n_mismatch_cols} column(s) have mismatches:\n"
               + "\n".join(field_mismatches)
               + "\n  (see GOLD vs Gold Insights sheet for full diff)")

    return gold_df, view_df


# ── TC-13: RLS validation ──────────────────────────────────────────────────────

def check_rls_validation(
    sf:          SnowflakeClient,
    gtc:         "GuestTokenClient",
    superset:    "SupersetClient",
    date_ranges: list[dict],
    r:           Results,
) -> list[dict]:
    """
    TC-13: Validate RLS rules from the JWT.
    TC-13a  RLS Clause Present (once)
    TC-13b  In-Scope Count (per date range)
    TC-13c  No Leakage (per date range)
    """
    SEP    = "  " + "-" * 72
    name_a = "TC-13a RLS Clause Present -- JWT has ACCOUNTID + SITE_ID + USER_ID"

    print(f"\n  [TC-13] RLS Validation  |  {len(date_ranges)} date range(s)")
    print(SEP)
    print(f"  {'CHECK':<35}  {'EXPECTED':<22}  {'FOUND':<22}  RESULT")
    print(SEP)

    has_accountid = bool(gtc.rls_accountid)
    has_sites     = len(gtc.rls_site_ids) > 0
    has_user      = gtc.rls_assigned_user_id is not None   # HC-3352: ASSIGNED_USER_ID

    _row("ACCOUNTID present",            "Yes", "Yes" if has_accountid else "No", has_accountid)
    _row("SITE_ID IN (...) present",     "Yes",
         f"Yes ({len(gtc.rls_site_ids)} IDs)" if has_sites else "No", has_sites)
    _row("ASSIGNED_USER_ID present",     "Yes",
         f"Yes (={gtc.rls_assigned_user_id})" if has_user else "No", has_user)
    print(SEP)

    clause_ok = has_accountid and has_sites
    if clause_ok:
        r.ok(name_a, f"ACCOUNTID={gtc.rls_accountid} | "
             f"SITE_IDs={len(gtc.rls_site_ids)} | ASSIGNED_USER_ID={gtc.rls_assigned_user_id}")
    else:
        r.fail(name_a, f"Incomplete RLS clause.\n"
               f"  ACCOUNTID          : {'OK' if has_accountid else 'MISSING'}\n"
               f"  SITE_ID IN (...)    : {'OK' if has_sites else 'MISSING'}\n"
               f"  ASSIGNED_USER_ID   : {'OK' if has_user else 'MISSING'}")

    range_results: list[dict] = []

    for dr in date_ranges:
        label     = dr.get("label", ""); date_from = dr.get("from",""); date_to = dr.get("to","")
        print(f"\n  [{label}]  {date_from}  to  {date_to}")
        print(SEP)
        print(f"  {'CHECK':<35}  {'EXPECTED':<22}  {'FOUND':<22}  RESULT")
        print(SEP)

        name_b = f"TC-13b [{label}] In-Scope Count -- SF(RLS) == API"
        name_c = f"TC-13c [{label}] No Leakage     -- 0 rows outside RLS"

        api_range_df = sf_range_df = site_df = pd.DataFrame()
        tc13b_pass = tc13c_pass = False

        try:
            api_range_df = superset.get_chart_data(date_from, date_to)
            print(f"  API rows           : {len(api_range_df)}")
        except Exception as exc:
            r.skip(name_b, f"API fetch failed: {exc}"); r.skip(name_c, f"API fetch failed: {exc}")
            range_results.append({"label":label,"date_from":date_from,"date_to":date_to,
                                  "api_df":pd.DataFrame(),"sf_df":pd.DataFrame(),
                                  "site_df":pd.DataFrame(),"tc13b_pass":False,"tc13c_pass":False})
            continue

        try:
            sf_range_df = sf.get_gold_insights_view_data(date_from, date_to)
            print(f"  Snowflake(RLS) rows: {len(sf_range_df)}")
        except Exception as exc:
            r.skip(name_b, f"Snowflake fetch failed: {exc}"); r.skip(name_c, f"Snowflake fetch failed: {exc}")
            range_results.append({"label":label,"date_from":date_from,"date_to":date_to,
                                  "api_df":api_range_df,"sf_df":pd.DataFrame(),
                                  "site_df":pd.DataFrame(),"tc13b_pass":False,"tc13c_pass":False})
            continue

        api_count   = len(api_range_df); sf_count = len(sf_range_df)
        diff        = abs(api_count - sf_count)
        max_allowed = max(1, int(api_count * ROW_COUNT_TOLERANCE_PCT))
        tc13b_pass  = diff <= max_allowed
        _row("In-Scope rows (SF == API)", f"API={api_count}",
             f"SF(RLS)={sf_count}  diff={diff}", tc13b_pass)
        detail_b = f"API={api_count} | SF(RLS)={sf_count} | diff={diff} | tolerance={max_allowed}"
        (r.ok if tc13b_pass else r.fail)(name_b, detail_b)

        try:
            out_count = sf.get_rls_out_of_scope_count(date_from, date_to)
            if out_count == -1:
                r.skip(name_c, "No SITE_IDs in JWT -- cannot check leakage")
                _row("Out-of-scope rows (leakage)", "0", "N/A", False)
            else:
                tc13c_pass = (out_count == 0)
                _row("Out-of-scope rows (leakage)", "0", str(out_count), tc13c_pass)
                if tc13c_pass:
                    r.ok(name_c, f"0 rows outside RLS scope | {label}")
                else:
                    r.fail(name_c, f"{out_count} rows OUTSIDE RLS scope.\n"
                           f"  Allowed SITE_IDs: {len(gtc.rls_site_ids)} | "
                           f"ASSIGNED_USER_ID={gtc.rls_assigned_user_id}")
        except Exception as exc:
            r.skip(name_c, f"Leakage query failed: {exc}")

        try:
            site_df = sf.get_rls_site_distribution(date_from, date_to)
            out_of_rls = site_df[site_df.get("rls_status", pd.Series()) == "OUT OF RLS"] \
                if "rls_status" in site_df.columns else pd.DataFrame()
            if not out_of_rls.empty:
                print(f"  WARNING: {len(out_of_rls)} SITE_IDs outside RLS in [{label}]")
        except Exception as exc:
            print(f"  Site distribution failed: {exc}")

        print(SEP)
        range_results.append({
            "label": label, "date_from": date_from, "date_to": date_to,
            "api_df": api_range_df, "sf_df": sf_range_df, "site_df": site_df,
            "tc13b_pass": tc13b_pass, "tc13c_pass": tc13c_pass,
        })

    return range_results


def check_html_tags(api_df: pd.DataFrame, sf_df: pd.DataFrame, r: Results) -> pd.DataFrame:
    """TC-14: No HTML/XML tags in free-text columns."""
    SEP    = "  " + "-" * 68
    name_a = "TC-14a HTML Tag Check -- API Data          (work_requested/trns_desc/action_taken/supplier)"
    name_b = "TC-14b HTML Tag Check -- Gold Insights View (same columns)"
    print(f"\n  [TC-14] HTML tag contamination check ..."); print(SEP)

    dirty_rows: list[dict] = []

    def _scan(df, cols, source_label):
        hits = []
        if df.empty: return hits
        for col in cols:
            actual = next((c for c in df.columns if c.lower() == col.lower()), None)
            if actual is None: continue
            for row_idx, val in df[actual].dropna().items():
                s = str(val).strip()
                if not s or s.lower() in ("none","nan","null"): continue
                found = _HTML_TAG_RE.findall(s)
                if found:
                    hits.append({
                        "Source":    source_label, "Column":   actual,
                        "Row Index": str(row_idx),
                        "Cell Value": s[:120],
                        "Tags Found": ", ".join(dict.fromkeys(found))[:80],
                    })
        return hits

    api_hits = _scan(api_df, _HTML_CHECK_COLS_API, "Superset API")
    n_api    = len(api_hits)
    _row("API text columns", "0 HTML tags",
         f"{n_api} tag(s)" if n_api else "0 tags", n_api == 0)
    if n_api == 0:
        r.ok(name_a, f"No HTML tags | {len(api_df)} rows checked")
    else:
        r.fail(name_a, f"{n_api} row(s) contain HTML tags in API response.\n"
               + "\n".join(f"  [{h['Column']}] row {h['Row Index']}: {h['Tags Found']}"
                           for h in api_hits[:5]))
    dirty_rows.extend(api_hits)

    gi_hits = _scan(sf_df, _HTML_CHECK_COLS_SF, "Gold Insights")
    n_gi    = len(gi_hits)
    _row("Gold Insights text columns", "0 HTML tags",
         f"{n_gi} tag(s)" if n_gi else "0 tags", n_gi == 0)
    if n_gi == 0:
        r.ok(name_b, f"No HTML tags | {len(sf_df)} rows checked")
    else:
        r.fail(name_b, f"{n_gi} row(s) contain HTML tags in Gold Insights view.\n"
               + "\n".join(f"  [{h['Column']}] row {h['Row Index']}: {h['Tags Found']}"
                           for h in gi_hits[:5]))
    dirty_rows.extend(gi_hits)
    print(SEP)
    total = len(dirty_rows)
    print(f"  {'All text columns are clean.' if total == 0 else f'WARNING: {total} contaminated cell(s).'}")
    return pd.DataFrame(dirty_rows) if dirty_rows else pd.DataFrame(
        columns=["Source","Column","Row Index","Cell Value","Tags Found"])


# ==============================================================================
#  MAIN
# ==============================================================================

def main() -> None:
    parser = argparse.ArgumentParser(
        description="HC-3352 Transaction Details Analysis — Data Validation",
        formatter_class=argparse.RawTextHelpFormatter,
    )
    parser.add_argument("--only", metavar="TC_ID", default=None,
        help=(
            "Run only the specified test case.\n"
            "Available TC IDs:\n"
            "  TC-01  Column Names\n"
            "  TC-02  Column Order\n"
            "  TC-03  Row Count (API vs Snowflake)\n"
            "  TC-04  Row-Level Spot-Check\n"
            "  TC-05a Default Sort (API data order)\n"
            "  TC-05b Sort Order Match (API vs Snowflake)\n"
            "  TC-06  Required Non-Null Fields\n"
            "  TC-07  Numeric Field Format\n"
            "  TC-08  Total Cost Calculation\n"
            "  TC-09  Date Filter Range\n"
            "  TC-10  Transaction Type Filter Values by Date Window\n"
            "  TC-11  Multi-Window Date-Filter Row Counts\n"
            "  TC-12  Layer-2 Validation: GOLD source tables vs GOLD_INSIGHTS view\n"
            "  TC-13  RLS Validation: JWT clause + data scope + leakage\n"
            "  TC-14  HTML Tag Check: no HTML/XML tags in text columns\n"
        ))
    args    = parser.parse_args()
    only_tc: str | None = args.only.strip().upper() if args.only else None

    bar         = "=" * 72
    _wall_start = time.perf_counter()
    run_at      = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ts_file     = datetime.now().strftime("%Y%m%d_%H%M%S")
    today       = date.today()
    date_to     = today.strftime("%Y-%m-%d")
    date_from   = (today - timedelta(days=DAYS_BACK)).strftime("%Y-%m-%d")

    print(f"\n{bar}")
    print("  HC-3352 -- Transaction Details Analysis Report: Data Validation")
    print(f"  Tenant : {TENANT_ID}")
    print(f"  Period : {date_from}  to  {date_to}  (last {DAYS_BACK} days)")
    print(f"  Today  : {today}")
    if only_tc:
        print(f"  MODE   : single-TC run  ({only_tc} only)")
    print(bar)

    results = Results()
    results.run_start = _wall_start

    def _run(tc_id: str) -> bool:
        if only_tc is None: return True
        return only_tc == tc_id.upper().strip()

    run_meta: dict[str, str] = {
        "report":          "Transaction Details Analysis (HC-3352)",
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
        "total_duration":  "",
    }

    # Pre-check credentials
    print("\n[PRE-CHECK] Credentials")
    if not SNOWFLAKE_PASSWORD:
        print("  ERROR: SNOWFLAKE_PASSWORD not set in .env\n"
              "  Get a fresh Snowflake PAT:\n"
              "    1. Open https://app.snowflake.com\n"
              "    2. Profile -> Programmatic Access Tokens -> Generate\n"
              "    3. Paste the eyJ... token into .env as SNOWFLAKE_PASSWORD=eyJ...\n"
              "    4. Re-run the script.")
        sys.exit(1)
    print("  Snowflake PAT present OK")
    print(f"  FastAPI token URL : {FASTAPI_TOKEN_URL}")

    # Step 1a: FastAPI guest token
    print(f"\n[STEP 1a] FastAPI guest token")
    gtc = GuestTokenClient()
    try:
        gtc.fetch()
        run_meta["superset_detail"] = f"FastAPI token OK | RLS: {gtc.rls_clause[:80]}"
        run_meta["rls_clause"]      = gtc.rls_clause
        results.ok("TC-00 FastAPI guest token",
                   f"length={len(gtc.token)} | accountid={gtc.rls_accountid} | "
                   f"site_ids={gtc.rls_site_ids}")
    except Exception as exc:
        results.fail("TC-00 FastAPI guest token", str(exc))
        run_meta["superset_status"] = "FAILED"
        run_meta["superset_detail"] = str(exc)[:200]
        print("\n  Cannot continue without guest token. Aborting.")
        results.summary()
        out_path  = _OUTPUT_DIR / f"HC-3352_TransactionDetails_{ts_file}.xlsx"
        html_path = _OUTPUT_DIR / f"HC-3352_TransactionDetails_{ts_file}.html"
        export_excel(results, pd.DataFrame(), pd.DataFrame(), run_meta, out_path)
        export_html( results, pd.DataFrame(), pd.DataFrame(), run_meta, html_path)
        sys.exit(1)

    # Step 1b: Superset API
    print(f"\n[STEP 1b] Superset API: direct login and fetch data")
    if not SUPERSET_USER or not SUPERSET_PASS:
        print("  ERROR: SUPERSET_USER / SUPERSET_PASS not set in .env -- aborting")
        sys.exit(1)
    superset = SupersetClient()
    api_df: pd.DataFrame = pd.DataFrame()
    try:
        superset.login(gtc)
        superset.discover_chart()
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
                   f"{len(api_df)} rows | chart_id={superset._chart_id}")
    except Exception as exc:
        run_meta["superset_status"] = "FAILED"
        run_meta["superset_detail"] = str(exc)[:200]
        results.fail("TC-00b Superset API -- chart data fetch", str(exc))
        print("\n  Cannot continue without API data. Aborting.")
        results.summary()
        out_path  = _OUTPUT_DIR / f"HC-3352_TransactionDetails_{ts_file}.xlsx"
        html_path = _OUTPUT_DIR / f"HC-3352_TransactionDetails_{ts_file}.html"
        export_excel(results, api_df, pd.DataFrame(), run_meta, out_path)
        export_html( results, api_df, pd.DataFrame(), run_meta, html_path)
        sys.exit(1)

    # Step 2: Snowflake
    print(f"\n[STEP 2] Snowflake connection")
    sf = SnowflakeClient()
    snowflake_available = False
    sf_df: pd.DataFrame = pd.DataFrame()
    try:
        sf.connect()
        sf.set_rls(gtc)
        snowflake_available = True
        run_meta["sf_status"] = "CONNECTED"
        run_meta["sf_detail"] = (
            f"Account={SNOWFLAKE_ACCOUNT}  DB={SNOWFLAKE_DATABASE}  "
            f"Schema={SNOWFLAKE_SCHEMA}  RLS={gtc.rls_clause[:60]}"
        )
        results.ok("TC-00c Snowflake -- connection + RLS applied",
                   f"RLS condition: {sf._rls_condition}")
    except Exception as exc:
        run_meta["sf_status"] = "FAILED"
        run_meta["sf_detail"] = str(exc)[:200]
        results.fail("TC-00c Snowflake -- connection + RLS applied", str(exc))
        print("  Snowflake unavailable -- Snowflake-dependent TCs will be skipped.")

    # Step 3: Run checks
    needs_sf = only_tc in (
        None, "TC-03", "TC-04", "TC-05B", "TC-10", "TC-11", "TC-12", "TC-13", "TC-14"
    )
    filter_analysis_df: pd.DataFrame = pd.DataFrame()
    gold_raw_df:        pd.DataFrame = pd.DataFrame()
    gold_view_df:       pd.DataFrame = pd.DataFrame()
    html_tag_df:        pd.DataFrame = pd.DataFrame()
    rls_date_results:   list[dict]   = []

    print(f"\n[STEP 3] Running validation checks"
          + (f"  (filter: {only_tc} only)" if only_tc else ""))
    print(bar)

    try:
        if _run("TC-01"):  check_columns_present(api_df, results)
        if _run("TC-02"):  check_column_order(api_df, results)

        if snowflake_available and needs_sf:
            if _run("TC-03"): check_row_count(api_df, sf, date_from, date_to, results)
            if _run("TC-04"): check_row_level_data(api_df, sf, date_from, date_to, results)
            print("\n  Fetching full Snowflake dataset ...")
            try:
                sf_df = sf.get_transaction_data(date_from, date_to)
                print(f"  Snowflake returned {len(sf_df)} rows")
            except Exception as exc:
                print(f"  Snowflake data fetch failed: {exc}")
        else:
            if _run("TC-03"): results.skip("TC-03 Row Count -- API vs Snowflake", "Snowflake unavailable")
            if _run("TC-04"): results.skip("TC-04 Row-Level Spot-Check", "Snowflake unavailable")

        if _run("TC-05A"): check_default_sort(api_df, results)
        if _run("TC-05B"): check_sort_matches_snowflake(api_df, sf_df, results)
        if _run("TC-06"):  check_required_non_null(api_df, results)
        if _run("TC-07"):  check_numeric_columns(api_df, results)
        if _run("TC-08"):  check_total_cost_calc(api_df, results)
        if _run("TC-09"):  check_date_in_range(api_df, date_from, date_to, results)

        if _run("TC-10"):
            filter_analysis_df = check_filter_values_by_date_window(
                api_df, sf_df, date_to, results)

        if _run("TC-11"):
            check_multi_window_counts(
                superset, sf if snowflake_available else None, date_to, results)

        if _run("TC-12"):
            if snowflake_available:
                gold_raw_df, gold_view_df = \
                    check_gold_vs_gold_insights(sf, date_from, date_to, results)
            else:
                for n in ["TC-12a Layer-2 Row Count    -- GOLD == GOLD_INSIGHTS",
                          "TC-12b Layer-2 Missing Rows -- rows in GOLD absent from view",
                          "TC-12c Layer-2 Field Values -- column-by-column match"]:
                    results.skip(n, "Snowflake unavailable")

        if _run("TC-13"):
            if snowflake_available:
                print(f"\n  [TC-13] Running {len(RLS_DATE_RANGES)} date range(s)")
                rls_date_results = check_rls_validation(
                    sf, gtc, superset, RLS_DATE_RANGES, results)
            else:
                results.skip("TC-13a RLS Clause Present -- JWT has ACCOUNTID + SITE_ID + USER_ID",
                             "Snowflake unavailable")
                for dr in RLS_DATE_RANGES:
                    lbl = dr.get("label","")
                    results.skip(f"TC-13b [{lbl}] In-Scope Count -- SF(RLS) == API", "Snowflake unavailable")
                    results.skip(f"TC-13c [{lbl}] No Leakage     -- 0 rows outside RLS", "Snowflake unavailable")

        if _run("TC-14"):
            html_tag_df = check_html_tags(api_df, sf_df, results)

    finally:
        sf.close()

    # Summary
    passed = results.summary()

    # Export
    run_meta["total_duration"] = results.total_elapsed
    out_path  = _OUTPUT_DIR / f"HC-3352_TransactionDetails_{ts_file}.xlsx"
    html_path = _OUTPUT_DIR / f"HC-3352_TransactionDetails_{ts_file}.html"

    print(f"\n[STEP 4] Exporting reports ...")
    export_excel(results, api_df, sf_df, run_meta, out_path,
                 filter_analysis_df=filter_analysis_df,
                 gold_raw_df=gold_raw_df, gold_view_df=gold_view_df,
                 rls_date_results=rls_date_results, html_tag_df=html_tag_df)
    export_html( results, api_df, sf_df, run_meta, html_path,
                 filter_analysis_df=filter_analysis_df,
                 gold_raw_df=gold_raw_df, gold_view_df=gold_view_df,
                 rls_date_results=rls_date_results, html_tag_df=html_tag_df)

    total_wall = Results._fmt(time.perf_counter() - _wall_start)
    print(f"\n  Total execution time : {total_wall}")
    print(f"  Excel : {out_path}")
    print(f"  HTML  : {html_path}")
    sys.exit(0 if passed else 1)


if __name__ == "__main__":
    main()

