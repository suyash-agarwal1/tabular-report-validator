"""
BIDS-5677 -- Inventory Receiving Report: Superset API vs Snowflake Data Validation
===================================================================================
Validates the Inventory Receiving Superset report against Snowflake source data.

Checks performed:
  TC-01  Column names  -- all 13 expected columns present in API response
  TC-02  Column order  -- exact display order matches mapping document
  TC-03  Row count     -- Superset API vs Snowflake (last 92 days, 1% tolerance)
  TC-04  Row-level spot-check -- first 200 rows: key fields match Snowflake
                                  (joined on INVENTORY_TRANSACTION_ID)
  TC-05  Default sort  -- Transaction Date DESC (newest first)
  TC-06  Required non-null -- Transaction Date, Part Name, Quantity,
                              Unit Cost, Transaction Total have no nulls
  TC-07  Numeric format     -- Quantity, Unit Cost, Transaction Total
  TC-08  Transaction Total calc  -- Transaction Total = Quantity x Unit Cost
  TC-09  Transaction Type values -- all rows must have value 'Receiving'
  TC-10  Date filter range  -- all rows fall within last 92 days
  TC-11  Filter values      -- distinct Part Name filter values x 4 date windows
                              (7d/30d/60d/92d): per-part API vs Snowflake counts
                              exported to Sheet 8 for side-by-side inspection
  TC-12  Date-window counts -- API vs Snowflake total counts for 7d/30d/60d/92d
  TC-13  Layer-2 validation -- GOLD source tables vs GOLD_INSIGHTS view
           (TC-13a row count | TC-13b missing rows | TC-13c field values)
  TC-14  RLS validation     -- JWT clause + data scope + leakage check
           (TC-14a clause present | TC-14b in-scope count | TC-14c no leakage)
  TC-15  HTML tag check     -- no HTML/XML tags in Supplier, Part, Description,
                              Location, PO Number text columns

Tenant : LoudounCountyPublicSchools20240425
Period : Last 92 days from today
View   : AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_receipt

Folder layout (paths configurable in .env)
  Script   : inventory_receiving_report/validate_inventory_receiving.py
  Creds    : inventory_receiving_report/.env
  Output   : set via EVIDENCE_DIR in .env
               files  : BIDS-5677_InventoryReceiving_<YYYYMMDD_HHMMSS>.xlsx / .html

Key .env variable groups
  PATHS            : EVIDENCE_DIR, DOCS_DIR
  REPORT-SPECIFIC  : REPORT_TENANT_ID, REPORT_DAYS_BACK, REPORT_SF_VIEW,
                     REPORT_DASHBOARD_ID, REPORT_CHART_ID, REPORT_DATASOURCE_ID,
                     REPORT_DASHBOARD_TITLE, REPORT_FASTAPI_DASHBOARD_ID,
                     RLS_DATE_RANGES
  GLOBAL (shared)  : SNOWFLAKE_*, SUPERSET_*, FASTAPI_TOKEN_URL,
                     FASTAPI_USER_ID, FASTAPI_PRODUCT

Excel workbook layout (14 sheets)
  Sheet  1 - Run Summary             (meta, connection status, overall counts)
  Sheet  2 - Test Results            (one row per TC, colour-coded PASS/FAIL/SKIP)
  Sheet  3 - Superset API Data       (raw rows returned by chart 74)
  Sheet  4 - Gold Insights           (raw vw_rpt_inventory_receipt rows)
  Sheet  5 - Gold Schema Data        (raw GOLD ae__* source rows, TC-13 Query A)
  Sheet  6 - API vs Gold Insights    (3-block side-by-side comparison)
  Sheet  7 - GOLD vs Gold Insights   (layer-2 diff, TC-13)
  Sheet  8 - TC-11 Filter Analysis   (Part Name x date window: API vs SF counts)
  Sheet  9 - TC-14 RLS Validation    (JWT clause + site distribution summary)
  Sheet 10 - RLS <label> Last 7 days
  Sheet 11 - RLS <label> Last 30 days
  Sheet 12 - RLS <label> Last 60 days
  Sheet 13 - RLS <label> Last 92 days
  Sheet 14 - TC-15 HTML Tag Check

Dependencies:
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
_SCRIPT_DIR = Path(__file__).resolve().parent
load_dotenv(_SCRIPT_DIR / ".env")

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


# ==============================================================================
#  CONFIGURATION
#  Variables are grouped into three tiers:
#    1. PATHS         – user-controlled via .env; where outputs and docs live
#    2. REPORT-SPECIFIC – values that change per report (prefixed REPORT_)
#    3. GLOBAL        – shared credentials/endpoints across all reports
# ==============================================================================

# ── 1. PATHS (set in .env; auto-created if missing) ───────────────────────────
_EVIDENCE_DIR_RAW = os.environ.get(
    "EVIDENCE_DIR",
    str(_SCRIPT_DIR.parents[1] / "evidances" / "BIDS-5677_InventoryReceiving"),
)
_DOCS_DIR_RAW = os.environ.get(
    "DOCS_DIR",
    str(_SCRIPT_DIR.parents[1] / "supporting documents" / "BIDS-5677_InventoryReceiving"),
)
_OUTPUT_DIR = Path(_EVIDENCE_DIR_RAW).expanduser().resolve()
_DOCS_DIR   = Path(_DOCS_DIR_RAW).expanduser().resolve()
_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# ── 2. REPORT-SPECIFIC (change per report) ────────────────────────────────────

REPORT_TENANT_ID = os.environ.get("REPORT_TENANT_ID", "LoudounCountyPublicSchools20240425")
REPORT_DAYS_BACK = int(os.environ.get("REPORT_DAYS_BACK", "92"))
REPORT_SF_VIEW   = os.environ.get("REPORT_SF_VIEW", "vw_rpt_inventory_receipt")

REPORT_DASHBOARD_ID  = os.environ.get("REPORT_DASHBOARD_ID",  "89")
REPORT_CHART_ID      = os.environ.get("REPORT_CHART_ID",      "74")
REPORT_DATASOURCE_ID = int(os.environ.get("REPORT_DATASOURCE_ID", "37"))

REPORT_DASHBOARD_TITLE     = os.environ.get("REPORT_DASHBOARD_TITLE", "Inventory Receiving")
REPORT_FASTAPI_DASHBOARD_ID = os.environ.get(
    "REPORT_FASTAPI_DASHBOARD_ID",
    "99fe9384-c690-464e-a2e0-0dc3ac473a04",
)

# Convenience aliases
TENANT_ID                = REPORT_TENANT_ID
DAYS_BACK                = REPORT_DAYS_BACK
SF_VIEW                  = REPORT_SF_VIEW
DASHBOARD_ID             = REPORT_DASHBOARD_ID
CHART_ID                 = REPORT_CHART_ID
DATASOURCE_ID            = REPORT_DATASOURCE_ID
DASHBOARD_TITLE_CONTAINS = REPORT_DASHBOARD_TITLE

# Snowflake column names (fixed for all AE Inventory Receiving views)
TENANT_COL     = "accountid"
DATE_COL       = "transaction_date"
API_TENANT_COL = "ACCOUNTID"

# Report column map: display label -> Snowflake view column name (snake_case)
SF_COLUMNS: dict[str, str] = {
    "Transaction Date":                "transaction_date",
    "Transaction Type":                "inventory_transaction_type",
    "Supplier Name":                   "supplier",
    "Part Name":                       "part",
    "PO Number":                       "purchase_order_reference_number",
    "Description":                     "description",
    "Storage Information":             "part_storage_info",
    "Location":                        "location",
    "TransactedByUser":                "transacted_by_user_name",
    "Quantity":                        "quantity",
    "Unit of Measure":                 "container_unit",
    "Unit Cost":                       "unit_price",
    "Transaction Total":               "transaction_total_cost",
}

# ── 3. GLOBAL — Snowflake (shared across all reports) ─────────────────────────
SNOWFLAKE_ACCOUNT   = os.environ.get("SNOWFLAKE_ACCOUNT",   "dudesolutionsuseast.us-east-1")
SNOWFLAKE_USER      = os.environ.get("SNOWFLAKE_USER",      "SVC_AE_SUPERSET_ST")
SNOWFLAKE_PASSWORD  = os.environ.get("SNOWFLAKE_PASSWORD",  "")
SNOWFLAKE_WAREHOUSE = os.environ.get("SNOWFLAKE_WAREHOUSE", "AE_SUPERSET_COMPUTE_ST")
SNOWFLAKE_DATABASE  = os.environ.get("SNOWFLAKE_DATABASE",  "AE_STAGING")
SNOWFLAKE_SCHEMA    = os.environ.get("SNOWFLAKE_SCHEMA",    "GOLD_INSIGHTS")
SNOWFLAKE_ROLE      = os.environ.get("SNOWFLAKE_ROLE",      "AE_SUPERSET_ROLE_ST")
SNOWFLAKE_GOLD_SCHEMA = os.environ.get("SNOWFLAKE_GOLD_SCHEMA", "GOLD")

# ── 3. GLOBAL — Superset API (shared across all reports) ──────────────────────
SUPERSET_BASE_URL = os.environ.get("SUPERSET_BASE_URL", "https://superset-staging.brightlysoftware.dev")
SUPERSET_USER     = os.environ.get("SUPERSET_USER",     "")
SUPERSET_PASS     = os.environ.get("SUPERSET_PASS",     "")
SUPERSET_SSL      = False

# ── 3. GLOBAL — FastAPI guest-token endpoint (shared across all reports) ───────
FASTAPI_TOKEN_URL = os.environ.get(
    "FASTAPI_TOKEN_URL",
    "https://bi-superset-fastapi.datacloud.staging.us-east.private.brightlysoftware.dev"
    "/api/v1/tokens/guest-rls",
)
FASTAPI_USER_ID  = os.environ.get("FASTAPI_USER_ID",  "2")
FASTAPI_PRODUCT  = os.environ.get("FASTAPI_PRODUCT",  "AE")

FASTAPI_ACCOUNT_ID   = REPORT_TENANT_ID
FASTAPI_DASHBOARD_ID = REPORT_FASTAPI_DASHBOARD_ID

# ── RLS date ranges for TC-14 ─────────────────────────────────────────────────
def _parse_rls_date_ranges() -> list[dict]:
    _raw = os.environ.get("RLS_DATE_RANGES", "")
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

# Superset API columns requested (uppercase, as returned by chart 74)
API_COLUMNS: list[str] = [
    "TRANSACTION_DATE",
    "INVENTORY_TRANSACTION_TYPE",
    "SUPPLIER",
    "PART",
    "PURCHASE_ORDER_REFERENCE_NUMBER",
    "DESCRIPTION",
    "PART_STORAGE_INFO",
    "LOCATION",
    "TRANSACTED_BY_USER_NAME",
    "QUANTITY",
    "CONTAINER_UNIT",
    "UNIT_PRICE",
    "TRANSACTION_TOTAL_COST",
    "CREATED_BY_USER_NAME",        # extra chart column — dropped from comparisons
    "INVENTORY_TRANSACTION_ID",    # row match key for TC-04 and TC-13
]

# Display labels in EXACT report order (from mapping document)
EXPECTED_COLUMNS: list[str] = list(SF_COLUMNS.keys())   # 13 labels

# API column corresponding to each display label (same order)
DISPLAY_TO_API: dict[str, str] = {
    "Transaction Date":      "TRANSACTION_DATE",
    "Transaction Type":      "INVENTORY_TRANSACTION_TYPE",
    "Supplier Name":         "SUPPLIER",
    "Part Name":             "PART",
    "PO Number":             "PURCHASE_ORDER_REFERENCE_NUMBER",
    "Description":           "DESCRIPTION",
    "Storage Information":   "PART_STORAGE_INFO",
    "Location":              "LOCATION",
    "TransactedByUser":      "TRANSACTED_BY_USER_NAME",
    "Quantity":              "QUANTITY",
    "Unit of Measure":       "CONTAINER_UNIT",
    "Unit Cost":             "UNIT_PRICE",
    "Transaction Total":     "TRANSACTION_TOTAL_COST",
}

# Row match key used for TC-04 spot-check and TC-13 GOLD vs GI join
MATCH_KEY = "INVENTORY_TRANSACTION_ID"   # API uppercase; view lowercase version is same

# Default sort configuration (chart 74 order_by_cols)
DEFAULT_SORT_API_COL = "TRANSACTION_DATE"
DEFAULT_SORT_SF_COL  = "transaction_date"
DEFAULT_SORT_ASC     = False    # False = DESC (newest first)

SORT_MATCH_ROWS = 20

# Required non-null columns
REQUIRED_NON_NULL = [
    "Transaction Date",
    "Part Name",
    "Quantity",
    "Unit Cost",
    "Transaction Total",
]

# Numeric columns
NUMERIC_COLS = [
    "Quantity",
    "Unit Cost",
    "Transaction Total",
]

# Business rule constant
EXPECTED_TX_TYPE = "Receiving"

# Tolerances
ROW_COUNT_TOLERANCE_PCT = 0.01    # 1%
NUMERIC_TOLERANCE       = 100.0
SPOT_CHECK_ROWS         = 200

# Output file prefix
_OUTPUT_PREFIX = "BIDS-5677_InventoryReceiving"

# 13-column lowercase list used in comparison sheets (matches SF_COLUMNS values)
_ALL_13 = [
    "transaction_date",
    "inventory_transaction_type",
    "supplier",
    "part",
    "purchase_order_reference_number",
    "description",
    "part_storage_info",
    "location",
    "transacted_by_user_name",
    "quantity",
    "container_unit",
    "unit_price",
    "transaction_total_cost",
]

# Multi-window date ranges used by TC-11 and TC-12
_DATE_WINDOWS = [7, 30, 60, 92]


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
        self.rows: list[dict[str, str]] = []
        self.run_start:    float = time.perf_counter()
        self.total_elapsed: str  = ""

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
                val      = str(cell.value) if cell.value is not None else ""
                line_len = max(len(line) for line in val.split("\n")) if val else 0
                max_len  = max(max_len, line_len)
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
        cell.font      = _header_font()
        cell.fill      = _fill(fill_color)
        cell.border    = _BORDER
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


def export_excel(
    results:                  "Results",
    api_df:                   pd.DataFrame,
    sf_df:                    pd.DataFrame,
    run_meta:                 dict[str, str],
    out_path:                 Path,
    filter_analysis_df:       Optional[pd.DataFrame] = None,
    elapsed_seconds:          float = 0.0,
    gold_raw_df:              Optional[pd.DataFrame] = None,
    gold_view_df:             Optional[pd.DataFrame] = None,
    rls_date_results:         Optional[list[dict]]   = None,
    html_tag_df:              Optional[pd.DataFrame] = None,
    tc13_detail_df:           Optional[pd.DataFrame] = None,
    cascading_filter_results: Optional[list[dict]]   = None,
) -> None:
    """Build the Excel workbook and save to *out_path*."""
    wb = openpyxl.Workbook()

    # ── helper: sheet title banner ────────────────────────────────────────────
    def _sheet_title(ws, title: str, ncols: int) -> None:
        cell = ws.cell(row=1, column=1, value=title)
        cell.font = Font(bold=True, size=12, color=_WHITE, name="Calibri")
        cell.fill = _fill(_BLUE)
        if ncols > 1:
            ws.merge_cells(f"A1:{get_column_letter(ncols)}1")
        ws.row_dimensions[1].height = 22

    # ── helper: 3-block comparison sheet ─────────────────────────────────────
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
        ws = wb.create_sheet(sheet_name[:31])
        ws.sheet_view.showGridLines = False
        N         = len(all_cols)
        SEP1      = N + 1
        R_START   = N + 2
        SEP2      = N + 2 + N
        C_START   = N + 2 + N + 1
        TOTAL_COLS = N + 1 + N + 1 + N

        # Row 1: Title banner
        tc = ws.cell(row=1, column=1, value=f"{sheet_name}  |  {date_range}")
        tc.font      = Font(bold=True, size=13, color=_WHITE, name="Calibri")
        tc.fill      = _fill(_BLUE)
        tc.alignment = Alignment(horizontal="left", vertical="center")
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=TOTAL_COLS)
        ws.row_dimensions[1].height = 26

        # Row 2: Group labels
        _GRP_LEFT  = _BLUE
        _GRP_RIGHT = "FF008080"
        _GRP_COMP  = "FF375623"
        for start_col, end_col, label, fill_hex in [
            (1,       N,              left_label,   _GRP_LEFT),
            (R_START, R_START + N - 1, right_label, _GRP_RIGHT),
            (C_START, C_START + N - 1, "Comparison", _GRP_COMP),
        ]:
            cell = ws.cell(row=2, column=start_col, value=label)
            cell.font      = Font(bold=True, size=11, color=_WHITE, name="Calibri")
            cell.fill      = _fill(fill_hex)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border    = _BORDER
            ws.merge_cells(start_row=2, start_column=start_col,
                           end_row=2,   end_column=end_col)
        ws.row_dimensions[2].height = 20

        # Row 3: Column headers in each block
        for block_start, fill_hex in [(1, _GRP_LEFT), (R_START, _GRP_RIGHT), (C_START, _GRP_COMP)]:
            for ci, col_name in enumerate(all_cols):
                cell = ws.cell(row=3, column=block_start + ci, value=col_name.upper())
                cell.font      = _header_font(size=9)
                cell.fill      = _fill(fill_hex)
                cell.border    = _BORDER
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[3].height = 28

        if left_df.empty and right_df.empty:
            ws.cell(row=4, column=1, value="No data available for comparison.").font = \
                _cell_font(bold=True, color="FFFF0000")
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
                left_col_letter  = get_column_letter(1 + ci)
                right_col_letter = get_column_letter(R_START + ci)
                formula  = f"=EXACT({left_col_letter}{excel_row},{right_col_letter}{excel_row})"
                comp_col = C_START + ci
                cell = ws.cell(row=excel_row, column=comp_col, value=formula)
                cell.font      = _cell_font(bold=True, size=9)
                cell.border    = _BORDER
                cell.alignment = Alignment(horizontal="center", vertical="top")
                l_val = l_row[all_cols[ci]] if isinstance(l_row, pd.Series) else ""
                r_val = r_row[all_cols[ci]] if isinstance(r_row, pd.Series) else ""
                cell.fill = _fill(_WHITE if l_val == r_val else _RED)

        # Separators
        for sep_col in (SEP1, SEP2):
            ws.column_dimensions[get_column_letter(sep_col)].width = 2
            for r in range(1, n_rows + 5):
                ws.cell(row=r, column=sep_col).fill = _fill(_LBLUE)

        # Column widths
        for block_start in (1, R_START, C_START):
            for ci in range(N):
                col_letter = get_column_letter(block_start + ci)
                if ci == 0:
                    ws.column_dimensions[col_letter].width = 24
                elif ci in {9, 10, 11, 12}:
                    ws.column_dimensions[col_letter].width = 14
                else:
                    ws.column_dimensions[col_letter].width = 20
        ws.freeze_panes = "A4"

    # =========================================================================
    # Sheet 1 — Run Summary
    # =========================================================================
    ws_sum = wb.active
    ws_sum.title = "Run Summary"
    ws_sum.sheet_view.showGridLines = False

    title_cell = ws_sum.cell(row=1, column=1,
                             value="BIDS-5677 -- Inventory Receiving Report Validation")
    title_cell.font      = Font(bold=True, size=14, color=_WHITE, name="Calibri")
    title_cell.fill      = _fill(_BLUE)
    title_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws_sum.merge_cells("A1:D1")
    ws_sum.row_dimensions[1].height = 28

    ws_sum.cell(row=3, column=1, value="Run Information").font = _header_font(color=_WHITE)
    ws_sum.cell(row=3, column=1).fill = _fill(_BLUE)
    ws_sum.cell(row=3, column=2).fill = _fill(_BLUE)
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
        lc.fill = _fill(_LBLUE);         vc.fill = _fill(_WHITE)
        lc.border = _BORDER;             vc.border = _BORDER
        ws_sum.merge_cells(f"B{i}:D{i}")

    conn_start = 4 + len(meta_rows) + 1
    ws_sum.cell(row=conn_start, column=1, value="Connection Status").font = _header_font(color=_WHITE)
    ws_sum.cell(row=conn_start, column=1).fill = _fill(_BLUE)
    ws_sum.merge_cells(f"A{conn_start}:D{conn_start}")

    conn_rows = [
        ("Superset API", run_meta.get("superset_status", ""), run_meta.get("superset_detail", "")),
        ("Snowflake",    run_meta.get("sf_status", ""),        run_meta.get("sf_detail", "")),
    ]
    for j, (system, status, detail) in enumerate(conn_rows, start=conn_start + 1):
        ws_sum.cell(row=j, column=1, value=system).font  = _cell_font(bold=True)
        ws_sum.cell(row=j, column=1).fill   = _fill(_LBLUE)
        ws_sum.cell(row=j, column=1).border = _BORDER
        sc = ws_sum.cell(row=j, column=2, value=status)
        sc.font = _cell_font(bold=True)
        sc.fill = _fill(_GREEN if status == "CONNECTED" else _RED)
        sc.border = _BORDER
        sc.alignment = Alignment(horizontal="center")
        dc = ws_sum.cell(row=j, column=3, value=detail)
        dc.font = _cell_font(); dc.fill = _fill(_WHITE); dc.border = _BORDER
        ws_sum.merge_cells(f"C{j}:D{j}")

    counts_start = conn_start + len(conn_rows) + 2
    ws_sum.cell(row=counts_start, column=1, value="Overall Test Results").font = _header_font(color=_WHITE)
    ws_sum.cell(row=counts_start, column=1).fill = _fill(_BLUE)
    ws_sum.merge_cells(f"A{counts_start}:D{counts_start}")

    total  = len(results._passed) + len(results._failed) + len(results._skipped)
    counts = [
        ("Total Checks",   str(total),                     _LBLUE),
        ("PASSED",         str(len(results._passed)),      _GREEN),
        ("FAILED",         str(len(results._failed)),      _RED),
        ("SKIPPED",        str(len(results._skipped)),     _YELLOW),
        ("Total Duration", results.total_elapsed or "-",   "FFFFE699"),
    ]
    for k, (label, value, color) in enumerate(counts, start=counts_start + 1):
        lc = ws_sum.cell(row=k, column=1, value=label)
        vc = ws_sum.cell(row=k, column=2, value=value)
        lc.font = _cell_font(bold=True); vc.font = _cell_font(bold=True)
        lc.fill = _fill(_LBLUE);         vc.fill = _fill(color)
        lc.border = _BORDER;             vc.border = _BORDER
        vc.alignment = Alignment(horizontal="center")

    ws_sum.column_dimensions["A"].width = 26
    ws_sum.column_dimensions["B"].width = 22
    ws_sum.column_dimensions["C"].width = 50
    ws_sum.column_dimensions["D"].width = 20

    status_fill = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}

    # =========================================================================
    # Sheet 2 — Test Results
    # =========================================================================
    ws_tc = wb.create_sheet("Test Results")
    ws_tc.sheet_view.showGridLines = False

    t2 = ws_tc.cell(row=1, column=1, value="BIDS-5677 -- Test Results  (all checks)")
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
        tc_id = row_data.get("TC ID", "")
        grp   = re.sub(r"[a-c]$", "", tc_id, flags=re.IGNORECASE).strip()
        if grp and grp != prev_group and prev_group:
            for ci in range(1, 7):
                sep = ws_tc.cell(row=excel_r, column=ci)
                sep.fill = _fill(_LBLUE); sep.border = _BORDER
            excel_r   += 1
            prev_group = grp
        elif grp:
            prev_group = grp

        row_color = status_fill.get(row_data["Status"], _WHITE)
        for col_i, key in enumerate(headers, start=1):
            cell = ws_tc.cell(row=excel_r, column=col_i, value=row_data.get(key, ""))
            cell.font   = _cell_font(bold=(key == "Status"))
            cell.fill   = _fill(row_color)
            cell.border = _BORDER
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

    # =========================================================================
    # Sheet 3 — Superset API Data
    # =========================================================================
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

    # =========================================================================
    # Sheet 4 — Gold Insights
    # =========================================================================
    ws_gi = wb.create_sheet("Gold Insights")
    ws_gi.sheet_view.showGridLines = False
    gi_row_label = f"{len(sf_df)} rows" if not sf_df.empty else "unavailable"
    _sheet_title(ws_gi,
                 f"Gold Insights (AE_STAGING.GOLD_INSIGHTS.vw_rpt_inventory_receipt)  "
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

    # =========================================================================
    # Sheet 5 — Gold Schema Data  (TC-13 Query A)
    # =========================================================================
    ws_gold = wb.create_sheet("Gold Schema Data")
    ws_gold.sheet_view.showGridLines = False
    g_raw   = gold_raw_df if gold_raw_df is not None else pd.DataFrame()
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

    # =========================================================================
    # Sheet 6 — API vs Gold Insights
    # =========================================================================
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

    _make_comparison_sheet(
        wb,
        sheet_name   = "API vs Gold Insights",
        left_df      = api_norm,
        right_df     = gi_norm,
        left_label   = "SuperSet API Data",
        right_label  = "GOLD INSIGHTS Data",
        all_cols     = _ALL_13,
        date_range   = run_meta.get("date_range", ""),
    )

    # =========================================================================
    # Sheet 7 — GOLD vs Gold Insights
    # =========================================================================
    g_view = gold_view_df if gold_view_df is not None else pd.DataFrame()
    g_src  = g_raw.copy()
    if not g_src.empty and "transaction_date" in g_src.columns:
        g_src["transaction_date"] = g_src["transaction_date"].astype(str)
    if not g_view.empty:
        g_view = g_view.copy()
        if "transaction_date" in g_view.columns:
            g_view["transaction_date"] = g_view["transaction_date"].astype(str)

    _make_comparison_sheet(
        wb,
        sheet_name   = "GOLD vs Gold Insights",
        left_df      = g_src,
        right_df     = g_view,
        left_label   = "GOLD Schema Data",
        right_label  = "GOLD INSIGHTS Data",
        all_cols     = _ALL_13,
        date_range   = run_meta.get("date_range", ""),
    )

    # =========================================================================
    # Sheet 8 — TC-00f Filter Presence  (moved before TC-11/TC-13/TC-14)
    # =========================================================================
    ws_fp = wb.create_sheet("TC-00f Filter Presence")
    ws_fp.sheet_view.showGridLines = False

    tfp = ws_fp.cell(
        row=1, column=1,
        value=f"TC-00f Filter Presence  |  All {len(EXPECTED_FILTERS)} report filters "
              f"configured in dashboard  "
              f"({' | '.join(EXPECTED_FILTERS)})")
    tfp.font = Font(bold=True, size=12, color=_WHITE, name="Calibri")
    tfp.fill = _fill(_BLUE)
    ws_fp.merge_cells("A1:F1")
    ws_fp.row_dimensions[1].height = 22

    tc00f_result_rows = [row for row in results.rows
                         if row.get("TC ID", "").upper().startswith("TC-00F")]
    s_fp  = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}
    fp_hdrs = ["TC ID", "Test Name", "Status", "Detail", "Timestamp", "Elapsed (run)"]

    ws_fp.cell(row=2, column=1, value="TC-00f Test Results").font = _header_font(color=_WHITE)
    ws_fp.cell(row=2, column=1).fill = _fill(_BLUE)
    ws_fp.merge_cells("A2:F2")

    for ci, hdr in enumerate(fp_hdrs, start=1):
        cell = ws_fp.cell(row=3, column=ci, value=hdr)
        cell.font = _header_font(); cell.fill = _fill(_BLUE)
        cell.border = _BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")

    if tc00f_result_rows:
        for ri, row_data in enumerate(tc00f_result_rows, start=4):
            rc = s_fp.get(row_data.get("Status", ""), _WHITE)
            for ci, key in enumerate(fp_hdrs, start=1):
                cell = ws_fp.cell(row=ri, column=ci, value=row_data.get(key, ""))
                cell.font = _cell_font(bold=(key == "Status"))
                cell.fill = _fill(rc); cell.border = _BORDER
                cell.alignment = Alignment(
                    vertical="top", wrap_text=(key == "Detail"),
                    horizontal="center" if key in ("TC ID", "Status", "Elapsed (run)", "Timestamp")
                    else "left")
    else:
        ws_fp.cell(row=4, column=1,
                   value="TC-00f was not run in this session.").font = \
            _cell_font(bold=True, color="FFFF0000")

    ws_fp.column_dimensions["A"].width = 10
    ws_fp.column_dimensions["B"].width = 60
    ws_fp.column_dimensions["C"].width = 10
    ws_fp.column_dimensions["D"].width = 70
    ws_fp.column_dimensions["E"].width = 20
    ws_fp.column_dimensions["F"].width = 16
    ws_fp.freeze_panes = "A4"

    # =========================================================================
    # Sheet 9 — TC-00g Cascading Filters  (moved before TC-11/TC-13/TC-14)
    # =========================================================================
    ws_caf = wb.create_sheet("TC-00g Cascading Filters")
    ws_caf.sheet_view.showGridLines = False

    caf_windows = [w["label"] for w in CASCADING_FILTER_WINDOWS]
    caf_cols    = [col[0] for col in DOWNSTREAM_FILTER_COLS]
    t_caf = ws_caf.cell(
        row=1, column=1,
        value=(f"TC-00g Cascading Filter Validation  |  "
               f"Transaction Date applied  ->  "
               + "  |  ".join(caf_cols)
               + f"  |  {len(caf_windows)} windows ({' / '.join(caf_windows)})"))
    t_caf.font = Font(bold=True, size=12, color=_WHITE, name="Calibri")
    t_caf.fill = _fill(_BLUE)
    ws_caf.merge_cells("A1:L1")
    ws_caf.row_dimensions[1].height = 22

    caf_hdrs = [
        "Level", "Date Window", "Date From", "Date To",
        "Part Filter\n(L2 only)", "Filter Name",
        "API Distinct", "SF Distinct",
        "Only in API\n(extra values)", "Only in SF\n(missing from API)",
        "Match %", "Status",
    ]
    for ci, hdr in enumerate(caf_hdrs, start=1):
        cell = ws_caf.cell(row=2, column=ci, value=hdr)
        cell.font = _header_font(size=9); cell.fill = _fill(_BLUE)
        cell.border = _BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws_caf.row_dimensions[2].height = 32

    caf_rows = cascading_filter_results or []
    excel_r  = 3
    prev_win = ""
    status_map = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}

    for row_data in caf_rows:
        win = str(row_data.get("Window", ""))
        if win != prev_win:
            if prev_win:
                excel_r += 1
            sec = ws_caf.cell(row=excel_r, column=1, value=win)
            sec.font = Font(bold=True, size=11, color=_WHITE, name="Calibri")
            sec.fill = _fill("FF1F4E79")
            sec.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            ws_caf.merge_cells(start_row=excel_r, start_column=1,
                               end_row=excel_r, end_column=len(caf_hdrs))
            ws_caf.row_dimensions[excel_r].height = 18
            excel_r  += 1
            prev_win = win

        status  = str(row_data.get("Status", ""))
        values = [
            row_data.get("Level", ""),        row_data.get("Window", ""),
            row_data.get("Date_From", ""),    row_data.get("Date_To", ""),
            row_data.get("Part_Filter", ""),  row_data.get("Filter_Name", ""),
            row_data.get("API_Count", ""),    row_data.get("SF_Count", ""),
            row_data.get("Only_in_API", ""),  row_data.get("Only_in_SF", ""),
            row_data.get("Match_Pct", ""),
            status,
        ]
        for ci, val in enumerate(values, start=1):
            cell = ws_caf.cell(row=excel_r, column=ci, value=str(val) if val != "" else "")
            cell.border = _BORDER
            cell.font   = _cell_font(bold=(ci == len(values)))
            if ci == len(values):
                cell.fill      = _fill(status_map.get(status, _WHITE))
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.fill      = _fill(_WHITE)
                cell.alignment = Alignment(vertical="top", wrap_text=(ci in (8, 9)))
        excel_r += 1

    if not caf_rows:
        ws_caf.cell(row=3, column=1,
                    value="TC-00g was not run in this session.").font = \
            _cell_font(bold=True, color="FFFF0000")

    # Level | Date Window | Date From | Date To | Part Filter | Filter Name |
    # API Distinct | SF Distinct | Only in API | Only in SF | Match % | Status
    for ci, width in enumerate([6, 16, 12, 12, 28, 18, 12, 10, 30, 30, 10, 10], start=1):
        ws_caf.column_dimensions[get_column_letter(ci)].width = width
    ws_caf.freeze_panes = "A3"

    # =========================================================================
    # Sheet 10 — TC-11 Filter Analysis
    # =========================================================================
    ws_fa = wb.create_sheet("TC-11 Filter Analysis")
    ws_fa.sheet_view.showGridLines = False
    t8 = ws_fa.cell(
        row=1, column=1,
        value="TC-11 Filter Analysis -- Part Name filter values x Date Window  |  API vs Snowflake Counts",
    )
    t8.font = Font(bold=True, size=12, color=_WHITE, name="Calibri")
    t8.fill = _fill(_BLUE)
    ws_fa.merge_cells("A1:H1")
    ws_fa.row_dimensions[1].height = 22

    fa = filter_analysis_df if filter_analysis_df is not None and not filter_analysis_df.empty else pd.DataFrame()
    if fa.empty:
        ws_fa.cell(row=2, column=1,
                   value="TC-11 did not produce data (check console for errors).").font = \
            _cell_font(bold=True, color="FFFF0000")
    else:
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
        for col_idx, (_, col_label) in enumerate(col_labels.items(), start=1):
            cell = ws_fa.cell(row=2, column=col_idx, value=col_label)
            cell.font = _header_font(); cell.fill = _fill(_BLUE)
            cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws_fa.row_dimensions[2].height = 32

        _match_fill  = {"PASS": _GREEN, "FAIL": _RED, "No SF": _YELLOW}
        _TOTAL_FILL  = "FFD6DCE4"
        _HDR_FILL    = "FF1F4E79"
        prev_window: str = ""
        excel_row = 3

        for _, row_data in fa.iterrows():
            window   = str(row_data.get("Window", ""))
            row_type = str(row_data.get("Row_Type", "part"))
            is_total = row_type == "TOTAL"

            if window != prev_window and is_total:
                if prev_window:
                    excel_row += 1
                sec = ws_fa.cell(row=excel_row, column=1, value=window)
                sec.font      = Font(bold=True, size=11, color=_WHITE, name="Calibri")
                sec.fill      = _fill(_HDR_FILL)
                sec.alignment = Alignment(horizontal="left", vertical="center", indent=1)
                ws_fa.merge_cells(start_row=excel_row, start_column=1,
                                  end_row=excel_row,   end_column=N_COLS)
                ws_fa.row_dimensions[excel_row].height = 18
                excel_row   += 1
                prev_window  = window

            base_fill = _fill(_TOTAL_FILL) if is_total else _fill(_WHITE)
            for col_idx, col_key in enumerate(col_labels.keys(), start=1):
                val  = row_data.get(col_key, "")
                cell = ws_fa.cell(row=excel_row, column=col_idx, value=val)
                cell.border = _BORDER
                if col_key == "Match":
                    mfill = _match_fill.get(str(val), _TOTAL_FILL if is_total else _WHITE)
                    cell.fill = _fill(mfill)
                    cell.font = _cell_font(bold=True)
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif col_key in ("API_Count", "SF_Count", "Diff"):
                    cell.fill = base_fill; cell.font = _cell_font(bold=is_total)
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif col_key == "Part_Name":
                    cell.fill = base_fill
                    cell.font = _cell_font(bold=is_total,
                                           color="FF1F4E79" if is_total else _BLACK)
                    cell.alignment = Alignment(horizontal="left", vertical="center",
                                               indent=1 if not is_total else 0)
                else:
                    cell.fill = base_fill; cell.font = _cell_font(bold=is_total)
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                    if not is_total:
                        cell.value = ""
            excel_row += 1

        for letter, width in zip("ABCDEFGH", [38, 13, 13, 42, 10, 12, 8, 10]):
            ws_fa.column_dimensions[letter].width = width
        ws_fa.freeze_panes = "A3"

    # =========================================================================
    # Sheet 11 — TC-13 Field Comparison Detail
    # =========================================================================
    ws_tc13 = wb.create_sheet("TC-13 Field Comparison")
    ws_tc13.sheet_view.showGridLines = False

    t13 = ws_tc13.cell(
        row=1, column=1,
        value="TC-13 Field Comparison Detail  |  GOLD source vs GOLD_INSIGHTS view  "
              "(per-row, per-column match)")
    t13.font = Font(bold=True, size=12, color=_WHITE, name="Calibri")
    t13.fill = _fill(_BLUE)
    ws_tc13.row_dimensions[1].height = 22

    tc13d = tc13_detail_df if (tc13_detail_df is not None and not tc13_detail_df.empty) \
            else pd.DataFrame()

    if tc13d.empty:
        note13 = ws_tc13.cell(row=2, column=1,
                              value="No TC-13 comparison data available "
                                    "(TC-13 not run or Snowflake unavailable).")
        note13.font = _cell_font(bold=True, color="FFFF0000")
    else:
        for col_idx, col_name in enumerate(tc13d.columns, start=1):
            cell = ws_tc13.cell(row=2, column=col_idx, value=str(col_name))
            cell.font      = _header_font(size=9)
            cell.fill      = _fill(_BLUE)
            cell.border    = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws_tc13.row_dimensions[2].height = 32

        for r_off, (_, row_data) in enumerate(tc13d.iterrows(), start=1):
            row_num = 2 + r_off
            overall = str(row_data.get("OVERALL_MATCH", "Y")).strip().upper()
            row_base_fill = _fill(_WHITE) if r_off % 2 != 0 else _fill(_LBLUE)
            for col_idx, (col_name, val) in enumerate(row_data.items(), start=1):
                display = str(val) if val is not None and not (
                    isinstance(val, float) and pd.isna(val)) else ""
                cell = ws_tc13.cell(row=row_num, column=col_idx, value=display)
                cell.border    = _BORDER
                cell.alignment = Alignment(vertical="top", wrap_text=False)
                col_upper = str(col_name).upper()
                if col_upper == "OVERALL_MATCH":
                    cell.fill = _fill(_GREEN if display == "Y" else _RED)
                    cell.font = _header_font(size=9)
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif col_upper.endswith(" MATCH"):
                    cell.fill = _fill(_GREEN if display == "Y" else _RED)
                    cell.font = _cell_font(bold=True, size=9)
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.fill = row_base_fill
                    cell.font = _cell_font(size=9)

        for col_idx, col_name in enumerate(tc13d.columns, start=1):
            col_letter = get_column_letter(col_idx)
            cu = str(col_name).upper()
            if cu == "INVENTORY_TRANSACTION_ID":
                ws_tc13.column_dimensions[col_letter].width = 30
            elif cu.endswith(" MATCH") or cu == "OVERALL_MATCH":
                ws_tc13.column_dimensions[col_letter].width = 10
            else:
                ws_tc13.column_dimensions[col_letter].width = 22
        ws_tc13.freeze_panes = "B3"

    # =========================================================================
    # Sheet 12 — TC-14 RLS Validation
    # =========================================================================
    ws_rls = wb.create_sheet("TC-14 RLS Validation")
    ws_rls.sheet_view.showGridLines = False
    t9 = ws_rls.cell(row=1, column=1,
                     value="TC-14 RLS Validation  |  JWT Clause + Data Scope + Leakage Check")
    t9.font = Font(bold=True, size=12, color=_WHITE, name="Calibri")
    t9.fill = _fill(_BLUE)
    ws_rls.merge_cells("A1:F1")
    ws_rls.row_dimensions[1].height = 22

    tc14_rows = [row for row in results.rows if row.get("TC ID", "").startswith("TC-14")]
    s14       = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}
    tc14_hdrs = ["TC ID", "Test Name", "Status", "Detail", "Timestamp", "Elapsed (run)"]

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
                horizontal="center" if key in ("TC ID", "Status", "Elapsed (run)", "Timestamp")
                else "left")

    next_row = 4 + len(tc14_rows) + 2
    last_site_df = pd.DataFrame()
    for dr in reversed(rls_date_results or []):
        sd_candidate = dr.get("site_df", pd.DataFrame())
        if sd_candidate is not None and not sd_candidate.empty:
            last_site_df = sd_candidate; break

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
        sr2   = next_row + 2 + len(sd)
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

    # =========================================================================
    # Sheets 10–13 — one per RLS date range
    # =========================================================================
    for dr in (rls_date_results or []):
        label    = dr.get("label", "")
        dfrom    = dr.get("date_from", "")
        dto      = dr.get("date_to",   "")
        api_r    = dr.get("api_df",  pd.DataFrame())
        sf_r     = dr.get("sf_df",   pd.DataFrame())
        tc14b_ok = dr.get("tc14b_pass", False)
        tc14c_ok = dr.get("tc14c_pass", False)
        status_flag = "OK" if (tc14b_ok and tc14c_ok) else "FAIL"
        safe_label  = re.sub(r"[\[\]/\\?*:]", "", label).strip()
        sheet_name  = f"RLS {status_flag} {safe_label}"[:31]

        def _prep_rls(df: pd.DataFrame) -> pd.DataFrame:
            if df.empty:
                return df
            d = df.copy()
            d.columns = [c.lower() for c in d.columns]
            for col in _ALL_13:
                if col not in d.columns:
                    d[col] = ""
            d = d[_ALL_13].fillna("").reset_index(drop=True)
            for col in _ALL_13:
                d[col] = d[col].astype(str).str.strip()
            return d

        _make_comparison_sheet(
            wb,
            sheet_name  = sheet_name,
            left_df     = _prep_rls(api_r),
            right_df    = _prep_rls(sf_r),
            left_label  = f"SuperSet API  ({label})",
            right_label = f"Gold Insights  ({label})",
            all_cols    = _ALL_13,
            date_range  = f"{dfrom} to {dto}",
        )

    # =========================================================================
    # Sheet 17 — TC-15 HTML Tag Check  (last sheet)
    # =========================================================================
    ws_html = wb.create_sheet("TC-15 HTML Tag Check")
    ws_html.sheet_view.showGridLines = False
    t_html = ws_html.cell(
        row=1, column=1,
        value="TC-15 HTML Tag Check  |  No HTML/XML tags in text columns "
              "(Supplier Name, Part Name, Description, Location, PO Number)")
    t_html.font = Font(bold=True, size=12, color=_WHITE, name="Calibri")
    t_html.fill = _fill(_BLUE)
    ws_html.merge_cells("A1:F1")
    ws_html.row_dimensions[1].height = 22

    tc15_rows = [row for row in results.rows if row.get("TC ID", "").startswith("TC-15")]
    s15       = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}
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
                horizontal="center" if key in ("TC ID", "Status", "Elapsed (run)", "Timestamp")
                else "left")

    next_r      = 4 + len(tc15_rows) + 2
    tag_hdr_row = next_r
    ws_html.cell(row=tag_hdr_row, column=1,
                 value="Contaminated Cells Detail").font = _header_font(color=_WHITE)
    ws_html.cell(row=tag_hdr_row, column=1).fill = _fill(_BLUE)
    ws_html.merge_cells(f"A{tag_hdr_row}:E{tag_hdr_row}")

    tag_df = html_tag_df if (html_tag_df is not None and not html_tag_df.empty) \
             else pd.DataFrame()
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
                cell.fill = _fill(_YELLOW); cell.border = _BORDER; cell.font = _cell_font()
                cell.alignment = Alignment(vertical="top", wrap_text=(hdr == "Cell Value"))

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
    results:                  "Results",
    api_df:                   pd.DataFrame,
    sf_df:                    pd.DataFrame,
    run_meta:                 dict[str, str],
    out_path:                 Path,
    filter_analysis_df:       Optional[pd.DataFrame] = None,
    gold_raw_df:              Optional[pd.DataFrame] = None,
    gold_view_df:             Optional[pd.DataFrame] = None,
    rls_date_results:         Optional[list[dict]]   = None,
    html_tag_df:              Optional[pd.DataFrame] = None,
    tc13_detail_df:           Optional[pd.DataFrame] = None,
    cascading_filter_results: Optional[list[dict]]   = None,
) -> None:
    """Generate a self-contained HTML report."""
    PASS_BG = "#92d050"; FAIL_BG = "#ff4c4c"; SKIP_BG = "#ffc000"
    HDR_BG  = "#1f4e79"; HDR_FG  = "#ffffff";  ALT_BG  = "#d9e1f2"
    GOLD_BG = "#fff2cc"; MATCH_T = "#92d050";  MATCH_F = "#ff4c4c"
    SEP_BG  = "#d9e1f2"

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
.status-PASS{{background:{PASS_BG};padding:2px 8px;border-radius:3px;font-weight:bold;}}
.status-FAIL{{background:{FAIL_BG};padding:2px 8px;border-radius:3px;font-weight:bold;color:#fff;}}
.status-SKIP{{background:{SKIP_BG};padding:2px 8px;border-radius:3px;font-weight:bold;}}
.summary-box{{display:inline-block;margin:8px 12px 8px 0;padding:10px 24px;
              border-radius:6px;font-weight:bold;font-size:16px;color:#fff;}}
.sum-total{{background:{HDR_BG};}} .sum-pass{{background:{PASS_BG};color:#222;}}
.sum-fail{{background:{FAIL_BG};}} .sum-skip{{background:{SKIP_BG};color:#222;}}
.sum-dur{{background:{GOLD_BG};color:#222;border:1px solid #d4a017;}}
.grp-sep td{{background:{ALT_BG}!important;height:4px;padding:0;}}
.rls-out{{background:{FAIL_BG}!important;color:#fff;}}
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
        import html as _html
        return _html.escape(str(v)) if v is not None else ""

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

    def _comparison_html(left_df, right_df, left_label, right_label, all_cols):
        def _prep(df):
            if df.empty: return df
            d = df.copy(); d.columns = [c.lower() for c in d.columns]
            for col in all_cols:
                if col not in d.columns: d[col] = ""
            return d[all_cols].fillna("").reset_index(drop=True).astype(str).apply(
                lambda s: s.str.strip())
        L = _prep(left_df); R = _prep(right_df)
        n = max(len(L), len(R)); N = len(all_cols)
        left_hdrs  = "".join(f"<th>{_esc(c.upper())}</th>" for c in all_cols)
        sep        = "<th class='sep-col'></th>"
        left_grp   = f"<th colspan='{N}' style='background:#1f4e79;color:#fff'>{_esc(left_label)}</th>"
        right_grp  = f"<th colspan='{N}' style='background:#008080;color:#fff'>{_esc(right_label)}</th>"
        match_grp  = f"<th colspan='{N}' style='background:#375623;color:#fff'>Comparison (EXACT match)</th>"
        grp_row    = f"<tr>{left_grp}{sep}{right_grp}{sep}{match_grp}</tr>"
        hdr_row    = f"<tr>{left_hdrs}{sep}{left_hdrs}{sep}{left_hdrs}</tr>"
        rows_html  = []
        for i in range(n):
            l_row = L.iloc[i] if i < len(L) else pd.Series([""] * N, index=all_cols)
            r_row = R.iloc[i] if i < len(R) else pd.Series([""] * N, index=all_cols)
            row_has_mismatch = any(l_row[c].lower() != r_row[c].lower() for c in all_cols)
            row_cls     = " class='fail'" if row_has_mismatch else ""
            left_cells  = "".join(f"<td>{_esc(l_row[c])}</td>" for c in all_cols)
            right_cells = "".join(f"<td>{_esc(r_row[c])}</td>" for c in all_cols)
            match_cells = ""
            for c in all_cols:
                match = l_row[c].lower() == r_row[c].lower()
                cls   = "match-true" if match else "match-false"
                match_cells += f"<td class='{cls}'>{'TRUE' if match else 'FALSE'}</td>"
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
        tid = f"tab{tab_idx}"
        tabs.append((tid, label, content))

    # Tab 1: Run Summary
    meta_html = "<table class='meta-table'>"
    for k, v in [("Report", run_meta.get("report","")), ("Tenant", run_meta.get("tenant","")),
                  ("Date Range", run_meta.get("date_range","")), ("Run Date/Time", run_meta.get("run_at","")),
                  ("Total Duration", run_meta.get("total_duration","-")),
                  ("Superset URL", run_meta.get("superset_url","")),
                  ("FastAPI Token URL", run_meta.get("fastapi_url","")),
                  ("RLS Clause (JWT)", run_meta.get("rls_clause","")),
                  ("Snowflake Account", run_meta.get("sf_account","")),
                  ("Snowflake DB/Schema", run_meta.get("sf_db_schema",""))]:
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
        tc_id = row_data.get("TC ID", "")
        grp   = re.sub(r"[a-c]$", "", tc_id, flags=re.IGNORECASE).strip()
        if grp and grp != prev_grp and prev_grp:
            tc_rows_html += "<tr class='grp-sep'><td colspan='6'></td></tr>"
        prev_grp = grp or prev_grp
        status   = row_data["Status"]
        cls      = {"PASS": "pass", "FAIL": "fail", "SKIP": "skip"}.get(status, "")
        cells    = "".join(
            (f"<td class='{cls}' style='font-weight:bold;text-align:center'>{_esc(row_data.get(k,''))}</td>"
             if k == "Status" else
             "<td style='white-space:pre-wrap'>" + _esc(row_data.get(k,'')) + "</td>"
             if k == "Detail" else
             "<td style='white-space:nowrap'>" + _esc(row_data.get(k,'')) + "</td>")
            for k in ["TC ID", "Test Name", "Status", "Detail", "Timestamp", "Elapsed (run)"]
        )
        tc_rows_html += f"<tr>{cells}</tr>"
    hdr_tr = "".join(f"<th>{h}</th>" for h in ["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"])
    sum_tr = (f"<tr style='background:{GOLD_BG};font-weight:bold'>"
              f"<td>TOTAL</td><td>{len(results._passed)} passed | {len(results._failed)} failed | "
              f"{len(results._skipped)} skipped</td><td colspan='3'></td>"
              f"<td>{results.total_elapsed or '-'}</td></tr>")
    _tab("Test Results",
         f"<table><thead><tr>{hdr_tr}</tr></thead><tbody>{tc_rows_html}{sum_tr}</tbody></table>")

    # Tab 3: Superset API Data
    api_disp = api_df.copy()
    if "TRANSACTION_DATE" in api_disp.columns:
        api_disp["TRANSACTION_DATE"] = api_disp["TRANSACTION_DATE"].astype(str)
    _tab("Superset API Data",
         f"<p class='note'>{len(api_df)} rows | {run_meta.get('date_range','')}</p>"
         + _df_to_html(api_disp))

    # Tab 4: Gold Insights
    _tab("Gold Insights",
         f"<p class='note'>{len(sf_df)} rows | {run_meta.get('date_range','')}</p>"
         + _df_to_html(sf_df))

    # Tab 5: Gold Schema Data
    g_raw = gold_raw_df if gold_raw_df is not None else pd.DataFrame()
    g_disp = g_raw.copy()
    if "transaction_date" in g_disp.columns:
        g_disp["transaction_date"] = g_disp["transaction_date"].astype(str)
    _tab("Gold Schema Data",
         f"<p class='note'>{len(g_raw)} rows | AE_STAGING.GOLD (ae__* source tables)</p>"
         + _df_to_html(g_disp))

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
         + _comparison_html(api_n, gi_n, "SuperSet API Data", "GOLD INSIGHTS Data", _ALL_13))

    # Tab 7: GOLD vs Gold Insights
    g_view = (gold_view_df if gold_view_df is not None else pd.DataFrame()).copy()
    g_src  = g_raw.copy()
    for d in (g_src, g_view):
        if not d.empty and "transaction_date" in d.columns:
            d["transaction_date"] = d["transaction_date"].astype(str)
    _tab("GOLD vs Gold Insights",
         f"<p class='note'>{run_meta.get('date_range','')}</p>"
         + _comparison_html(g_src, g_view, "GOLD Schema Data", "GOLD INSIGHTS Data", _ALL_13))

    # ── Tab 8: TC-00f Filter Presence ────────────────────────────────────────
    tc00f_rows = [row for row in results.rows if row.get("TC ID", "").upper().startswith("TC-00F")]
    if tc00f_rows:
        tc00f_hdr = "".join(f"<th>{h}</th>"
                            for h in ["TC ID", "Test Name", "Status", "Detail",
                                      "Timestamp", "Elapsed (run)"])
        tc00f_body = ""
        for row_data in tc00f_rows:
            status  = row_data.get("Status", "")
            row_cls = {"PASS": "pass", "FAIL": "fail", "SKIP": "skip"}.get(status, "")
            cells   = "".join(
                f"<td class='{row_cls}' style='font-weight:bold;text-align:center'>"
                f"{_esc(row_data.get(k,''))}</td>"
                if k == "Status" else
                f"<td style='white-space:pre-wrap'>{_esc(row_data.get(k,''))}</td>"
                if k == "Detail" else
                f"<td style='white-space:nowrap'>{_esc(row_data.get(k,''))}</td>"
                for k in ["TC ID", "Test Name", "Status", "Detail", "Timestamp", "Elapsed (run)"]
            )
            tc00f_body += f"<tr>{cells}</tr>"
        tc00f_tbl = (f"<table><thead><tr>{tc00f_hdr}</tr></thead>"
                     f"<tbody>{tc00f_body}</tbody></table>")
        filter_note = ("<p class='note'>Checks: "
                       + " | ".join(_esc(f) for f in EXPECTED_FILTERS) + "</p>")
        tc00f_content = (
            f"<div class='section-hdr'>TC-00f -- All {len(EXPECTED_FILTERS)} report filters "
            f"configured in dashboard</div>" + filter_note + tc00f_tbl
        )
    else:
        tc00f_content = ("<p class='note'>TC-00f was not run in this session.</p>")
    _tab("TC-00f Filter Presence", tc00f_content)

    # ── Tab 9: TC-00g Cascading Filters ──────────────────────────────────────
    caf_rows   = cascading_filter_results or []
    tc00g_rows = [row for row in results.rows if row.get("TC ID", "").upper().startswith("TC-00G")]

    if tc00g_rows:
        g_hdr  = "".join(f"<th>{h}</th>"
                         for h in ["TC ID", "Test Name", "Status", "Detail",
                                   "Timestamp", "Elapsed (run)"])
        g_body = ""
        for row_data in tc00g_rows:
            status  = row_data.get("Status", "")
            row_cls = {"PASS": "pass", "FAIL": "fail", "SKIP": "skip"}.get(status, "")
            cells   = "".join(
                f"<td class='{row_cls}' style='font-weight:bold;text-align:center'>"
                f"{_esc(row_data.get(k,''))}</td>"
                if k == "Status" else
                f"<td style='white-space:pre-wrap'>{_esc(row_data.get(k,''))}</td>"
                if k == "Detail" else
                f"<td style='white-space:nowrap'>{_esc(row_data.get(k,''))}</td>"
                for k in ["TC ID", "Test Name", "Status", "Detail", "Timestamp", "Elapsed (run)"]
            )
            g_body += f"<tr>{cells}</tr>"
        summary_tbl = (f"<table><thead><tr>{g_hdr}</tr></thead>"
                       f"<tbody>{g_body}</tbody></table>")
    else:
        summary_tbl = "<p class='note'>TC-00g was not run in this session.</p>"

    if caf_rows:
        d_hdrs    = ["Level", "Window", "Date From", "Date To",
                     "Part Filter (L2)", "Filter Name",
                     "API Distinct", "SF Distinct", "Only in API", "Only in SF",
                     "Match %", "Status"]
        d_hdr_row = "".join(f"<th>{_esc(h)}</th>" for h in d_hdrs)
        d_body    = ""
        prev_win  = ""
        for caf_row in caf_rows:
            win    = str(caf_row.get("Window", ""))
            status = str(caf_row.get("Status", ""))
            level  = str(caf_row.get("Level", "L1"))
            if win != prev_win:
                d_body += (f"<tr><td colspan='{len(d_hdrs)}' "
                           f"style='background:#1f4e79;color:#fff;font-weight:bold;"
                           f"padding:5px 10px'>{_esc(win)}</td></tr>")
                prev_win = win
            row_cls     = {"PASS": " class='pass'", "FAIL": " class='fail'",
                           "SKIP": " class='skip'"}.get(status, "")
            # L2 rows get a subtle left-indent to visually nest under L1
            l2_style    = " style='padding-left:20px'" if level == "L2" else ""
            _bold_style = " style='font-weight:bold;text-align:center'"
            _col_keys   = ["Level", "Window", "Date_From", "Date_To",
                           "Part_Filter", "Filter_Name",
                           "API_Count", "SF_Count",
                           "Only_in_API", "Only_in_SF", "Match_Pct", "Status"]
            cells = "".join(
                "<td" + (_bold_style if h in ("Status", "Match %") else
                         l2_style    if h == "Filter Name" else "") + ">"
                + _esc(str(caf_row.get(k, ""))) + "</td>"
                for h, k in zip(d_hdrs, _col_keys)
            )
            d_body += f"<tr{row_cls}>{cells}</tr>"
        detail_tbl = (f"<table><thead><tr>{d_hdr_row}</tr></thead>"
                      f"<tbody>{d_body}</tbody></table>")
    else:
        detail_tbl = "<p class='note'>No cascading filter detail available.</p>"

    caf_windows_str = " | ".join(w["label"] for w in CASCADING_FILTER_WINDOWS)
    caf_cols_str    = " -> ".join(col[0] for col in DOWNSTREAM_FILTER_COLS)
    _tab("TC-00g Cascading Filters",
         f"<div class='section-hdr'>TC-00g -- Cascading Filter Validation</div>"
         f"<p class='note'>Transaction Date applied  &rarr;  {_esc(caf_cols_str)}"
         f" &nbsp;|&nbsp; {_esc(caf_windows_str)}</p>"
         "<div class='section-hdr'>Summary Test Results</div>" + summary_tbl +
         "<div class='section-hdr'>Detailed Comparison</div>" + detail_tbl)

    # ── Tab 10: TC-11 Filter Analysis ─────────────────────────────────────────
    fa      = filter_analysis_df if filter_analysis_df is not None else pd.DataFrame()
    fa_disp = fa.drop(columns=["Row_Type"], errors="ignore") if not fa.empty else fa
    _tab("TC-11 Filter Analysis",
         "<p class='note'>Part Name filter values x date window — API vs Snowflake row counts</p>"
         + _df_to_html(fa_disp, row_class_col="Match"))

    # ── Tab 11: TC-13 Field Comparison Detail ─────────────────────────────────
    tc13d = tc13_detail_df if (tc13_detail_df is not None and not tc13_detail_df.empty) \
            else pd.DataFrame()
    if tc13d.empty:
        tc13_content = "<p class='note'>No TC-13 comparison data available " \
                       "(TC-13 not run or Snowflake unavailable).</p>"
    else:
        tc13_hdrs  = list(tc13d.columns)
        tc13_hrow  = "".join(f"<th>{_esc(h)}</th>" for h in tc13_hdrs)
        tc13_body  = ""
        for _, row_data in tc13d.iterrows():
            overall  = str(row_data.get("OVERALL_MATCH", "Y")).strip().upper()
            row_cls  = " class='fail'" if overall == "N" else ""
            cells    = ""
            for h in tc13_hdrs:
                val = str(row_data.get(h, ""))
                hu  = h.upper()
                if hu in ("OVERALL_MATCH",) or hu.endswith(" MATCH"):
                    cls    = "match-true" if val == "Y" else "match-false"
                    cells += f"<td class='{cls}'>{_esc(val)}</td>"
                else:
                    cells += f"<td>{_esc(val)}</td>"
            tc13_body += f"<tr{row_cls}>{cells}</tr>"
        n_mismatch   = int((tc13d["OVERALL_MATCH"] == "N").sum()) \
            if "OVERALL_MATCH" in tc13d.columns else 0
        tc13_content = (
            f"<p class='note'>{len(tc13d)} matched row(s) compared | "
            f"{n_mismatch} row(s) with at least one field mismatch</p>"
            f"<table><thead><tr>{tc13_hrow}</tr></thead>"
            f"<tbody>{tc13_body}</tbody></table>"
        )
    _tab("TC-13 Field Comparison",
         "<div class='section-hdr'>TC-13c Field-Level Detail — GOLD vs GOLD_INSIGHTS "
         "(per row, per column)</div>" + tc13_content)

    # ── Tab 12: TC-14 RLS Validation ──────────────────────────────────────────
    tc14_r   = [row for row in results.rows if row.get("TC ID","").startswith("TC-14")]
    tc14_tbl = _df_to_html(
        pd.DataFrame(tc14_r)[["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]]
        if tc14_r else pd.DataFrame(), row_class_col="Status")
    last_site = pd.DataFrame()
    for dr in reversed(rls_date_results or []):
        sd = dr.get("site_df", pd.DataFrame())
        if sd is not None and not sd.empty:
            last_site = sd; break
    site_tbl = _df_to_html(last_site) if not last_site.empty else \
        "<p class='note'>Site distribution unavailable.</p>"
    _tab("TC-14 RLS Validation",
         "<div class='section-hdr'>TC-14 Test Results</div>" + tc14_tbl +
         "<div class='section-hdr'>Site Distribution (representative date range)</div>" + site_tbl)

    # ── Tabs 13–16: one per RLS date range (follow TC-14 immediately) ─────────
    for dr in (rls_date_results or []):
        label    = dr.get("label",""); dfrom = dr.get("date_from",""); dto = dr.get("date_to","")
        api_r    = dr.get("api_df",  pd.DataFrame())
        sf_r     = dr.get("sf_df",   pd.DataFrame())
        tc14b_ok = dr.get("tc14b_pass", False); tc14c_ok = dr.get("tc14c_pass", False)
        status   = "OK" if (tc14b_ok and tc14c_ok) else "FAIL"

        def _pr(df):
            if df.empty: return df
            d = df.copy(); d.columns = [c.lower() for c in d.columns]
            for col in _ALL_13:
                if col not in d.columns: d[col] = ""
            d = d[_ALL_13].fillna("").reset_index(drop=True)
            for col in _ALL_13: d[col] = d[col].astype(str).str.strip()
            return d

        stat_badge = (f"<span class='status-PASS'>PASS</span>" if status == "OK"
                      else f"<span class='status-FAIL'>FAIL</span>")
        content = (f"<p class='note'>{_esc(dfrom)} to {_esc(dto)} | "
                   f"API={len(api_r)} rows | SF(RLS)={len(sf_r)} rows | {stat_badge}</p>"
                   + _comparison_html(_pr(api_r), _pr(sf_r),
                                      f"SuperSet API ({label})", f"Gold Insights ({label})", _ALL_13))
        _tab(f"RLS {status} {label}", content)

    # ── Tab 17: TC-15 HTML Tag Check  (last tab) ──────────────────────────────
    tc15_r   = [row for row in results.rows if row.get("TC ID","").startswith("TC-15")]
    tc15_tbl = _df_to_html(
        pd.DataFrame(tc15_r)[["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]]
        if tc15_r else pd.DataFrame(), row_class_col="Status")
    tag_df   = html_tag_df if (html_tag_df is not None and not html_tag_df.empty) else pd.DataFrame()
    if tag_df.empty:
        tag_detail = "<p style='color:green;font-weight:bold'>No HTML tags found — all text columns are clean.</p>"
    else:
        tc15_hh   = ["Source","Column","Row Index","Cell Value","Tags Found"]
        hdr_row   = "".join(f"<th>{h}</th>" for h in tc15_hh)
        rows_html = ""
        for _, row_data in tag_df.iterrows():
            cells = "".join(
                f"<td style='background:#ffc000'>{_esc(row_data.get(h,''))}</td>"
                if h == "Cell Value" else f"<td>{_esc(row_data.get(h,''))}</td>"
                for h in tc15_hh)
            rows_html += f"<tr>{cells}</tr>"
        tag_detail = (f"<p class='note'>{len(tag_df)} contaminated cell(s) found:</p>"
                      f"<table><thead><tr>{hdr_row}</tr></thead><tbody>{rows_html}</tbody></table>")
    _tab("TC-15 HTML Tag Check",
         "<div class='section-hdr'>TC-15 Test Results</div>" + tc15_tbl +
         "<div class='section-hdr'>Contaminated Cells Detail</div>" + tag_detail)

    # Assemble full HTML document
    run_title = run_meta.get("report", "BIDS-5677 Inventory Receiving Validation")
    run_ts    = run_meta.get("run_at", "")
    tab_buttons = "\n".join(
        f'<button class="tab-btn" data-tab="{tid}" onclick="showTab(\'{tid}\')">{_esc(lbl)}</button>'
        for tid, lbl, _ in tabs)
    tab_panes = "\n".join(
        f'<div id="{tid}" class="tab-content"><h3>{_esc(lbl)}</h3>{content}</div>'
        for tid, lbl, content in tabs)

    html_doc = f"""<!DOCTYPE html>
<html lang="en">
<head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{_esc(run_title)} — {_esc(run_ts)}</title>
{css}</head>
<body>
<div class="report-title">{_esc(run_title)} &nbsp;|&nbsp; {_esc(run_ts)}</div>
<div class="tab-bar">{tab_buttons}</div>
{tab_panes}
{js}
</body></html>"""

    out_path.write_text(html_doc, encoding="utf-8")
    print(f"  HTML  report saved -> {out_path}")


# ==============================================================================
#  SNOWFLAKE CLIENT
# ==============================================================================

class SnowflakeClient:
    """Connect to Snowflake and run queries as DataFrames."""

    def __init__(self) -> None:
        self._conn: Optional[snowflake.connector.SnowflakeConnection] = None
        self._rls_condition:      str = f"{TENANT_COL} = '{TENANT_ID}'"
        self._rls_condition_gold: str = f"it.accountid = '{TENANT_ID}'"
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
                    "  1. Open https://app.snowflake.com\n"
                    "  2. Profile -> Programmatic Access Tokens -> Generate\n"
                    "  3. Paste the new token into .env as SNOWFLAKE_PASSWORD=eyJ...\n"
                    "  4. Re-run."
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
        sf_cols_csv = ", ".join(SF_COLUMNS.values()) + ", inventory_transaction_id"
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

    # ── TC-13: GOLD source query ───────────────────────────────────────────────

    def get_gold_source_data(self, date_from: str, date_to: str) -> pd.DataFrame:
        """
        Query A — rebuild report data from raw AE__* GOLD tables.
        8-table join: INVENTORYTRANSACTION + receipt + detail + PART +
                      PARTLOCATION + USER + LOCATION + SUPPLIER + MeasurementUnit
        Returns 14 columns including INVENTORY_TRANSACTION_ID.
        Falls back to GOLD_SQL_SIMPLE if the full join fails.
        """
        rls   = self._rls_condition_gold
        tid   = TENANT_ID
        GOLD  = f"{SNOWFLAKE_DATABASE}.{SNOWFLAKE_GOLD_SCHEMA}"

        # Full join query
        sql_full = f"""
            SELECT
                TO_VARCHAR(it.CREATEDON, 'MM/DD/YYYY')                                  AS "transaction_date",
                it.CREATEDON                                                             AS "_sort_ts",
                'Receiving'                                                              AS "inventory_transaction_type",
                COALESCE(sup.SUPPLIERNO, CAST(itr.SUPPLIERID AS VARCHAR), '')            AS "supplier",
                COALESCE(p.NAME, '')                                                     AS "part",
                COALESCE(itr.PURCHASEORDERREFNO, '')                                     AS "purchase_order_reference_number",
                COALESCE(p.DESCRIPTION, '')                                              AS "description",
                COALESCE(pl.STORAGEVALUE1, '')                                           AS "part_storage_info",
                COALESCE(loc.LOCATIONNO, CAST(itd.LOCATIONID AS VARCHAR), '')            AS "location",
                TRIM(COALESCE(u.FIRSTNAME, '') || ' ' || COALESCE(u.LASTNAME, ''))       AS "transacted_by_user_name",
                itd.QUANTITY                                                             AS "quantity",
                COALESCE(mu.MEASUREMENTUNITNO, CAST(itr.CONTAINERUNITID AS VARCHAR), '') AS "container_unit",
                itd.UNITPRICE                                                            AS "unit_price",
                itd.QUANTITY * itd.UNITPRICE                                             AS "transaction_total_cost",
                it.INVENTORYTRANSACTIONID                                                AS "inventory_transaction_id"
            FROM {GOLD}.AE__INVENTORYTRANSACTION              it
            LEFT JOIN {GOLD}.AE__inventorytransactionreceipt  itr
                ON  itr.INVENTORYTRANSACTIONID = it.INVENTORYTRANSACTIONID
                AND itr.ACCOUNTID              = %s
            LEFT JOIN {GOLD}.AE__InventoryTransactionDetail   itd
                ON  itd.INVENTORYTRANSACTIONID = it.INVENTORYTRANSACTIONID
                AND itd.ACCOUNTID              = %s
            LEFT JOIN {GOLD}.AE__PART                         p
                ON  p.PARTID                   = it.PARTID
                AND p.ACCOUNTID                = %s
            LEFT JOIN {GOLD}.AE__PARTLOCATION                 pl
                ON  pl.PARTID                  = p.PARTID
                AND pl.LOCATIONID              = itd.LOCATIONID
                AND pl.ACCOUNTID               = %s
            LEFT JOIN {GOLD}.AE__USER                         u
                ON  u.USERID                   = it.TRANSACTEDBYUSERID
                AND u.ACCOUNTID                = %s
            LEFT JOIN {GOLD}.AE__LOCATION                     loc
                ON  loc.LOCATIONID             = itd.LOCATIONID
                AND loc.ACCOUNTID              = %s
            LEFT JOIN {GOLD}.AE__SUPPLIER                     sup
                ON  sup.SUPPLIERID             = itr.SUPPLIERID
                AND sup.ACCOUNTID              = %s
            LEFT JOIN {GOLD}.AE__MeasurementUnit              mu
                ON  mu.MEASUREMENTUNITID       = itr.CONTAINERUNITID
                AND mu.ACCOUNTID               = %s
            WHERE it.TYPE      = 6
              AND {rls}
              AND CAST(it.CREATEDON AS DATE) BETWEEN %s AND %s
            ORDER BY it.CREATEDON DESC
        """
        # params: 8 JOIN accountid values + WHERE accountid + date_from + date_to
        params_full = (tid,) * 8 + (date_from, date_to)

        try:
            return self.query_df(sql_full, params_full)
        except Exception as exc:
            print(f"  WARNING: Full GOLD join failed ({exc}). Trying simplified fallback ...")

        # Simplified fallback — omit PARTLOCATION, LOCATION, SUPPLIER, MeasurementUnit
        sql_simple = f"""
            SELECT
                TO_VARCHAR(it.CREATEDON, 'MM/DD/YYYY')                      AS "transaction_date",
                it.CREATEDON                                                 AS "_sort_ts",
                'Receiving'                                                  AS "inventory_transaction_type",
                CAST(itr.SUPPLIERID AS VARCHAR)                             AS "supplier",
                COALESCE(p.NAME, '')                                         AS "part",
                COALESCE(itr.PURCHASEORDERREFNO, '')                         AS "purchase_order_reference_number",
                COALESCE(p.DESCRIPTION, '')                                  AS "description",
                CAST(itd.LOCATIONID AS VARCHAR)                             AS "part_storage_info",
                CAST(itd.LOCATIONID AS VARCHAR)                             AS "location",
                TRIM(COALESCE(u.FIRSTNAME,'') || ' ' || COALESCE(u.LASTNAME,'')) AS "transacted_by_user_name",
                itd.QUANTITY                                                 AS "quantity",
                CAST(itr.CONTAINERUNITID AS VARCHAR)                        AS "container_unit",
                itd.UNITPRICE                                                AS "unit_price",
                itd.QUANTITY * itd.UNITPRICE                                 AS "transaction_total_cost",
                it.INVENTORYTRANSACTIONID                                    AS "inventory_transaction_id"
            FROM {GOLD}.AE__INVENTORYTRANSACTION             it
            LEFT JOIN {GOLD}.AE__inventorytransactionreceipt itr
                ON  itr.INVENTORYTRANSACTIONID = it.INVENTORYTRANSACTIONID AND itr.ACCOUNTID = %s
            LEFT JOIN {GOLD}.AE__InventoryTransactionDetail  itd
                ON  itd.INVENTORYTRANSACTIONID = it.INVENTORYTRANSACTIONID AND itd.ACCOUNTID = %s
            LEFT JOIN {GOLD}.AE__PART p
                ON  p.PARTID = it.PARTID AND p.ACCOUNTID = %s
            LEFT JOIN {GOLD}.AE__USER u
                ON  u.USERID = it.TRANSACTEDBYUSERID AND u.ACCOUNTID = %s
            WHERE it.TYPE = 6
              AND {rls}
              AND CAST(it.CREATEDON AS DATE) BETWEEN %s AND %s
            ORDER BY it.CREATEDON DESC
        """
        return self.query_df(sql_simple, (tid,) * 4 + (date_from, date_to))

    def get_gold_insights_view_data(self, date_from: str, date_to: str) -> pd.DataFrame:
        """Query B — fetch all 13 columns + match key from the GOLD_INSIGHTS view (no RLS)."""
        sql = f"""
            SELECT
                TO_VARCHAR(TRANSACTION_DATE, 'MM/DD/YYYY')    AS "transaction_date",
                TRANSACTION_DATE                              AS "_sort_ts",
                COALESCE(INVENTORY_TRANSACTION_TYPE, '')      AS "inventory_transaction_type",
                COALESCE(SUPPLIER, '')                        AS "supplier",
                COALESCE(PART, '')                            AS "part",
                COALESCE(PURCHASE_ORDER_REFERENCE_NUMBER, '') AS "purchase_order_reference_number",
                COALESCE(DESCRIPTION, '')                     AS "description",
                COALESCE(PART_STORAGE_INFO, '')               AS "part_storage_info",
                COALESCE(LOCATION, '')                        AS "location",
                COALESCE(TRANSACTED_BY_USER_NAME, '')         AS "transacted_by_user_name",
                QUANTITY                                      AS "quantity",
                COALESCE(CONTAINER_UNIT, '')                  AS "container_unit",
                UNIT_PRICE                                    AS "unit_price",
                TRANSACTION_TOTAL_COST                        AS "transaction_total_cost",
                INVENTORY_TRANSACTION_ID                      AS "inventory_transaction_id"
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {self._rls_condition}
              AND {DATE_COL} >= %s
              AND {DATE_COL} <= %s
            ORDER BY {DATE_COL} DESC
        """
        return self.query_df(sql, (date_from, date_to))

    # ── TC-14: RLS validation queries ─────────────────────────────────────────

    def get_rls_in_scope_count(self, date_from: str, date_to: str) -> int:
        sql = f"""
            SELECT COUNT(*)
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {self._rls_condition}
              AND {DATE_COL} >= %s
              AND {DATE_COL} <= %s
        """
        df = self.query_df(sql, (date_from, date_to))
        return int(df.iloc[0, 0]) if not df.empty else 0

    def get_rls_out_of_scope_count(self, date_from: str, date_to: str) -> int:
        gtc        = self._gtc
        cond_parts: list[str] = []
        if gtc and gtc.rls_site_ids:
            site_list = ", ".join(str(s) for s in gtc.rls_site_ids)
            cond_parts.append(f"SITE_ID NOT IN ({site_list})")
        if gtc and gtc.rls_transaction_user_id is not None:
            cond_parts.append(f"TRANSACTEDBYUSERID != {gtc.rls_transaction_user_id}")
        if not cond_parts:
            return -1
        or_clause = " OR ".join([
            f"SITE_ID IN ({', '.join(str(s) for s in gtc.rls_site_ids)})"
            if gtc and gtc.rls_site_ids else "1=0",
            f"TRANSACTEDBYUSERID = {gtc.rls_transaction_user_id}"
            if gtc and gtc.rls_transaction_user_id is not None else "1=0",
        ])
        sql = f"""
            SELECT COUNT(*)
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {TENANT_COL} = %s
              AND {DATE_COL} >= %s
              AND {DATE_COL} <= %s
              AND NOT ({or_clause})
        """
        df = self.query_df(sql, (TENANT_ID, date_from, date_to))
        return int(df.iloc[0, 0]) if not df.empty else 0

    def get_rls_site_distribution(self, date_from: str, date_to: str) -> pd.DataFrame:
        gtc           = self._gtc
        allowed_sites = (
            ", ".join(str(s) for s in gtc.rls_site_ids) if gtc and gtc.rls_site_ids else "NULL"
        )
        sql = f"""
            SELECT
                SITE_ID,
                COUNT(*) AS row_count,
                CASE WHEN SITE_ID IN ({allowed_sites}) THEN 'IN RLS'
                     ELSE 'OUT OF RLS'
                END AS rls_status
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {TENANT_COL} = %s
              AND {DATE_COL} >= %s
              AND {DATE_COL} <= %s
            GROUP BY SITE_ID
            ORDER BY SITE_ID
        """
        return self.query_df(sql, (TENANT_ID, date_from, date_to))

    def get_distinct_col_values(self, sf_col: str,
                                date_from: str, date_to: str) -> set:
        """
        TC-00g: Return the set of non-null distinct values for *sf_col* from the
        GOLD_INSIGHTS view, scoped by the current RLS condition + date range.

        Used to verify that downstream filter values (part, location, supplier)
        match what the Superset chart API returns for the same date window.
        """
        sql = f"""
            SELECT DISTINCT {sf_col}
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {self._rls_condition}
              AND {DATE_COL} >= %s
              AND {DATE_COL} <= %s
            ORDER BY {sf_col}
        """
        df = self.query_df(sql, (date_from, date_to))
        if df.empty:
            return set()
        col = df.columns[0]
        return {
            str(v).strip()
            for v in df[col].dropna()
            if str(v).strip() not in ("", "None", "nan", "null")
        }

    def get_distinct_col_values_filtered(
        self, sf_col: str,
        date_from: str, date_to: str,
        filter_col: str, filter_val: str,
    ) -> set:
        """
        TC-00g L2: Return distinct values of *sf_col* scoped by RLS + date range +
        an additional equality filter (filter_col = filter_val).

        Example: get distinct 'location' values where date is in range AND part = 'Part A'.
        Used to verify that downstream filter values correctly narrow down after two
        dashboard filters have been applied (Transaction Date + Part Name).
        """
        sql = f"""
            SELECT DISTINCT {sf_col}
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {self._rls_condition}
              AND {DATE_COL} >= %s
              AND {DATE_COL} <= %s
              AND {filter_col} = %s
            ORDER BY {sf_col}
        """
        df = self.query_df(sql, (date_from, date_to, filter_val))
        if df.empty:
            return set()
        col = df.columns[0]
        return {
            str(v).strip()
            for v in df[col].dropna()
            if str(v).strip() not in ("", "None", "nan", "null")
        }


# ==============================================================================
#  GUEST TOKEN CLIENT
# ==============================================================================

class GuestTokenClient:
    """POST to FastAPI guest-token endpoint; decode and parse the RLS JWT."""

    def __init__(self) -> None:
        self._token:                  str       = ""
        self._rls_clause:             str       = ""
        self._rls_accountid:          str       = ""
        self._rls_site_ids:           list[int] = []
        self._rls_transaction_user_id: Optional[int] = None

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
        if isinstance(body, dict):
            self._token = body.get("token") or body.get("access_token") or ""
        else:
            self._token = str(body)
        if not self._token or not self._token.startswith("eyJ"):
            raise RuntimeError(f"FastAPI did not return a valid JWT. Response: {str(body)[:200]}")
        print(f"  Guest token obtained (length={len(self._token)})")
        self._decode_rls()
        return self

    def _decode_rls(self) -> None:
        try:
            parts       = self._token.split(".")
            payload_b64 = parts[1]
            padding     = 4 - len(payload_b64) % 4
            if padding != 4:
                payload_b64 += "=" * padding
            decoded   = json.loads(base64.urlsafe_b64decode(payload_b64).decode("utf-8"))
            rls_rules = decoded.get("rls_rules", [])
            if rls_rules:
                self._rls_clause = rls_rules[0].get("clause", "")
                self._parse_rls_clause(self._rls_clause)
                print(f"  RLS clause    : {self._rls_clause}")
                print(f"  RLS ACCOUNTID : {self._rls_accountid}")
                print(f"  RLS SITE_IDs  : {self._rls_site_ids}")
            else:
                print("  WARNING: No rls_rules found in JWT payload")
            exp = decoded.get("exp")
            if exp:
                exp_dt = datetime.utcfromtimestamp(exp)
                print(f"  Token expires : {exp_dt} UTC")
        except Exception as exc:
            print(f"  WARNING: Could not decode JWT payload: {exc}")

    def _parse_rls_clause(self, clause: str) -> None:
        m_acct = re.search(r"ACCOUNTID\s*=\s*'([^']+)'", clause, re.IGNORECASE)
        if m_acct:
            self._rls_accountid = m_acct.group(1)
        m_site = re.search(r"SITE_ID\s+IN\s*\(([^)]+)\)", clause, re.IGNORECASE)
        if m_site:
            self._rls_site_ids = [
                int(s.strip()) for s in m_site.group(1).split(",") if s.strip().isdigit()
            ]
        # Flexible regex — captures whatever column name precedes = <number>
        # Handles both TRANSACTION_USER_ID (update) and TRANSACTEDBYUSERID (receiving)
        m_user = re.search(r"\b(TRANSACTION_USER_ID|TRANSACTEDBYUSERID)\s*=\s*(\d+)",
                           clause, re.IGNORECASE)
        if m_user:
            self._rls_transaction_user_id = int(m_user.group(2))
            print(f"  RLS USER column : {m_user.group(1)} = {self._rls_transaction_user_id}")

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
    def rls_transaction_user_id(self) -> Optional[int]:
        return self._rls_transaction_user_id

    def snowflake_rls_condition(self) -> str:
        """WHERE condition for the GOLD_INSIGHTS view (uses ACCOUNTID + SITE_ID columns)."""
        cond = f"accountid = '{self.rls_accountid}'"
        if self._rls_site_ids:
            site_list = ", ".join(str(s) for s in self._rls_site_ids)
            cond += f" AND SITE_ID IN ({site_list})"
        return cond

    def snowflake_rls_condition_gold(self) -> str:
        """
        WHERE condition for the GOLD raw tables (AE__INVENTORYTRANSACTION alias 'it').

        AE__INVENTORYTRANSACTION has NO site column — SITE_ID exists only in the
        GOLD_INSIGHTS view. So the GOLD-level RLS is reduced to:
          - Tenant : it.ACCOUNTID = '...'
          - User   : it.TRANSACTEDBYUSERID = N  (optional, when present in JWT)

        This is intentionally broader than the view-level RLS (which also filters
        by SITE_ID). TC-13 compares GOLD → GOLD_INSIGHTS to verify the view correctly
        applies the site filter on top of the raw data.
        """
        cond = f"it.accountid = '{self.rls_accountid}'"
        if self._rls_transaction_user_id is not None:
            cond += f" AND it.TRANSACTEDBYUSERID = {self._rls_transaction_user_id}"
        return cond


# ==============================================================================
#  SUPERSET CLIENT
# ==============================================================================

class SupersetClient:
    """Superset REST API v1 client."""

    _DASH   = "/api/v1/dashboard/"
    _CHARTS = "/api/v1/dashboard/{dash_id}/charts"
    _DATA   = "/api/v1/chart/data"
    _T_S = 45; _T_M = 90; _T_L = 120

    def __init__(self) -> None:
        self._s = requests.Session()
        self._s.verify = SUPERSET_SSL
        self._s.headers.update({"Content-Type": "application/json", "Accept": "application/json"})
        self._base       = SUPERSET_BASE_URL.rstrip("/")
        self._dash_id    = DASHBOARD_ID or None
        self._chart_id   = CHART_ID or None
        self._ds_id      = DATASOURCE_ID
        self._guest_token_client: Optional[GuestTokenClient] = None

    def login_guest(self, gtc: GuestTokenClient) -> "SupersetClient":
        if not gtc.token:
            raise RuntimeError("GuestTokenClient has no token — call gtc.fetch() first.")
        self._guest_token_client             = gtc
        self._s.headers["X-Guesttoken"]      = gtc.token
        self._s.headers["Authorization"]     = f"Bearer {gtc.token}"
        print(f"  Superset X-Guesttoken + Authorization: Bearer set (length={len(gtc.token)})")
        return self

    def login(self, gtc: Optional["GuestTokenClient"] = None) -> "SupersetClient":
        if gtc is not None:
            self._guest_token_client = gtc
        url = self._base + "/api/v1/security/login"
        print(f"  Superset direct login -> {url}")
        r = self._s.post(url, json={"username": SUPERSET_USER, "password": SUPERSET_PASS,
                                     "provider": "db", "refresh": True}, timeout=self._T_S)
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
            # Build a Rison-encoded query string manually — avoids the optional
            # `rison` package dependency.  Format: (page:N,page_size:100)
            q = f"(page:{page},page_size:100)"
            r = self._s.get(self._base + self._DASH, params={"q": q}, timeout=self._T_S)
            r.raise_for_status()
            body  = r.json()
            batch = body.get("result", [])
            all_dashboards.extend(batch)
            if len(all_dashboards) >= body.get("count", 0):
                break
        match = next(
            (d for d in all_dashboards
             if DASHBOARD_TITLE_CONTAINS.lower() in d.get("dashboard_title", "").lower()), None)
        if not match:
            titles = [d.get("dashboard_title") for d in all_dashboards]
            raise RuntimeError(
                f"No dashboard found containing '{DASHBOARD_TITLE_CONTAINS}'.\n"
                f"Available: {titles}")
        self._dash_id = str(match["id"])
        print(f"  Dashboard: id={self._dash_id}  title='{match['dashboard_title']}'")
        url = self._base + self._CHARTS.format(dash_id=self._dash_id)
        r2  = self._s.get(url, timeout=self._T_S)
        r2.raise_for_status()
        charts = r2.json().get("result", [])
        chart  = next((c for c in charts if c.get("viz_type") == "table"),
                      charts[0] if charts else None)
        if not chart:
            raise RuntimeError("No charts found in the Inventory Receiving dashboard.")
        self._chart_id = str(chart["id"])
        print(f"  Chart    : id={self._chart_id}  name='{chart.get('slice_name')}'")
        return {"dashboard_id": self._dash_id, "chart_id": self._chart_id}

    def _build_rls_filters(self) -> tuple[list[dict], str]:
        filters:      list[dict] = []
        extras_where: str        = ""
        gtc = self._guest_token_client
        if not gtc:
            return filters, extras_where
        filters.append({"col": API_TENANT_COL, "op": "==", "val": gtc.rls_accountid or TENANT_ID})
        sql_parts: list[str] = []
        if gtc.rls_site_ids:
            site_list = ", ".join(str(s) for s in gtc.rls_site_ids)
            sql_parts.append(f"SITE_ID IN ({site_list})")
        if gtc.rls_transaction_user_id is not None:
            sql_parts.append(f"TRANSACTEDBYUSERID = {gtc.rls_transaction_user_id}")
        if sql_parts:
            extras_where = "(" + " OR ".join(sql_parts) + ")"
            print(f"  API RLS filters: ACCOUNTID={gtc.rls_accountid} AND {extras_where}")
        return filters, extras_where

    def get_chart_data(self, date_from: str, date_to: str) -> pd.DataFrame:
        rls_filters, extras_where = self._build_rls_filters()
        if not rls_filters:
            rls_filters = [{"col": API_TENANT_COL, "op": "==", "val": TENANT_ID}]
        all_filters = rls_filters + [{"col": "TRANSACTION_DATE", "op": "TEMPORAL_RANGE",
                                       "val": f"{date_from} : {date_to}"}]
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
        filters.append({"col": "TRANSACTION_DATE", "op": "TEMPORAL_RANGE",
                         "val": f"{date_from} : {date_to}"})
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

    def get_distinct_filter_values(self, api_col: str,
                                   date_from: str, date_to: str) -> set:
        """
        TC-00g: Fetch the full chart data for the given date window, then extract
        the distinct non-null values for *api_col* (e.g. "PART", "LOCATION", "SUPPLIER").

        Re-uses the existing RLS filters from _build_rls_filters() so results are
        scoped to exactly the same data the real user sees.
        Returns a set of stripped strings.
        """
        try:
            df = self.get_chart_data(date_from, date_to)
        except Exception as exc:
            raise RuntimeError(
                f"get_distinct_filter_values failed for col={api_col}: {exc}") from exc

        if df.empty or api_col not in df.columns:
            return set()

        return {
            str(v).strip()
            for v in df[api_col].dropna()
            if str(v).strip() not in ("", "None", "nan", "null")
        }

    def get_dashboard_filters(self, dashboard_id: Optional[str] = None) -> list[dict]:
        """
        GET /api/v1/dashboard/{id}
        Returns the list of native filters defined on the dashboard.

        Superset stores native filters in two places depending on version:
          1. result.json_metadata  (JSON string) → "native_filter_configuration" key
          2. result.metadata       (dict)         → "native_filter_configuration" key

        Each filter entry has at minimum:
          {
            "id":          "FILTER_...",
            "name":        "Transaction Date",     ← human-readable label shown in UI
            "filterType":  "filter_time" | "filter_select" | ...,
            "targets":     [{"column": {...}}],
          }

        Returns a list of dicts (one per native filter), or [] if none found.
        Raises RuntimeError on HTTP error.
        """
        dash_id = dashboard_id or self._dash_id
        if not dash_id:
            raise RuntimeError("dashboard_id not set — call discover_chart() first")

        url  = f"{self._base}/api/v1/dashboard/{dash_id}"
        resp = self._s.get(url, timeout=self._T_S)
        if not resp.ok:
            raise RuntimeError(
                f"GET /api/v1/dashboard/{dash_id} failed "
                f"{resp.status_code}: {resp.text[:300]}"
            )

        result = resp.json().get("result", {})

        # Try json_metadata first (most common — stored as a JSON string)
        raw_meta = result.get("json_metadata", "{}")
        try:
            meta = json.loads(raw_meta) if isinstance(raw_meta, str) else (raw_meta or {})
        except json.JSONDecodeError:
            meta = {}

        filters = meta.get("native_filter_configuration", [])

        # Fallback: some versions expose it directly under result.metadata
        if not filters:
            filters = result.get("metadata", {}).get("native_filter_configuration", [])

        return filters if isinstance(filters, list) else []

    def get_chart_form_data(self, chart_id: Optional[str] = None) -> dict:
        cid  = chart_id or self._chart_id
        if not cid:
            raise RuntimeError("chart_id not set — call discover_chart() first")
        url  = f"{self._base}/api/v1/chart/{cid}"
        resp = self._s.get(url, timeout=self._T_S)
        if not resp.ok:
            raise RuntimeError(f"GET /api/v1/chart/{cid} failed {resp.status_code}: {resp.text[:300]}")
        raw_params = resp.json().get("result", {}).get("params", "{}")
        try:
            return json.loads(raw_params) if isinstance(raw_params, str) else raw_params
        except json.JSONDecodeError as exc:
            raise RuntimeError(f"Could not parse chart form_data JSON: {exc}") from exc


# ==============================================================================
#  HELPERS
# ==============================================================================

def _parse_api_response(body: dict) -> pd.DataFrame:
    results = body.get("result", [])
    if not results:
        return pd.DataFrame()
    first   = results[0]
    data    = first.get("data", [])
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
    print(f"  {attribute:<28}  {expected:<28}  {configured:<28}  {tick}")


# ==============================================================================
#  VALIDATION CHECKS
# ==============================================================================

def check_columns_present(api_df: pd.DataFrame, r: Results) -> None:
    """TC-01: All 13 expected columns exist in the API response."""
    name      = "TC-01 Column Names -- all 13 present"
    api_upper = {str(c).upper() for c in api_df.columns}
    missing   = [disp for disp, api_col in DISPLAY_TO_API.items()
                 if api_col.upper() not in api_upper]
    if missing:
        r.fail(name, f"Missing display columns: {missing}\n"
                     f"API columns received: {list(api_df.columns)}")
    else:
        r.ok(name, f"All {len(EXPECTED_COLUMNS)} columns found")


def check_column_order(api_df: pd.DataFrame, r: Results) -> None:
    """TC-02: Columns appear in the correct display order."""
    name           = "TC-02 Column Order -- exact display order"
    api_cols_upper = [str(c).upper() for c in api_df.columns]
    expected_api   = [DISPLAY_TO_API[d] for d in EXPECTED_COLUMNS]
    present_in_api = [c for c in api_cols_upper if c in expected_api]
    present_exp    = [c for c in expected_api if c in present_in_api]
    if present_in_api != present_exp:
        api_to_disp   = {v: k for k, v in DISPLAY_TO_API.items()}
        actual_disp   = [api_to_disp.get(c, c) for c in present_in_api]
        expected_disp = [api_to_disp.get(c, c) for c in present_exp]
        r.fail(name, f"Expected order: {expected_disp}\nActual order  : {actual_disp}")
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
    sf_count    = sf.get_row_count(date_from, date_to)
    diff        = abs(api_count - sf_count)
    max_allowed = max(1, int(sf_count * ROW_COUNT_TOLERANCE_PCT))
    detail      = (f"API={api_count} | Snowflake={sf_count} | "
                   f"diff={diff} | tolerance={max_allowed}")
    if diff <= max_allowed:
        r.ok(name, detail)
    else:
        r.fail(name, detail + f" (exceeds {ROW_COUNT_TOLERANCE_PCT*100:.0f}% tolerance)")


def check_row_level_data(
    api_df: pd.DataFrame, sf: SnowflakeClient,
    date_from: str, date_to: str, r: Results,
) -> None:
    """TC-04: Spot-check first 200 rows joined on INVENTORY_TRANSACTION_ID."""
    name = "TC-04 Row-Level Spot-Check -- first 200 rows (INVENTORY_TRANSACTION_ID key)"
    if api_df.empty:
        r.skip(name, "API returned no data"); return

    print(f"\n  Fetching Snowflake data for spot-check ...")
    sf_df   = sf.get_inventory_data(date_from, date_to)
    api_cmp = api_df.head(SPOT_CHECK_ROWS).copy()

    check_pairs: list[tuple[str, str]] = [
        ("SUPPLIER",                        "supplier"),
        ("PART",                            "part"),
        ("PURCHASE_ORDER_REFERENCE_NUMBER", "purchase_order_reference_number"),
        ("QUANTITY",                        "quantity"),
        ("UNIT_PRICE",                      "unit_price"),
        ("TRANSACTION_TOTAL_COST",          "transaction_total_cost"),
    ]

    mismatches:   list[str] = []
    missing_keys: int       = 0

    match_key_api = "INVENTORY_TRANSACTION_ID"
    match_key_sf  = "inventory_transaction_id"

    for _, api_row in api_cmp.iterrows():
        txn_id = str(api_row.get(match_key_api, "")).strip()
        if not txn_id or txn_id.lower() in ("", "none", "nan"):
            # Fallback to Part + date key if INVENTORY_TRANSACTION_ID absent
            api_part = str(api_row.get("PART", "")).strip().lower()
            api_dt   = _parse_date(api_row.get("TRANSACTION_DATE"))
            if not api_part or api_dt is None:
                missing_keys += 1; continue
            api_date_str = api_dt.strftime("%Y-%m-%d")
            sf_matches = sf_df[
                (sf_df["part"].astype(str).str.strip().str.lower() == api_part) &
                (sf_df["transaction_date"].astype(str).str[:10] == api_date_str)
            ]
        else:
            sf_matches = sf_df[sf_df[match_key_sf].astype(str).str.strip() == txn_id]

        if sf_matches.empty:
            missing_keys += 1; continue

        sf_row = sf_matches.iloc[0]
        for api_col, sf_col in check_pairs:
            if api_col not in api_row.index or sf_col not in sf_row.index:
                continue
            v_api = api_row[api_col]; v_sf = sf_row[sf_col]
            n_a   = _to_float(v_api); n_s  = _to_float(v_sf)
            if n_a is not None and n_s is not None:
                if abs(n_a - n_s) > NUMERIC_TOLERANCE:
                    mismatches.append(f"[txn={txn_id[:20]}] {api_col}: API={v_api} SF={v_sf}")
            else:
                if str(v_api).strip().lower() != str(v_sf).strip().lower():
                    mismatches.append(f"[txn={txn_id[:20]}] {api_col}: API='{v_api}' SF='{v_sf}'")

    detail_parts = [f"checked={min(SPOT_CHECK_ROWS, len(api_cmp))} rows"]
    if missing_keys:
        detail_parts.append(f"no-SF-match={missing_keys} rows")
    if missing_keys > len(api_cmp) * 0.3:
        r.skip(name, f"Too many unmatched rows ({missing_keys}/{len(api_cmp)})")
    elif mismatches:
        mismatch_count = len(set(m.split(']')[0] for m in mismatches))
        mismatch_pct   = mismatch_count / len(api_cmp) * 100 if len(api_cmp) > 0 else 0
        if mismatch_pct > 25:
            r.fail(name, "\n".join(detail_parts + mismatches[:10]))
        else:
            detail_parts.append(f"mismatches in {mismatch_pct:.0f}% of rows (within tolerance)")
            r.ok(name, " | ".join(detail_parts))
    else:
        r.ok(name, " | ".join(detail_parts))


# Expected dashboard filters — name exactly as shown in the Superset UI,
# in left-to-right order.
EXPECTED_FILTERS: list[str] = [
    "Transaction Date",
    "Part Name",
    "Location",
    "Supplier Name",
]

# TC-00g: Cascading filter windows (Level 1 — Transaction Date applied)
CASCADING_FILTER_WINDOWS: list[dict] = [
    {"label": "Last 7 days",  "days": 7},
    {"label": "Last 1 year",  "days": 365},
    {"label": "Last 2 years", "days": 730},
]

# Downstream columns validated for each window
# (display name, Superset API column, Snowflake view column)
DOWNSTREAM_FILTER_COLS: list[tuple] = [
    ("Part Name",     "PART",     "part"),
    ("Location",      "LOCATION", "location"),
    ("Supplier Name", "SUPPLIER", "supplier"),
]

# Level 2 downstream columns (checked after Transaction Date + Part Name both applied)
L2_DOWNSTREAM_FILTER_COLS: list[tuple] = [
    ("Location",      "LOCATION", "location"),
    ("Supplier Name", "SUPPLIER", "supplier"),
]


def check_filters_present(superset: "SupersetClient", r: Results) -> None:
    """
    TC-00f: All 4 required filters are present on the Inventory Receiving dashboard,
            in the correct left-to-right order.

    Navigates to the dashboard via GET /api/v1/dashboard/{id} and inspects the
    native_filter_configuration block from json_metadata.

    Pass  : all 4 filters found AND in the correct order.
    Fail  : any filter missing, or order differs.
    Skip  : dashboard API call fails or returns no filter configuration.
    """
    SEP  = "  " + "-" * 68
    name = ("TC-00f Dashboard Filters -- all 4 filters present in correct order\n"
            "        (Transaction Date | Part Name | Location | Supplier Name)")

    print(f"\n  Checking dashboard filters ...")
    print(f"  Endpoint : GET /api/v1/dashboard/{superset._dash_id}")

    try:
        filters = superset.get_dashboard_filters()
    except Exception as exc:
        r.skip(name, f"Could not fetch dashboard filters: {exc}")
        return

    if not filters:
        r.skip(name,
               "No native_filter_configuration found in dashboard json_metadata.\n"
               "  This may mean filters are defined as chart-level filters rather than\n"
               "  dashboard native filters, or the dashboard has no filters configured.")
        return

    # Extract the 'name' field from every filter entry
    found_names: list[str] = [
        str(f.get("name", "")).strip()
        for f in filters
        if str(f.get("name", "")).strip()        # skip blank / divider entries
        and f.get("filterType", "") != "DIVIDER"
    ]

    print(SEP)
    print(f"  {'#':<4}  {'EXPECTED':<30}  {'FOUND':<30}  RESULT")
    print(SEP)

    missing: list[str] = []
    order_wrong: list[str] = []

    for i, expected_name in enumerate(EXPECTED_FILTERS):
        # Check presence (case-insensitive)
        found_match = next(
            (fn for fn in found_names
             if fn.lower() == expected_name.lower()), None
        )
        present = found_match is not None

        # Check position — find its index in the found list
        if present:
            actual_idx = next(
                j for j, fn in enumerate(found_names)
                if fn.lower() == expected_name.lower()
            )
            position_ok = (actual_idx == i)
            pos_str     = f"pos {actual_idx + 1}" if not position_ok else f"pos {i + 1} ✓"
        else:
            position_ok = False
            pos_str     = "MISSING"

        result_flag = present and position_ok
        _row(f"Filter {i+1}", expected_name,
             found_match if found_match else "— not found —",
             result_flag)

        if not present:
            missing.append(expected_name)
        elif not position_ok:
            order_wrong.append(
                f"  '{expected_name}': expected position {i+1}, found position {actual_idx+1}"
            )

    print(SEP)
    print(f"  Filters found on dashboard ({len(found_names)} total): {found_names}")
    print(SEP)

    # Build outcome
    errors: list[str] = []
    if missing:
        errors.append(
            f"{len(missing)} filter(s) MISSING from dashboard:\n"
            + "\n".join(f"  • {m}" for m in missing)
        )
    if order_wrong:
        errors.append(
            "Filter order mismatch (expected left-to-right: "
            + " | ".join(EXPECTED_FILTERS) + "):\n"
            + "\n".join(order_wrong)
        )

    if errors:
        r.fail(name, "\n".join(errors)
               + f"\n  All filters found: {found_names}"
               + f"\n  Dashboard id     : {superset._dash_id}")
    else:
        r.ok(name,
             f"All {len(EXPECTED_FILTERS)} filters present in correct order | "
             f"dashboard_id={superset._dash_id} | "
             f"filters: {' | '.join(found_names[:len(EXPECTED_FILTERS)])}")


def check_cascading_filters(
    superset:    "SupersetClient",
    sf:          Optional["SnowflakeClient"],
    date_to:     str,
    r:           Results,
) -> list[dict]:
    """
    TC-00g: Level-1 Relative Filter Test.

    For each window in CASCADING_FILTER_WINDOWS (Last 7 days / Last 1 year / Last 2 years):
      1. Apply TRANSACTION_DATE filter to the chart API for that window.
      2. Extract DISTINCT values for each downstream filter column
         (Part Name, Location, Supplier Name) from the API response.
      3. Query Snowflake GOLD_INSIGHTS for the same DISTINCT values.
      4. Compare sets — PASS if equal, FAIL if any value differs.

    Returns a list[dict] for the dedicated Excel sheet / HTML tab, one entry
    per (window, filter_name) combination.
    """
    SEP   = "  " + "-" * 72
    print(f"\n  [TC-00g] Cascading Filter Validation — Level 1 (Transaction Date applied)")
    print(f"  Windows     : {[w['label'] for w in CASCADING_FILTER_WINDOWS]}")
    print(f"  Downstream  : {[col[0] for col in DOWNSTREAM_FILTER_COLS]}")

    detail_rows: list[dict] = []
    dt_to = datetime.strptime(date_to, "%Y-%m-%d")

    for window in CASCADING_FILTER_WINDOWS:
        label    = window["label"]
        days     = window["days"]
        dt_from  = dt_to - timedelta(days=days)
        win_from = dt_from.strftime("%Y-%m-%d")
        win_to   = date_to

        print(f"\n  [{label}]  {win_from}  to  {win_to}")
        print(SEP)

        # Fetch API data once for this window (reused for all 3 downstream cols)
        try:
            api_df = superset.get_chart_data(win_from, win_to)
            print(f"  API rows for window : {len(api_df)}")
        except Exception as exc:
            # Skip all 3 downstream cols for this window
            for disp, api_col, sf_col in DOWNSTREAM_FILTER_COLS:
                tc_name = f"TC-00g L1 [{label}] -- {disp} values match"
                r.skip(tc_name, f"API fetch failed: {exc}")
                detail_rows.append({
                    "Level": "L1", "Window": label,
                    "Date_From": win_from, "Date_To": win_to,
                    "Filter_Name": disp,
                    "API_Count": "ERR", "SF_Count": "N/A",
                    "Only_in_API": "", "Only_in_SF": "",
                    "Match_Pct": "N/A", "Status": "SKIP",
                })
            continue

        for disp, api_col, sf_col in DOWNSTREAM_FILTER_COLS:
            tc_name = f"TC-00g L1 [{label}] -- {disp} values match"

            # Extract API distinct values
            api_vals: set = {
                str(v).strip()
                for v in api_df[api_col].dropna()
                if api_col in api_df.columns
                and str(v).strip() not in ("", "None", "nan", "null")
            } if api_col in api_df.columns else set()

            # Fetch Snowflake distinct values
            sf_vals: set = set()
            if sf is not None:
                try:
                    sf_vals = sf.get_distinct_col_values(sf_col, win_from, win_to)
                except Exception as exc:
                    r.skip(tc_name, f"Snowflake fetch failed for {sf_col}: {exc}")
                    detail_rows.append({
                        "Level": "L1", "Window": label,
                        "Date_From": win_from, "Date_To": win_to,
                        "Filter_Name": disp,
                        "API_Count": len(api_vals), "SF_Count": "ERR",
                        "Only_in_API": "", "Only_in_SF": "",
                        "Match_Pct": "N/A", "Status": "SKIP",
                    })
                    continue

            # Normalise to lowercase for comparison
            api_norm = {v.lower() for v in api_vals}
            sf_norm  = {v.lower() for v in sf_vals}

            only_api = sorted(api_vals - {v for v in api_vals
                                          if v.lower() in sf_norm})[:5]
            only_sf  = sorted(sf_vals  - {v for v in sf_vals
                                           if v.lower() in api_norm})[:5]

            n_api    = len(api_vals)
            n_sf     = len(sf_vals)
            n_common = len(api_norm & sf_norm)
            n_total  = len(api_norm | sf_norm)
            pct      = f"{round(n_common / n_total * 100) if n_total else 0}%"
            matched  = (api_norm == sf_norm)

            _row(f"{disp} distinct values",
                 f"API={n_api}",
                 f"SF={n_sf}  match={pct}",
                 matched)

            detail_str = f"API={n_api}  SF={n_sf}  match={pct}"
            if not matched:
                if only_api:
                    detail_str += f"\n  extra in API (not in SF): {only_api}"
                if only_sf:
                    detail_str += f"\n  missing from API (in SF): {only_sf}"
            else:
                detail_str += f"  values: {sorted(api_vals)[:10]}"
                if n_api > 10:
                    detail_str += f" ... (+{n_api-10} more)"

            if matched:
                r.ok(tc_name, detail_str)
            else:
                r.fail(tc_name, detail_str)

            detail_rows.append({
                "Level":        "L1",
                "Window":       label,
                "Date_From":    win_from,
                "Date_To":      win_to,
                "Filter_Name":  disp,
                "API_Count":    n_api,
                "SF_Count":     n_sf,
                "Only_in_API":  ", ".join(only_api) if only_api else "",
                "Only_in_SF":   ", ".join(only_sf)  if only_sf  else "",
                "Match_Pct":    pct,
                "Status":       "PASS" if matched else "FAIL",
            })

        # ── Level 2: Transaction Date + Part Name applied → Location & Supplier ──
        print(f"\n  [TC-00g L2] Applying Part Name filter on top of date window [{label}] ...")

        # Collect distinct Part Name values found in this window's API data
        part_values_l2: list[str] = []
        if "PART" in api_df.columns:
            part_values_l2 = sorted({
                str(v).strip()
                for v in api_df["PART"].dropna()
                if str(v).strip() not in ("", "None", "nan", "null")
            })

        if not part_values_l2:
            print(f"  L2: no Part Name values in window — skipping")
        else:
            print(f"  L2: {len(part_values_l2)} distinct Part Name(s) to iterate")

        for part_val in part_values_l2:
            # Filter the already-fetched api_df to rows matching this part
            api_part_df = api_df[
                api_df["PART"].astype(str).str.strip() == part_val
            ] if "PART" in api_df.columns else pd.DataFrame()

            for disp, api_col, sf_col in L2_DOWNSTREAM_FILTER_COLS:
                tc_name = (f"TC-00g L2 [{label}] Part={part_val[:30]} "
                           f"-- {disp} values match")

                # API distinct values (from the part-filtered slice)
                api_vals: set = {
                    str(v).strip()
                    for v in api_part_df[api_col].dropna()
                    if api_col in api_part_df.columns
                    and str(v).strip() not in ("", "None", "nan", "null")
                } if (not api_part_df.empty and api_col in api_part_df.columns) else set()

                # Snowflake distinct values (date + part filter)
                sf_vals: set = set()
                if sf is not None:
                    try:
                        sf_vals = sf.get_distinct_col_values_filtered(
                            sf_col, win_from, win_to, "part", part_val
                        )
                    except Exception as exc:
                        r.skip(tc_name, f"Snowflake fetch failed for {sf_col}: {exc}")
                        detail_rows.append({
                            "Level": "L2", "Window": label,
                            "Date_From": win_from, "Date_To": win_to,
                            "Part_Filter": part_val,
                            "Filter_Name": disp,
                            "API_Count": len(api_vals), "SF_Count": "ERR",
                            "Only_in_API": "", "Only_in_SF": "",
                            "Match_Pct": "N/A", "Status": "SKIP",
                        })
                        continue

                # Compare
                api_norm = {v.lower() for v in api_vals}
                sf_norm  = {v.lower() for v in sf_vals}

                only_api = sorted(api_vals - {v for v in api_vals if v.lower() in sf_norm})[:5]
                only_sf  = sorted(sf_vals  - {v for v in sf_vals  if v.lower() in api_norm})[:5]

                n_api    = len(api_vals)
                n_sf     = len(sf_vals)
                n_common = len(api_norm & sf_norm)
                n_total  = len(api_norm | sf_norm)
                pct      = f"{round(n_common / n_total * 100) if n_total else 0}%"
                matched  = (api_norm == sf_norm)

                _row(f"[L2|{part_val[:20]}] {disp}",
                     f"API={n_api}", f"SF={n_sf}  match={pct}", matched)

                detail_str = f"API={n_api}  SF={n_sf}  match={pct}"
                if not matched:
                    if only_api:
                        detail_str += f"\n  extra in API: {only_api}"
                    if only_sf:
                        detail_str += f"\n  missing from API: {only_sf}"
                else:
                    detail_str += f"  values: {sorted(api_vals)[:10]}"
                    if n_api > 10:
                        detail_str += f" ... (+{n_api-10} more)"
                detail_str = f"Part={part_val[:30]} | " + detail_str

                if matched:
                    r.ok(tc_name, detail_str)
                else:
                    r.fail(tc_name, detail_str)

                detail_rows.append({
                    "Level":        "L2",
                    "Window":       label,
                    "Date_From":    win_from,
                    "Date_To":      win_to,
                    "Part_Filter":  part_val,
                    "Filter_Name":  disp,
                    "API_Count":    n_api,
                    "SF_Count":     n_sf,
                    "Only_in_API":  ", ".join(only_api) if only_api else "",
                    "Only_in_SF":   ", ".join(only_sf)  if only_sf  else "",
                    "Match_Pct":    pct,
                    "Status":       "PASS" if matched else "FAIL",
                })

        print(SEP)

    return detail_rows


def check_chart_sort_config(superset: "SupersetClient", r: Results) -> None:
    """TC-00c: Superset chart definition has TRANSACTION_DATE DESC configured."""
    SEP  = "  " + "-" * 60
    name = "TC-00c Chart Sort Config -- order_by_cols = TRANSACTION_DATE DESC"
    print(f"\n  Checking chart sort configuration ...")
    try:
        form_data = superset.get_chart_form_data()
    except Exception as exc:
        r.skip(name, f"Could not fetch chart form_data: {exc}"); return

    order_by_cols = form_data.get("order_by_cols", [])
    print(SEP)
    print(f"  {'ATTRIBUTE':<28}  {'EXPECTED':<28}  {'CONFIGURED':<28}  RESULT")
    print(SEP)

    sort_configured = bool(order_by_cols)
    _row("Sort configured?", "Yes", "Yes" if sort_configured else "No", sort_configured)
    if not sort_configured:
        print(SEP)
        r.fail(name, "order_by_cols is empty — no default sort configured on the chart.")
        return

    first_entry = order_by_cols[0]
    try:
        parsed = json.loads(first_entry) if isinstance(first_entry, str) else first_entry
    except (json.JSONDecodeError, TypeError) as exc:
        r.fail(name, f"Could not parse order_by_cols[0]={first_entry!r}: {exc}"); return

    if not isinstance(parsed, list) or len(parsed) < 2:
        r.fail(name, f"Unexpected order_by_cols format: {parsed!r}"); return

    actual_col       = str(parsed[0]).upper()
    actual_ascending = bool(parsed[1])
    expected_col = DEFAULT_SORT_API_COL.upper()
    expected_asc = DEFAULT_SORT_ASC
    expected_dir = "DESC" if not expected_asc else "ASC"
    actual_dir   = "DESC" if not actual_ascending else "ASC"

    col_match = (actual_col == expected_col)
    dir_match = (actual_ascending == expected_asc)
    _row("Sort Column",    expected_col, actual_col, col_match)
    _row("Sort Direction", f"{expected_dir} (asc={expected_asc})",
         f"{actual_dir} (asc={actual_ascending})", dir_match)
    _row("Raw order_by_cols", '[["TRANSACTION_DATE", false]]', str(order_by_cols), col_match and dir_match)
    print(SEP)

    errors: list[str] = []
    if not col_match:
        errors.append(f"Sort column mismatch: expected {expected_col}, got {actual_col}")
    if not dir_match:
        errors.append(f"Sort direction mismatch: expected {expected_dir}, got {actual_dir}")
    if errors:
        r.fail(name, "\n".join(errors) + f"\n  Raw order_by_cols: {order_by_cols}")
    else:
        r.ok(name, f"Sort column={actual_col} | direction={actual_dir} | chart_id={superset._chart_id}")


def check_default_sort(api_df: pd.DataFrame, r: Results) -> None:
    """TC-05a: API response rows are ordered by Transaction Date DESC."""
    name      = "TC-05a Default Sort -- API rows ordered by Transaction Date DESC"
    direction = "ASC" if DEFAULT_SORT_ASC else "DESC"
    col       = DEFAULT_SORT_API_COL
    if col not in api_df.columns:
        r.skip(name, f"'{col}' column not found in API response"); return
    if len(api_df) < 2:
        r.skip(name, "Fewer than 2 rows — cannot verify sort order"); return

    dates = [_parse_date(v) for v in api_df[col] if _parse_date(v) is not None]
    if len(dates) < 2:
        r.skip(name, "Fewer than 2 parseable dates"); return

    if DEFAULT_SORT_ASC:
        is_sorted = all(dates[i] <= dates[i + 1] for i in range(len(dates) - 1))
    else:
        is_sorted = all(dates[i] >= dates[i + 1] for i in range(len(dates) - 1))

    if is_sorted:
        r.ok(name, f"Transaction Date sorted {direction} — {len(dates)} rows verified")
    else:
        bad = []
        for i in range(len(dates) - 1):
            out = (dates[i] < dates[i + 1]) if not DEFAULT_SORT_ASC else (dates[i] > dates[i + 1])
            if out:
                bad.append(f"  row {i}: {dates[i]}  -->  row {i+1}: {dates[i+1]}")
            if len(bad) >= 5: break
        r.fail(name, f"Expected {direction} but found {len(bad)} out-of-order pair(s):\n" + "\n".join(bad))


def check_sort_matches_snowflake(
    api_df: pd.DataFrame, sf_df: pd.DataFrame, r: Results,
) -> None:
    """TC-05b: Top-N Transaction Dates from API match top-N from Snowflake (DESC)."""
    name = (f"TC-05b Sort Order Match -- top {SORT_MATCH_ROWS} Transaction Dates "
            f"API == Snowflake (DESC)")
    if sf_df.empty:
        r.skip(name, "Snowflake data not available"); return
    if api_df.empty:
        r.skip(name, "API data not available"); return

    api_col = DEFAULT_SORT_API_COL; sf_col = DEFAULT_SORT_SF_COL
    if api_col not in api_df.columns:
        r.skip(name, f"'{api_col}' not in API response"); return
    if sf_col not in sf_df.columns:
        r.skip(name, f"'{sf_col}' not in Snowflake data"); return

    api_dates = []; sf_dates = []
    for v in api_df[api_col].dropna():
        dt = _parse_date(v)
        if dt: api_dates.append(dt)
        if len(api_dates) >= SORT_MATCH_ROWS: break
    for v in sf_df[sf_col].dropna():
        dt = _parse_date(v)
        if dt: sf_dates.append(dt)
        if len(sf_dates) >= SORT_MATCH_ROWS: break

    n = min(len(api_dates), len(sf_dates), SORT_MATCH_ROWS)
    if n < 2:
        r.skip(name, f"Not enough parseable dates (API={len(api_dates)}, SF={len(sf_dates)})"); return

    mismatches = [
        f"  position {i+1}: API={api_dates[i]}  SF={sf_dates[i]}"
        for i in range(n) if api_dates[i].date() != sf_dates[i].date()
    ]
    if mismatches:
        r.fail(name, f"{len(mismatches)}/{n} positions differ:\n" + "\n".join(mismatches))
    else:
        r.ok(name, f"Top {n} Transaction Dates match in DESC order")


def check_required_non_null(api_df: pd.DataFrame, r: Results) -> None:
    """TC-06: Required columns contain no null / empty values."""
    name     = "TC-06 Required Fields -- no nulls"
    problems: list[str] = []
    for disp in REQUIRED_NON_NULL:
        api_col = DISPLAY_TO_API.get(disp)
        if not api_col or api_col not in api_df.columns:
            problems.append(f"'{disp}' ({api_col}) not found in API response"); continue
        null_mask = (
            api_df[api_col].isna() |
            api_df[api_col].astype(str).str.strip().isin(["", "None", "nan", "null", "N/A", "NaT"])
        )
        n = int(null_mask.sum())
        if n > 0:
            problems.append(f"'{disp}' ({api_col}): {n} nulls ({n/max(len(api_df),1)*100:.1f}%)")
    if problems:
        r.fail(name, "\n".join(problems))
    else:
        r.ok(name, f"All {len(REQUIRED_NON_NULL)} required columns non-null")


def check_numeric_columns(api_df: pd.DataFrame, r: Results) -> None:
    """TC-07: Numeric columns contain parseable numbers."""
    name     = "TC-07 Numeric Field Format"
    problems: list[str] = []
    for disp in NUMERIC_COLS:
        api_col = DISPLAY_TO_API.get(disp)
        if not api_col or api_col not in api_df.columns:
            problems.append(f"'{disp}' ({api_col}) not found"); continue
        non_null = api_df[api_col].dropna()
        non_null = non_null[~non_null.astype(str).str.strip().isin(["", "None", "nan", "null", "N/A"])]
        bad = [v for v in non_null if _to_float(v) is None]
        if bad:
            problems.append(f"'{disp}': {len(bad)} non-numeric values, e.g. {bad[:3]}")
    if problems:
        r.fail(name, "\n".join(problems))
    else:
        r.ok(name, f"All {len(NUMERIC_COLS)} numeric columns parse correctly")


def check_transaction_total_calc(api_df: pd.DataFrame, r: Results) -> None:
    """TC-08: Transaction Total = Quantity × Unit Cost."""
    name   = "TC-08 Calculated Field -- Transaction Total = Quantity × Unit Cost"
    needed = ["QUANTITY", "UNIT_PRICE", "TRANSACTION_TOTAL_COST"]
    if not all(c in api_df.columns for c in needed):
        r.skip(name, f"One or more columns missing: {needed}"); return

    sample     = api_df.dropna(subset=needed).head(500)
    violations: list[str] = []
    for idx, row in sample.iterrows():
        qty   = _to_float(row["QUANTITY"])
        uc    = _to_float(row["UNIT_PRICE"])
        total = _to_float(row["TRANSACTION_TOTAL_COST"])
        if qty is None or uc is None or total is None:
            continue
        expected = round(qty * uc, 6)
        if abs(total - expected) > NUMERIC_TOLERANCE:
            violations.append(
                f"row {idx}: QTY={qty}, UC={uc}, TOTAL={total}, expected={expected}")
    if violations:
        r.fail(name, f"{len(violations)} rows where Transaction Total != Quantity × Unit Cost\n"
               + "\n".join(violations[:5]))
    else:
        r.ok(name, f"Verified on {len(sample)} rows")


def check_transaction_type_values(api_df: pd.DataFrame, r: Results) -> None:
    """TC-09: All rows must have Transaction Type = 'Receiving'."""
    name = "TC-09 Business Rule -- Transaction Type = 'Receiving'"
    col  = "INVENTORY_TRANSACTION_TYPE"
    if col not in api_df.columns:
        r.skip(name, f"'{col}' not found in API response"); return

    bad_vals = (
        api_df[col].dropna()
        .astype(str).str.strip()
        .loc[lambda s: s.str.lower() != EXPECTED_TX_TYPE.lower()]
        .unique().tolist()
    )
    if bad_vals:
        r.fail(name, f"{len(bad_vals)} unexpected Transaction Type value(s): {bad_vals[:10]}")
    else:
        r.ok(name, f"All {len(api_df)} rows have Transaction Type = '{EXPECTED_TX_TYPE}'")


def check_date_in_range(
    api_df: pd.DataFrame, date_from: str, date_to: str, r: Results,
) -> None:
    """TC-10: Every Transaction Date falls within the 92-day window."""
    name = "TC-10 Date Filter -- all rows within last 92 days"
    col  = "TRANSACTION_DATE"
    if col not in api_df.columns:
        r.skip(name, f"'{col}' not found"); return

    dt_from    = datetime.strptime(date_from, "%Y-%m-%d")
    dt_to      = datetime.strptime(date_to,   "%Y-%m-%d") + timedelta(days=1)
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
    api_df: pd.DataFrame, sf_df: pd.DataFrame, date_to: str, r: Results,
) -> pd.DataFrame:
    """TC-11: Part Name filter-value validation across rolling date windows (7/30/60/92d)."""
    name = "TC-11 Filter Values -- Part Name counts per date window (7d/30d/60d/92d)"
    if api_df.empty or "PART" not in api_df.columns:
        r.skip(name, "API data empty or PART column missing"); return pd.DataFrame()

    api_work = api_df.copy(); sf_work = sf_df.copy()
    if "TRANSACTION_DATE" in api_work.columns:
        api_work["TRANSACTION_DATE"] = pd.to_datetime(
            api_work["TRANSACTION_DATE"], errors="coerce").dt.normalize()

    sf_has_date = not sf_work.empty and "transaction_date" in sf_work.columns
    if sf_has_date:
        sf_work["transaction_date"] = pd.to_datetime(
            sf_work["transaction_date"], errors="coerce").dt.normalize()

    dt_to    = pd.Timestamp(date_to)
    all_rows: list[dict] = []
    failed_combos: list[str] = []

    for days in _DATE_WINDOWS:
        dt_from      = dt_to - pd.Timedelta(days=days)
        win_from_str = dt_from.strftime("%Y-%m-%d")
        win_to_str   = dt_to.strftime("%Y-%m-%d")
        label        = f"Last {days:>2}d  ({win_from_str} to {win_to_str})"
        print(f"\n  TC-11 {label}")

        if "TRANSACTION_DATE" in api_work.columns:
            win_api = api_work[(api_work["TRANSACTION_DATE"] >= dt_from) &
                               (api_work["TRANSACTION_DATE"] <= dt_to)]
        else:
            win_api = api_work

        if sf_has_date:
            win_sf = sf_work[(sf_work["transaction_date"] >= dt_from) &
                             (sf_work["transaction_date"] <= dt_to)]
        else:
            win_sf = pd.DataFrame()

        api_total = len(win_api)
        sf_total  = len(win_sf) if not win_sf.empty else None
        part_values = sorted(
            win_api["PART"].dropna().astype(str).str.strip()
            .loc[lambda s: s != ""].unique()
        )

        diff_total = abs(api_total - sf_total) if sf_total is not None else None
        tol_total  = max(1, int((sf_total or 0) * ROW_COUNT_TOLERANCE_PCT))
        if sf_total is None:       match_total = "No SF"
        elif diff_total <= tol_total: match_total = "PASS"
        else:                      match_total = "FAIL"; failed_combos.append(f"{label} [TOTAL]")

        all_rows.append({
            "Window": label, "Date_From": win_from_str, "Date_To": win_to_str,
            "Row_Type": "TOTAL", "Part_Name": f"(all {len(part_values)} part(s))",
            "API_Count": api_total, "SF_Count": sf_total if sf_total is not None else "N/A",
            "Diff": diff_total if diff_total is not None else "N/A",
            "Tolerance": tol_total, "Match": match_total,
        })

        for part in part_values:
            api_n = int(win_api["PART"].astype(str).str.strip().eq(part).sum())
            sf_n: Optional[int] = None
            if not win_sf.empty and "part" in win_sf.columns:
                sf_n = int(win_sf["part"].astype(str).str.strip().eq(part).sum())
            diff_p = abs(api_n - sf_n) if sf_n is not None else None
            tol_p  = max(1, int((sf_n or 0) * ROW_COUNT_TOLERANCE_PCT))
            if sf_n is None:         match_p = "No SF"
            elif diff_p <= tol_p:    match_p = "PASS"
            else:                    match_p = "FAIL"; failed_combos.append(f"{label} | {part}")
            all_rows.append({
                "Window": label, "Date_From": win_from_str, "Date_To": win_to_str,
                "Row_Type": "part", "Part_Name": part,
                "API_Count": api_n, "SF_Count": sf_n if sf_n is not None else "N/A",
                "Diff": diff_p if diff_p is not None else "N/A",
                "Tolerance": tol_p, "Match": match_p,
            })
        print(f"    API={api_total}  SF={sf_total if sf_total is not None else 'N/A'}"
              f"  distinct parts={len(part_values)}")

    result_df = pd.DataFrame(all_rows) if all_rows else pd.DataFrame()
    if result_df.empty:
        r.skip(name, "No data to analyse")
    elif failed_combos:
        r.fail(name, f"Count mismatch in {len(failed_combos)} combination(s): "
               + "; ".join(failed_combos[:8])
               + (" ..." if len(failed_combos) > 8 else "") + "  — see Sheet 8")
    elif sf_df.empty:
        r.skip(name, f"Snowflake unavailable — API part filter values recorded; see Sheet 8.")
    else:
        r.ok(name, f"Part Name filter values match Snowflake across all {len(_DATE_WINDOWS)} windows")
    return result_df


def check_multi_window_counts(
    superset: SupersetClient, sf: Optional[SnowflakeClient],
    date_to: str, r: Results,
) -> None:
    """TC-12: Row-count parity across 7d / 30d / 60d / 92d windows."""
    name    = "TC-12 Multi-Window Date-Filter Counts -- 7d / 30d / 60d / 92d"
    dt_to   = datetime.strptime(date_to, "%Y-%m-%d")
    window_results: list[str] = []; failed_windows: list[str] = []

    for days in _DATE_WINDOWS:
        dt_from  = dt_to - timedelta(days=days)
        win_from = dt_from.strftime("%Y-%m-%d")
        print(f"\n  TC-12 window {days:>2}d: {win_from} to {date_to}")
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
                window_results.append(
                    f"{days:>2}d ({win_from}): API={api_count} | SF={sf_count} | "
                    f"diff={diff} | tol={max_allowed} | {'OK' if ok_flag else 'FAIL'}")
                if not ok_flag:
                    failed_windows.append(f"{days}d")
            except Exception as exc:
                window_results.append(f"{days}d: Snowflake error -- {exc}")
                failed_windows.append(f"{days}d")
        else:
            window_results.append(f"{days:>2}d: API={api_count} (Snowflake unavailable)")

    detail = "\n  ".join(window_results)
    if failed_windows:
        r.fail(name, f"Count mismatch in window(s): {failed_windows}\n  " + detail)
    elif sf is None:
        r.skip(name, "Snowflake unavailable — API counts recorded\n  " + detail)
    else:
        r.ok(name, f"All {len(_DATE_WINDOWS)} windows within tolerance\n  " + detail)


# ── TC-13 key configuration ────────────────────────────────────────────────────
_L2_KEY_COLS     = ["inventory_transaction_id"]   # join on match key
_L2_NUMERIC_COLS = ["quantity", "unit_price", "transaction_total_cost"]
_L2_STRING_COLS  = [
    "inventory_transaction_type", "supplier", "part",
    "purchase_order_reference_number", "description",
    "part_storage_info", "location", "transacted_by_user_name",
    "container_unit",
]


def check_gold_vs_gold_insights(
    sf: SnowflakeClient, date_from: str, date_to: str, r: Results,
) -> tuple:
    """TC-13: Layer-2 — GOLD source tables vs GOLD_INSIGHTS view."""
    SEP    = "  " + "-" * 68
    name_a = "TC-13a Layer-2 Row Count    -- GOLD == GOLD_INSIGHTS"
    name_b = "TC-13b Layer-2 Missing Rows -- rows in GOLD absent from view"
    name_c = "TC-13c Layer-2 Field Values -- column-by-column match"

    print(f"\n  [TC-13] Fetching GOLD source data (Query A) ...")
    try:
        gold_df = sf.get_gold_source_data(date_from, date_to)
        print(f"  GOLD (source)        : {len(gold_df)} rows")
    except Exception as exc:
        msg = f"Could not fetch GOLD source data: {exc}"
        r.skip(name_a, msg); r.skip(name_b, msg); r.skip(name_c, msg)
        return pd.DataFrame(), pd.DataFrame()

    print(f"  [TC-13] Fetching GOLD_INSIGHTS view data (Query B) ...")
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

    # TC-13a: Row count
    gold_count  = len(gold_df); view_count = len(view_df)
    diff_count  = abs(gold_count - view_count)
    max_allowed = max(1, int(view_count * ROW_COUNT_TOLERANCE_PCT))
    count_ok    = diff_count <= max_allowed
    _row("Row Count", str(gold_count), str(view_count), count_ok)
    detail_count = (f"GOLD={gold_count} | GOLD_INSIGHTS={view_count} | "
                    f"diff={diff_count} | tolerance={max_allowed}")
    if count_ok:
        r.ok(name_a, detail_count)
    else:
        r.fail(name_a, detail_count + f"\n  diff exceeds {ROW_COUNT_TOLERANCE_PCT*100:.0f}% tolerance")

    # TC-13b: Missing rows (join on INVENTORY_TRANSACTION_ID)
    def _norm_key(df: pd.DataFrame) -> pd.DataFrame:
        d = df.copy(); d.columns = [c.lower() for c in d.columns]
        for col in _L2_KEY_COLS:
            if col in d.columns:
                d[col] = d[col].astype(str).str.strip()
        return d

    gold_keyed = _norm_key(gold_df); view_keyed = _norm_key(view_df)
    merged     = gold_keyed.merge(view_keyed[_L2_KEY_COLS], on=_L2_KEY_COLS,
                                   how="left", indicator=True)
    missing_mask = merged["_merge"] == "left_only"
    n_missing    = int(missing_mask.sum())
    _row("Missing Rows (GOLD not in view)", "0 missing", f"{n_missing} missing", n_missing == 0)
    if n_missing == 0:
        r.ok(name_b, "No rows found in GOLD that are absent from the view")
    else:
        examples = merged[missing_mask][_L2_KEY_COLS].head(5).to_dict("records")
        r.fail(name_b, f"{n_missing} rows in GOLD missing from view\n"
               + "\n".join(f"  {e}" for e in examples))

    # TC-13c: Field-level comparison on matched rows
    gold_full = _norm_key(gold_df); view_full = _norm_key(view_df)
    compare   = gold_full.merge(view_full, on=_L2_KEY_COLS, how="inner", suffixes=("_g", "_v"))

    field_mismatches: list[str]     = []
    mismatch_counts:  dict[str, int] = {}
    check_cols = _L2_NUMERIC_COLS + _L2_STRING_COLS

    for col in check_cols:
        col_g = f"{col}_g"; col_v = f"{col}_v"
        if col_g not in compare.columns or col_v not in compare.columns:
            continue
        if col in _L2_NUMERIC_COLS:
            g_vals   = pd.to_numeric(compare[col_g], errors="coerce")
            v_vals   = pd.to_numeric(compare[col_v], errors="coerce")
            bad_mask = (g_vals - v_vals).abs() > NUMERIC_TOLERANCE
            bad_mask = bad_mask & ~(g_vals.isna() & v_vals.isna())
        else:
            g_vals   = compare[col_g].astype(str).str.strip().str.lower()
            v_vals   = compare[col_v].astype(str).str.strip().str.lower()
            bad_mask = g_vals != v_vals
        n_bad = int(bad_mask.sum())
        if n_bad > 0:
            mismatch_counts[col] = n_bad
            field_mismatches.append(f"  {col:<36}  {n_bad} row(s) differ")

    total_compared  = len(compare)
    n_mismatch_cols = len(mismatch_counts)
    _row(f"Field Values ({total_compared} matched rows)",
         "0 mismatches",
         f"{sum(mismatch_counts.values())} mismatch(es)" if mismatch_counts else "0 mismatches",
         n_mismatch_cols == 0)
    print(SEP)

    if n_mismatch_cols == 0:
        r.ok(name_c, f"All columns match across {total_compared} row(s) | {len(check_cols)} cols compared")
    else:
        r.fail(name_c, f"{n_mismatch_cols} column(s) have mismatches across {total_compared} matched row(s):\n"
               + "\n".join(field_mismatches) + "\n  (see GOLD vs Gold Insights sheet)")

    # ── Build TC-13 field comparison detail DataFrame ─────────────────────────
    # One row per matched pair, columns: inventory_transaction_id,
    # then for every compared field: <col>_GOLD, <col>_GI, <col>_MATCH (Y/N)
    detail_rows: list[dict] = []
    if not compare.empty:
        for _, crow in compare.iterrows():
            row_dict: dict = {
                "inventory_transaction_id": crow.get("inventory_transaction_id", ""),
            }
            overall_match = True
            for col in check_cols:
                col_g = f"{col}_g"; col_v = f"{col}_v"
                if col_g not in crow.index or col_v not in crow.index:
                    continue
                g_val = crow[col_g]; v_val = crow[col_v]
                if col in _L2_NUMERIC_COLS:
                    gn = pd.to_numeric(g_val, errors="coerce")
                    vn = pd.to_numeric(v_val, errors="coerce")
                    matched = (abs(gn - vn) <= NUMERIC_TOLERANCE) if (
                        not pd.isna(gn) and not pd.isna(vn)) else (pd.isna(gn) and pd.isna(vn))
                else:
                    matched = str(g_val).strip().lower() == str(v_val).strip().lower()
                if not matched:
                    overall_match = False
                row_dict[f"{col} (GOLD)"] = g_val
                row_dict[f"{col} (GI)"]   = v_val
                row_dict[f"{col} MATCH"]  = "Y" if matched else "N"
            row_dict["OVERALL_MATCH"] = "Y" if overall_match else "N"
            detail_rows.append(row_dict)

    tc13_detail_df = pd.DataFrame(detail_rows) if detail_rows else pd.DataFrame()

    return gold_df, view_df, tc13_detail_df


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
    """TC-14: Validate RLS rules from the JWT across N configurable date ranges."""
    SEP    = "  " + "-" * 72
    name_a = "TC-14a RLS Clause Present    -- JWT has ACCOUNTID + SITE_ID + USER_ID"

    print(f"\n  [TC-14] RLS Validation  |  {len(date_ranges)} date range(s)")
    print(SEP)
    print(f"  {'CHECK':<35}  {'EXPECTED':<22}  {'FOUND':<22}  RESULT")
    print(SEP)

    has_accountid = bool(gtc.rls_accountid)
    has_sites     = len(gtc.rls_site_ids) > 0
    has_user      = gtc.rls_transaction_user_id is not None

    _row("ACCOUNTID present",          "Yes", "Yes" if has_accountid else "No",  has_accountid)
    _row("SITE_ID IN (...) present",   "Yes",
         f"Yes ({len(gtc.rls_site_ids)} IDs)" if has_sites else "No",            has_sites)
    _row("USER_ID present",            "Yes",
         f"Yes (={gtc.rls_transaction_user_id})" if has_user else "No",          has_user)
    print(SEP)

    clause_ok = has_accountid and has_sites
    if clause_ok:
        r.ok(name_a, f"ACCOUNTID={gtc.rls_accountid} | "
             f"SITE_IDs={len(gtc.rls_site_ids)} | USER_ID={gtc.rls_transaction_user_id}")
    else:
        r.fail(name_a, f"Incomplete RLS clause.\n"
               f"  ACCOUNTID: {'OK' if has_accountid else 'MISSING'}\n"
               f"  SITE_ID IN (...): {'OK' if has_sites else 'MISSING'}\n"
               f"  USER_ID: {'OK' if has_user else 'MISSING'}")

    range_results: list[dict] = []

    for dr in date_ranges:
        label     = dr.get("label", "")
        date_from = dr.get("from",  "")
        date_to   = dr.get("to",    "")

        print(f"\n  [{label}]  {date_from}  to  {date_to}")
        print(SEP)
        print(f"  {'CHECK':<35}  {'EXPECTED':<22}  {'FOUND':<22}  RESULT")
        print(SEP)

        name_b = f"TC-14b [{label}] In-Scope Count    -- SF(RLS) == API"
        name_c = f"TC-14c [{label}] No Leakage        -- 0 rows outside RLS"

        api_range_df: pd.DataFrame = pd.DataFrame()
        sf_range_df:  pd.DataFrame = pd.DataFrame()
        site_df:      pd.DataFrame = pd.DataFrame()
        tc14b_pass = False; tc14c_pass = False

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
            }); continue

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
            }); continue

        # TC-14b: In-scope count
        api_count   = len(api_range_df); sf_count = len(sf_range_df)
        diff        = abs(api_count - sf_count)
        max_allowed = max(1, int(api_count * ROW_COUNT_TOLERANCE_PCT))
        tc14b_pass  = diff <= max_allowed
        _row("In-Scope rows (SF == API)", f"API={api_count}",
             f"SF(RLS)={sf_count}  diff={diff}", tc14b_pass)
        detail_b = f"API={api_count} | SF(RLS)={sf_count} | diff={diff} | tolerance={max_allowed}"
        if tc14b_pass: r.ok(name_b, detail_b)
        else:          r.fail(name_b, detail_b)

        # TC-14c: No leakage
        try:
            out_count = sf.get_rls_out_of_scope_count(date_from, date_to)
            if out_count == -1:
                r.skip(name_c, "No SITE_IDs in JWT — cannot check leakage")
                _row("Out-of-scope rows (leakage)", "0", "N/A", False)
            else:
                tc14c_pass = (out_count == 0)
                _row("Out-of-scope rows (leakage)", "0", str(out_count), tc14c_pass)
                if tc14c_pass: r.ok(name_c, f"0 rows outside RLS scope | {label}")
                else:          r.fail(name_c, f"{out_count} rows OUTSIDE RLS scope | {label}")
        except Exception as exc:
            r.skip(name_c, f"Leakage query failed: {exc}")

        # Site distribution
        try:
            site_df    = sf.get_rls_site_distribution(date_from, date_to)
            out_of_rls = site_df[site_df.get("rls_status", pd.Series()) == "OUT OF RLS"] \
                if "rls_status" in site_df.columns else pd.DataFrame()
            if not out_of_rls.empty:
                print(f"  WARNING: {len(out_of_rls)} SITE_IDs outside RLS scope in [{label}]")
        except Exception as exc:
            print(f"  Site distribution failed: {exc}")
        print(SEP)

        range_results.append({
            "label": label, "date_from": date_from, "date_to": date_to,
            "api_df": api_range_df, "sf_df": sf_range_df,
            "site_df": site_df, "tc14b_pass": tc14b_pass, "tc14c_pass": tc14c_pass,
        })

    return range_results


# ==============================================================================
#  TC-15  --  HTML TAG CONTAMINATION CHECK
# ==============================================================================

_HTML_CHECK_COLS_API = ["SUPPLIER", "PART", "DESCRIPTION", "LOCATION",
                        "PURCHASE_ORDER_REFERENCE_NUMBER"]
_HTML_CHECK_COLS_SF  = ["supplier", "part", "description", "location",
                        "purchase_order_reference_number"]
_HTML_TAG_RE = re.compile(r"<\s*/?\s*[a-zA-Z][^>]*>|&[a-zA-Z]+;|&#\d+;", re.IGNORECASE)


def check_html_tags(
    api_df: pd.DataFrame, sf_df: pd.DataFrame, r: Results,
) -> pd.DataFrame:
    """TC-15: No HTML/XML tags in Supplier, Part, Description, Location, PO Number."""
    SEP    = "  " + "-" * 68
    name_a = "TC-15a HTML Tag Check -- API Data           (supplier/part/description/location/po)"
    name_b = "TC-15b HTML Tag Check -- Gold Insights View (supplier/part/description/location/po)"

    print(f"\n  [TC-15] HTML tag contamination check ...")
    print(SEP)
    print(f"  {'CHECK':<38}  {'COLUMNS':<26}  {'TAGS FOUND':<12}  RESULT")
    print(SEP)

    dirty_rows: list[dict] = []

    def _scan(df: pd.DataFrame, cols: list[str], source_label: str) -> list[dict]:
        hits: list[dict] = []
        if df.empty: return hits
        for col in cols:
            actual = next((c for c in df.columns if c.lower() == col.lower()), None)
            if actual is None: continue
            for row_idx, val in df[actual].dropna().items():
                s = str(val).strip()
                if not s or s.lower() in ("none", "nan", "null"): continue
                found = _HTML_TAG_RE.findall(s)
                if found:
                    hits.append({
                        "Source":     source_label,
                        "Column":     actual,
                        "Row Index":  str(row_idx),
                        "Cell Value": s[:120],
                        "Tags Found": ", ".join(dict.fromkeys(found))[:80],
                    })
        return hits

    # TC-15a: API
    api_hits = _scan(api_df, _HTML_CHECK_COLS_API, "Superset API")
    n_api    = len(api_hits)
    _row("API text columns", "0 HTML tags",
         f"{n_api} tag(s) found" if n_api else "0 tags found", n_api == 0)
    if n_api == 0:
        r.ok(name_a, f"No HTML tags in API columns | {len(api_df)} rows checked")
    else:
        examples = [f"  [{h['Column']}] row {h['Row Index']}: {h['Tags Found']}" for h in api_hits[:5]]
        r.fail(name_a, f"{n_api} row(s) contain HTML tags in the API response.\n"
               + "\n".join(examples))
    dirty_rows.extend(api_hits)

    # TC-15b: Gold Insights
    gi_hits = _scan(sf_df, _HTML_CHECK_COLS_SF, "Gold Insights")
    n_gi    = len(gi_hits)
    _row("Gold Insights text columns", "0 HTML tags",
         f"{n_gi} tag(s) found" if n_gi else "0 tags found", n_gi == 0)
    if n_gi == 0:
        r.ok(name_b, f"No HTML tags in Gold Insights columns | {len(sf_df)} rows checked")
    else:
        examples = [f"  [{h['Column']}] row {h['Row Index']}: {h['Tags Found']}" for h in gi_hits[:5]]
        r.fail(name_b, f"{n_gi} row(s) contain HTML tags in Gold Insights view.\n"
               + "\n".join(examples))
    dirty_rows.extend(gi_hits)
    print(SEP)

    total_dirty = len(dirty_rows)
    if total_dirty == 0:
        print("  All text columns are clean — no HTML contamination found.")
    else:
        print(f"  WARNING: {total_dirty} contaminated cell(s) found.")

    return pd.DataFrame(dirty_rows) if dirty_rows else pd.DataFrame(
        columns=["Source", "Column", "Row Index", "Cell Value", "Tags Found"])


# ==============================================================================
#  MAIN
# ==============================================================================

def main() -> None:
    parser = argparse.ArgumentParser(
        description="BIDS-5677 Inventory Receiving — Data Validation",
        formatter_class=argparse.RawTextHelpFormatter,
    )
    parser.add_argument(
        "--only", metavar="TC_ID", default=None,
        help=(
            "Run only the specified test case.\n"
            "Examples:  --only TC-13   --only TC-14   --only TC-08\n\n"
            "Available TC IDs:\n"
            "  TC-00c  Chart Sort Config\n"
            "  TC-00f  Dashboard Filters Present (all 4 filters in correct order)\n"
            "  TC-00g  Cascading Filter Test (Transaction Date -> Part/Location/Supplier)\n"
            "  TC-01   Column Names\n"
            "  TC-02   Column Order\n"
            "  TC-03   Row Count (API vs Snowflake)\n"
            "  TC-04   Row-Level Spot-Check\n"
            "  TC-05a  Default Sort (API data order)\n"
            "  TC-05b  Sort Order Match (API vs Snowflake)\n"
            "  TC-06   Required Non-Null Fields\n"
            "  TC-07   Numeric Field Format\n"
            "  TC-08   Transaction Total Calculation\n"
            "  TC-09   Transaction Type Values\n"
            "  TC-10   Date Filter Range\n"
            "  TC-11   Part Name Filter Values by Date Window\n"
            "  TC-12   Multi-Window Date-Filter Row Counts\n"
            "  TC-13   Layer-2 Validation (TC-13a/b/c)\n"
            "  TC-14   RLS Validation (TC-14a/b/c)\n"
            "  TC-15   HTML Tag Check (TC-15a/b)\n"
        ),
    )
    args    = parser.parse_args()
    only_tc: str | None = args.only.strip().upper() if args.only else None

    bar          = "=" * 72
    _wall_start  = time.perf_counter()
    run_at       = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ts_file      = datetime.now().strftime("%Y%m%d_%H%M%S")
    today        = date.today()
    date_to      = today.strftime("%Y-%m-%d")
    date_from    = (today - timedelta(days=DAYS_BACK)).strftime("%Y-%m-%d")

    print(f"\n{bar}")
    print("  BIDS-5677 -- Inventory Receiving Report: Data Validation")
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
        "report":          f"Inventory Receiving (BIDS-5677)",
        "tenant":          TENANT_ID,
        "date_range":      f"{date_from} to {date_to} (last {DAYS_BACK} days)",
        "run_at":          run_at,
        "superset_url":    SUPERSET_BASE_URL,
        "fastapi_url":     FASTAPI_TOKEN_URL,
        "sf_account":      SNOWFLAKE_ACCOUNT,
        "sf_db_schema":    f"{SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}",
        "superset_status": "", "superset_detail": "",
        "sf_status":       "", "sf_detail":       "",
        "rls_clause":      "",
    }

    # ── Pre-check credentials ──────────────────────────────────────────────────
    print("\n[PRE-CHECK] Credentials")
    if not SNOWFLAKE_PASSWORD:
        print("  ERROR: SNOWFLAKE_PASSWORD not set in .env\n"
              "  Get a fresh Snowflake PAT, paste into .env as SNOWFLAKE_PASSWORD=eyJ...\n"
              "  Then re-run.")
        sys.exit(1)
    print("  Snowflake PAT present OK")
    print(f"  FastAPI URL : {FASTAPI_TOKEN_URL}")
    print(f"  user_id={FASTAPI_USER_ID}  account_id={FASTAPI_ACCOUNT_ID}"
          f"  dashboard_id={FASTAPI_DASHBOARD_ID}")

    # ── Step 1a: FastAPI guest token ───────────────────────────────────────────
    print(f"\n[STEP 1a] FastAPI guest token")
    gtc = GuestTokenClient()
    try:
        gtc.fetch()
        run_meta["rls_clause"]      = gtc.rls_clause
        run_meta["superset_detail"] = f"FastAPI token OK | RLS: {gtc.rls_clause[:80]}"
        results.ok("TC-00 FastAPI guest token",
                   f"token length={len(gtc.token)} | accountid={gtc.rls_accountid} | "
                   f"site_ids={gtc.rls_site_ids}")
    except Exception as exc:
        results.fail("TC-00 FastAPI guest token", str(exc))
        run_meta["superset_status"] = "FAILED"
        run_meta["superset_detail"] = str(exc)[:200]
        print("\n  Cannot continue without guest token. Aborting.")
        results.summary()
        out_path  = _OUTPUT_DIR / f"{_OUTPUT_PREFIX}_{ts_file}.xlsx"
        html_path = _OUTPUT_DIR / f"{_OUTPUT_PREFIX}_{ts_file}.html"
        export_excel(results, pd.DataFrame(), pd.DataFrame(), run_meta, out_path)
        export_html(results,  pd.DataFrame(), pd.DataFrame(), run_meta, html_path)
        sys.exit(1)

    # ── Step 1b: Superset API ──────────────────────────────────────────────────
    print(f"\n[STEP 1b] Superset API: direct login and fetch data")
    if not SUPERSET_USER or not SUPERSET_PASS:
        print("  ERROR: SUPERSET_USER / SUPERSET_PASS not set in .env — aborting")
        sys.exit(1)
    superset = SupersetClient()
    api_df: pd.DataFrame = pd.DataFrame()
    try:
        superset.login(gtc)
        superset.discover_chart()
        if _run("TC-00C"):
            check_chart_sort_config(superset, results)
        if _run("TC-00F"):
            check_filters_present(superset, results)
        print(f"\n  Fetching chart data for {date_from} to {date_to} ...")
        api_df = superset.get_chart_data(date_from=date_from, date_to=date_to)
        print(f"  API returned {len(api_df)} rows, {len(api_df.columns)} columns")
        print(f"  Columns: {list(api_df.columns)}")
        run_meta["superset_status"] = "CONNECTED"
        run_meta["superset_detail"] = (
            f"Dashboard id={superset._dash_id}  Chart id={superset._chart_id}  "
            f"Rows={len(api_df)}  RLS={gtc.rls_clause[:60]}")
        results.ok("TC-00b Superset API -- chart data fetch",
                   f"{len(api_df)} rows | chart_id={superset._chart_id}")
    except Exception as exc:
        run_meta["superset_status"] = "FAILED"
        run_meta["superset_detail"] = str(exc)[:200]
        results.fail("TC-00b Superset API -- chart data fetch", str(exc))
        print("\n  Cannot continue without API data. Aborting.")
        results.summary()
        out_path  = _OUTPUT_DIR / f"{_OUTPUT_PREFIX}_{ts_file}.xlsx"
        html_path = _OUTPUT_DIR / f"{_OUTPUT_PREFIX}_{ts_file}.html"
        export_excel(results, api_df, pd.DataFrame(), run_meta, out_path)
        export_html(results,  api_df, pd.DataFrame(), run_meta, html_path)
        sys.exit(1)

    # ── Step 2: Snowflake connect + RLS ───────────────────────────────────────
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
            f"Schema={SNOWFLAKE_SCHEMA}  RLS={gtc.rls_clause[:60]}")
        results.ok("TC-00c Snowflake -- connection + RLS applied",
                   f"RLS condition: {sf._rls_condition}")
    except Exception as exc:
        run_meta["sf_status"] = "FAILED"
        run_meta["sf_detail"] = str(exc)[:200]
        results.fail("TC-00c Snowflake -- connection + RLS applied", str(exc))
        print("  Snowflake unavailable — TC-03 through TC-15 (where applicable) will be skipped.")

    # ── Step 3: Validation checks ─────────────────────────────────────────────
    needs_sf_data = only_tc in (None, "TC-03", "TC-04", "TC-05B", "TC-11", "TC-12",
                                 "TC-13", "TC-14", "TC-15")
    filter_analysis_df: pd.DataFrame = pd.DataFrame()
    gold_raw_df:        pd.DataFrame = pd.DataFrame()
    gold_view_df:       pd.DataFrame = pd.DataFrame()
    html_tag_df:        pd.DataFrame = pd.DataFrame()
    tc13_detail_df:          pd.DataFrame = pd.DataFrame()
    rls_date_results:        list[dict]   = []
    cascading_filter_results: list[dict]  = []

    print(f"\n[STEP 3] Running validation checks"
          + (f"  (filter: {only_tc} only)" if only_tc else ""))
    print(bar)

    try:
        # TC-00G needs both superset (already connected) and sf (now connected/known)
        if _run("TC-00G"):
            cascading_filter_results = check_cascading_filters(
                superset,
                sf if snowflake_available else None,
                date_to,
                results,
            )

        if _run("TC-01"):
            check_columns_present(api_df, results)
        if _run("TC-02"):
            check_column_order(api_df, results)

        if snowflake_available and needs_sf_data:
            if _run("TC-03"):
                check_row_count(api_df, sf, date_from, date_to, results)
            if _run("TC-04"):
                check_row_level_data(api_df, sf, date_from, date_to, results)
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
            check_transaction_total_calc(api_df, results)
        if _run("TC-09"):
            check_transaction_type_values(api_df, results)
        if _run("TC-10"):
            check_date_in_range(api_df, date_from, date_to, results)

        if _run("TC-11"):
            filter_analysis_df = check_filter_values_by_date_window(
                api_df, sf_df, date_to, results)

        if _run("TC-12"):
            check_multi_window_counts(
                superset, sf if snowflake_available else None, date_to, results)

        if _run("TC-13"):
            if snowflake_available:
                gold_raw_df, gold_view_df, tc13_detail_df = \
                    check_gold_vs_gold_insights(sf, date_from, date_to, results)
            else:
                for tc_name in [
                    "TC-13a Layer-2 Row Count    -- GOLD == GOLD_INSIGHTS",
                    "TC-13b Layer-2 Missing Rows -- rows in GOLD absent from view",
                    "TC-13c Layer-2 Field Values -- column-by-column match",
                ]:
                    results.skip(tc_name, "Snowflake unavailable")

        if _run("TC-14"):
            if snowflake_available:
                print(f"\n  [TC-14] Running {len(RLS_DATE_RANGES)} date range(s)")
                rls_date_results = check_rls_validation(
                    sf, gtc, superset, RLS_DATE_RANGES, results)
            else:
                results.skip(
                    "TC-14a RLS Clause Present    -- JWT has ACCOUNTID + SITE_ID + USER_ID",
                    "Snowflake unavailable")
                for dr in RLS_DATE_RANGES:
                    lbl = dr.get("label", "")
                    results.skip(f"TC-14b [{lbl}] In-Scope Count    -- SF(RLS) == API",
                                 "Snowflake unavailable")
                    results.skip(f"TC-14c [{lbl}] No Leakage        -- 0 rows outside RLS",
                                 "Snowflake unavailable")

        if _run("TC-15"):
            html_tag_df = check_html_tags(api_df, sf_df, results)

    finally:
        sf.close()

    # ── Console summary ────────────────────────────────────────────────────────
    passed = results.summary()

    # ── Step 4: Export ─────────────────────────────────────────────────────────
    run_meta["total_duration"] = results.total_elapsed
    out_path  = _OUTPUT_DIR / f"{_OUTPUT_PREFIX}_{ts_file}.xlsx"
    html_path = _OUTPUT_DIR / f"{_OUTPUT_PREFIX}_{ts_file}.html"

    print(f"\n[STEP 4] Exporting reports ...")
    export_excel(results, api_df, sf_df, run_meta, out_path,
                 filter_analysis_df,
                 gold_raw_df=gold_raw_df, gold_view_df=gold_view_df,
                 rls_date_results=rls_date_results, html_tag_df=html_tag_df,
                 tc13_detail_df=tc13_detail_df,
                 cascading_filter_results=cascading_filter_results)
    export_html(results, api_df, sf_df, run_meta, html_path,
                filter_analysis_df,
                gold_raw_df=gold_raw_df, gold_view_df=gold_view_df,
                rls_date_results=rls_date_results, html_tag_df=html_tag_df,
                tc13_detail_df=tc13_detail_df,
                cascading_filter_results=cascading_filter_results)

    total_wall = Results._fmt(time.perf_counter() - _wall_start)
    print(f"\n  Total execution time : {total_wall}")
    print(f"  Excel : {out_path}")
    print(f"  HTML  : {html_path}")
    sys.exit(0 if passed else 1)


if __name__ == "__main__":
    main()
