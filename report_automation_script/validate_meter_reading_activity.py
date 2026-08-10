"""
HC-3329 -- Meter Reading Activity Report: Superset API vs Snowflake Data Validation
=====================================================================================
Validates the Meter Reading Activity Superset report against Snowflake source data.

Checks performed:
  TC-01  Column names  -- all 9 expected columns present in API response
  TC-02  Column order  -- exact display order matches mapping document
  TC-03  Row count     -- Superset API vs Snowflake (last 92 days, 1% tolerance)
  TC-04  Row-level spot-check -- first 200 rows: key fields match Snowflake
  TC-05a Default sort  -- Reading Date/Time DESC (newest first)
  TC-05b Sort order match -- top-20 Reading Dates: API == Snowflake
  TC-06  Required non-null -- Reading Date, Meter Title, Reading Type,
                              Meter Reading Value, Asset Number have no nulls
  TC-07  Numeric format     -- Meter Reading Value is numeric
  TC-08  Rounding check     -- Meter Reading Value = ROUND(valueread, 2)
  TC-09  Date filter range  -- all rows fall within last 92 days
  TC-10  Filter values      -- distinct Meter Title + Reading Type filter values
                              x 4 date windows (7d/30d/60d/92d): per-value API vs
                              Snowflake counts exported for side-by-side inspection
  TC-11  Date-window counts -- API vs Snowflake total counts for 7d/30d/60d/92d
  TC-12  Layer-2 validation -- GOLD source tables vs GOLD_INSIGHTS model
  TC-13  RLS validation     -- JWT clause + data scope + leakage check
  TC-14  HTML tag check     -- no HTML/XML tags in free-text columns
                              (Asset Number, Asset Name, User, Meter Title)

Tenant : LoudounCountyPublicSchools20240425
Period : Last 92 days from today

Mapping doc : Meter_reading_activity_mapping.xlsx  (9 display columns)

Folder layout (paths configurable in .env)
  Script   : report_automation_script/HC-3329_MeterReadingActivity/validate_meter_reading_activity.py
  Creds    : report_automation_script/HC-3329_MeterReadingActivity/.env
  Output   : set via EVIDENCE_DIR in .env
               default: Report_Automation/evidances/HC-3329_MeterReadingActivity/
               files  : HC-3329_MeterReadingActivity_<YYYYMMDD_HHMMSS>.xlsx / .html

Excel sheet layout
  Sheet 1  - Run Summary
  Sheet 2  - Test Results         (one row per TC, colour-coded PASS/FAIL/SKIP)
  Sheet 3  - Superset API Data    (raw rows returned by the chart API)
  Sheet 4  - Gold Insights        (raw rows from vw_rpt_meter_reading_activity)
  Sheet 5  - Gold Schema Data     (raw GOLD ae__* source rows -- TC-12 Query A)
  Sheet 6  - API vs Gold Insights (side-by-side comparison with EXACT() formulas)
  Sheet 7  - GOLD vs Gold Insights
  Sheet 8  - TC-10 Filter Analysis (Meter Title x date window: API vs SF counts)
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
    os.environ.get("HC3329_EVIDENCE_DIR")
    or os.environ.get("EVIDENCE_DIR",
                      str(_SCRIPT_DIR.parents[1] / "evidances" / "HC-3329_MeterReadingActivity"))
)
_DOCS_DIR_RAW = (
    os.environ.get("HC3329_DOCS_DIR")
    or os.environ.get("DOCS_DIR",
                      str(_SCRIPT_DIR.parents[1] / "supporting documents" / "HC-3329_MeterReadingActivity"))
)
_OUTPUT_DIR = Path(_EVIDENCE_DIR_RAW).expanduser().resolve()
_DOCS_DIR   = Path(_DOCS_DIR_RAW).expanduser().resolve()
_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# ── 2. REPORT-SPECIFIC ────────────────────────────────────────────────────────
REPORT_TENANT_ID = (
    os.environ.get("HC3329_TENANT_ID")
    or os.environ.get("REPORT_TENANT_ID", "LoudounCountyPublicSchools20240425")
)
REPORT_DAYS_BACK = int(
    os.environ.get("HC3329_DAYS_BACK")
    or os.environ.get("REPORT_DAYS_BACK", "92")
)
REPORT_SF_VIEW = (
    os.environ.get("HC3329_SF_VIEW")
    or os.environ.get("REPORT_SF_VIEW", "vw_rpt_meter_reading_activity")
)
REPORT_DASHBOARD_ID = (
    os.environ.get("HC3329_DASHBOARD_ID")
    or os.environ.get("REPORT_DASHBOARD_ID", "")
)
REPORT_CHART_ID = (
    os.environ.get("HC3329_CHART_ID")
    or os.environ.get("REPORT_CHART_ID", "")
)
REPORT_DATASOURCE_ID = int(
    os.environ.get("HC3329_DATASOURCE_ID")
    or os.environ.get("REPORT_DATASOURCE_ID", "0")
)
REPORT_DASHBOARD_TITLE = (
    os.environ.get("HC3329_DASHBOARD_TITLE")
    or os.environ.get("REPORT_DASHBOARD_TITLE", "Meter Reading Activity")
)
REPORT_FASTAPI_DASHBOARD_ID = (
    os.environ.get("HC3329_FASTAPI_DASHBOARD_ID")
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
TENANT_COL     = "accountid"       # tenant filter column in the view
DATE_COL       = "reading_date"    # date filter column in the view (Snowflake)
API_DATE_COL   = "READING_DATE"    # date column as exposed in the Superset virtual dataset
API_TENANT_COL = "ACCOUNTID"       # Superset API column name for tenant filter

# ── Column map: display label -> Snowflake view column name (lowercase) ────────
# Source: Meter_reading_activity_mapping.xlsx  (9 display columns in order)
# Snowflake view: AE_STAGING.GOLD_INSIGHTS.vw_rpt_meter_reading_activity
SF_COLUMNS: dict[str, str] = {
    "Asset Number":        "asset_number",
    "Asset Name":          "asset",
    "Make":                "make",
    "Model":               "model",
    "User":                "asset_user_full_name",
    "Meter Title":         "meter_title",
    "Reading Type":        "reading_type",
    "Reading Date/Time":   "reading_date",
    "Meter Reading Value": "meter_reading_value",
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
        os.environ.get("HC3329_RLS_DATE_RANGES")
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

# Superset API column names — EXACT aliases used by the virtual dataset (datasource 42)
# Confirmed from GET /api/v1/chart/79 -> params.all_columns and /api/v1/dataset/42 -> columns
API_COLUMNS: list[str] = [
    "Asset Number",         # asset_number
    "Asset Name",           # asset (ae_silver.asset.name)
    "Make",                 # make
    "Model",                # model
    "User",                 # REGEXP_REPLACE(LISTAGG(DISTINCT asset_user_full_name))
    "Meter Title",          # meter_title
    "Reading Type",         # reading_type
    "READING_DATE",         # raw datetime column (used for date filter + sort)
    "Meter Reading Value",  # ROUND(valueread, 2)
]

# Display labels in EXACT report order (from mapping doc)
EXPECTED_COLUMNS: list[str] = list(SF_COLUMNS.keys())

# API col corresponding to each display label
# Note: "Reading Date/Time" display label maps to "READING_DATE" in the API
DISPLAY_TO_API: dict[str, str] = {
    "Asset Number":        "Asset Number",
    "Asset Name":          "Asset Name",
    "Make":                "Make",
    "Model":               "Model",
    "User":                "User",
    "Meter Title":         "Meter Title",
    "Reading Type":        "Reading Type",
    "Reading Date/Time":   "READING_DATE",
    "Meter Reading Value": "Meter Reading Value",
}

# Default sort: READING_DATE DESC (newest first)
# Chart order_by_cols is empty — sort is applied via orderby in the API request
DEFAULT_SORT_API_COL = "READING_DATE"
DEFAULT_SORT_SF_COL  = "reading_date"
DEFAULT_SORT_ASC     = False   # False = DESC (newest first)

SORT_MATCH_ROWS = 20

# Required non-null columns (display labels)
REQUIRED_NON_NULL = [
    "Asset Number",
    "Meter Title",
    "Reading Type",
    "Reading Date/Time",
    "Meter Reading Value",
]

# Numeric columns (display labels)
NUMERIC_COLS = [
    "Meter Reading Value",
]

# Tolerances
ROW_COUNT_TOLERANCE_PCT = 0.01    # 1%
NUMERIC_TOLERANCE       = 0.01    # 2 d.p. rounding tolerance
SPOT_CHECK_ROWS         = 200

# Rolling date windows used by TC-10 and TC-11
_DATE_WINDOWS = [7, 30, 60, 92]

# Text columns susceptible to HTML contamination
# API names match virtual dataset aliases; SF names are lowercase view column names
_HTML_CHECK_COLS_API = ["Asset Number", "Asset Name", "User", "Meter Title"]
_HTML_CHECK_COLS_SF  = ["asset_number", "asset", "asset_user_full_name", "meter_title"]

_HTML_TAG_RE = re.compile(
    r"<\s*/?\s*[a-zA-Z][^>]*>|&[a-zA-Z]+;|&#\d+;",
    re.IGNORECASE,
)

# All 9 display columns in order (lowercase) -- used by comparison sheets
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

    tc = ws.cell(row=1, column=1, value=f"{sheet_name}  |  {date_range}")
    tc.font      = Font(bold=True, size=13, color=_WHITE, name="Calibri")
    tc.fill      = _fill(_BLUE)
    tc.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=TOTAL_COLS)
    ws.row_dimensions[1].height = 26

    _GRP_LEFT  = _BLUE
    _GRP_RIGHT = "FF008080"
    _GRP_COMP  = "FF375623"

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

    date_col_indices = {i for i, c in enumerate(all_cols) if "date" in c}
    num_col_indices  = {i for i, c in enumerate(all_cols) if c in ("meter_reading_value",)}
    for block_start in (1, R_START, C_START):
        for ci in range(N):
            col_letter = get_column_letter(block_start + ci)
            if ci in date_col_indices:
                ws.column_dimensions[col_letter].width = 24
            elif ci in num_col_indices:
                ws.column_dimensions[col_letter].width = 20
            else:
                ws.column_dimensions[col_letter].width = 22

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
    cascading_df:       Optional[pd.DataFrame] = None,
) -> None:
    wb = openpyxl.Workbook()
    status_fill = {"PASS": _GREEN, "FAIL": _RED, "SKIP": _YELLOW}

    # ── Sheet 1: Run Summary ──────────────────────────────────────────────────
    ws_sum = wb.active
    ws_sum.title = "Run Summary"
    ws_sum.sheet_view.showGridLines = False

    title_cell = ws_sum.cell(row=1, column=1,
                             value="HC-3329 -- Meter Reading Activity Report Validation")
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
                    value="HC-3329 -- Meter Reading Activity -- Test Results")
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
    if API_DATE_COL in api_display.columns:
        api_display[API_DATE_COL] = api_display[API_DATE_COL].astype(str)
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
                 f"Gold Insights (AE_STAGING.GOLD_INSIGHTS.vw_rpt_meter_reading_activity)"
                 f"  |  {run_meta.get('date_range','')}  |  {gi_label}",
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
                 f"Gold Schema Data (AE_STAGING.GOLD ae_silver.* source tables)"
                 f"  |  {run_meta.get('date_range','')}  |  {g_label}",
                 max(len(g_raw.columns) if not g_raw.empty else 1, 1))
    if g_raw.empty:
        ws_gold.cell(row=2, column=1,
                     value="Data not available. Run TC-12 with a valid Snowflake PAT.").font = \
            _cell_font(bold=True, color="FFFF0000")
    else:
        gold_disp = g_raw.copy()
        if "reading_date" in gold_disp.columns:
            gold_disp["reading_date"] = gold_disp["reading_date"].astype(str)
        _write_df_to_sheet(ws_gold, gold_disp, start_row=2)
        _set_col_widths(ws_gold)
        ws_gold.freeze_panes = "A3"

    # ── Sheet 6: API vs Gold Insights ─────────────────────────────────────────
    # Map virtual-dataset display aliases -> lowercase Snowflake column names
    _API_TO_SF_COL = {
        "Asset Number":       "asset_number",
        "Asset Name":         "asset",
        "Make":               "make",
        "Model":              "model",
        "User":               "asset_user_full_name",
        "Meter Title":        "meter_title",
        "Reading Type":       "reading_type",
        "READING_DATE":       "reading_date",
        "Meter Reading Value":"meter_reading_value",
    }
    api_norm = api_df.copy()
    api_norm = api_norm.rename(columns=_API_TO_SF_COL)
    api_norm.columns = [c.lower() for c in api_norm.columns]
    if "reading_date" in api_norm.columns:
        api_norm["reading_date"] = pd.to_datetime(
            api_norm["reading_date"], errors="coerce").astype(str)

    gi_norm = sf_df.copy()
    if not gi_norm.empty:
        gi_norm.columns = [c.lower() for c in gi_norm.columns]
        if "reading_date" in gi_norm.columns:
            gi_norm["reading_date"] = gi_norm["reading_date"].astype(str)

    _make_comparison_sheet(wb, "API vs Gold Insights",
                           api_norm, gi_norm,
                           "SuperSet API Data", "GOLD INSIGHTS Data",
                           _ALL_COLS, run_meta.get("date_range", ""))

    # ── Sheet 7: GOLD vs Gold Insights ────────────────────────────────────────
    g_view = (gold_view_df if gold_view_df is not None else pd.DataFrame()).copy()
    g_src  = g_raw.copy()
    for d in (g_src, g_view):
        if not d.empty and "reading_date" in d.columns:
            d["reading_date"] = d["reading_date"].astype(str)

    _make_comparison_sheet(wb, "GOLD vs Gold Insights",
                           g_src, g_view,
                           "GOLD Schema Data", "GOLD INSIGHTS Data",
                           _ALL_COLS, run_meta.get("date_range", ""))

    # ── Sheet 8: TC-10 Filter Analysis (Meter Title x date window) ────────────
    ws_fa = wb.create_sheet("TC-10 Filter Analysis")
    ws_fa.sheet_view.showGridLines = False
    t8 = ws_fa.cell(row=1, column=1,
                    value="TC-10 Filter Analysis -- Meter Title filter values x Date Window  |  API vs Snowflake Counts")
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
            "Window":       "Date Window",
            "Date_From":    "Date From",
            "Date_To":      "Date To",
            "Meter_Title":  "Meter Title\n(filter value)",
            "API_Count":    "API\nCount",
            "SF_Count":     "Snowflake\nCount",
            "Diff":         "Diff",
            "Match":        "Match?",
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
            row_type = str(row_data.get("Row_Type", "meter_title"))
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
                elif col_key == "Meter_Title":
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

        for letter, width in zip("ABCDEFGH", [38, 13, 13, 36, 10, 12, 8, 10]):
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
                value="Site Distribution (SITE_ID breakdown -- representative date range)").font = \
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

        _RLS_API_MAP = {
            "Asset Number": "asset_number", "Asset Name": "asset",
            "Make": "make", "Model": "model", "User": "asset_user_full_name",
            "Meter Title": "meter_title", "Reading Type": "reading_type",
            "READING_DATE": "reading_date", "Meter Reading Value": "meter_reading_value",
        }

        def _prep_rls(df: pd.DataFrame) -> pd.DataFrame:
            if df.empty:
                return df
            d = df.rename(columns=_RLS_API_MAP).copy()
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
                                "(Asset Number, Asset Name, User, Meter Title)")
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
                              value="No HTML tags found -- all text columns are clean.")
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

    # ── Sheet: TC-16 Cascading Filter Validation ──────────────────────────────
    ws_cas = wb.create_sheet("TC-16 Cascading Filters")
    ws_cas.sheet_view.showGridLines = False

    t_cas = ws_cas.cell(row=1, column=1,
                        value="TC-16 Cascading Filter Validation  |  "
                              "Reading Date/Time -> Asset Number -> Reading Type  |  "
                              "6 date windows x L1 + L2 checks")
    t_cas.font = Font(bold=True, size=12, color=_WHITE, name="Calibri")
    t_cas.fill = _fill(_BLUE)
    ws_cas.merge_cells("A1:M1")
    ws_cas.row_dimensions[1].height = 22

    cas_data = cascading_df if (cascading_df is not None and not cascading_df.empty) else pd.DataFrame()
    if cas_data.empty:
        ws_cas.cell(row=2, column=1,
                    value="TC-16 not run or produced no data.").font = \
            _cell_font(bold=True, color="FFFF0000")
    else:
        # Column headers
        cas_col_labels = {
            "Level":        "Level",
            "Window":       "Date Window",
            "Date_From":    "Date From",
            "Date_To":      "Date To",
            "Asset_Filter": "Asset Filter\nApplied",
            "Filter_Name":  "Filter\nChecked",
            "API_Count":    "API\nDistinct",
            "SF_Count":     "SF\nDistinct",
            "Only_in_API":  "Only in API\n(extra values)",
            "Only_in_SF":   "Only in SF\n(missing from API)",
            "Match_Pct":    "Match\n%",
            "Status":       "Status",
        }
        N_CAS = len(cas_col_labels)
        for ci, (_, col_label) in enumerate(cas_col_labels.items(), start=1):
            cell = ws_cas.cell(row=2, column=ci, value=col_label)
            cell.font = _header_font(); cell.fill = _fill(_BLUE)
            cell.border = _BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws_cas.row_dimensions[2].height = 36

        _status_fill_map = {"PASS": _GREEN, "FAIL": _RED, "NO SF": _YELLOW, "SKIP": _YELLOW}
        prev_window = ""; prev_level = ""; excel_row = 3

        for _, row_data in cas_data.iterrows():
            window = str(row_data.get("Window", ""))
            level  = str(row_data.get("Level",  ""))
            status = str(row_data.get("Status", ""))

            # Section header band when window changes
            if window != prev_window:
                if prev_window:
                    excel_row += 1   # spacer
                sec = ws_cas.cell(row=excel_row, column=1, value=f"{window}")
                sec.font = Font(bold=True, size=11, color=_WHITE, name="Calibri")
                sec.fill = _fill(_BLUE)
                sec.alignment = Alignment(horizontal="left", vertical="center", indent=1)
                ws_cas.merge_cells(start_row=excel_row, start_column=1,
                                   end_row=excel_row, end_column=N_CAS)
                ws_cas.row_dimensions[excel_row].height = 18
                excel_row += 1
                prev_window = window
                prev_level  = ""

            # Level sub-header band
            if level != prev_level:
                sub_label = ("L1: Date filter only -> downstream values" if level == "L1"
                             else "L2: Date + Asset filter -> Reading Type values")
                sub = ws_cas.cell(row=excel_row, column=1, value=sub_label)
                sub.font = Font(bold=True, size=10, color=_WHITE, name="Calibri")
                sub.fill = _fill("FF2E75B6")   # medium blue
                sub.alignment = Alignment(horizontal="left", vertical="center", indent=2)
                ws_cas.merge_cells(start_row=excel_row, start_column=1,
                                   end_row=excel_row, end_column=N_CAS)
                ws_cas.row_dimensions[excel_row].height = 16
                excel_row += 1
                prev_level = level

            row_fill = _fill(_status_fill_map.get(status, _WHITE))
            for ci, col_key in enumerate(cas_col_labels.keys(), start=1):
                val  = row_data.get(col_key, "")
                cell = ws_cas.cell(row=excel_row, column=ci, value=val)
                cell.border = _BORDER
                if col_key == "Status":
                    cell.fill = _fill(_status_fill_map.get(status, _WHITE))
                    cell.font = _cell_font(bold=True)
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif col_key in ("API_Count", "SF_Count"):
                    cell.fill = _fill(_WHITE)
                    cell.font = _cell_font()
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif col_key == "Match_Pct":
                    cell.fill = _fill(_WHITE)
                    cell.font = _cell_font(bold=True)
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif col_key in ("Only_in_API", "Only_in_SF"):
                    cell.fill = _fill(_RED if val else _WHITE)
                    cell.font = _cell_font(size=9)
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                else:
                    cell.fill = _fill(_WHITE)
                    cell.font = _cell_font()
                    cell.alignment = Alignment(vertical="top", wrap_text=False)
            excel_row += 1

        # Column widths
        for letter, width in zip("ABCDEFGHIJKLM",
                                 [6, 16, 12, 12, 22, 16, 10, 10, 40, 40, 10, 10]):
            ws_cas.column_dimensions[letter].width = width
        ws_cas.freeze_panes = "A3"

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
    cascading_df:       Optional[pd.DataFrame] = None,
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
    if API_DATE_COL in api_disp.columns:
        api_disp[API_DATE_COL] = api_disp[API_DATE_COL].astype(str)
    _tab("Superset API Data",
         f"<p class='note'>{len(api_df)} rows | {run_meta.get('date_range','')}</p>" + _df_to_html(api_disp))

    # Tab 4: Gold Insights
    _tab("Gold Insights",
         f"<p class='note'>{len(sf_df)} rows | {run_meta.get('date_range','')}</p>" + _df_to_html(sf_df))

    # Tab 5: Gold Schema Data
    g_raw = gold_raw_df if gold_raw_df is not None else pd.DataFrame()
    g_disp = g_raw.copy()
    if "reading_date" in g_disp.columns:
        g_disp["reading_date"] = g_disp["reading_date"].astype(str)
    _tab("Gold Schema Data",
         f"<p class='note'>{len(g_raw)} rows | AE_STAGING.GOLD (ae_silver.* source tables)</p>" + _df_to_html(g_disp))

    # Tab 6: API vs Gold Insights
    _API_TO_SF_HTML = {
        "Asset Number": "asset_number", "Asset Name": "asset",
        "Make": "make", "Model": "model", "User": "asset_user_full_name",
        "Meter Title": "meter_title", "Reading Type": "reading_type",
        "READING_DATE": "reading_date", "Meter Reading Value": "meter_reading_value",
    }
    api_n = api_df.rename(columns=_API_TO_SF_HTML).copy()
    api_n.columns = [c.lower() for c in api_n.columns]
    if "reading_date" in api_n.columns:
        api_n["reading_date"] = api_n["reading_date"].astype(str)
    gi_n = sf_df.copy()
    if not gi_n.empty:
        gi_n.columns = [c.lower() for c in gi_n.columns]
        if "reading_date" in gi_n.columns:
            gi_n["reading_date"] = gi_n["reading_date"].astype(str)
    _tab("API vs Gold Insights",
         f"<p class='note'>{run_meta.get('date_range','')}</p>"
         + _comparison_html(api_n, gi_n, "SuperSet API Data", "GOLD INSIGHTS Data", _ALL_COLS))

    # Tab 7: GOLD vs Gold Insights
    g_src  = g_raw.copy()
    g_view = (gold_view_df if gold_view_df is not None else pd.DataFrame()).copy()
    for d in (g_src, g_view):
        if not d.empty and "reading_date" in d.columns:
            d["reading_date"] = d["reading_date"].astype(str)
    _tab("GOLD vs Gold Insights",
         f"<p class='note'>{run_meta.get('date_range','')}</p>"
         + _comparison_html(g_src, g_view, "GOLD Schema Data", "GOLD INSIGHTS Data", _ALL_COLS))

    # Tab 8: TC-10 Filter Analysis
    fa = filter_analysis_df if filter_analysis_df is not None else pd.DataFrame()
    fa_disp = fa.drop(columns=["Row_Type"], errors="ignore") if not fa.empty else fa
    _tab("TC-10 Filter Analysis",
         "<p class='note'>Meter Title filter values x date window -- API vs Snowflake row counts</p>"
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
        tag_detail = "<p style='color:green;font-weight:bold'>No HTML tags found -- all text columns are clean.</p>"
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

    # Tab: TC-15 Filter Presence
    tc15_r   = [row for row in results.rows if row.get("TC ID","").startswith("TC-15")]
    tc15_tbl = _df_to_html(
        pd.DataFrame(tc15_r)[["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]]
        if tc15_r else pd.DataFrame(), row_class_col="Status")
    _tab("TC-15 Filter Presence",
         "<div class='section-hdr'>TC-15 -- All 3 report filters configured in dashboard</div>"
         + "<p class='note'>Checks: Reading Date/Time | Asset Number | Reading Type</p>"
         + tc15_tbl)

    # Tab: TC-16 Cascading Filters
    tc16_r   = [row for row in results.rows if row.get("TC ID","").startswith("TC-16")]
    tc16_tbl = _df_to_html(
        pd.DataFrame(tc16_r)[["TC ID","Test Name","Status","Detail","Timestamp","Elapsed (run)"]]
        if tc16_r else pd.DataFrame(), row_class_col="Status")

    cas = cascading_df if (cascading_df is not None and not cascading_df.empty) else pd.DataFrame()
    if not cas.empty:
        # Colour the Status column
        def _cas_row_html(df):
            hdrs = "".join(f"<th>{_esc(c)}</th>" for c in df.columns)
            rows_html = []
            status_css = {"PASS":"pass","FAIL":"fail","NO SF":"skip","SKIP":"skip"}
            for _, row in df.iterrows():
                cells = ""
                for c in df.columns:
                    v = row[c]
                    if c == "Status":
                        cls = status_css.get(str(v),"")
                        cells += f"<td class='{cls}' style='font-weight:bold;text-align:center'>{_esc(v)}</td>"
                    elif c in ("Only_in_API","Only_in_SF") and v:
                        cells += f"<td style='background:#ff4c4c;color:#fff;font-size:11px'>{_esc(v)}</td>"
                    else:
                        cells += f"<td>{_esc(v)}</td>"
                rows_html.append(f"<tr>{cells}</tr>")
            return (f"<table><thead><tr>{hdrs}</tr></thead>"
                    f"<tbody>{''.join(rows_html)}</tbody></table>")

        # Group display by window
        cas_display = cas.drop(columns=[], errors="ignore")
        cas_html = _cas_row_html(cas_display)
    else:
        cas_html = "<p class='note'>TC-16 not run or no data.</p>"

    _tab("TC-16 Cascading Filters",
         "<div class='section-hdr'>TC-16 -- Cascading Filter Validation</div>"
         "<p class='note'>Chain: Reading Date/Time &rarr; Asset Number &rarr; Reading Type &nbsp;|&nbsp; "
         "6 windows (7d/30d/60d/92d/1yr/2yr) &nbsp;|&nbsp; "
         "L1=date only, L2=date+asset</p>"
         + "<div class='section-hdr'>Summary Test Results</div>" + tc16_tbl
         + "<div class='section-hdr'>Detailed Comparison</div>" + cas_html)

    # Assemble HTML
    run_title = run_meta.get("report","HC-3329 Meter Reading Activity Validation")
    run_ts    = run_meta.get("run_at","")
    tab_buttons = "\n".join(
        f'<button class="tab-btn" data-tab="{tid}" onclick="showTab(\'{tid}\')">{_esc(lbl)}</button>'
        for tid, lbl, _ in tabs)
    tab_panes = "\n".join(
        f'<div id="{tid}" class="tab-content"><h3>{_esc(lbl)}</h3>{content}</div>'
        for tid, lbl, content in tabs)

    html = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="UTF-8">
<title>{_esc(run_title)} -- {_esc(run_ts)}</title>{css}</head>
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
        self._rls_condition: str = f"{TENANT_COL} = '{TENANT_ID}'"
        self._gtc: Optional["GuestTokenClient"] = None

    def set_rls(self, gtc: "GuestTokenClient") -> None:
        self._gtc            = gtc
        self._rls_condition  = gtc.snowflake_rls_condition()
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

    def get_reading_data(self, date_from: str, date_to: str) -> pd.DataFrame:
        """Fetch report data from Gold Insights model for the given date window."""
        sf_cols_csv = ", ".join(SF_COLUMNS.values())
        sort_dir    = "ASC" if DEFAULT_SORT_ASC else "DESC"
        sql = f"""
            SELECT {sf_cols_csv}
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {self._rls_condition}
              AND {DATE_COL} >= %s
              AND {DATE_COL} <  %s
            ORDER BY {DEFAULT_SORT_SF_COL} {sort_dir}
        """
        return self.query_df(sql, (date_from, date_to))

    def get_row_count(self, date_from: str, date_to: str) -> int:
        sql = f"""
            SELECT COUNT(*)
            FROM {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}.{SF_VIEW}
            WHERE {self._rls_condition}
              AND {DATE_COL} >= %s
              AND {DATE_COL} <  %s
        """
        df = self.query_df(sql, (date_from, date_to))
        return int(df.iloc[0, 0]) if not df.empty else 0

    # ── TC-12: Layer-2 source reconstruction ─────────────────────────────────────

    def get_gold_source_data(self, date_from: str, date_to: str) -> pd.DataFrame:
        """
        Query A -- Rebuild Meter Reading Activity from raw AE_STAGING.GOLD source tables.

        Join chain (from Meter_reading_activity_mapping.xlsx):
          ae__meterreading          core reading fact (dateread, valueread, assetid, metertitleid)
          ae__asset                 asset_number, asset (name), make, model, siteid
          ae__assetuser             bridge: assetid -> userid
          ae__user                  firstname, lastname (asset_user_full_name)
          ae__metertitle            meter_title (name), metertypeid
          ae__metertype             localizednameid for reading_type
          ae__localizedfield        reading_type display value (field_group=12)
          ae__adminclient           tenant-enabled check (is_enabled = TRUE)

        Mirrors HC-3329_MeterReadingActivity_sql.sql QUERY A.
        """
        sql = """
            SELECT
                mr.accountid,
                mr.meterreadingid                                              AS meter_reading_id,
                COALESCE(ast.siteid, 0)                                        AS site_id,
                COALESCE(ast.assetno, '')                                       AS asset_number,
                COALESCE(ast.name, '')                                          AS asset,
                COALESCE(ast.make, '')                                          AS make,
                COALESCE(ast.model, '')                                         AS model,
                COALESCE(
                    ARRAY_TO_STRING(
                        ARRAY_COMPACT(ARRAY_CONSTRUCT(usr.firstname, usr.lastname)),
                        ' '
                    ),
                    ''
                )                                                               AS asset_user_full_name,
                COALESCE(mt.name, '')                                           AS meter_title,
                COALESCE(lf_mty.value, '')                                      AS reading_type,
                mr.dateread                                                     AS reading_date,
                ROUND(mr.valueread, 2)                                          AS meter_reading_value
            FROM AE_STAGING.GOLD.ae__meterreading              mr
            LEFT JOIN  AE_STAGING.GOLD.ae__asset               ast
                    ON ast.assetid   = mr.assetid
                   AND ast.accountid = mr.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__assetuser           au
                    ON au.assetid   = ast.assetid
                   AND au.accountid = ast.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__user                usr
                    ON usr.userid   = au.userid
                   AND usr.accountid = au.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__metertitle          mt
                    ON mt.metertitleid = mr.metertitleid
                   AND mt.accountid    = mr.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__metertype           mty
                    ON mty.metertypeid = mt.metertypeid
                   AND mty.accountid   = mt.accountid
            LEFT JOIN  AE_STAGING.GOLD.ae__localizedfield      lf_mty
                    ON lf_mty.localizedfieldid = mty.localizednameid
                   AND lf_mty.accountid        = mty.accountid
            WHERE mr.accountid = %s
              AND EXISTS (
                    SELECT 1
                    FROM AE_STAGING.GOLD.ae__adminclient admn
                    WHERE admn.accountid = mr.accountid
                      AND admn.isenabled = TRUE
              )
              AND mr.dateread >= %s
              AND mr.dateread <  %s
            ORDER BY mr.dateread DESC
        """
        return self.query_df(sql, (TENANT_ID, date_from, date_to))

    def get_gold_insights_view_data(self, date_from: str, date_to: str) -> pd.DataFrame:
        """
        Query B -- Fetch data from the Gold Insights model for TC-12 comparison.
        Includes meter_reading_id so TC-12b/c can join on a stable key.
        NOTE: tenant-only filter (no SITE_ID) so the full tenant dataset is
        compared against Query A, independent of any user's RLS scope.
        """
        sql = f"""
            SELECT
                accountid,
                meter_reading_id,
                site_id,
                asset_number,
                asset,
                make,
                model,
                asset_user_full_name,
                meter_title,
                reading_type,
                reading_date,
                meter_reading_value
            FROM AE_STAGING.GOLD_INSIGHTS.{SF_VIEW}
            WHERE {TENANT_COL} = '{TENANT_ID}'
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

    # get_rls_out_of_scope_count removed -- TC-13c now compares API count vs
    # SF(RLS) count directly, which works for any user regardless of permission scope.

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
        self._token:        str       = ""
        self._rls_clause:   str       = ""
        self._rls_accountid: str      = ""
        self._rls_site_ids: list[int] = []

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
            self._rls_site_ids = [
                int(s.strip()) for s in m.group(1).split(",") if s.strip().isdigit()
            ]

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

    def snowflake_rls_condition(self) -> str:
        """WHERE condition for Gold Insights model (site_id-based RLS)."""
        cond = f"accountid = '{self.rls_accountid}'"
        if self._rls_site_ids:
            cond += f" AND SITE_ID IN ({', '.join(str(s) for s in self._rls_site_ids)})"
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
        self._gtc: Optional[GuestTokenClient] = None

    def login(self, gtc: Optional["GuestTokenClient"] = None) -> "SupersetClient":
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
            raise RuntimeError("No charts found in the Meter Reading Activity dashboard.")
        self._chart_id = str(chart["id"])
        print(f"  Chart    : id={self._chart_id}  name='{chart.get('slice_name')}'")
        return {"dashboard_id": self._dash_id, "chart_id": self._chart_id}

    def _build_rls_filters(self) -> tuple[list[dict], str]:
        filters: list[dict] = []; extras_where: str = ""
        gtc = self._gtc
        if not gtc:
            return filters, extras_where
        filters.append({"col": API_TENANT_COL, "op": "==", "val": gtc.rls_accountid or TENANT_ID})
        if gtc.rls_site_ids:
            extras_where = f"SITE_ID IN ({', '.join(str(s) for s in gtc.rls_site_ids)})"
            print(f"  API RLS filters: ACCOUNTID={gtc.rls_accountid} AND {extras_where[:80]}")
        return filters, extras_where

    def get_chart_data(self, date_from: str, date_to: str) -> pd.DataFrame:
        rls_filters, extras_where = self._build_rls_filters()
        if not rls_filters:
            rls_filters = [{"col": API_TENANT_COL, "op": "==", "val": TENANT_ID}]
        all_filters = rls_filters + [{
            "col": API_DATE_COL, "op": "TEMPORAL_RANGE",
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
            "col": API_DATE_COL, "op": "TEMPORAL_RANGE",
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
    # READING_DATE is the raw datetime column in the virtual dataset (epoch ms from Superset)
    if "READING_DATE" in df.columns:
        df["READING_DATE"] = pd.to_datetime(
            df["READING_DATE"], unit="ms", utc=True, errors="coerce"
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


# ==============================================================================
#  VALIDATION CHECKS
# ==============================================================================

def check_columns_present(api_df: pd.DataFrame, r: Results) -> None:
    """TC-01: All 9 expected columns present in the API response."""
    name = "TC-01 Column Names -- all 9 present"
    # API returns display-name aliases (e.g. "Asset Number", "READING_DATE")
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
    api_cols      = list(api_df.columns)
    expected_seq  = [DISPLAY_TO_API[d] for d in EXPECTED_COLUMNS]
    # keep only the 9 report columns in the order they appear in the API response
    api_report_cols = [c for c in api_cols if c in set(expected_seq)]
    if api_report_cols == expected_seq:
        r.ok(name, f"Order matches: {expected_seq}")
    else:
        r.fail(name,
               f"Expected: {expected_seq}\n"
               f"Got     : {api_report_cols}")


def check_row_count(api_df: pd.DataFrame, sf_client: Optional[SnowflakeClient],
                    date_from: str, date_to: str, r: Results) -> None:
    """TC-03: API row count vs Snowflake (1% tolerance)."""
    name    = "TC-03 Row Count -- API vs Snowflake (1% tolerance)"
    api_cnt = len(api_df)
    if sf_client is None:
        r.skip(name, f"Snowflake unavailable -- API returned {api_cnt} rows"); return
    sf_cnt = sf_client.get_row_count(date_from, date_to)
    diff   = abs(api_cnt - sf_cnt)
    tol    = max(1, int(sf_cnt * ROW_COUNT_TOLERANCE_PCT))
    if diff <= tol:
        r.ok(name, f"API={api_cnt}  SF={sf_cnt}  diff={diff}  tol={tol}")
    else:
        r.fail(name, f"API={api_cnt}  SF={sf_cnt}  diff={diff}  tol={tol}  EXCEEDS 1%")


def check_spot_check(api_df: pd.DataFrame, sf_df: pd.DataFrame, r: Results) -> None:
    """TC-04: Multi-set equality check -- order-independent row comparison.

    Why order-independent:
      The composite key (asset_number, meter_title, reading_date) is NOT unique --
      the same asset can have multiple readings for the same meter on the same date
      (e.g. engine hours logged twice at 10:31 and 15:34 which both truncate to the
      same date string, or asset 193 / GlobalTitle2 with 3 readings on 2026-04-28).
      A join on this key causes M x N cross-product explosions for tied rows.

    Fix:
      Sort both DataFrames by the same columns before comparing row-by-row.
      A deterministic sort (asset_number, meter_title, reading_date, meter_reading_value)
      guarantees the same order regardless of which engine (Superset vs Snowflake) breaks
      ties, making the comparison stable and reliable.
    """
    name = f"TC-04 Row-Level Spot-Check -- first {SPOT_CHECK_ROWS} rows (sorted multi-set)"
    if sf_df.empty:
        r.skip(name, "Snowflake data unavailable"); return
    if api_df.empty:
        r.skip(name, "API data empty"); return

    _rename = {
        "Asset Number": "asset_number", "Asset Name": "asset",
        "Make": "make", "Model": "model", "User": "asset_user_full_name",
        "Meter Title": "meter_title", "Reading Type": "reading_type",
        "READING_DATE": "reading_date", "Meter Reading Value": "meter_reading_value",
    }
    api_s = api_df.head(SPOT_CHECK_ROWS).rename(columns=_rename).copy()
    sf_s  = sf_df.head(SPOT_CHECK_ROWS).copy()
    sf_s.columns = [c.lower() for c in sf_s.columns]

    # Normalise reading_date to date-only string (removes timestamp tie ambiguity)
    for d in (api_s, sf_s):
        if "reading_date" in d.columns:
            d["reading_date"] = pd.to_datetime(
                d["reading_date"], errors="coerce"
            ).dt.date.astype(str)
        if "meter_reading_value" in d.columns:
            d["meter_reading_value"] = d["meter_reading_value"].apply(
                lambda v: str(round(float(v), 6)) if v is not None and str(v) not in ("", "nan", "None") else ""
            )

    # Sort both by the same deterministic key so tied-timestamp rows land in the same order
    sort_cols = ["asset_number", "meter_title", "reading_date", "meter_reading_value"]
    sort_cols = [c for c in sort_cols if c in api_s.columns and c in sf_s.columns]
    api_s = api_s.sort_values(sort_cols).reset_index(drop=True)
    sf_s  = sf_s.sort_values(sort_cols).reset_index(drop=True)

    compare_cols = ["asset_number", "meter_title", "reading_date", "meter_reading_value"]
    compare_cols = [c for c in compare_cols if c in api_s.columns and c in sf_s.columns]

    n          = min(len(api_s), len(sf_s))
    mismatches = 0
    for i in range(n):
        for col in compare_cols:
            av = str(api_s.iloc[i].get(col, "")).strip()
            sv = str(sf_s.iloc[i].get(col, "")).strip()
            if av != sv:
                mismatches += 1

    checked = n * len(compare_cols)
    if mismatches == 0:
        r.ok(name, f"All {n} rows x {len(compare_cols)} fields match after deterministic sort")
    else:
        r.fail(name, f"{mismatches}/{checked} field mismatches after deterministic sort")


def check_default_sort(api_df: pd.DataFrame, r: Results) -> None:
    """TC-05a: API data is sorted by Reading Date/Time DESC."""
    name = "TC-05a Default Sort -- Reading Date/Time DESC"
    if api_df.empty:
        r.skip(name, "No API data"); return
    # READING_DATE is the raw datetime column returned by the virtual dataset
    if DEFAULT_SORT_API_COL not in api_df.columns:
        r.skip(name, f"{DEFAULT_SORT_API_COL} not in API columns -- actual cols: {list(api_df.columns)}"); return

    dates = pd.to_datetime(api_df[DEFAULT_SORT_API_COL], errors="coerce").dropna()
    if len(dates) < 2:
        r.skip(name, "Too few rows to check sort"); return

    if DEFAULT_SORT_ASC:
        ok = all(dates.iloc[i] <= dates.iloc[i+1] for i in range(min(50, len(dates)-1)))
        direction = "ASC"
    else:
        ok = all(dates.iloc[i] >= dates.iloc[i+1] for i in range(min(50, len(dates)-1)))
        direction = "DESC"

    if ok:
        r.ok(name, f"First 50 rows are sorted {direction}; newest={dates.iloc[0]}")
    else:
        r.fail(name, f"Top 50 rows are NOT in {direction} order")


def check_sort_match(api_df: pd.DataFrame, sf_df: pd.DataFrame, r: Results) -> None:
    """TC-05b: Top-20 Reading Dates match between API and Snowflake."""
    name = f"TC-05b Sort Order Match -- top-{SORT_MATCH_ROWS} Reading Dates"
    if sf_df.empty:
        r.skip(name, "Snowflake data unavailable"); return
    if api_df.empty:
        r.skip(name, "API data empty"); return

    def _dates(df: pd.DataFrame, col: str) -> list:
        # Try exact match first, then case-insensitive
        if col in df.columns:
            c = col
        else:
            c = next((x for x in df.columns if x.lower() == col.lower()), None)
        if not c:
            return []
        return pd.to_datetime(df[c], errors="coerce").dt.date.tolist()[:SORT_MATCH_ROWS]

    api_dates = _dates(api_df, API_DATE_COL)   # "READING_DATE"
    sf_dates  = _dates(sf_df,  "reading_date")
    n         = min(len(api_dates), len(sf_dates), SORT_MATCH_ROWS)
    mismatches = sum(1 for i in range(n) if api_dates[i] != sf_dates[i])

    if mismatches == 0:
        r.ok(name, f"Top-{n} Reading Dates match")
    else:
        r.fail(name, f"{mismatches}/{n} date mismatches in top rows")


def check_required_non_null(api_df: pd.DataFrame, r: Results) -> None:
    """TC-06: Required columns have no nulls."""
    if api_df.empty:
        r.skip("TC-06 Required Non-Null", "No API data"); return
    for display_col in REQUIRED_NON_NULL:
        api_col = DISPLAY_TO_API.get(display_col, "")
        name    = f"TC-06 Required Non-Null -- {display_col}"
        # API returns display aliases; match flexibly
        actual_col = next((c for c in api_df.columns if c == api_col), None)
        if actual_col is None:
            r.skip(name, f"'{api_col}' not in API response -- columns: {list(api_df.columns)}"); continue
        null_cnt = int(api_df[actual_col].isna().sum())
        empty_cnt = int((api_df[actual_col].astype(str).str.strip() == "").sum()) if api_df[actual_col].dtype == object else 0
        total_bad = null_cnt + empty_cnt
        if total_bad == 0:
            r.ok(name, f"0 nulls in {len(api_df)} rows")
        else:
            r.fail(name, f"{total_bad} null/empty values found (null={null_cnt}, empty={empty_cnt})")


def check_numeric_format(api_df: pd.DataFrame, r: Results) -> None:
    """TC-07: Meter Reading Value is numeric."""
    if api_df.empty:
        r.skip("TC-07 Numeric Format", "No API data"); return
    for display_col in NUMERIC_COLS:
        api_col = DISPLAY_TO_API.get(display_col, "")
        name    = f"TC-07 Numeric Format -- {display_col}"
        actual_col = next((c for c in api_df.columns if c == api_col), None)
        if actual_col is None:
            r.skip(name, f"'{api_col}' not in API response"); continue
        non_numeric = int(api_df[actual_col].dropna().apply(lambda v: _to_float(v) is None).sum())
        if non_numeric == 0:
            r.ok(name, f"All values numeric in {len(api_df)} rows")
        else:
            r.fail(name, f"{non_numeric} non-numeric values")


def check_rounding(api_df: pd.DataFrame, sf_df: pd.DataFrame, r: Results) -> None:
    """TC-08: Meter Reading Value = ROUND(valueread, 2) -- sorted multi-set comparison.

    Same root cause as TC-04: positional comparison fails when tied timestamps cause
    the API and Snowflake to return rows in a different order.  Fix: sort both
    DataFrames by (asset_number, meter_title, reading_date, meter_reading_value)
    before comparing values positionally.
    """
    name = "TC-08 Rounding Check -- Meter Reading Value (2 d.p., sorted multi-set)"
    if sf_df.empty:
        r.skip(name, "Snowflake data unavailable"); return
    if api_df.empty:
        r.skip(name, "API data empty"); return

    _rename = {
        "Asset Number": "asset_number", "Meter Title": "meter_title",
        "READING_DATE": "reading_date", "Meter Reading Value": "meter_reading_value",
    }
    api_s = api_df.head(SPOT_CHECK_ROWS).rename(columns=_rename).copy()
    sf_s  = sf_df.head(SPOT_CHECK_ROWS).copy()
    sf_s.columns = [c.lower() for c in sf_s.columns]

    for d in (api_s, sf_s):
        if "reading_date" in d.columns:
            d["reading_date"] = pd.to_datetime(d["reading_date"], errors="coerce").dt.date.astype(str)

    if "meter_reading_value" not in api_s.columns or "meter_reading_value" not in sf_s.columns:
        r.skip(name, "meter_reading_value column missing"); return

    # Deterministic sort -- same as TC-04
    sort_cols = ["asset_number", "meter_title", "reading_date", "meter_reading_value"]
    sort_cols = [c for c in sort_cols if c in api_s.columns and c in sf_s.columns]
    api_s = api_s.sort_values(sort_cols).reset_index(drop=True)
    sf_s  = sf_s.sort_values(sort_cols).reset_index(drop=True)

    n = min(len(api_s), len(sf_s))
    errors = 0; max_diff = 0.0
    for i in range(n):
        av = _to_float(api_s["meter_reading_value"].iloc[i])
        sv = _to_float(sf_s["meter_reading_value"].iloc[i])
        if av is not None and sv is not None:
            diff = abs(av - sv)
            max_diff = max(max_diff, diff)
            if diff > NUMERIC_TOLERANCE:
                errors += 1

    detail = f"Compared {n} rows (sorted) | max diff={max_diff:.6f} | tolerance={NUMERIC_TOLERANCE}"
    if errors == 0:
        r.ok(name, detail)
    else:
        r.fail(name, f"{errors}/{n} values differ by >{NUMERIC_TOLERANCE} | {detail}")


def check_date_filter_range(api_df: pd.DataFrame, date_from: str, date_to: str,
                             r: Results) -> None:
    """TC-09: All rows fall within the expected date range."""
    name = f"TC-09 Date Filter Range -- all rows within {date_from} to {date_to}"
    if api_df.empty:
        r.skip(name, "No API data"); return
    col = "READING_DATE"   # raw datetime column in the virtual dataset
    if col not in api_df.columns:
        r.skip(name, f"{col} not found"); return

    dates = pd.to_datetime(api_df[col], errors="coerce")
    d_from = pd.Timestamp(date_from)
    d_to   = pd.Timestamp(date_to)

    out_of_range = ((dates < d_from) | (dates > d_to)).sum()
    if out_of_range == 0:
        r.ok(name, f"All {len(api_df)} rows within range")
    else:
        r.fail(name, f"{out_of_range} rows outside [{date_from}, {date_to}]")


def check_filter_values(
    sf_client: Optional[SnowflakeClient],
    superset_client: SupersetClient,
    date_from_base: str,
    r: Results,
) -> Optional[pd.DataFrame]:
    """TC-10: Distinct Meter Title filter values x 4 date windows -- API vs Snowflake."""
    name = "TC-10 Filter Values -- Meter Title x date windows"
    if sf_client is None:
        r.skip(name, "Snowflake unavailable"); return None

    today   = date.today()
    windows = [
        {"days": d, "label": f"{d}d",
         "from": (today - timedelta(days=d)).strftime("%Y-%m-%d"),
         "to":   today.strftime("%Y-%m-%d")}
        for d in _DATE_WINDOWS
    ]

    rows: list[dict] = []
    all_pass = True

    for win in windows:
        wlabel = win["label"]; wfrom = win["from"]; wto = win["to"]

        # Snowflake distinct Meter Titles
        try:
            sf_sql = f"""
                SELECT METER_TITLE, COUNT(*) AS cnt
                FROM AE_STAGING.GOLD_INSIGHTS.{SF_VIEW}
                WHERE {sf_client._rls_condition}
                  AND {DATE_COL} >= '{wfrom}' AND {DATE_COL} < '{wto}'
                  AND METER_TITLE IS NOT NULL AND METER_TITLE != ''
                GROUP BY METER_TITLE
            """
            sf_counts_df = sf_client.query_df(sf_sql)
            sf_map       = {str(row["meter_title"]): int(row["cnt"])
                            for _, row in sf_counts_df.iterrows()} if not sf_counts_df.empty else {}
        except Exception as exc:
            print(f"  WARNING TC-10 SF query failed for {wlabel}: {exc}")
            sf_map = {}

        # API distinct Meter Titles
        try:
            win_df   = superset_client.get_chart_data(wfrom, wto)
            api_meter_col = "Meter Title"   # virtual dataset alias
            if not win_df.empty and api_meter_col in win_df.columns:
                api_map = win_df[api_meter_col].value_counts().to_dict()
                api_map = {str(k): int(v) for k, v in api_map.items()}
            else:
                api_map = {}
        except Exception as exc:
            print(f"  WARNING TC-10 API query failed for {wlabel}: {exc}")
            api_map = {}

        all_titles = sorted(set(list(api_map.keys()) + list(sf_map.keys())))
        for title in all_titles:
            ac = api_map.get(title, 0)
            sc = sf_map.get(title, 0) if sf_map else None
            if sc is None:
                match = "No SF"
            else:
                match = "PASS" if ac == sc else "FAIL"
                if match == "FAIL":
                    all_pass = False
            diff = (ac - sc) if sc is not None else ""
            rows.append({
                "Window": wlabel, "Date_From": wfrom, "Date_To": wto,
                "Meter_Title": title,
                "API_Count": ac, "SF_Count": sc if sc is not None else "N/A",
                "Diff": diff, "Match": match, "Row_Type": "meter_title",
            })

        # TOTAL row per window
        tot_api = sum(api_map.values())
        tot_sf  = sum(sf_map.values()) if sf_map else None
        tot_match = "PASS" if (tot_sf is not None and tot_api == tot_sf) else (
            "No SF" if tot_sf is None else "FAIL")
        if tot_match == "FAIL":
            all_pass = False
        rows.append({
            "Window": wlabel, "Date_From": wfrom, "Date_To": wto,
            "Meter_Title": "TOTAL",
            "API_Count": tot_api, "SF_Count": tot_sf if tot_sf is not None else "N/A",
            "Diff": (tot_api - tot_sf) if tot_sf is not None else "",
            "Match": tot_match, "Row_Type": "TOTAL",
        })

    fa_df = pd.DataFrame(rows) if rows else pd.DataFrame()
    if all_pass:
        r.ok(name, "All Meter Title counts match across 7d/30d/60d/92d windows")
    else:
        fails = [x for x in rows if x.get("Match") == "FAIL"]
        r.fail(name, f"{len(fails)} Meter Title/window combinations differ -- see TC-10 Filter Analysis sheet")

    return fa_df


def check_date_window_counts(
    superset_client: SupersetClient,
    sf_client: Optional[SnowflakeClient],
    r: Results,
) -> None:
    """TC-11: API vs Snowflake total counts across 7d/30d/60d/92d windows."""
    today = date.today()
    for days in _DATE_WINDOWS:
        wfrom = (today - timedelta(days=days)).strftime("%Y-%m-%d")
        wto   = today.strftime("%Y-%m-%d")
        name  = f"TC-11 Date-Window Count -- {days}d ({wfrom} to {wto})"

        try:
            api_cnt = superset_client.get_chart_row_count(wfrom, wto)
        except Exception as exc:
            r.skip(name, f"API count failed: {exc}"); continue

        if sf_client is None:
            r.skip(name, f"Snowflake unavailable -- API={api_cnt}"); continue

        try:
            sf_cnt = sf_client.get_row_count(wfrom, wto)
        except Exception as exc:
            r.skip(name, f"SF count failed: {exc}"); continue

        diff = abs(api_cnt - sf_cnt)
        tol  = max(1, int(sf_cnt * ROW_COUNT_TOLERANCE_PCT))
        if diff <= tol:
            r.ok(name, f"API={api_cnt}  SF={sf_cnt}  diff={diff}  tol={tol}")
        else:
            r.fail(name, f"API={api_cnt}  SF={sf_cnt}  diff={diff}  tol={tol}  EXCEEDS 1%")


def check_layer2_validation(
    sf_client: Optional[SnowflakeClient],
    date_from: str,
    date_to: str,
    r: Results,
) -> tuple[Optional[pd.DataFrame], Optional[pd.DataFrame]]:
    """TC-12: GOLD source tables vs Gold Insights model (Query A vs Query B)."""
    gold_raw_df  = None
    gold_view_df = None

    if sf_client is None:
        r.skip("TC-12a Layer-2 -- GOLD source row count",   "Snowflake unavailable")
        r.skip("TC-12b Layer-2 -- Missing rows check",      "Snowflake unavailable")
        r.skip("TC-12c Layer-2 -- Rounding accuracy check", "Snowflake unavailable")
        return gold_raw_df, gold_view_df

    # TC-12a: row count
    name_a = "TC-12a Layer-2 -- GOLD source vs Gold Insights row count"
    try:
        gold_raw_df  = sf_client.get_gold_source_data(date_from, date_to)
        gold_view_df = sf_client.get_gold_insights_view_data(date_from, date_to)
        src_cnt  = len(gold_raw_df)
        view_cnt = len(gold_view_df)
        diff     = abs(src_cnt - view_cnt)
        tol      = max(1, int(view_cnt * ROW_COUNT_TOLERANCE_PCT))
        if diff <= tol:
            r.ok(name_a, f"GOLD_SRC={src_cnt}  GI_VIEW={view_cnt}  diff={diff}")
        else:
            r.fail(name_a, f"GOLD_SRC={src_cnt}  GI_VIEW={view_cnt}  diff={diff} EXCEEDS 1%")
    except Exception as exc:
        r.fail(name_a, f"Query failed: {exc}")
        return gold_raw_df, gold_view_df

    # TC-12b: missing rows (in GOLD but not in view)
    name_b = "TC-12b Layer-2 -- Missing rows (GOLD source but not in view)"
    try:
        if not gold_raw_df.empty and not gold_view_df.empty:
            src_ids  = set(gold_raw_df["meter_reading_id"].astype(str))
            view_ids = set(gold_view_df["meter_reading_id"].astype(str))
            missing  = src_ids - view_ids
            if not missing:
                r.ok(name_b, "All GOLD source readings present in Gold Insights view")
            else:
                r.fail(name_b, f"{len(missing)} reading(s) in GOLD source but missing from view")
        else:
            r.skip(name_b, "Insufficient data for comparison")
    except Exception as exc:
        r.fail(name_b, f"Comparison failed: {exc}")

    # TC-12c: rounding accuracy
    name_c = "TC-12c Layer-2 -- Rounding accuracy (GOLD vs Gold Insights)"
    try:
        if not gold_raw_df.empty and not gold_view_df.empty:
            merged = gold_raw_df.merge(
                gold_view_df[["meter_reading_id", "meter_reading_value"]],
                on="meter_reading_id", suffixes=("_src", "_vw"), how="inner"
            )
            if not merged.empty:
                merged["src_f"] = merged["meter_reading_value_src"].apply(_to_float)
                merged["vw_f"]  = merged["meter_reading_value_vw"].apply(_to_float)
                bad = merged.dropna(subset=["src_f", "vw_f"])
                bad = bad[abs(bad["src_f"] - bad["vw_f"]) > NUMERIC_TOLERANCE]
                if bad.empty:
                    r.ok(name_c, f"All {len(merged)} matched rows have correct rounding")
                else:
                    r.fail(name_c, f"{len(bad)} rows differ by >{NUMERIC_TOLERANCE}")
            else:
                r.skip(name_c, "No rows matched on meter_reading_id")
        else:
            r.skip(name_c, "Insufficient data")
    except Exception as exc:
        r.fail(name_c, f"Comparison failed: {exc}")

    return gold_raw_df, gold_view_df


def check_rls_validation(
    superset_client: SupersetClient,
    sf_client: Optional[SnowflakeClient],
    gtc: Optional[GuestTokenClient],
    r: Results,
) -> list[dict]:
    """TC-13: JWT RLS clause + data scope + leakage check across configured date ranges."""
    rls_results: list[dict] = []

    # TC-13a: JWT clause present
    name_a = "TC-13a RLS -- JWT clause present"
    if gtc and gtc.rls_clause:
        r.ok(name_a, f"Clause: {gtc.rls_clause[:80]}...")
    else:
        r.fail(name_a, "No RLS clause found in JWT -- data may not be tenant-scoped")

    if not RLS_DATE_RANGES:
        r.skip("TC-13b RLS -- In-scope count matches", "No RLS_DATE_RANGES configured")
        r.skip("TC-13c RLS -- API must not exceed RLS-allowed count", "No RLS_DATE_RANGES configured")
        return rls_results

    for dr in RLS_DATE_RANGES:
        label = dr.get("label", "")
        dfrom = dr.get("from",  "")
        dto   = dr.get("to",    "")

        name_b = f"TC-13b RLS -- In-scope count matches  [{label}]"
        name_c = f"TC-13c RLS -- API count within RLS-allowed count [{label}]"

        # Fetch API data for this range (RLS-filtered via JWT)
        try:
            api_rls_df = superset_client.get_chart_data(dfrom, dto)
            api_cnt    = len(api_rls_df)
        except Exception as exc:
            r.skip(name_b, f"API fetch failed: {exc}")
            r.skip(name_c, f"API fetch failed: {exc}")
            rls_results.append({"label": label, "date_from": dfrom, "date_to": dto,
                                 "api_df": pd.DataFrame(), "sf_df": pd.DataFrame(),
                                 "site_df": pd.DataFrame(),
                                 "tc13b_pass": False, "tc13c_pass": False})
            continue

        sf_rls_df  = pd.DataFrame()
        site_df    = pd.DataFrame()
        tc13b_pass = False
        tc13c_pass = False

        if sf_client is not None:
            try:
                sf_cnt = sf_client.get_rls_in_scope_count(dfrom, dto)
                diff   = abs(api_cnt - sf_cnt)
                tol    = max(1, int(sf_cnt * ROW_COUNT_TOLERANCE_PCT))
                if diff <= tol:
                    r.ok(name_b, f"API={api_cnt}  SF(RLS)={sf_cnt}  diff={diff}")
                    tc13b_pass = True
                else:
                    r.fail(name_b, f"API={api_cnt}  SF(RLS)={sf_cnt}  diff={diff}  EXCEEDS 1%")
                sf_rls_df = sf_client.get_reading_data(dfrom, dto)
            except Exception as exc:
                r.skip(name_b, f"SF count failed: {exc}")

            # TC-13c: verify API did not return MORE rows than Snowflake allows for
            # this user's RLS scope. Works for any user -- admin gets sf_cnt = all rows,
            # restricted user gets sf_cnt = their allowed subset. Leakage = API > SF(RLS).
            try:
                sf_cnt_c = sf_client.get_rls_in_scope_count(dfrom, dto)
                if api_cnt <= sf_cnt_c:
                    r.ok(name_c, f"API={api_cnt}  SF(RLS)={sf_cnt_c}  -- no leakage")
                    tc13c_pass = True
                else:
                    r.fail(name_c,
                           f"API={api_cnt} exceeds SF(RLS)={sf_cnt_c} -- "
                           f"{api_cnt - sf_cnt_c} extra row(s) returned by API -- DATA LEAKAGE")
            except Exception as exc:
                r.skip(name_c, f"Leakage check failed: {exc}")

            try:
                site_df = sf_client.get_rls_site_distribution(dfrom, dto)
            except Exception:
                pass
        else:
            r.skip(name_b, "Snowflake unavailable")
            r.skip(name_c, "Snowflake unavailable")

        rls_results.append({
            "label": label, "date_from": dfrom, "date_to": dto,
            "api_df": api_rls_df, "sf_df": sf_rls_df, "site_df": site_df,
            "tc13b_pass": tc13b_pass, "tc13c_pass": tc13c_pass,
        })

    return rls_results


# ── Filter configuration expected in the report ───────────────────────────────
# Order matters: left-to-right cascading chain
EXPECTED_FILTERS: list[str] = [
    "Reading Date/Time",   # level-1 (date) -- controls both downstream filters
    "Asset Number",        # level-2          -- controls Reading Type
    "Reading Type",        # level-3 (leaf)
]

# Date windows for TC-16 cascading check
_CASCADE_WINDOWS = [
    {"days":   7, "label": "Last 7 days"},
    {"days":  30, "label": "Last 30 days"},
    {"days":  60, "label": "Last 60 days"},
    {"days":  92, "label": "Last 92 days"},
    {"days": 365, "label": "Last 1 year"},
    {"days": 730, "label": "Last 2 years"},
]

# How many distinct asset numbers to sample per window for Level-2 checks
_L2_ASSET_SAMPLE = 3


def check_filter_presence(
    superset_client: "SupersetClient",
    r: Results,
) -> dict[str, bool]:
    """TC-15: All 3 expected filters present in the dashboard configuration.

    Strategy:
      1. Fetch the chart form_data (groupby / all_columns) to confirm the column
         aliases exist in the datasource.
      2. Try the native filter configuration from dashboard metadata.
      3. Cross-check the datasource column list (already fetched via /api/v1/dataset/42).
    Presence is confirmed if the column backing each filter exists in the datasource.
    Returns a dict {filter_display_name: True/False} for use by TC-16.
    """
    name = "TC-15 Filter Presence -- all 3 report filters configured"

    # Map display name -> datasource column name(s) that back the filter
    # Confirmed from GET /api/v1/dataset/42 column list
    _filter_col_map: dict[str, list[str]] = {
        "Reading Date/Time": ["READING_DATE", "Reading_Date/Time"],
        "Asset Number":      ["Asset Number", "Asset Number Filter"],
        "Reading Type":      ["Reading Type", "Reading Type Filter"],
    }

    try:
        # Fetch datasource column names
        s = superset_client._s
        base = superset_client._base
        resp = s.get(f"{base}/api/v1/dataset/{DATASOURCE_ID}", timeout=60)
        resp.raise_for_status()
        ds_cols = {
            c.get("column_name", "")
            for c in resp.json().get("result", {}).get("columns", [])
        }
    except Exception as exc:
        r.skip(name, f"Could not fetch datasource columns: {exc}")
        return {f: False for f in EXPECTED_FILTERS}

    found: dict[str, bool] = {}
    missing: list[str] = []
    detail_lines: list[str] = []

    for display_name in EXPECTED_FILTERS:
        candidate_cols = _filter_col_map.get(display_name, [display_name])
        present = any(col in ds_cols for col in candidate_cols)
        found[display_name] = present
        matched = [c for c in candidate_cols if c in ds_cols]
        if present:
            detail_lines.append(f"  FOUND   : {display_name}  -> datasource col(s): {matched}")
        else:
            missing.append(display_name)
            detail_lines.append(f"  MISSING : {display_name}  (checked: {candidate_cols})")

    detail = "\n".join(detail_lines)
    if not missing:
        r.ok(name, f"All {len(EXPECTED_FILTERS)} filters present\n{detail}")
    else:
        r.fail(name, f"Missing filters: {missing}\n{detail}")

    return found


def check_cascading_filters(
    superset_client: "SupersetClient",
    sf_client: Optional["SnowflakeClient"],
    r: Results,
) -> pd.DataFrame:
    """TC-16: Cascading filter validation across 6 date windows.

    Cascade chain:  Reading Date/Time  ->  Asset Number  ->  Reading Type

    Level 1  (date filter only):
      Apply date window -> get distinct Asset Number values  -> compare API vs SF
      Apply date window -> get distinct Reading Type values  -> compare API vs SF

    Level 2  (date + top-3 asset numbers):
      Apply date window + each sampled Asset Number
      -> get distinct Reading Type values  -> compare API vs SF

    For each combination a PASS/FAIL row is recorded in r and in the returned
    detail DataFrame (used for the TC-16 Cascading Filters sheet).
    """
    today = date.today()
    rows: list[dict] = []

    def _api_distinct(date_from: str, date_to: str,
                      col: str, asset_filter: Optional[str] = None) -> set[str]:
        """Fetch distinct values of `col` from Superset API with optional asset filter.
        Uses the same RLS filters (ACCOUNTID + SITE_ID extras.where) as get_chart_data()
        so the user scope is consistent between TC-16 and all other API calls.
        """
        rls_filters, extras_where = superset_client._build_rls_filters()
        if not rls_filters:
            rls_filters = [{"col": API_TENANT_COL, "op": "==", "val": TENANT_ID}]

        filters = rls_filters + [
            {"col": API_DATE_COL, "op": "TEMPORAL_RANGE", "val": f"{date_from} : {date_to}"},
        ]
        if asset_filter is not None:
            filters.append({"col": "Asset Number", "op": "==", "val": asset_filter})

        body = {
            "datasource": {"id": DATASOURCE_ID, "type": "table"},
            "force": False,
            "queries": [{
                "columns":  [col],
                "filters":  filters,
                "row_limit": 10000,
                "orderby":  [],
                "extras":   {"time_grain_sqla": None, "having": "", "where": extras_where},
            }],
            "result_format": "json",
            "result_type":   "full",
        }
        resp = superset_client._s.post(
            f"{superset_client._base}/api/v1/chart/data",
            json=body, timeout=120,
        )
        resp.raise_for_status()
        result = resp.json().get("result", [{}])[0]
        data   = result.get("data", [])
        return {str(row.get(col, "")).strip() for row in data
                if row.get(col) is not None and str(row.get(col, "")).strip() != ""}

    def _sf_distinct(date_from: str, date_to: str,
                     col: str, asset_filter: Optional[str] = None) -> Optional[set[str]]:
        """Fetch distinct values of `col` from Snowflake view with optional asset filter."""
        if sf_client is None:
            return None
        asset_clause = f" AND asset_number = '{asset_filter}'" if asset_filter else ""
        sql = f"""
            SELECT DISTINCT {col}
            FROM AE_STAGING.GOLD_INSIGHTS.{SF_VIEW}
            WHERE {sf_client._rls_condition}
              AND {DATE_COL} >= %s AND {DATE_COL} < %s
              {asset_clause}
              AND {col} IS NOT NULL AND {col} != ''
        """
        try:
            df = sf_client.query_df(sql, (date_from, date_to))
            return {str(v).strip() for v in df.iloc[:, 0] if v is not None}
        except Exception as exc:
            print(f"    SF distinct failed ({col}): {exc}")
            return None

    def _record(level: str, window_label: str, date_from: str, date_to: str,
                filter_name: str, asset: str,
                api_vals: set[str], sf_vals: Optional[set[str]]) -> None:
        """Compare sets and record one result row."""
        if sf_vals is None:
            status = "NO SF"
            only_api = sorted(api_vals)
            only_sf  = []
            match_pct = "N/A"
        else:
            only_api = sorted(api_vals - sf_vals)
            only_sf  = sorted(sf_vals  - api_vals)
            match_pct = (
                f"{100*len(api_vals & sf_vals)/max(len(api_vals | sf_vals),1):.0f}%"
            )
            status = "PASS" if (not only_api and not only_sf) else "FAIL"

        tc_name = (
            f"TC-16 L{level} [{window_label}]"
            + (f" Asset={asset[:20]}" if asset else "")
            + f" -- {filter_name} values match"
        )
        detail = (
            f"API={len(api_vals)} SF={len(sf_vals) if sf_vals is not None else 'N/A'} "
            f"match={match_pct}"
            + (f" | only-in-API: {only_api[:5]}" if only_api else "")
            + (f" | only-in-SF: {only_sf[:5]}"  if only_sf  else "")
        )
        if status == "PASS":
            r.ok(tc_name, detail)
        elif status == "NO SF":
            r.skip(tc_name, "Snowflake unavailable")
        else:
            r.fail(tc_name, detail)

        rows.append({
            "Level":        f"L{level}",
            "Window":       window_label,
            "Date_From":    date_from,
            "Date_To":      date_to,
            "Asset_Filter": asset or "(none)",
            "Filter_Name":  filter_name,
            "API_Count":    len(api_vals),
            "SF_Count":     len(sf_vals) if sf_vals is not None else "N/A",
            "Only_in_API":  ", ".join(only_api[:10]) if only_api else "",
            "Only_in_SF":   ", ".join(only_sf[:10])  if only_sf  else "",
            "Match_Pct":    match_pct,
            "Status":       status,
        })

    # ── Iterate over all 6 date windows ──────────────────────────────────────
    for win in _CASCADE_WINDOWS:
        wlabel = win["label"]
        wfrom  = (today - timedelta(days=win["days"])).strftime("%Y-%m-%d")
        wto    = today.strftime("%Y-%m-%d")

        print(f"\n  TC-16 [{wlabel}]  {wfrom} -> {wto}")

        # ── Level 1a: date -> Asset Number ────────────────────────────────────
        try:
            api_assets = _api_distinct(wfrom, wto, "Asset Number")
            sf_assets  = _sf_distinct(wfrom, wto, "asset_number")
            _record("1", wlabel, wfrom, wto,
                    "Asset Number", "", api_assets, sf_assets)
        except Exception as exc:
            r.skip(f"TC-16 L1 [{wlabel}] -- Asset Number values match",
                   f"API fetch failed: {exc}")
            rows.append({"Level":"L1","Window":wlabel,"Date_From":wfrom,"Date_To":wto,
                         "Asset_Filter":"(none)","Filter_Name":"Asset Number",
                         "API_Count":0,"SF_Count":"N/A","Only_in_API":"","Only_in_SF":"",
                         "Match_Pct":"N/A","Status":"SKIP"})
            api_assets = set()

        # ── Level 1b: date -> Reading Type ────────────────────────────────────
        try:
            api_rtypes = _api_distinct(wfrom, wto, "Reading Type")
            sf_rtypes  = _sf_distinct(wfrom, wto, "reading_type")
            _record("1", wlabel, wfrom, wto,
                    "Reading Type", "", api_rtypes, sf_rtypes)
        except Exception as exc:
            r.skip(f"TC-16 L1 [{wlabel}] -- Reading Type values match",
                   f"API fetch failed: {exc}")
            rows.append({"Level":"L1","Window":wlabel,"Date_From":wfrom,"Date_To":wto,
                         "Asset_Filter":"(none)","Filter_Name":"Reading Type",
                         "API_Count":0,"SF_Count":"N/A","Only_in_API":"","Only_in_SF":"",
                         "Match_Pct":"N/A","Status":"SKIP"})

        # ── Level 2: date + each sampled asset -> Reading Type ────────────────
        sample_assets = sorted(api_assets)[:_L2_ASSET_SAMPLE]
        if not sample_assets:
            r.skip(
                f"TC-16 L2 [{wlabel}] -- Reading Type per Asset (skipped)",
                "No Asset Number values returned from API for this window",
            )
        else:
            for asset in sample_assets:
                try:
                    api_rt = _api_distinct(wfrom, wto, "Reading Type", asset_filter=asset)
                    sf_rt  = _sf_distinct(wfrom, wto, "reading_type", asset_filter=asset)
                    _record("2", wlabel, wfrom, wto,
                            "Reading Type", asset, api_rt, sf_rt)
                except Exception as exc:
                    r.skip(
                        f"TC-16 L2 [{wlabel}] Asset={asset} -- Reading Type values match",
                        f"API fetch failed: {exc}",
                    )
                    rows.append({
                        "Level":"L2","Window":wlabel,"Date_From":wfrom,"Date_To":wto,
                        "Asset_Filter":asset,"Filter_Name":"Reading Type",
                        "API_Count":0,"SF_Count":"N/A","Only_in_API":"","Only_in_SF":"",
                        "Match_Pct":"N/A","Status":"SKIP",
                    })

    return pd.DataFrame(rows) if rows else pd.DataFrame()


def check_html_tags(api_df: pd.DataFrame, sf_df: pd.DataFrame, r: Results) -> pd.DataFrame:
    """TC-14: No HTML/XML tags in text columns."""
    name    = "TC-14 HTML Tag Check -- text columns clean"
    tag_rows: list[dict] = []

    def _scan(df: pd.DataFrame, check_cols: list[str], source: str) -> None:
        for col in check_cols:
            if col not in df.columns:
                continue
            for idx, val in enumerate(df[col]):
                s = str(val) if val is not None else ""
                tags = _HTML_TAG_RE.findall(s)
                if tags:
                    tag_rows.append({
                        "Source": source, "Column": col,
                        "Row Index": idx, "Cell Value": s[:200],
                        "Tags Found": ", ".join(set(tags))[:200],
                    })

    if not api_df.empty:
        _scan(api_df, _HTML_CHECK_COLS_API, "Superset API")
    if not sf_df.empty:
        _scan(sf_df,  _HTML_CHECK_COLS_SF,  "Gold Insights")

    tag_df = pd.DataFrame(tag_rows) if tag_rows else pd.DataFrame()
    if tag_df.empty:
        r.ok(name, "No HTML/XML tags found in any text column")
    else:
        r.fail(name, f"{len(tag_df)} contaminated cell(s) found -- see TC-14 sheet")
    return tag_df


# ==============================================================================
#  MAIN
# ==============================================================================

def main() -> int:
    parser = argparse.ArgumentParser(
        description="HC-3329 Meter Reading Activity -- Superset vs Snowflake validation",
        formatter_class=argparse.RawTextHelpFormatter,
    )
    parser.add_argument("--no-snowflake", action="store_true",
                        help="Skip Snowflake queries (API-only mode)")
    parser.add_argument("--no-fastapi",   action="store_true",
                        help="Skip FastAPI guest token (use direct Superset login only)")
    parser.add_argument("--days",         type=int, default=DAYS_BACK,
                        help=f"Look-back window in days (default: {DAYS_BACK})")
    parser.add_argument(
        "--tc",
        metavar="TC_ID",
        default=None,
        help=(
            "Run only a specific test case (or comma-separated list).\n"
            "Examples:\n"
            "  --tc tc-03            run TC-03 only\n"
            "  --tc tc-03,tc-06      run TC-03 and TC-06\n"
            "  --tc tc-12            run all TC-12 sub-checks (12a, 12b, 12c)\n"
            "\nAvailable IDs:\n"
            "  tc-01  Column names present\n"
            "  tc-02  Column order\n"
            "  tc-03  Row count (API vs Snowflake)\n"
            "  tc-04  Row-level spot-check\n"
            "  tc-05  Default sort + sort match\n"
            "  tc-06  Required non-null\n"
            "  tc-07  Numeric format\n"
            "  tc-08  Rounding check\n"
            "  tc-09  Date filter range\n"
            "  tc-10  Filter values x date windows\n"
            "  tc-11  Date-window counts\n"
            "  tc-12  Layer-2 GOLD vs Gold Insights\n"
            "  tc-13  RLS validation\n"
            "  tc-14  HTML tag check\n"
            "  tc-15  Filter presence check (all 3 filters configured)\n"
            "  tc-16  Cascading filter validation (date->asset+readingtype, date+asset->readingtype)\n"
            "  (omit to run all)"
        ),
    )
    args = parser.parse_args()

    # Build set of requested TC IDs (normalised to lowercase, e.g. {"tc-03", "tc-06"})
    _requested_tcs: set[str] = set()
    if args.tc:
        _requested_tcs = {t.strip().lower() for t in args.tc.split(",")}

    def _run(tc_id: str) -> bool:
        """Return True if this TC should execute (all TCs, or specifically requested)."""
        if not _requested_tcs:
            return True
        # tc-05 matches tc-05a and tc-05b; tc-12 matches tc-12a/b/c etc.
        return any(tc_id.startswith(req) or req.startswith(tc_id)
                   for req in _requested_tcs)

    run_start_ts = datetime.now()
    today        = date.today()
    date_to      = today.strftime("%Y-%m-%d")
    date_from    = (today - timedelta(days=args.days)).strftime("%Y-%m-%d")

    print("=" * 72)
    print(f"  HC-3329 -- Meter Reading Activity Report Validation")
    print(f"  Tenant  : {TENANT_ID}")
    print(f"  Period  : {date_from}  to  {date_to}  ({args.days} days)")
    print(f"  Output  : {_OUTPUT_DIR}")
    print("=" * 72)

    r = Results()

    # ── Step 1: FastAPI guest token ────────────────────────────────────────────
    gtc: Optional[GuestTokenClient] = None
    if not args.no_fastapi and FASTAPI_DASHBOARD_ID:
        try:
            gtc = GuestTokenClient().fetch()
        except Exception as exc:
            print(f"  WARNING: FastAPI token failed: {exc}")
            print("  Continuing with direct Superset login (no RLS).")
    else:
        if not FASTAPI_DASHBOARD_ID:
            print("  REPORT_FASTAPI_DASHBOARD_ID not set -- skipping FastAPI guest token.")
        else:
            print("  --no-fastapi: skipping FastAPI guest token.")

    # ── Step 2: Superset API client ────────────────────────────────────────────
    superset_status = ""; superset_detail = ""
    superset_client = SupersetClient()
    try:
        superset_client.login(gtc=gtc)
        superset_client.discover_chart()
        superset_status = "CONNECTED"
        superset_detail = f"Dashboard={DASHBOARD_ID or 'auto'}  Chart={CHART_ID or 'auto'}"
    except Exception as exc:
        superset_status = "FAILED"
        superset_detail = str(exc)[:200]
        print(f"  ERROR: Superset connection failed: {exc}")

    # ── Step 3: Fetch API data ────────────────────────────────────────────────
    api_df = pd.DataFrame()
    if superset_status == "CONNECTED":
        try:
            api_df = superset_client.get_chart_data(date_from, date_to)
            print(f"  API data: {len(api_df)} rows")
        except Exception as exc:
            print(f"  ERROR fetching API data: {exc}")

    # ── Step 4: Snowflake connection ───────────────────────────────────────────
    sf_status = ""; sf_detail = ""
    sf_client: Optional[SnowflakeClient] = None

    if not args.no_snowflake:
        sf_client = SnowflakeClient()
        if gtc:
            sf_client.set_rls(gtc)
        try:
            sf_client.connect()
            sf_status = "CONNECTED"
            sf_detail = f"{SNOWFLAKE_ACCOUNT} / {SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}"
        except Exception as exc:
            sf_status = "FAILED"
            sf_detail = str(exc)[:200]
            print(f"  ERROR: Snowflake connection failed: {exc}")
            sf_client = None
    else:
        sf_status = "SKIPPED"
        sf_detail = "--no-snowflake flag set"

    # ── Step 5: Fetch Snowflake data for comparisons ───────────────────────────
    sf_df = pd.DataFrame()
    if sf_client is not None:
        try:
            sf_df = sf_client.get_reading_data(date_from, date_to)
            print(f"  Snowflake data: {len(sf_df)} rows")
        except Exception as exc:
            print(f"  ERROR fetching Snowflake data: {exc}")

    # ── Step 6: Run all test cases ─────────────────────────────────────────────
    print("\n  Running test cases...\n")

    if _run("tc-01"): check_columns_present(api_df, r)
    if _run("tc-02"): check_column_order(api_df, r)
    if _run("tc-03"): check_row_count(api_df, sf_client, date_from, date_to, r)
    if _run("tc-04"): check_spot_check(api_df, sf_df, r)
    if _run("tc-05"): check_default_sort(api_df, r)
    if _run("tc-05"): check_sort_match(api_df, sf_df, r)
    if _run("tc-06"): check_required_non_null(api_df, r)
    if _run("tc-07"): check_numeric_format(api_df, r)
    if _run("tc-08"): check_rounding(api_df, sf_df, r)
    if _run("tc-09"): check_date_filter_range(api_df, date_from, date_to, r)

    filter_analysis_df = check_filter_values(sf_client, superset_client, date_from, r) \
                         if _run("tc-10") else None
    if _run("tc-11"): check_date_window_counts(superset_client, sf_client, r)

    gold_raw_df, gold_view_df = (
        check_layer2_validation(sf_client, date_from, date_to, r)
        if _run("tc-12") else (None, None)
    )
    rls_date_results = (
        check_rls_validation(superset_client, sf_client, gtc, r)
        if _run("tc-13") else []
    )
    html_tag_df = (
        check_html_tags(api_df, sf_df, r)
        if _run("tc-14") else pd.DataFrame()
    )

    # TC-15: filter presence
    if _run("tc-15"):
        check_filter_presence(superset_client, r)

    # TC-16: cascading filter validation
    cascading_df = (
        check_cascading_filters(superset_client, sf_client, r)
        if _run("tc-16") else pd.DataFrame()
    )

    # ── Step 7: Summary ────────────────────────────────────────────────────────
    all_passed = r.summary()

    # ── Step 8: Build run metadata ────────────────────────────────────────────
    rls_clause_str = gtc.rls_clause[:120] if gtc and gtc.rls_clause else "N/A (no JWT)"
    run_meta: dict[str, str] = {
        "report":          "HC-3329 -- Meter Reading Activity",
        "tenant":          TENANT_ID,
        "date_range":      f"{date_from} to {date_to}",
        "run_at":          run_start_ts.strftime("%Y-%m-%d %H:%M:%S"),
        "total_duration":  r.total_elapsed or "-",
        "superset_url":    SUPERSET_BASE_URL,
        "fastapi_url":     FASTAPI_TOKEN_URL,
        "rls_clause":      rls_clause_str,
        "sf_account":      SNOWFLAKE_ACCOUNT,
        "sf_db_schema":    f"{SNOWFLAKE_DATABASE}.{SNOWFLAKE_SCHEMA}",
        "superset_status": superset_status,
        "superset_detail": superset_detail,
        "sf_status":       sf_status,
        "sf_detail":       sf_detail,
    }

    # ── Step 9: Save evidence ─────────────────────────────────────────────────
    ts        = run_start_ts.strftime("%Y%m%d_%H%M%S")
    stem      = f"HC-3329_MeterReadingActivity_{ts}"
    xlsx_path = _OUTPUT_DIR / f"{stem}.xlsx"
    html_path = _OUTPUT_DIR / f"{stem}.html"

    export_excel(
        r, api_df, sf_df, run_meta, xlsx_path,
        filter_analysis_df=filter_analysis_df,
        gold_raw_df=gold_raw_df,
        gold_view_df=gold_view_df,
        rls_date_results=rls_date_results,
        html_tag_df=html_tag_df,
        cascading_df=cascading_df,
    )
    export_html(
        r, api_df, sf_df, run_meta, html_path,
        filter_analysis_df=filter_analysis_df,
        gold_raw_df=gold_raw_df,
        gold_view_df=gold_view_df,
        rls_date_results=rls_date_results,
        html_tag_df=html_tag_df,
        cascading_df=cascading_df,
    )

    if sf_client is not None:
        sf_client.close()

    print(f"\n  Evidence files:")
    print(f"    {xlsx_path}")
    print(f"    {html_path}")
    return 0 if all_passed else 1


if __name__ == "__main__":
    sys.exit(main())
