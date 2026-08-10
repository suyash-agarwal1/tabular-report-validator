"""
BIDS-5840 -- Asset Hierarchy Dashboard: Auto-Discover IDs and Patch .env
=========================================================================
Connects to the Superset API using credentials already in .env, then:

  Step 1  Login with SUPERSET_USER / SUPERSET_PASS
  Step 2  Find the dashboard by REPORT_DASHBOARD_TITLE substring
  Step 3  Parse position_json to build a full tab -> row -> chart map:
            - Identifies every TAB by label
            - For each CHART entry extracts chartId, sliceName, tab, row
  Step 4  Call GET /api/v1/chart/{id} for each chart to get viz_type
          and datasource_id
  Step 5  Pick the best primary chart per tab:
            table > echarts_timeseries* > big_number_total > first
  Step 6  Extract dashboard UUID from dashboard detail
  Step 7  Write all discovered values back into .env, preserving every
          other line exactly as-is

Values written to .env
-----------------------
  REPORT_DASHBOARD_ID          numeric dashboard id
  REPORT_CHART_ID              primary chart id (Asset Hierarchy tab, table viz)
  REPORT_DATASOURCE_ID         datasource id of the primary chart
  REPORT_FASTAPI_DASHBOARD_ID  dashboard UUID for FastAPI guest token
  REPORT_TRENDS_CHART_ID       primary chart id (Trend Analysis tab, timeseries viz)
  REPORT_TRENDS_DATASOURCE_ID  datasource id of the trend chart

Run once before running validate_asset_hierarchy.py for the first time.
Re-running is safe -- only overwrites ID lines, never credentials.

Usage:
    cd report_automation_script/BIDS-5840_AssetHierarchy
    python discover_ids.py
"""

from __future__ import annotations

import json
import os
import re
import sys
from pathlib import Path

import requests
import urllib3
from dotenv import load_dotenv

# ── Bootstrap ─────────────────────────────────────────────────────────────────
_SCRIPT_DIR = Path(__file__).resolve().parent
_ENV_PATH   = _SCRIPT_DIR / ".env"
load_dotenv(_ENV_PATH)

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ── Read config from .env ──────────────────────────────────────────────────────
SUPERSET_BASE_URL = os.environ.get("SUPERSET_BASE_URL",
                                   "https://superset-staging.brightlysoftware.dev")
SUPERSET_USER     = os.environ.get("SUPERSET_USER", "")
SUPERSET_PASS     = os.environ.get("SUPERSET_PASS", "")
TITLE_SEARCH      = os.environ.get("REPORT_DASHBOARD_TITLE", "Asset Hierarchy")

_BASE = SUPERSET_BASE_URL.rstrip("/")
_T_S  = 45
_T_M  = 90

# ── viz_type preference order for picking primary chart per tab ────────────────
_VIZ_PREFERENCE = ["table", "echarts_timeseries_bar", "echarts_timeseries_line",
                   "echarts_timeseries", "big_number_total", "handlebars"]

# ── Keys that will be patched in .env ─────────────────────────────────────────
_PATCH_KEYS = [
    "REPORT_DASHBOARD_ID",
    "REPORT_CHART_ID",
    "REPORT_DATASOURCE_ID",
    "REPORT_FASTAPI_DASHBOARD_ID",
    "REPORT_TRENDS_CHART_ID",
    "REPORT_TRENDS_DATASOURCE_ID",
]


# ==============================================================================
#  HELPERS
# ==============================================================================

def _sep(title: str) -> None:
    print(f"\n{'-' * 64}")
    print(f"  {title}")
    print('-' * 64)


def _ok(label: str, value: str) -> None:
    print(f"  [OK]      {label:<46s}  {value}")


def _warn(msg: str) -> None:
    print(f"  [WARN]    {msg}")


def _fail(msg: str) -> None:
    print(f"  [FAIL]    {msg}")
    sys.exit(1)


# ==============================================================================
#  SUPERSET LOGIN
# ==============================================================================

def superset_login() -> requests.Session:
    _sep("Step 1 -- Superset Login")
    s = requests.Session()
    s.verify = False
    s.headers.update({"Content-Type": "application/json", "Accept": "application/json"})

    url = _BASE + "/api/v1/security/login"
    print(f"  URL  : {url}")
    print(f"  User : {SUPERSET_USER}")

    r = s.post(url, json={
        "username": SUPERSET_USER,
        "password": SUPERSET_PASS,
        "provider": "db",
        "refresh":  True,
    }, timeout=_T_S)

    if not r.ok:
        _fail(f"Login failed HTTP {r.status_code}: {r.text[:300]}")

    s.headers["Authorization"] = f"Bearer {r.json()['access_token']}"
    _ok("Login", "CONNECTED")

    r2 = s.get(_BASE + "/api/v1/security/csrf_token/", timeout=_T_S)
    if r2.ok and r2.json().get("result"):
        s.headers["X-CSRFToken"] = r2.json()["result"]
        _ok("CSRF token", "obtained")

    return s


# ==============================================================================
#  DASHBOARD DISCOVERY
# ==============================================================================

def find_dashboard(s: requests.Session, title_contains: str) -> dict:
    """Paginate /api/v1/dashboard/ and return matching dashboard dict."""
    _sep("Step 2 -- Find dashboard by title")
    print(f"  Searching for title containing: '{title_contains}'")
    all_dashboards: list[dict] = []
    for page in range(50):
        q   = f"(page:{page},page_size:100)"
        r   = s.get(_BASE + "/api/v1/dashboard/", params={"q": q}, timeout=_T_S)
        r.raise_for_status()
        body  = r.json()
        batch = body.get("result", [])
        all_dashboards.extend(batch)
        if len(all_dashboards) >= body.get("count", 0):
            break
    print(f"  Total dashboards found: {len(all_dashboards)}")

    match = next(
        (d for d in all_dashboards
         if title_contains.lower() in d.get("dashboard_title", "").lower()),
        None,
    )
    if not match:
        titles = [d.get("dashboard_title","") for d in all_dashboards]
        _fail(
            f"No dashboard found containing '{title_contains}'.\n"
            f"  Available ({len(titles)}): {titles}"
        )

    _ok("Dashboard title", match["dashboard_title"])
    _ok("Dashboard ID",    str(match["id"]))
    return match


def get_dashboard_detail(s: requests.Session, dash_id: str) -> dict:
    """GET /api/v1/dashboard/{id} -- returns full result dict."""
    r = s.get(_BASE + f"/api/v1/dashboard/{dash_id}", timeout=_T_M)
    r.raise_for_status()
    return r.json().get("result", {})


# ==============================================================================
#  POSITION_JSON PARSER  (tab-aware chart map)
# ==============================================================================

def parse_position_json(pos: dict) -> dict[str, list[dict]]:
    """
    Walk position_json and return:
        { tab_label: [ {chart_id, slice_name, row_id, position_key}, ... ] }

    Algorithm:
      1. Collect all TAB nodes       (type == 'TAB')
      2. Collect all CHART nodes     (type == 'CHART')
      3. For each CHART, walk upward through position_json to find its
         parent TAB label.
    """
    # Build parent lookup: child_key -> parent_key
    parent_of: dict[str, str] = {}
    for key, node in pos.items():
        if not isinstance(node, dict):
            continue
        for child_key in node.get("children", []):
            parent_of[child_key] = key

    def find_tab_label(key: str) -> str:
        """Walk parents until we hit a TAB node; return its label."""
        visited = set()
        cur = key
        while cur and cur not in visited:
            visited.add(cur)
            node = pos.get(cur, {})
            if isinstance(node, dict) and node.get("type") == "TAB":
                return node.get("meta", {}).get("text", cur)
            cur = parent_of.get(cur, "")
        return "Unknown"

    tab_charts: dict[str, list[dict]] = {}
    for key, node in pos.items():
        if not isinstance(node, dict):
            continue
        if node.get("type") != "CHART":
            continue
        meta      = node.get("meta", {})
        chart_id  = meta.get("chartId")
        slice_name= meta.get("sliceName", "")
        if not chart_id:
            continue
        # find parent row
        row_id = parent_of.get(key, "")
        # find parent tab
        tab_label = find_tab_label(key)

        tab_charts.setdefault(tab_label, []).append({
            "chart_id":    int(chart_id),
            "slice_name":  slice_name,
            "row_id":      row_id,
            "position_key": key,
        })

    return tab_charts


# ==============================================================================
#  CHART DETAIL ENRICHMENT
# ==============================================================================

def enrich_with_chart_detail(
    s: requests.Session,
    tab_charts: dict[str, list[dict]],
) -> dict[str, list[dict]]:
    """
    For every chart in tab_charts, call GET /api/v1/chart/{id} and add:
        viz_type, datasource_id
    """
    _sep("Step 4 -- Fetch chart detail (viz_type + datasource_id)")

    # Collect unique chart ids across all tabs
    all_chart_ids = sorted({c["chart_id"] for charts in tab_charts.values() for c in charts})
    print(f"  Fetching detail for {len(all_chart_ids)} unique chart(s) ...")

    detail_cache: dict[int, dict] = {}
    for cid in all_chart_ids:
        r = s.get(_BASE + f"/api/v1/chart/{cid}", timeout=_T_S)
        if r.ok:
            res = r.json().get("result", {})
            detail_cache[cid] = {
                "viz_type":     res.get("viz_type", "?"),
                "datasource_id": str(res.get("datasource_id") or "0"),
                "slice_name":   res.get("slice_name", ""),
            }
        else:
            _warn(f"chart/{cid} returned HTTP {r.status_code}")
            detail_cache[cid] = {"viz_type": "?", "datasource_id": "0", "slice_name": ""}

    # Merge detail back into tab_charts
    enriched: dict[str, list[dict]] = {}
    for tab_label, charts in tab_charts.items():
        enriched[tab_label] = []
        for c in charts:
            d = detail_cache.get(c["chart_id"], {})
            enriched[tab_label].append({**c, **d})

    return enriched


# ==============================================================================
#  PRINT FULL TAB INVENTORY
# ==============================================================================

def print_tab_inventory(enriched: dict[str, list[dict]]) -> None:
    _sep("Step 5 -- Full tab-aware chart inventory")
    for tab_label, charts in enriched.items():
        print(f"\n  TAB: '{tab_label}'  ({len(charts)} chart(s))")
        print(f"  {'ChartID':<10} {'viz_type':<32} {'datasource_id':<16} {'sliceName'}")
        print("  " + "-" * 80)
        for c in sorted(charts, key=lambda x: x["chart_id"]):
            print(f"  {c['chart_id']:<10} {c.get('viz_type','?'):<32} "
                  f"{c.get('datasource_id','?'):<16} {c.get('slice_name','')}")


# ==============================================================================
#  PICK PRIMARY CHARTS
# ==============================================================================

def pick_primary(charts: list[dict]) -> dict | None:
    """
    From a list of chart dicts (enriched), return the best primary chart:
    preference order: table > echarts_timeseries* > big_number_total > first.
    """
    if not charts:
        return None
    for preferred_viz in _VIZ_PREFERENCE:
        match = next((c for c in charts
                      if c.get("viz_type","").startswith(preferred_viz.rstrip("*"))), None)
        if match:
            return match
    return charts[0]


# ==============================================================================
#  PATCH .env
# ==============================================================================

def patch_env(updates: dict[str, str]) -> None:
    _sep("Step 7 -- Patch .env")

    env_text  = _ENV_PATH.read_text(encoding="utf-8")
    lines     = env_text.splitlines(keepends=True)
    found_keys: set[str] = set()
    new_lines: list[str] = []

    for line in lines:
        stripped = line.rstrip("\r\n")
        m = re.match(r"^([A-Z_][A-Z0-9_]*)=(.*)", stripped)
        if m and m.group(1) in updates:
            key     = m.group(1)
            old_val = m.group(2)
            new_val = updates[key]
            found_keys.add(key)
            new_lines.append(f"{key}={new_val}\n")
            if old_val != new_val:
                print(f"  [UPDATED  ]  {key}")
                print(f"               old: {old_val!r}")
                print(f"               new: {new_val!r}")
            else:
                print(f"  [UNCHANGED]  {key}  (already {new_val!r})")
        else:
            new_lines.append(line if line.endswith("\n") else line + "\n")

    # Append any keys not already present in file
    missing_keys = set(updates) - found_keys
    if missing_keys:
        new_lines.append("\n# -- Auto-discovered IDs (added by discover_ids.py) --\n")
        for key in sorted(missing_keys):
            new_lines.append(f"{key}={updates[key]}\n")
            print(f"  [APPENDED  ]  {key}={updates[key]}")

    _ENV_PATH.write_text("".join(new_lines), encoding="utf-8")
    print(f"\n  .env written -> {_ENV_PATH}")


# ==============================================================================
#  MAIN
# ==============================================================================

def main() -> None:
    print("\n" + "=" * 64)
    print("  BIDS-5840 -- Auto-Discover Dashboard IDs (tab-aware)")
    print(f"  Superset : {_BASE}")
    print(f"  .env     : {_ENV_PATH}")
    print("=" * 64)

    if not SUPERSET_USER or not SUPERSET_PASS:
        _fail("SUPERSET_USER or SUPERSET_PASS is empty in .env -- cannot login.")

    # Step 1: Login
    s = superset_login()

    # Step 2: Find dashboard
    dashboard = find_dashboard(s, TITLE_SEARCH)
    dash_id   = str(dashboard["id"])

    # Step 3: Get dashboard detail + UUID
    _sep("Step 3 -- Get dashboard detail + UUID")
    detail   = get_dashboard_detail(s, dash_id)
    dash_uuid = detail.get("uuid", "")
    _ok("Dashboard UUID (for FastAPI token)", dash_uuid or "(not found)")

    # Parse position_json into tab -> charts map
    pos_raw   = detail.get("position_json", "{}")
    pos       = json.loads(pos_raw) if isinstance(pos_raw, str) else pos_raw
    tab_charts = parse_position_json(pos)

    if not tab_charts:
        _fail("No charts found in position_json. Dashboard may be empty.")

    print(f"\n  Tabs found in position_json: {list(tab_charts.keys())}")
    for tab_label, charts in tab_charts.items():
        print(f"    '{tab_label}': {len(charts)} chart(s) "
              f"-> ids: {[c['chart_id'] for c in charts]}")

    # Step 4: Enrich with chart detail
    enriched = enrich_with_chart_detail(s, tab_charts)

    # Step 5: Print full inventory
    print_tab_inventory(enriched)

    # Step 6: Pick primary charts per tab
    _sep("Step 6 -- Select primary charts per tab")

    # Tab 1: prefer 'table' viz (the main Asset Hierarchy data grid)
    ah_tab_key  = next((k for k in enriched if "asset hierarchy" in k.lower()), None)
    ta_tab_key  = next((k for k in enriched if "trend" in k.lower()), None)

    # Fallback: use tab order if label matching fails
    if not ah_tab_key and not ta_tab_key:
        keys = list(enriched.keys())
        ah_tab_key = keys[0] if len(keys) > 0 else None
        ta_tab_key = keys[1] if len(keys) > 1 else None

    # Primary chart for Asset Hierarchy tab (table preferred)
    p1_chart = None
    p1_ds    = "0"
    if ah_tab_key:
        p1_chart = pick_primary(enriched[ah_tab_key])
        if p1_chart:
            p1_ds = p1_chart.get("datasource_id", "0")
            _ok(f"Asset Hierarchy tab primary chart",
                f"id={p1_chart['chart_id']}  viz={p1_chart.get('viz_type','?')}  "
                f"ds={p1_ds}  name='{p1_chart.get('slice_name','')}'")
        else:
            _warn("No chart found in Asset Hierarchy tab")
    else:
        _warn("Asset Hierarchy tab not found in position_json")

    # Primary chart for Trend Analysis tab (timeseries preferred)
    ta_chart = None
    ta_ds    = "0"
    if ta_tab_key:
        ta_chart = pick_primary(enriched[ta_tab_key])
        if ta_chart:
            ta_ds = ta_chart.get("datasource_id", "0")
            _ok(f"Trend Analysis tab primary chart",
                f"id={ta_chart['chart_id']}  viz={ta_chart.get('viz_type','?')}  "
                f"ds={ta_ds}  name='{ta_chart.get('slice_name','')}'")
        else:
            _warn("No chart found in Trend Analysis tab")
    else:
        _warn("Trend Analysis tab not found in position_json")

    # Step 7: Build update dict and patch .env
    updates: dict[str, str] = {
        "REPORT_DASHBOARD_ID":         dash_id,
        "REPORT_CHART_ID":             str(p1_chart["chart_id"]) if p1_chart else "",
        "REPORT_DATASOURCE_ID":        p1_ds,
        "REPORT_FASTAPI_DASHBOARD_ID": dash_uuid,
        "REPORT_TRENDS_CHART_ID":      str(ta_chart["chart_id"]) if ta_chart else "",
        "REPORT_TRENDS_DATASOURCE_ID": ta_ds,
    }

    _sep("Summary of values to write")
    for key, val in updates.items():
        status = "FOUND" if val and val not in ("", "0") else "MISSING"
        print(f"  [{status:<7}]  {key:<46s}  {val}")

    patch_env(updates)

    # Print all tabs + charts as a reference table (handy to paste into tickets)
    _sep("Full chart reference (paste into ticket / .env comment)")
    print(f"  Dashboard ID  : {dash_id}")
    print(f"  Dashboard UUID: {dash_uuid}")
    for tab_label, charts in enriched.items():
        print(f"\n  TAB '{tab_label}'")
        for c in sorted(charts, key=lambda x: x["chart_id"]):
            print(f"    chart_id={c['chart_id']:<6}  ds={c.get('datasource_id','?'):<4}"
                  f"  viz={c.get('viz_type','?'):<32}  '{c.get('slice_name','')}'")

    # Final status
    missing = [k for k, v in updates.items() if not v or v == "0"]
    print("\n" + "=" * 64)
    if missing:
        print(f"  WARNING: {len(missing)} value(s) could not be auto-discovered:")
        for m in missing:
            print(f"    - {m}")
        print("  Fill these in manually in .env before running the validation script.")
    else:
        print("  All values discovered and written to .env successfully.")
        print("  You can now run:  python validate_asset_hierarchy.py")
    print("=" * 64 + "\n")


if __name__ == "__main__":
    main()
