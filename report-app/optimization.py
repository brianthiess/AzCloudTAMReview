"""
optimization.py
Azure TAM Cost Dashboard Toolkit - Optimization Summary

Two ways to use this file:

1) Standalone CLI (prints to terminal, writes its own XLSX to Output\\):
     py optimization.py "Data\\BowheadSU_Advisor.csv" --customer "Bowhead Specialty Underwriters"

2) Imported by build_tam_dashboard to add an Optimization sheet to an
   existing workbook:
     from optimization import add_optimization_sheet
     add_optimization_sheet(wb, customer_name, advisor_csv_path,
                            position=3, config=CONFIG)

Self contained. Does NOT import from or modify build_tam_dashboard.
"""

from __future__ import annotations

import sys
import csv
import re
import argparse
from pathlib import Path
from datetime import datetime
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


# ---------------------------------------------------------------------------
# Category logic
# ---------------------------------------------------------------------------

# First matching pattern wins, so order matters.
CATEGORY_PATTERNS = [
    ("right-size",                        "VM Right-sizing"),
    # The right-sizing drill-in export describes the finding instead of
    # naming it, so the summary phrase above never matches those rows.
    ("identified virtual machines with low", "VM Right-sizing"),
    ("shutdown underutilized",             "VM Right-sizing"),
    ("low usage",                          "VM Right-sizing"),
    ("virtual machine reserved instance", "VM Reservations"),
    ("sql paas",                          "SQL Reservations"),
    ("sql database reserved",             "SQL Reservations"),
    ("app service reserved",              "App Service Reservations"),
    ("savings plan",                      "Savings Plans"),
    ("redis",                             "Redis Reservations"),
    ("fabric",                            "Fabric Reservations"),
    # Advisor phrases every reservation the same way:
    #   "Consider <service> reserved instance to save over ..."
    # Without these the storage/Cosmos/disk reservations fell into "Other",
    # which made the catch-all the single largest cost bucket.
    ("blob storage reserved",             "Storage Reservations"),
    ("blob storage reservation",          "Storage Reservations"),
    ("storage reserved",                  "Storage Reservations"),
    ("storage reservation",               "Storage Reservations"),
    ("cosmos db reserved",                "Cosmos DB Reservations"),
    ("cosmos db reservation",             "Cosmos DB Reservations"),
    ("disks billing caps",                "Disk Optimization"),
    ("front door",                        "Front Door Optimization"),
    ("not attached to a vm",              "Orphaned Disks"),
    ("spot nodes",                        "Spot Optimization"),
    ("autoscaler",                        "Kubernetes Optimization"),
    ("kubernetes service cost analysis",  "Kubernetes Optimization"),
    ("health probes",                     "Front Door Optimization"),
    ("basic logs",                        "Log Analytics Optimization"),
]
OTHER_BUCKET = "Other"

COST_CATEGORIES = {
    "VM Right-sizing",
    "VM Reservations",
    "SQL Reservations",
    "App Service Reservations",
    "Savings Plans",
    "Redis Reservations",
    "Fabric Reservations",
    "Storage Reservations",
    "Cosmos DB Reservations",
    "Disk Optimization",
    "Front Door Optimization",
}
OPERATIONAL_CATEGORIES = {
    "Orphaned Disks",
    "Spot Optimization",
    "Kubernetes Optimization",
    "Log Analytics Optimization",
}

RECO_COLUMNS = [
    "Recommendation",
    "Short Description",
    "Recommendation Title",
    "Problem",
    "Description",
    # On drill-in rows "Recommendation" is blank and the sentence sits in
    # the recommended-action column instead.
    "Recommended action 1",
    "Recommended action 2",
]

# Columns that help identify the commitment type when the sentence is
# generic. Advisor's marketing wording is near-identical across vehicles,
# so the SKU is the more reliable signal when it is present.
SKU_COLUMNS = ["Sku", "SKU", "Recommended SKU", "Target Sku"]
SAVINGS_COLUMNS = [
    "Potential Annual Cost Savings",
    "Potential Annual Retail Savings",
    # The per-recommendation drill-in export names the column differently.
    # Without this the Optimization tab reads those rows as $0.
    "Potential Annual Retail Cost Savings",
    "Potential Annual Savings",
    "Potential Yearly Savings",
    "Potential yearly savings",
    "Annual Savings",
    "Savings",
]
CURRENCY_COLUMNS = [
    "Potential Cost Savings Currency",
    "Savings Currency",
    "Currency",
]

# Advisor stamps every recommendation with a lifecycle state. Only "Active"
# is still outstanding; "Completed" means Azure verified the action was
# already taken, and postponed/dismissed rows were deliberately set aside.
# The portal excludes all of those from its potential-savings figure, so we
# do too -- otherwise the customer is quoted savings they have already
# banked. reservations.py has always filtered this way; this brings the
# Optimization tab and the per-type tabs onto the same basis.
STATE_COLUMNS = ["State", "Recommendation State", "Status"]
ACTIVE_STATES = {"active", ""}


def _is_active_row(row, state_col):
    """True when a row is still an outstanding recommendation.

    Exports without a State column (notably the top-level summary export)
    only ever contain active rows, so a missing column means keep.
    """
    if not state_col:
        return True
    return (row.get(state_col) or "").strip().lower() in ACTIVE_STATES


# ---------------------------------------------------------------------------
# Default style config (used when running standalone). When imported by
# build_tam_dashboard, the dashboard's CONFIG is passed in instead.
# ---------------------------------------------------------------------------

DEFAULT_STYLE = {
    "FONT_NAME": "Aptos",
    "TITLE_BANNER_FILL": "0F2744",
    "HEADER_FILL": "1F4E5F",
    "ACCENT_FILL": "E7EEF2",
    "CURRENCY_FMT": '"$"#,##0.00',
    "PERCENT_FMT": "0.0%",
}


def _style_from_config(config):
    """Merge a caller-supplied config dict with the defaults."""
    style = dict(DEFAULT_STYLE)
    if config:
        for k in DEFAULT_STYLE:
            if k in config and config[k]:
                style[k] = config[k]
    return style


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _find_column(fieldnames, candidates):
    if not fieldnames:
        return None
    lookup = {f.lower().strip(): f for f in fieldnames if f}
    for cand in candidates:
        actual = lookup.get(cand.lower().strip())
        if actual:
            return actual
    return None


# Azure Advisor phrases reservation recommendations consistently, e.g.
#   "Consider Blob storage reserved instance to save over your on-demand costs"
#   "Consider Cosmos DB reserved instance to save over the pay-as-you-go costs"
#   "Consider Microsoft Fabric reservations to save over your pay-as-you-go costs"
# Rather than hard-coding every Azure service, pull the service name out of
# that phrasing so any reservation type gets its own category automatically -
# including services Microsoft adds later.
_RESERVATION_RE = re.compile(
    r"consider\s+(?:purchasing\s+)?(?:an?\s+)?"
    r"(.+?)\s+"
    r"(?:reserved\s+instances?|reservations?|reserved\s+capacity)",
    re.IGNORECASE,
)

# The per-recommendation exports use the reverse wording - "Consider
# reserved instance for Cool_GRS_Data_Stored_100 Tb in westus2" - and name
# the SKU rather than the service. Matched separately so both read alike.
_RESERVATION_FOR_RE = re.compile(
    r"consider\s+(?:purchasing\s+)?(?:an?\s+)?"
    r"(?:reserved\s+instances?|reservations?|reserved\s+capacity)"
    r"\s+for\s+(.+?)(?:\s+in\s+\S+)?\s*$",
    re.IGNORECASE,
)

# Tidy up the captured service name so it reads like the other categories.
_SERVICE_CLEANUP = [
    (re.compile(r"^microsoft\s+", re.I), ""),
    (re.compile(r"^azure\s+", re.I), ""),
    (re.compile(r"\s+$"), ""),
]
_SERVICE_CANONICAL = {
    "blob storage": "Storage",
    "storage": "Storage",
    "virtual machine": "VM",
    "virtual machines": "VM",
    "vm": "VM",
    "sql database": "SQL",
    "sql paas db": "SQL",
    "sql": "SQL",
    "app service": "App Service",
    "cosmos db": "Cosmos DB",
    "azure cosmos db": "Cosmos DB",
    "redis cache": "Redis",
    "redis": "Redis",
    "fabric": "Fabric",
    "databricks": "Databricks",
    "synapse analytics": "Synapse",
    "mysql": "MySQL",
    "postgresql": "PostgreSQL",
    "mariadb": "MariaDB",
    "data explorer": "Data Explorer",
    "dedicated host": "Dedicated Host",
}


def _reservation_category(text):
    """Return a '<Service> Reservations' category, or None if not a reservation."""
    text = text or ""
    m = _RESERVATION_RE.search(text)
    if not m:
        m = _RESERVATION_FOR_RE.search(text)
    if not m:
        return None
    service = m.group(1).strip()
    # The reverse wording names a SKU; map it the same way a SKU is mapped.
    by_sku = _classify_sku(service)
    if by_sku:
        return by_sku
    for rx, repl in _SERVICE_CLEANUP:
        service = rx.sub(repl, service)
    service = service.strip(" ,.-")
    if not service or len(service) > 40:
        return None
    canonical = _SERVICE_CANONICAL.get(service.lower())
    if canonical:
        return canonical + " Reservations"
    # Title-case anything unrecognised so a new Azure service still lands in
    # its own clearly-named bucket instead of the catch-all.
    return service.title() + " Reservations"


# SKU prefixes are a more reliable signal than Advisor's marketing sentence,
# which is nearly identical across commitment vehicles. Checked before the
# free-text patterns so a storage reservation is not misfiled as "Other".
# Matched against the SKU with separators normalised to spaces, so
# "Azure_App_Service_Premium_v3" and "Azure App Service Premium v3" behave
# identically. Order matters: the engine-specific database names must be
# tested before the bare "sql", or MySQL lands in the SQL bucket.
SKU_HINTS = [
    ("standard b", "VM Reservations"),
    ("standard d", "VM Reservations"),
    ("standard e", "VM Reservations"),
    ("standard f", "VM Reservations"),
    ("standard l", "VM Reservations"),
    ("standard m", "VM Reservations"),
    ("standard n", "VM Reservations"),
    ("mysql", "MySQL Reservations"),
    ("postgresql", "PostgreSQL Reservations"),
    ("postgres", "PostgreSQL Reservations"),
    ("mariadb", "MariaDB Reservations"),
    ("app service", "App Service Reservations"),
    ("appservice", "App Service Reservations"),
    ("savings plan", "Savings Plans"),
    ("data stored", "Storage Reservations"),
    ("blob", "Storage Reservations"),
    ("storage", "Storage Reservations"),
    ("cosmos", "Cosmos DB Reservations"),
    ("synapse", "Synapse Reservations"),
    ("databricks", "Databricks Reservations"),
    ("data explorer", "Data Explorer Reservations"),
    ("dedicated host", "Dedicated Host Reservations"),
    ("redis", "Redis Reservations"),
    ("fabric", "Fabric Reservations"),
    ("sql", "SQL Reservations"),
]


def _classify_sku(sku):
    """Return a category from a recommended SKU, or None."""
    if not sku:
        return None
    s = re.sub(r"[_\-]+", " ", str(sku).strip().lower())
    s = re.sub(r"\s{2,}", " ", s)
    if not s:
        return None
    for token, bucket in SKU_HINTS:
        if token in s:
            return bucket
    return None


def classify_recommendation(text, sku=None):
    """Bucket one Advisor recommendation.

    This is the single classifier used by every Advisor-driven tab. Keeping
    one implementation is deliberate: a second copy in another renderer is
    how a summary tab and the detail tabs built from the same rows end up
    disagreeing while both look plausible.

    Args:
        text: recommendation sentence, or the recommended-action text on
              drill-in rows where "Recommendation" is blank.
        sku:  recommended SKU when the export provides one.

    Returns:
        A category name, or OTHER_BUCKET when nothing matches.
    """
    t = (text or "").lower()
    # Explicit phrases win: they name the vehicle unambiguously.
    for pattern, bucket in CATEGORY_PATTERNS:
        if pattern in t:
            return bucket
    # SKU before generic free text - see SKU_HINTS.
    by_sku = _classify_sku(sku)
    if by_sku:
        return by_sku
    generic = _reservation_category(text)
    if generic:
        return generic
    return OTHER_BUCKET


def is_commitment_category(bucket):
    """True for reservation / savings-plan buckets that get their own tab."""
    if not bucket or bucket == OTHER_BUCKET:
        return False
    return bucket.endswith("Reservations") or bucket == "Savings Plans"


def _classify(text, sku=None):
    if not text and not sku:
        return OTHER_BUCKET
    return classify_recommendation(text, sku)


def _kind_for(bucket):
    if bucket in OPERATIONAL_CATEGORIES:
        return "operational"
    return "cost"


def _parse_money(value):
    if value is None:
        return 0.0
    s = str(value).strip()
    if not s:
        return 0.0
    for junk in ("$", "USD", "usd", ",", "\u00a0"):
        s = s.replace(junk, "")
    s = s.strip()
    try:
        return float(s)
    except ValueError:
        return 0.0


def _load_rows(csv_path):
    encodings = ("utf-8-sig", "utf-8", "cp1252", "latin-1")
    last_err = None
    for enc in encodings:
        try:
            with open(csv_path, newline="", encoding=enc) as f:
                pos = f.tell()
                first = f.readline()
                if not first.strip().strip('"').lower().startswith("sep="):
                    f.seek(pos)
                reader = csv.DictReader(f)
                rows = list(reader)
                return reader.fieldnames or [], rows
        except UnicodeDecodeError as e:
            last_err = e
            continue
    raise last_err
# ---------------------------------------------------------------------------
# Public API: parse_advisor_csv
# ---------------------------------------------------------------------------

def _resolve_csv_paths(csv_path):
    """Accept a single CSV, a folder of CSVs, or a list of either."""
    if csv_path is None:
        return []
    candidates = (csv_path if isinstance(csv_path, (list, tuple, set))
                  else [csv_path])
    out = []
    for c in candidates:
        p = Path(c)
        if p.is_dir():
            out.extend(sorted(p.glob("*.csv")))
        elif p.exists():
            out.append(p)
    seen = set()
    unique = []
    for p in out:
        key = str(p.resolve())
        if key not in seen:
            seen.add(key)
            unique.append(p)
    return unique


def parse_advisor_csv(csv_path):
    """
    Parse an Azure Advisor CSV and return a structured summary dict.

    Returns a dict with these keys:
      ok               : bool, False if the file is empty or missing key cols
      reason           : str, explanation if ok=False
      reco_col         : str, the recommendation column header that was matched
      savings_col      : str or None, the savings column header that was matched
      currency_label   : str, e.g. "USD"
      total_count      : int, total recommendation rows processed
      total_savings    : float, sum of savings across all rows
      cost_count       : dict {category: count} for cost categories
      cost_savings     : dict {category: float} for cost categories
      op_count         : dict {category: count} for operational categories
      cost_total_count : int
      cost_total_savings : float
      op_total_count   : int
      unmatched_samples: list of up to 5 sample 'Other' recommendation strings
    """
    csv_path = Path(csv_path)
    fieldnames, rows = _load_rows(csv_path)

    if not rows:
        return {
            "ok": False,
            "reason": f"No rows found in {csv_path.name}",
        }

    reco_col = _find_column(fieldnames, RECO_COLUMNS)
    savings_col = _find_column(fieldnames, SAVINGS_COLUMNS)
    currency_col = _find_column(fieldnames, CURRENCY_COLUMNS)
    sku_col = _find_column(fieldnames, SKU_COLUMNS)
    state_col = _find_column(fieldnames, STATE_COLUMNS)
    # On drill-in rows the "Recommendation" sentence is generic boilerplate
    # that names no service; the vehicle is only visible in the action text.
    action_cols = [c for c in ("Recommended action 1", "Recommended action 2")
                   if c in fieldnames and c != reco_col]

    if not reco_col:
        return {
            "ok": False,
            "reason": (f"Could not find a recommendation column in "
                       f"{csv_path.name}. Headers: {fieldnames}"),
        }

    cost_count = defaultdict(int)
    cost_savings = defaultdict(float)
    op_count = defaultdict(int)
    currencies = set()
    total_count = 0
    total_savings = 0.0
    unmatched_samples = []
    skipped_inactive = 0

    for row in rows:
        if not _is_active_row(row, state_col):
            skipped_inactive += 1
            continue
        reco_text = (row.get(reco_col) or "").strip()
        action_text = " ".join(
            (row.get(c) or "").strip() for c in action_cols).strip()
        sku_value = (row.get(sku_col) or "").strip() if sku_col else ""
        if not reco_text and not action_text and not sku_value:
            continue
        if not reco_text:
            reco_text = action_text
        # Classify on the sentence, the action text and the SKU together.
        bucket = _classify(
            (reco_text + " " + action_text).strip(), sku_value)
        savings = _parse_money(row.get(savings_col)) if savings_col else 0.0
        cur = (row.get(currency_col) or "").strip() if currency_col else ""

        if _kind_for(bucket) == "cost":
            cost_count[bucket] += 1
            cost_savings[bucket] += savings
        else:
            op_count[bucket] += 1

        total_count += 1
        total_savings += savings
        if cur:
            currencies.add(cur)
        if bucket == OTHER_BUCKET and len(unmatched_samples) < 5:
            unmatched_samples.append(reco_text)

    currency_label = "/".join(sorted(currencies)) if currencies else "USD"

    return {
        "ok": True,
        "reason": "",
        "reco_col": reco_col,
        "savings_col": savings_col,
        "currency_label": currency_label,
        "total_count": total_count,
        "total_savings": total_savings,
        "cost_count": dict(cost_count),
        "cost_savings": dict(cost_savings),
        "op_count": dict(op_count),
        "cost_total_count": sum(cost_count.values()),
        "cost_total_savings": sum(cost_savings.values()),
        "op_total_count": sum(op_count.values()),
        "unmatched_samples": unmatched_samples,
        "skipped_inactive": skipped_inactive,
    }


# ---------------------------------------------------------------------------
# Internal: write the Optimization content to a worksheet object
# ---------------------------------------------------------------------------

def _write_optimization_to_sheet(ws, customer_name, report_date,
                                 source_filename, data, style):
    FN = style["FONT_NAME"]
    CURR = style["CURRENCY_FMT"]
    PCT = style["PERCENT_FMT"]

    title_font = Font(name=FN, size=16, bold=True, color="FFFFFF")
    title_fill = PatternFill("solid", fgColor=style["TITLE_BANNER_FILL"])
    subtitle_font = Font(name=FN, size=10, italic=True, color="0F2744")
    section_font = Font(name=FN, size=12, bold=True, color="FFFFFF")
    section_fill = PatternFill("solid", fgColor=style["HEADER_FILL"])
    header_font = Font(name=FN, size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor=style["HEADER_FILL"])
    total_font = Font(name=FN, size=11, bold=True, color="000000")
    total_fill = PatternFill("solid", fgColor=style["ACCENT_FILL"])
    normal_font = Font(name=FN, size=11)
    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center")
    right = Alignment(horizontal="right", vertical="center")
    thin = Side(border_style="thin", color="D5DDE3")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    cost_total_count = data["cost_total_count"]
    cost_total_savings = data["cost_total_savings"]
    op_total_count = data["op_total_count"]
    currency_label = data["currency_label"]
    cost_count = data["cost_count"]
    cost_savings = data["cost_savings"]
    op_count = data["op_count"]

    # Row 1: Title
    ws.merge_cells("A1:D1")
    c = ws["A1"]
    c.value = f"{customer_name} - Azure Optimization Summary"
    c.font = title_font
    c.fill = title_fill
    c.alignment = center
    ws.row_dimensions[1].height = 32

    # Row 2: Subtitle
    ws.merge_cells("A2:D2")
    c = ws["A2"]
    subtitle = (f"Report date: {report_date}    |    "
                f"Source: {source_filename}")
    # Advisor exports carry recommendations it has already marked Completed
    # or set aside. Those are excluded so this total matches the portal;
    # say so rather than leaving a silent difference in the row count.
    skipped = data.get("skipped_inactive") or 0
    if skipped:
        subtitle += (f"    |    {skipped} non-active Advisor "
                     f"recommendation(s) excluded")
    c.value = subtitle
    c.font = subtitle_font
    c.fill = PatternFill("solid", fgColor=style["ACCENT_FILL"])
    c.alignment = center
    ws.row_dimensions[2].height = 18

    # Row 4: Cost section header
    ws.merge_cells("A4:D4")
    c = ws["A4"]
    c.value = (f"Cost Recommendations   "
               f"({cost_total_count} items, {currency_label} "
               f"{cost_total_savings:,.2f} annual potential)")
    c.font = section_font
    c.fill = section_fill
    c.alignment = left

    # Row 5: Cost table headers
    cost_headers = ["Category", "Count",
                    "Potential Annual Savings", "% of Cost Opportunity"]
    for i, h in enumerate(cost_headers, 1):
        c = ws.cell(row=5, column=i, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center
        c.border = box

    # Cost rows
    r = 6
    cost_sorted = sorted(
        cost_count.keys(),
        key=lambda b: (cost_savings.get(b, 0), cost_count[b]),
        reverse=True,
    )
    for bucket in cost_sorted:
        ws.cell(row=r, column=1, value=bucket).font = normal_font
        ws.cell(row=r, column=1).alignment = left
        ws.cell(row=r, column=2, value=cost_count[bucket]).font = normal_font
        ws.cell(row=r, column=2).alignment = center
        sav = ws.cell(row=r, column=3, value=cost_savings.get(bucket, 0))
        sav.font = normal_font
        sav.number_format = CURR
        sav.alignment = right
        pct_val = (cost_savings.get(bucket, 0) / cost_total_savings) if cost_total_savings else 0
        pct = ws.cell(row=r, column=4, value=pct_val)
        pct.font = normal_font
        pct.number_format = PCT
        pct.alignment = right
        for col in range(1, 5):
            ws.cell(row=r, column=col).border = box
        r += 1

    # Cost totals row
    ws.cell(row=r, column=1, value="Total").font = total_font
    ws.cell(row=r, column=1).fill = total_fill
    ws.cell(row=r, column=1).alignment = left
    ws.cell(row=r, column=2, value=cost_total_count).font = total_font
    ws.cell(row=r, column=2).fill = total_fill
    ws.cell(row=r, column=2).alignment = center
    tot = ws.cell(row=r, column=3, value=cost_total_savings)
    tot.font = total_font
    tot.fill = total_fill
    tot.number_format = CURR
    tot.alignment = right
    pct_tot = ws.cell(row=r, column=4, value=1.0 if cost_total_savings else 0)
    pct_tot.font = total_font
    pct_tot.fill = total_fill
    pct_tot.number_format = PCT
    pct_tot.alignment = right
    for col in range(1, 5):
        ws.cell(row=r, column=col).border = box
    r += 2

    # Operational section header
    ws.merge_cells(f"A{r}:D{r}")
    op_header = ws.cell(
        row=r, column=1,
        value=(f"Operational Recommendations   "
               f"({op_total_count} items, no dollar value from Advisor)")
    )
    op_header.font = section_font
    op_header.fill = section_fill
    op_header.alignment = left
    r += 1

    # Operational table headers
    for i, h in enumerate(["Category", "Count"], 1):
        c = ws.cell(row=r, column=i, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center
        c.border = box
    r += 1

    # Operational rows
    op_sorted = sorted(op_count.keys(), key=lambda b: op_count[b], reverse=True)
    for bucket in op_sorted:
        ws.cell(row=r, column=1, value=bucket).font = normal_font
        ws.cell(row=r, column=1).alignment = left
        ws.cell(row=r, column=1).border = box
        ws.cell(row=r, column=2, value=op_count[bucket]).font = normal_font
        ws.cell(row=r, column=2).alignment = center
        ws.cell(row=r, column=2).border = box
        r += 1

    # Operational totals row
    ws.cell(row=r, column=1, value="Total").font = total_font
    ws.cell(row=r, column=1).fill = total_fill
    ws.cell(row=r, column=1).alignment = left
    ws.cell(row=r, column=1).border = box
    ws.cell(row=r, column=2, value=op_total_count).font = total_font
    ws.cell(row=r, column=2).fill = total_fill
    ws.cell(row=r, column=2).alignment = center
    ws.cell(row=r, column=2).border = box

    # Column widths
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 26
    ws.column_dimensions["D"].width = 22

    ws.sheet_view.showGridLines = False


def _is_drill_in(csv_path):
    """True when a file is a per-recommendation drill-in export.

    Those exports carry a SKU (and usually a region) for each resource;
    the summary export never does.
    """
    try:
        fieldnames, _ = _load_rows(Path(csv_path))
    except Exception:
        return False
    # Not every drill-in carries a SKU - the right-sizing export instead
    # carries the recommended actions and utilisation columns. What they all
    # share is a "Recommended action" column, which the summary never has.
    return _find_column(fieldnames, ["Sku", "SKU", "Recommended Quantity",
                                     "Recommended action 1"]) is not None


def _parse_advisor_csvs(paths):
    """Combine one or more Advisor exports into a single summary dict.

    Advisor makes you download a separate CSV per cost recommendation, so
    the normal input is several files that each cover different
    recommendations. Their totals are simply added.
    """
    paths = list(paths)
    if len(paths) == 1:
        return parse_advisor_csv(paths[0])

    parsed = []
    for p in paths:
        part = parse_advisor_csv(p)
        if not part.get("ok") or not part.get("total_count"):
            continue
        parsed.append((Path(p).name, part, _is_drill_in(p)))

    # Advisor lists the same recommendation in both the summary export and
    # the per-recommendation drill-in. Adding both inflates the customer's
    # total, so for any category a drill-in covers, the summary's figures
    # for that category are set aside - the drill-in supersedes them.
    detail_cats = set()
    for _, part, is_detail in parsed:
        if is_detail:
            detail_cats |= set(part["cost_savings"]) | set(part["op_count"])

    combined = None
    sources = []
    superseded = {}
    for name, part, is_detail in parsed:
        sources.append(name)
        skip = set() if is_detail else (detail_cats & (
            set(part["cost_savings"]) | set(part["op_count"])))
        for cat in skip:
            superseded[cat] = (superseded.get(cat, 0.0)
                               + part["cost_savings"].get(cat, 0.0))
        if combined is None:
            combined = dict(part)
            combined["cost_count"] = {}
            combined["cost_savings"] = {}
            combined["op_count"] = {}
            combined["unmatched_samples"] = []
            for key in ("total_count", "total_savings", "cost_total_count",
                        "cost_total_savings", "op_total_count",
                        "skipped_inactive"):
                combined[key] = 0
        combined["skipped_inactive"] += part.get("skipped_inactive", 0)
        for key in ("cost_count", "cost_savings", "op_count"):
            for k, v in part[key].items():
                if k in skip:
                    continue
                combined[key][k] = combined[key].get(k, 0) + v
        kept_savings = sum(v for k, v in part["cost_savings"].items()
                           if k not in skip)
        kept_rows = (sum(v for k, v in part["cost_count"].items() if k not in skip)
                     + sum(v for k, v in part["op_count"].items() if k not in skip))
        combined["total_count"] += kept_rows
        combined["total_savings"] += kept_savings
        combined["cost_total_count"] += sum(
            v for k, v in part["cost_count"].items() if k not in skip)
        combined["cost_total_savings"] += kept_savings
        combined["op_total_count"] += sum(
            v for k, v in part["op_count"].items() if k not in skip)
        for sample in part["unmatched_samples"]:
            if len(combined["unmatched_samples"]) < 5:
                combined["unmatched_samples"].append(sample)

    # Where a drill-in carries no savings of its own, Advisor published the
    # figure only at summary level - carry it so it is not lost.
    if combined is not None:
        for cat, amount in superseded.items():
            if amount and not combined["cost_savings"].get(cat):
                combined["cost_savings"][cat] = amount
                combined["total_savings"] += amount
                combined["cost_total_savings"] += amount

    if combined is None:
        return {"ok": False,
                "reason": "No readable Advisor recommendations in: "
                          + ", ".join(Path(p).name for p in paths)}
    combined["sources"] = sources
    return combined


# ---------------------------------------------------------------------------
# Public API: add_optimization_sheet (for dashboard integration)
# ---------------------------------------------------------------------------

def add_optimization_sheet(wb, customer_name, advisor_csv_path,
                           position=None, config=None,
                           sheet_title="Optimization"):
    """
    Add an Optimization sheet to an existing openpyxl Workbook.

    Returns the new worksheet on success, or None if the Advisor CSV
    is missing, empty, or unreadable (graceful degradation).

    Args:
        wb               : openpyxl Workbook to add the sheet to
        customer_name    : Customer display name for the title bar
        advisor_csv_path : Path to the Advisor CSV. If None or missing,
                           the function returns None silently.
        position         : Zero-based index where the sheet should be
                           inserted. None = append at the end.
        config           : Optional style dict (e.g. dashboard's CONFIG).
                           Falls back to DEFAULT_STYLE if not provided.
        sheet_title      : Tab name. Defaults to "Optimization".
    """
    if not advisor_csv_path:
        return None

    paths = _resolve_csv_paths(advisor_csv_path)
    if not paths:
        return None

    csv_path = paths[0]
    data = _parse_advisor_csvs(paths)
    if not data.get("ok"):
        print(f"  WARN: Optimization sheet skipped. {data.get('reason', '')}")
        return None

    style = _style_from_config(config)
    report_date = datetime.now().strftime("%B %d, %Y")

    # Remove any prior Optimization sheet so re-runs replace cleanly
    if sheet_title in wb.sheetnames:
        del wb[sheet_title]

    if position is None:
        ws = wb.create_sheet(title=sheet_title)
    else:
        ws = wb.create_sheet(title=sheet_title, index=position)

    _write_optimization_to_sheet(
        ws=ws,
        customer_name=customer_name,
        report_date=report_date,
        source_filename=(csv_path.name if len(paths) == 1 else
                         "%d Advisor exports" % len(data.get("sources")
                                                    or paths)),
        data=data,
        style=style,
    )
    return ws


# ---------------------------------------------------------------------------
# Standalone CLI mode (unchanged behavior)
# ---------------------------------------------------------------------------

def _print_terminal_summary(csv_path, customer_name, data):
    currency_label = data["currency_label"]
    print()
    print("=" * 72)
    print(f"Azure Advisor Optimization Summary - {customer_name}")
    print(f"Report date : {datetime.now().strftime('%B %d, %Y')}")
    print(f"Source      : {csv_path}")
    print("=" * 72)
    print(f"Recommendation column  : {data['reco_col']}")
    print(f"Savings column         : {data['savings_col'] or '(not found, savings=0)'}")
    print(f"Currency               : {currency_label}")
    print(f"Total recommendations  : {data['total_count']}")
    print(f"Total potential savings: {data['total_savings']:,.2f} {currency_label}")
    print()
    print(f"--- Cost Recommendations ({data['cost_total_count']} items, "
          f"{currency_label} {data['cost_total_savings']:,.2f}) ---")
    print(f"{'Category':32} {'Count':>7} {'Savings':>20}")
    print("-" * 72)
    cost_sorted = sorted(
        data["cost_count"].keys(),
        key=lambda b: (data["cost_savings"].get(b, 0), data["cost_count"][b]),
        reverse=True,
    )
    for bucket in cost_sorted:
        count = data["cost_count"][bucket]
        sav = data["cost_savings"].get(bucket, 0)
        print(f"{bucket:32} {count:>7} {sav:>16,.2f} {currency_label}")
    print()
    print(f"--- Operational Recommendations ({data['op_total_count']} items, "
          f"no dollar value from Advisor) ---")
    print(f"{'Category':32} {'Count':>7}")
    print("-" * 72)
    op_sorted = sorted(data["op_count"].keys(),
                       key=lambda b: data["op_count"][b], reverse=True)
    for bucket in op_sorted:
        print(f"{bucket:32} {data['op_count'][bucket]:>7}")
    print("=" * 72)

    if data["unmatched_samples"]:
        print()
        print("Sample 'Other' recommendations (first 5):")
        for s in data["unmatched_samples"]:
            print(f"  - {s[:120]}")
        print()


def _write_standalone_xlsx(csv_path, customer_name, data):
    """Write the standalone customer-ready XLSX to Output\\."""
    csv_path = Path(csv_path)
    output_dir = csv_path.parent.parent / "Output"
    output_dir.mkdir(parents=True, exist_ok=True)
    safe_customer = customer_name.replace("/", "_").replace("\\", "_")
    out_path = output_dir / f"{safe_customer} - Optimization Summary.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "Optimization Summary"

    style = _style_from_config(None)
    report_date = datetime.now().strftime("%B %d, %Y")

    _write_optimization_to_sheet(
        ws=ws,
        customer_name=customer_name,
        report_date=report_date,
        source_filename=csv_path.name,
        data=data,
        style=style,
    )
    wb.save(out_path)
    return out_path


def main():
    parser = argparse.ArgumentParser(
        description="Azure Advisor Optimization Summary")
    parser.add_argument("csv_path", help="Path to Advisor CSV export")
    parser.add_argument(
        "--customer", default=None,
        help='Customer display name, e.g. "Bowhead Specialty Underwriters"',
    )
    args = parser.parse_args()

    csv_path = Path(args.csv_path)
    if not csv_path.exists():
        print(f"File not found: {csv_path}")
        sys.exit(1)

    customer_name = args.customer or csv_path.stem
    data = parse_advisor_csv(csv_path)

    if not data.get("ok"):
        print(data.get("reason", "Unknown error parsing Advisor CSV"))
        sys.exit(1)

    _print_terminal_summary(csv_path, customer_name, data)
    out_path = _write_standalone_xlsx(csv_path, customer_name, data)
    print(f"Saved: {out_path}")
    print()


if __name__ == "__main__":
    main()