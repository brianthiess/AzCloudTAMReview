"""
vantage_to_pivot.py
Azure TAM Cost Dashboard Toolkit - Vantage Cost Export Converter

Reads a Vantage cost CSV export and writes the same pivot XLSX shape that
build_tam_dashboard (1).py already consumes.

Supported Vantage CSV shapes:
  Summary:   Provider, Service, Account, Account Name, 2026-01-01, 2026-02-01, ...
  Detailed:  Provider, Service, Account, Account Name, Region, Resource, 2026-01-01, ...
             ("All Resources" export; the Resource column holds the full Azure
              resource ID, from which the Resource Group is parsed.)

Behavior:
- Maps Vantage Service values into the existing executive category taxonomy.
- Keeps all months by default. Use --drop-current-month only if the export
  includes a partial, in-progress month.
- Writes a Pivot sheet compatible with the existing dashboard build.
- Writes a hidden _ResourceData sheet. When the detailed export provides a
  Resource column, the sheet carries a real Subscription -> Resource Group
  hierarchy (each subscription keeps its RG_TOP_N largest resource groups; the
  remainder roll into a single "All other resource groups (N)" line). When only
  the summary export is present, Account Name is used as the breakdown unit.
- Prints reconciliation totals by month and lists services mapped to Other.

Usage:
  py vantage_to_pivot.py --input "Data\\Deerfield_Vantage.csv" --output "Data\\Deerfield Pivot.xlsx"
  py vantage_to_pivot.py --input "Data\\Deerfield_Vantage.csv" --output "Data\\Deerfield Pivot.xlsx" --drop-current-month
"""
from __future__ import annotations

import argparse
import csv
import re
import sys
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

MONTH_FULL = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December",
]

# Vantage Service -> report category. Case-insensitive exact matching.
SERVICE_CATEGORY_MAP = {
    # Compute
    "virtual machines": "Compute",
    "virtual machines licenses": "Compute",
    "vm licenses": "Compute",
    "azure app service": "Compute",
    "azure kubernetes service": "Compute",
    "azure container apps": "Compute",
    "container instances": "Compute",
    "functions": "Compute",
    # Databases
    "sql database": "Databases",
    "azure cosmos db": "Databases",
    "azure database for postgresql": "Databases",
    "redis cache": "Databases",
    # Storage
    "storage": "Storage",
    "backup": "Storage",
    "azure site recovery": "Storage",
    # Networking
    "virtual network": "Networking",
    "application gateway": "Networking",
    "azure front door service": "Networking",
    "content delivery network": "Networking",
    "expressroute": "Networking",
    "vpn gateway": "Networking",
    "load balancer": "Networking",
    "nat gateway": "Networking",
    "azure dns": "Networking",
    "network watcher": "Networking",
    "bandwidth": "Networking",
    "advanced container networking services": "Networking",
    "azure bastion": "Networking",
    # Security
    "microsoft defender for cloud": "Security",
    "sentinel": "Security",
    "key vault": "Security",
    "microsoft entra domain services": "Security",
    "microsoft purview": "Security",
    # Management and Governance
    "azure monitor": "Management and Governance",
    "log analytics": "Management and Governance",
    "insight and analytics": "Management and Governance",
    "automation": "Management and Governance",
    "azure grafana service": "Management and Governance",
    # Analytics
    "azure databricks": "Analytics",
    "azure synapse analytics": "Analytics",
    "azure data factory v2": "Analytics",
    "microsoft fabric": "Analytics",
    "clickhouse": "Analytics",
    # AI + Machine Learning
    "azure cognitive search": "AI + Machine Learning",
    "foundry models": "AI + Machine Learning",
    "foundry tools": "AI + Machine Learning",
    "mistral ai": "AI + Machine Learning",
    "ms bing services": "AI + Machine Learning",
    # Messaging and Integration
    "event grid": "Messaging and Integration",
    "event hubs": "Messaging and Integration",
    "service bus": "Messaging and Integration",
    "logic apps": "Messaging and Integration",
    "email": "Messaging and Integration",
    "api management": "Messaging and Integration",
    # Developer Tools
    "azure devops": "Developer Tools",
    "container registry": "Developer Tools",
    "visual studio subscription": "Developer Tools",
    "azure firewall": "Networking",
    "virtual wan": "Networking",
    "azure ddos protection": "Security",
    "azure database for mysql": "Databases",
    "azure arc": "Management and Governance",
    "azure update manager": "Management and Governance",
    "azure bot service": "AI + Machine Learning",
    "iot hub": "Messaging and Integration",
    "iot central": "Messaging and Integration",
    # Other
    "nerdio": "Other",
    "glueckkanja ag": "Other",
}

DEFAULT_CATEGORY = "Other"

# Parse the resource group out of an Azure resource ID in the Vantage
# "Resource" column, e.g. /subscriptions/<id>/resourcegroups/<RG>/providers/...
RESOURCE_GROUP_RE = re.compile(r"/resourcegroups/([^/]+)/", re.IGNORECASE)
NO_RG_LABEL = "(no resource group)"
# Max resource groups shown per subscription before rolling the remainder into
# a single "All other resource groups (N)" line.
RG_TOP_N = 30


def _load_rows(csv_path: Path):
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


def _find_month_columns(fieldnames):
    month_cols = []
    for h in fieldnames or []:
        label = (h or "").strip()
        m = re.fullmatch(r"(\d{4})-(\d{2})-\d{2}", label)
        if m:
            month_cols.append((label, f"{m.group(1)}-{m.group(2)}"))
    month_cols.sort(key=lambda x: x[1])
    return month_cols


def _parse_money(value):
    if value is None:
        return 0.0
    s = str(value).strip()
    if not s:
        return 0.0
    for junk in ("$", ",", "USD", "usd", "\u00a0"):
        s = s.replace(junk, "")
    try:
        return float(s)
    except ValueError:
        return 0.0


def _category_for(service):
    key = (service or "").strip().lower()
    return SERVICE_CATEGORY_MAP.get(key, DEFAULT_CATEGORY)


def parse_vantage_cost(csv_path: Path, include_current_month: bool = True):
    fieldnames, rows = _load_rows(csv_path)
    if not rows:
        raise ValueError(f"No data rows found in {csv_path}")

    required = ["Provider", "Service", "Account Name"]
    missing = [c for c in required if c not in fieldnames]
    if missing:
        raise ValueError(f"Missing required column(s): {', '.join(missing)}. Headers: {fieldnames}")

    all_month_cols = _find_month_columns(fieldnames)
    if not all_month_cols:
        raise ValueError("No monthly columns found. Expected headers like 2026-01-01.")

    if include_current_month:
        kept_month_cols = all_month_cols
        dropped_month_cols = []
    else:
        kept_month_cols = all_month_cols[:-1]
        dropped_month_cols = all_month_cols[-1:]

    if not kept_month_cols:
        raise ValueError("No whole months available after dropping the latest month.")

    # Does this export carry the detailed resource column? Vantage has named it
    # "Resource" and (in newer "All Resources" exports) "Resource ID".
    resource_col = next((c for c in ("Resource", "Resource ID", "Resource Id", "ResourceID") if c in fieldnames), None)
    has_resource_col = resource_col is not None

    category_month_totals = defaultdict(lambda: defaultdict(float))
    account_month_totals = defaultdict(lambda: defaultdict(float))
    account_category_month_totals = defaultdict(lambda: defaultdict(float))
    other_services = set()
    # subscription (Account Name) -> resource group -> yyyy_mm -> cost
    sub_rg_month_totals = defaultdict(lambda: defaultdict(lambda: defaultdict(float)))
    rows_without_rg = 0

    for row in rows:
        service = (row.get("Service") or "").strip()
        account_name = (row.get("Account Name") or "Unassigned").strip() or "Unassigned"
        category = _category_for(service)
        if category == DEFAULT_CATEGORY and service:
            other_services.add(service)

        breakdown_name = account_name

        resource_group = NO_RG_LABEL
        if has_resource_col:
            resource_id = (row.get(resource_col) or "").strip()
            rg_match = RESOURCE_GROUP_RE.search(resource_id)
            if rg_match:
                resource_group = rg_match.group(1)
            else:
                rows_without_rg += 1

        for original_col, yyyy_mm in kept_month_cols:
            cost = _parse_money(row.get(original_col))
            if cost == 0:
                continue
            category_month_totals[category][yyyy_mm] += cost
            account_month_totals[breakdown_name][yyyy_mm] += cost
            account_category_month_totals[(breakdown_name, category)][yyyy_mm] += cost
            sub_rg_month_totals[breakdown_name][resource_group][yyyy_mm] += cost

    months = [yyyy_mm for _orig, yyyy_mm in kept_month_cols]
    dropped = [yyyy_mm for _orig, yyyy_mm in dropped_month_cols]

    return {
        "rows": rows,
        "months": months,
        "dropped_months": dropped,
        "has_resource_col": has_resource_col,
        "category_month_totals": category_month_totals,
        "account_month_totals": account_month_totals,
        "account_category_month_totals": account_category_month_totals,
        "sub_rg_month_totals": sub_rg_month_totals,
        "other_services": sorted(other_services),
    }


def _write_pivot_sheet(wb, months, category_month_totals):
    ws = wb.active
    ws.title = "Pivot"
    ws.cell(row=1, column=1, value="Sum of Cost")

    category_totals = {cat: sum(vals.values()) for cat, vals in category_month_totals.items()}
    sorted_categories = sorted(category_totals.keys(),
                               key=lambda c: category_totals[c], reverse=True)

    for block_idx, yyyy_mm in enumerate(months):
        base_col = 1 + block_idx * 3
        year, month = yyyy_mm.split("-")
        ws.cell(row=2, column=base_col, value=MONTH_FULL[int(month) - 1])
        ws.cell(row=2, column=base_col + 1, value=int(year))
        ws.cell(row=3, column=base_col, value="Row Labels")
        ws.cell(row=3, column=base_col + 1, value="Sum of Cost")

        grand = 0.0
        r = 4
        for cat in sorted_categories:
            value = round(category_month_totals[cat].get(yyyy_mm, 0.0), 2)
            if value == 0:
                continue
            ws.cell(row=r, column=base_col, value=cat)
            ws.cell(row=r, column=base_col + 1, value=value)
            grand += value
            r += 1
        ws.cell(row=r, column=base_col, value="Grand Total")
        ws.cell(row=r, column=base_col + 1, value=round(grand, 2))


def _write_resource_data_sheet(wb, months, data):
    """Hidden _ResourceData sheet in the format the dashboard engine expects:
    col A = Subscription, col B = Resource Group, col C = Resource, then one
    column per month (YYYY-MM), one row per (subscription, resource group).
    Each subscription keeps its RG_TOP_N largest resource groups; the remainder
    roll into a single 'All other resource groups (N)' line."""
    ws = wb.create_sheet("_ResourceData")
    ws.sheet_state = "hidden"

    headers = ["Subscription", "Resource Group", "Resource"] + months
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="E7EEF2")

    sub_rg_month_totals = data["sub_rg_month_totals"]
    r = 2
    for subscription in sorted(sub_rg_month_totals.keys()):
        rg_map = sub_rg_month_totals[subscription]
        rg_totals = {rg: sum(mv.values()) for rg, mv in rg_map.items()}
        ordered = sorted(rg_totals.keys(), key=lambda rg: rg_totals[rg], reverse=True)
        top = ordered[:RG_TOP_N]
        rest = ordered[RG_TOP_N:]

        for rg in top:
            ws.cell(row=r, column=1, value=subscription)
            ws.cell(row=r, column=2, value=rg)
            ws.cell(row=r, column=3, value="")
            for idx, yyyy_mm in enumerate(months, 4):
                ws.cell(row=r, column=idx, value=round(rg_map[rg].get(yyyy_mm, 0.0), 2))
            r += 1

        if rest:
            rollup = defaultdict(float)
            for rg in rest:
                for yyyy_mm, v in rg_map[rg].items():
                    rollup[yyyy_mm] += v
            ws.cell(row=r, column=1, value=subscription)
            ws.cell(row=r, column=2, value="All other resource groups (" + str(len(rest)) + ")")
            ws.cell(row=r, column=3, value="")
            for idx, yyyy_mm in enumerate(months, 4):
                ws.cell(row=r, column=idx, value=round(rollup.get(yyyy_mm, 0.0), 2))
            r += 1

    note_col = len(headers) + 2
    ws.cell(row=1, column=note_col, value="Other Category Contents").font = Font(bold=True)
    other_services = data["other_services"]
    if other_services:
        for i, service in enumerate(other_services, start=2):
            ws.cell(row=i, column=note_col, value=service)
    else:
        ws.cell(row=2, column=note_col, value="(none)")


def _print_summary(data):
    months = data["months"]
    dropped = data["dropped_months"]
    category_month_totals = data["category_month_totals"]
    other_services = data["other_services"]

    print("Month columns kept     :", months)
    print("Month columns dropped  :", dropped if dropped else "(none)")
    print("Resource-level detail  :", "yes (Sub -> Resource Group)" if data["has_resource_col"] else "no (Account Name only)")
    print("-" * 72)
    print("RECONCILIATION - total by kept month:")
    grand_total = 0.0
    for m in months:
        month_total = sum(vals.get(m, 0.0) for vals in category_month_totals.values())
        grand_total += month_total
        print(f"  {m}: ${month_total:,.2f}")
    print(f"  GRAND TOTAL: ${grand_total:,.2f}")
    print("-" * 72)
    print("Per-category totals, descending:")
    category_totals = {cat: sum(vals.values()) for cat, vals in category_month_totals.items()}
    for cat, total in sorted(category_totals.items(), key=lambda kv: kv[1], reverse=True):
        print(f"  {cat:30} ${total:,.2f}")
    print("-" * 72)
    print(f"Other Category Contents ({len(other_services)}):")
    if other_services:
        for service in other_services:
            print(f"  - {service}")
    else:
        print("  (none)")


def convert_vantage_to_pivot(input_path, output_path, include_current_month=True):
    """Library entry point mirroring main(). Callable by the Azure Function.

    Converts a Vantage cost CSV export into the toolkit pivot XLSX shape
    (Pivot sheet + hidden _ResourceData with a real Subscription -> Resource
    Group hierarchy when the detailed export includes a Resource column) that
    build_tam_dashboard consumes.

    Args:
        input_path:          Path (or str) to the Vantage cost CSV.
        output_path:         Path (or str) where the pivot XLSX is saved.
        include_current_month: If True (default for the Web App), keep every
                             month present in the file. If False, drop the
                             newest month as a partial in-progress month.

    Returns:
        dict: months, dropped_months, category_count, grand_total, output_path.

    Raises:
        FileNotFoundError: if the input file is missing.
        ValueError:        if no data rows / required columns are found.
    """
    in_path = Path(input_path)
    out_path = Path(output_path)
    if not in_path.exists():
        raise FileNotFoundError(f"Input file not found: {in_path}")

    data = parse_vantage_cost(in_path, include_current_month=include_current_month)

    wb = Workbook()
    _write_pivot_sheet(wb, data["months"], data["category_month_totals"])
    _write_resource_data_sheet(wb, data["months"], data)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)

    grand_total = round(sum(
        sum(mv.get(mk, 0.0) for mk in data["months"])
        for mv in data["category_month_totals"].values()
    ), 2)
    return {
        "months": data["months"],
        "dropped_months": data["dropped_months"],
        "category_count": len(data["category_month_totals"]),
        "grand_total": grand_total,
        "output_path": out_path,
    }


def main():
    parser = argparse.ArgumentParser(description="Convert Vantage cost export to dashboard pivot XLSX")
    parser.add_argument("--input", required=True, help="Path to Vantage cost CSV export")
    parser.add_argument("--output", required=True, help="Path to write pivot XLSX")
    parser.add_argument("--drop-current-month", action="store_true",
                        help="Drop the newest month (use only if the export includes a partial, in-progress month)")
    args = parser.parse_args()

    in_path = Path(args.input)
    out_path = Path(args.output)
    if not in_path.exists():
        print(f"ERROR: input file not found: {in_path}")
        sys.exit(1)

    try:
        data = parse_vantage_cost(in_path, include_current_month=not args.drop_current_month)
    except Exception as e:
        print(f"ERROR: {e}")
        sys.exit(1)

    wb = Workbook()
    _write_pivot_sheet(wb, data["months"], data["category_month_totals"])
    _write_resource_data_sheet(wb, data["months"], data)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)

    _print_summary(data)
    print(f"Saved: {out_path}")


if __name__ == "__main__":
    main()
