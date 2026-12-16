"""
retirements.py
Azure TAM Cost Dashboard Toolkit - Service Retirements (standalone)

Reads the Azure Service Retirements export and produces a customer ready
Service Retirements XLSX for the cadence call. Each row represents a
retirement category with a count of affected resources.

Self contained. Does NOT modify build_tam_dashboard, optimization, or
reservations.

Usage:
    py retirements.py --retirements "Data\\SchumanCheese_Retirements.csv" --customer "Schuman Cheese"
"""

from __future__ import annotations

import sys
import argparse
import csv
from pathlib import Path
from datetime import datetime, date
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


# Column candidates (case insensitive). First match wins.
SERVICE_COLUMNS  = ["Service Name", "Service", "ServiceName"]
FEATURE_COLUMNS  = ["Retiring Feature", "Feature", "Retirement"]
DATE_COLUMNS     = ["Retirement Date", "Date"]
ACTION_COLUMNS   = ["Actions", "Action", "URL", "Link"]
COUNT_COLUMNS    = ["# Resources", "Resources", "Resource Count", "Count"]

# Urgency thresholds (days from today)
URGENT_DAYS  = 90    # < 90 days = red
WARNING_DAYS = 180   # < 180 days = orange

# Tab name mapping for detail sheets. Excel has a 31-char tab name limit.
# Retiring Feature → short tab name.
RETIREMENT_TAB_NAMES = {
    "D, Ds, Dv2, Dsv2 and Ls series":                  "D-Ls Series Retirement",
    "LSv2, G, GS, F, FS, Fsv2, B, Av2 - Series":       "LSv2-Av2 Series Retirement",
    "Basic SKU":                                        "Basic Public IPs",
    "Basic Load Balancer":                              "Basic LB Retirement",
    "Legacy Blob and General-Purpose v1 storage accounts": "GPv1 Storage Retirement",
    "Support for TLS 1.0 and 1.1":                     "TLS 1.0-1.1 Retirement",
    "NSG Flow Logs":                                    "NSG Flow Logs Retirement",
    "Operating System (OS) Disks on Standard HDD":     "HDD OS Disks Retirement",
    "Dependency Agent and VM Insights Map":            "VM Insights Retirement",
}


def _tab_name_for(retiring_feature):
    """Map a retiring feature to a short tab name (31 char max)."""
    if not retiring_feature:
        return "Retirement Detail"
    mapped = RETIREMENT_TAB_NAMES.get(retiring_feature.strip())
    if mapped:
        return mapped[:31]
    # Fallback: use first 28 chars of the feature name + " Rt"
    short = retiring_feature.strip()[:28]
    return f"{short} Rt"[:31]


# Detail CSV column candidates
DETAIL_TYPE_COLUMNS         = ["Type", "Resource Type"]
DETAIL_FEATURE_COLUMNS      = ["Retiring Feature", "Feature"]
DETAIL_DATE_COLUMNS         = ["Retirement Date", "Date"]
DETAIL_RG_COLUMNS           = ["Resource Group", "ResourceGroup"]
DETAIL_LOCATION_COLUMNS     = ["Location", "Region"]
DETAIL_RESOURCE_COLUMNS     = ["Resource Name", "Resource", "ResourceId"]
DETAIL_SUBSCRIPTION_COLUMNS = ["Subscription Name", "Subscription"]
DETAIL_ACTION_COLUMNS       = ["Action", "URL", "Actions"]


DEFAULT_STYLE = {
    "FONT_NAME": "Aptos",
    "TITLE_BANNER_FILL": "0F2744",
    "HEADER_FILL": "1F4E5F",
    "ACCENT_FILL": "E7EEF2",
    "URGENT_COLOR": "C00000",
    "WARNING_COLOR": "E97132",
    "NORMAL_COLOR": "000000",
}


def _style_from_config(config):
    style = dict(DEFAULT_STYLE)
    if config:
        for k in DEFAULT_STYLE:
            if k in config:
                style[k] = config[k]
    return style


def _find_column(fieldnames, candidates):
    if not fieldnames:
        return None
    lookup = {f.lower().strip(): f for f in fieldnames if f}
    for cand in candidates:
        actual = lookup.get(cand.lower().strip())
        if actual:
            return actual
    return None


def _parse_int(value):
    if value is None:
        return 0
    s = str(value).strip().replace(",", "")
    if not s:
        return 0
    try:
        return int(float(s))
    except ValueError:
        return 0


def _parse_date(value):
    if value is None:
        return None
    s = str(value).strip()
    if not s:
        return None
    # Try common formats: 2025-09-30, 09/30/2025, Sep 30 2025
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%b %d %Y", "%B %d %Y", "%m/%d/%y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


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


def parse_retirements(csv_path):
    """Parse the Service Retirements export. Returns list of dicts."""
    fieldnames, rows = _load_rows(csv_path)
    if not rows:
        return [], "(empty file)"

    service_col = _find_column(fieldnames, SERVICE_COLUMNS)
    feature_col = _find_column(fieldnames, FEATURE_COLUMNS)
    date_col    = _find_column(fieldnames, DATE_COLUMNS)
    action_col  = _find_column(fieldnames, ACTION_COLUMNS)
    count_col   = _find_column(fieldnames, COUNT_COLUMNS)

    if not service_col or not date_col:
        missing = []
        if not service_col:
            missing.append("Service Name")
        if not date_col:
            missing.append("Retirement Date")
        return [], f"Missing columns: {', '.join(missing)}. Headers: {fieldnames}"

    today = date.today()
    items = []
    for row in rows:
        service = (row.get(service_col) or "").strip()
        if not service:
            continue
        feature = (row.get(feature_col) or "").strip() if feature_col else ""
        retire_date = _parse_date(row.get(date_col))
        action = (row.get(action_col) or "").strip() if action_col else ""
        count = _parse_int(row.get(count_col)) if count_col else 0

        if retire_date:
            days_until = (retire_date - today).days
        else:
            days_until = None

        # Status flag
        if days_until is None:
            status = "Unknown"
            urgency = "normal"
        elif days_until < 0:
            status = "Date passed"
            urgency = "urgent"
        elif days_until < URGENT_DAYS:
            status = f"< {URGENT_DAYS} days"
            urgency = "urgent"
        elif days_until < WARNING_DAYS:
            status = f"< {WARNING_DAYS} days"
            urgency = "warning"
        else:
            status = "> 180 days"
            urgency = "normal"

        items.append({
            "service": service,
            "feature": feature,
            "retirement_date": retire_date,
            "days_until": days_until,
            "status": status,
            "urgency": urgency,
            "count": count,
            "action": action,
        })

    return items, ""

def parse_retirements_detail(csv_path):
    """
    Parse the combined Retirements Detail CSV export from Azure Portal.
    Returns a dict: retiring_feature -> list of resource dicts.
    """
    fieldnames, rows = _load_rows(csv_path)
    if not rows:
        return {}, "(empty file)"

    type_col    = _find_column(fieldnames, DETAIL_TYPE_COLUMNS)
    feature_col = _find_column(fieldnames, DETAIL_FEATURE_COLUMNS)
    date_col    = _find_column(fieldnames, DETAIL_DATE_COLUMNS)
    rg_col      = _find_column(fieldnames, DETAIL_RG_COLUMNS)
    loc_col     = _find_column(fieldnames, DETAIL_LOCATION_COLUMNS)
    res_col     = _find_column(fieldnames, DETAIL_RESOURCE_COLUMNS)
    sub_col     = _find_column(fieldnames, DETAIL_SUBSCRIPTION_COLUMNS)
    action_col  = _find_column(fieldnames, DETAIL_ACTION_COLUMNS)

    if not feature_col or not res_col:
        missing = []
        if not feature_col:
            missing.append("Retiring Feature")
        if not res_col:
            missing.append("Resource Name")
        return {}, f"Missing columns: {', '.join(missing)}. Headers: {fieldnames}"

    today = date.today()
    groups = defaultdict(list)

    for row in rows:
        feature = (row.get(feature_col) or "").strip()
        raw_resource = (row.get(res_col) or "").strip()
        if not feature or not raw_resource:
            continue

        # Resource Name column often has full Azure resource ID.
        # Extract just the short name (last segment after last slash).
        short_name = raw_resource.rsplit("/", 1)[-1] if "/" in raw_resource else raw_resource

        rtype   = (row.get(type_col) or "").strip() if type_col else ""
        retire_date = _parse_date(row.get(date_col)) if date_col else None
        rg      = (row.get(rg_col) or "").strip() if rg_col else ""
        loc     = (row.get(loc_col) or "").strip() if loc_col else ""
        sub     = (row.get(sub_col) or "").strip() if sub_col else ""
        action  = (row.get(action_col) or "").strip() if action_col else ""

        days_until = (retire_date - today).days if retire_date else None

        groups[feature].append({
            "type": rtype,
            "feature": feature,
            "retirement_date": retire_date,
            "days_until": days_until,
            "resource_group": rg,
            "location": loc,
            "resource_name": short_name,
            "full_resource_id": raw_resource,
            "subscription": sub,
            "action": action,
        })

    return dict(groups), ""

def _classify_summary(items):
    """Compute summary counts for the callout at the top."""
    past_due_items = [i for i in items if i["days_until"] is not None and i["days_until"] < 0]
    urgent_items = [i for i in items
                    if i["days_until"] is not None
                    and 0 <= i["days_until"] < URGENT_DAYS]
    warning_items = [i for i in items
                     if i["days_until"] is not None
                     and URGENT_DAYS <= i["days_until"] < WARNING_DAYS]

    past_due_count = len(past_due_items)
    past_due_resources = sum(i["count"] for i in past_due_items)
    urgent_count = len(urgent_items)
    urgent_resources = sum(i["count"] for i in urgent_items)
    warning_count = len(warning_items)
    warning_resources = sum(i["count"] for i in warning_items)

    return {
        "past_due_count": past_due_count,
        "past_due_resources": past_due_resources,
        "urgent_count": urgent_count,
        "urgent_resources": urgent_resources,
        "warning_count": warning_count,
        "warning_resources": warning_resources,
    }


def _build_callout_text(summary):
    parts = []
    if summary["past_due_count"] > 0:
        parts.append(f"{summary['past_due_count']} retirement(s) with the date passed "
                     f"({summary['past_due_resources']} resources affected)")
    if summary["urgent_count"] > 0:
        parts.append(f"{summary['urgent_count']} upcoming in 90 days "
                     f"({summary['urgent_resources']} resources)")
    if summary["warning_count"] > 0:
        parts.append(f"{summary['warning_count']} upcoming in 180 days "
                     f"({summary['warning_resources']} resources)")
    if not parts:
        return "No urgent retirements in the next 180 days."
    return ".  ".join(parts) + "."


def _write_retirements_to_sheet(ws, customer_name, report_date,
                                source_filename, items, summary, style):
    FN = style["FONT_NAME"]

    title_font = Font(name=FN, size=16, bold=True, color="FFFFFF")
    title_fill = PatternFill("solid", fgColor=style["TITLE_BANNER_FILL"])
    subtitle_font = Font(name=FN, size=10, italic=True, color="0F2744")
    callout_font = Font(name=FN, size=11, bold=True, color="000000")
    callout_fill = PatternFill("solid", fgColor=style["ACCENT_FILL"])
    header_font = Font(name=FN, size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor=style["HEADER_FILL"])
    normal_font = Font(name=FN, size=11, color=style["NORMAL_COLOR"])
    urgent_font = Font(name=FN, size=11, color=style["URGENT_COLOR"], bold=True)
    warning_font = Font(name=FN, size=11, color=style["WARNING_COLOR"], bold=True)
    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    right = Alignment(horizontal="right", vertical="center")
    thin = Side(border_style="thin", color="D5DDE3")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Row 1: Title
    ws.merge_cells("A1:G1")
    c = ws["A1"]
    c.value = f"{customer_name} - Service Retirements"
    c.font = title_font
    c.fill = title_fill
    c.alignment = center
    ws.row_dimensions[1].height = 32

    # Row 2: Subtitle
    ws.merge_cells("A2:G2")
    c = ws["A2"]
    c.value = f"Report date: {report_date}    |    Source: {source_filename}"
    c.font = subtitle_font
    c.fill = PatternFill("solid", fgColor=style["ACCENT_FILL"])
    c.alignment = center
    ws.row_dimensions[2].height = 18

    # Row 4: Summary callout
    ws.merge_cells("A4:G4")
    c = ws["A4"]
    c.value = _build_callout_text(summary)
    c.font = callout_font
    c.fill = callout_fill
    c.alignment = left
    ws.row_dimensions[4].height = 22

    # Row 6: Headers
    headers = ["Service Name", "Retiring Feature", "Retirement Date",
               "Days Until", "Status", "# Resources", "Actions"]
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=6, column=i, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center
        c.border = box
    ws.row_dimensions[6].height = 22

    # Sort: retirement date ascending (None at end), past due first
    items_sorted = sorted(items, key=lambda x: (
        x["retirement_date"] if x["retirement_date"] else date.max
    ))

    # Data rows
    r = 7
    for item in items_sorted:
        # Pick font based on urgency
        if item["urgency"] == "urgent":
            row_font = urgent_font
        elif item["urgency"] == "warning":
            row_font = warning_font
        else:
            row_font = normal_font

        ws.cell(row=r, column=1, value=item["service"]).font = row_font
        ws.cell(row=r, column=1).alignment = left
        ws.cell(row=r, column=2, value=item["feature"]).font = row_font
        ws.cell(row=r, column=2).alignment = left
        date_str = (item["retirement_date"].strftime("%Y-%m-%d")
                    if item["retirement_date"] else "(unknown)")
        ws.cell(row=r, column=3, value=date_str).font = row_font
        ws.cell(row=r, column=3).alignment = center
        days_str = str(item["days_until"]) if item["days_until"] is not None else "?"
        ws.cell(row=r, column=4, value=days_str).font = row_font
        ws.cell(row=r, column=4).alignment = center
        ws.cell(row=r, column=5, value=item["status"]).font = row_font
        ws.cell(row=r, column=5).alignment = center
        ws.cell(row=r, column=6, value=item["count"]).font = row_font
        ws.cell(row=r, column=6).alignment = center
        ws.cell(row=r, column=7, value=item["action"]).font = row_font
        ws.cell(row=r, column=7).alignment = left

        for col in range(1, 8):
            ws.cell(row=r, column=col).border = box
        r += 1

    # Column widths
    ws.column_dimensions["A"].width = 22  # Service
    ws.column_dimensions["B"].width = 38  # Feature
    ws.column_dimensions["C"].width = 14  # Date
    ws.column_dimensions["D"].width = 10  # Days Until
    ws.column_dimensions["E"].width = 16  # Status
    ws.column_dimensions["F"].width = 12  # # Resources
    ws.column_dimensions["G"].width = 80  # Actions

    ws.sheet_view.showGridLines = False


def _print_terminal_summary(customer_name, items, summary, source_path):
    print()
    print("=" * 84)
    print(f"Service Retirements - {customer_name}")
    print(f"Report date : {datetime.now().strftime('%B %d, %Y')}")
    print(f"Source      : {source_path}")
    print("=" * 84)
    print(_build_callout_text(summary))
    print("-" * 84)
    print(f"{'Service':22} {'Feature':38} {'Date':12} {'Days':>6} {'Count':>6}")
    print("-" * 84)
    items_sorted = sorted(items, key=lambda x: (
        x["retirement_date"] if x["retirement_date"] else date.max
    ))
    for item in items_sorted:
        date_str = (item["retirement_date"].strftime("%Y-%m-%d")
                    if item["retirement_date"] else "unknown")
        days = str(item["days_until"]) if item["days_until"] is not None else "?"
        marker = "  "
        if item["urgency"] == "urgent":
            marker = "!!"
        elif item["urgency"] == "warning":
            marker = "! "
        print(f"{marker}{item['service']:20} {item['feature'][:38]:38} "
              f"{date_str:12} {days:>6} {item['count']:>6}")
    print("=" * 84)


def _write_standalone_xlsx(customer_name, items, summary, source_path):
    source_path = Path(source_path)
    output_dir = source_path.parent.parent / "Output"
    output_dir.mkdir(parents=True, exist_ok=True)
    safe_customer = customer_name.replace("/", "_").replace("\\", "_")
    out_path = output_dir / f"{safe_customer} - Service Retirements.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "Service Retirements"

    style = _style_from_config(None)
    report_date = datetime.now().strftime("%B %d, %Y")

    _write_retirements_to_sheet(
        ws=ws,
        customer_name=customer_name,
        report_date=report_date,
        source_filename=source_path.name,
        items=items,
        summary=summary,
        style=style,
    )
    wb.save(out_path)
    return out_path

def _write_detail_to_sheet(ws, customer_name, feature, resources, style):
    """Write one retirement detail tab. resources = list of resource dicts."""
    FN = style["FONT_NAME"]

    title_font = Font(name=FN, size=16, bold=True, color="FFFFFF")
    title_fill = PatternFill("solid", fgColor=style["TITLE_BANNER_FILL"])
    subtitle_font = Font(name=FN, size=10, italic=True, color="0F2744")
    header_font = Font(name=FN, size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor=style["HEADER_FILL"])
    normal_font = Font(name=FN, size=11, color=style["NORMAL_COLOR"])
    urgent_font = Font(name=FN, size=11, color=style["URGENT_COLOR"], bold=True)
    warning_font = Font(name=FN, size=11, color=style["WARNING_COLOR"], bold=True)
    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin = Side(border_style="thin", color="D5DDE3")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    # All rows in this tab share the same retirement date
    first_res = resources[0] if resources else None
    retire_date = first_res.get("retirement_date") if first_res else None
    days_until = first_res.get("days_until") if first_res else None

    if days_until is None:
        row_font = normal_font
    elif days_until < 0:
        row_font = urgent_font
    elif days_until < URGENT_DAYS:
        row_font = urgent_font
    elif days_until < WARNING_DAYS:
        row_font = warning_font
    else:
        row_font = normal_font

    date_str = retire_date.strftime("%Y-%m-%d") if retire_date else "unknown"
    if days_until is not None and days_until < 0:
        date_str = f"{date_str} (date passed)"
    days_str = str(days_until) if days_until is not None else "?"

    # Row 1: Title
    ws.merge_cells("A1:H1")
    c = ws["A1"]
    c.value = f"{customer_name} - {feature}"
    c.font = title_font
    c.fill = title_fill
    c.alignment = center
    ws.row_dimensions[1].height = 32

    # Row 2: Subtitle with date and count
    ws.merge_cells("A2:H2")
    c = ws["A2"]
    c.value = (f"Retirement Date: {date_str}    |    "
               f"Days Until: {days_str}    |    "
               f"Affected Resources: {len(resources)}")
    c.font = subtitle_font
    c.fill = PatternFill("solid", fgColor=style["ACCENT_FILL"])
    c.alignment = center
    ws.row_dimensions[2].height = 18

    # Row 4: Column headers
    headers = ["Type", "Subscription", "Resource Group", "Location",
               "Resource Name", "Retirement Date", "Days Until", "Action"]
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=4, column=i, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center
        c.border = box
    ws.row_dimensions[4].height = 22

    # Sort resources by name ascending
    resources_sorted = sorted(resources, key=lambda r: r.get("resource_name", ""))

    r = 5
    for res in resources_sorted:
        ws.cell(row=r, column=1, value=res.get("type", "")).font = row_font
        ws.cell(row=r, column=1).alignment = left
        ws.cell(row=r, column=2, value=res.get("subscription", "")).font = row_font
        ws.cell(row=r, column=2).alignment = left
        ws.cell(row=r, column=3, value=res.get("resource_group", "")).font = row_font
        ws.cell(row=r, column=3).alignment = left
        ws.cell(row=r, column=4, value=res.get("location", "")).font = row_font
        ws.cell(row=r, column=4).alignment = center
        ws.cell(row=r, column=5, value=res.get("resource_name", "")).font = row_font
        ws.cell(row=r, column=5).alignment = left
        d = res.get("retirement_date")
        d_str = d.strftime("%Y-%m-%d") if d else ""
        ws.cell(row=r, column=6, value=d_str).font = row_font
        ws.cell(row=r, column=6).alignment = center
        du = res.get("days_until")
        du_str = "Date passed" if du is not None and du < 0 else (str(du) if du is not None else "")
        ws.cell(row=r, column=7, value=du_str).font = row_font
        ws.cell(row=r, column=7).alignment = center
        ws.cell(row=r, column=8, value=res.get("action", "")).font = row_font
        ws.cell(row=r, column=8).alignment = left

        for col in range(1, 9):
            ws.cell(row=r, column=col).border = box
        r += 1

    # Column widths
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 30
    ws.column_dimensions["F"].width = 14
    ws.column_dimensions["G"].width = 14
    ws.column_dimensions["H"].width = 60

    ws.sheet_view.showGridLines = False


def add_retirements_detail_sheets(wb, customer_name, detail_csv_path,
                                   position=None, config=None):
    """
    Add one detail tab per unique retirement type from the detail CSV.
    Sorted by retirement date ascending (past-due first).
    Returns list of worksheet objects added, or empty list if file missing.
    """
    if not detail_csv_path:
        return []

    csv_path = Path(detail_csv_path)
    if not csv_path.exists():
        return []

    groups, err = parse_retirements_detail(csv_path)
    if err or not groups:
        print(f"  WARN: Retirements Detail sheets skipped. {err or 'No items.'}")
        return []

    style = _style_from_config(config)

    # Sort retirement types by retirement date ascending
    def _sort_key(feature):
        resources = groups[feature]
        if resources:
            d = resources[0].get("retirement_date")
            return d if d else date.max
        return date.max
    sorted_features = sorted(groups.keys(), key=_sort_key)

    added_sheets = []
    insert_at = position

    for feature in sorted_features:
        tab_title = _tab_name_for(feature)

        # Handle duplicate tab names by appending a number
        original_title = tab_title
        n = 2
        while tab_title in wb.sheetnames:
            suffix = f" ({n})"
            tab_title = (original_title[:31 - len(suffix)]) + suffix
            n += 1

        if insert_at is None:
            ws = wb.create_sheet(title=tab_title)
        else:
            ws = wb.create_sheet(title=tab_title, index=insert_at)
            insert_at += 1

        _write_detail_to_sheet(ws, customer_name, feature, groups[feature], style)
        added_sheets.append(ws)

    return added_sheets


def add_retirements_sheet(wb, customer_name, retirements_csv_path,
                          position=None, config=None,
                          sheet_title="Service Retirements"):
    """Add a Service Retirements sheet to an existing openpyxl Workbook."""
    if not retirements_csv_path:
        return None

    csv_path = Path(retirements_csv_path)
    if not csv_path.exists():
        return None

    items, err = parse_retirements(csv_path)
    if err or not items:
        print(f"  WARN: Service Retirements sheet skipped. {err or 'No items.'}")
        return None

    summary = _classify_summary(items)
    style = _style_from_config(config)
    report_date = datetime.now().strftime("%B %d, %Y")

    if sheet_title in wb.sheetnames:
        del wb[sheet_title]

    if position is None:
        ws = wb.create_sheet(title=sheet_title)
    else:
        ws = wb.create_sheet(title=sheet_title, index=position)

    _write_retirements_to_sheet(
        ws=ws,
        customer_name=customer_name,
        report_date=report_date,
        source_filename=csv_path.name,
        items=items,
        summary=summary,
        style=style,
    )
    return ws


def main():
    parser = argparse.ArgumentParser(description="Azure Service Retirements")
    parser.add_argument("--retirements", required=True,
                        help="Path to Service Retirements CSV")
    parser.add_argument("--detail", required=False, default=None,
                        help="Optional path to Retirements Detail CSV for per-retirement tabs")
    parser.add_argument("--customer", required=True,
                        help="Customer display name")
    args = parser.parse_args()

    src_path = Path(args.retirements)
    if not src_path.exists():
        print(f"File not found: {src_path}")
        sys.exit(1)

    items, err = parse_retirements(src_path)
    if err:
        print(f"ERROR: {err}")
        sys.exit(1)
    if not items:
        print("No retirements found in file.")
        sys.exit(1)

    summary = _classify_summary(items)
    _print_terminal_summary(args.customer, items, summary, src_path)
     # If --detail was provided, print per-retirement breakdown to terminal
    if args.detail:
        detail_path = Path(args.detail)
        if not detail_path.exists():
            print(f"WARN: --detail file not found: {detail_path}")
        else:
            groups, err = parse_retirements_detail(detail_path)
            if err:
                print(f"WARN: --detail parse error: {err}")
            elif groups:
                print()
                print(f"Detail sheets: {len(groups)} retirement types found in {detail_path.name}")
                for feature in sorted(groups.keys(),
                                       key=lambda f: groups[f][0].get("retirement_date") or date.max):
                    print(f"  - {_tab_name_for(feature):32}  {len(groups[feature]):>3} resources")
    out_path = _write_standalone_xlsx(args.customer, items, summary, src_path)
    print(f"Saved: {out_path}")
    print()


if __name__ == "__main__":
    main()