"""
simple_recommendations.py
Azure TAM Cost Dashboard Toolkit - Simple Reservation Recommendations

Handles Azure Advisor cost recommendations that follow a "simple" shape:
one row per recommendation, with annual savings, currency, and a
recommendation description. NO VM matching, NO existing reservation
cross-check, NO inventory join.

Covers these recommendation types from one Advisor CSV export:
  Savings Plans
  Fabric Reservations
  SQL Reservations
  App Service Reservations
  Redis Reservations

Each type becomes its own tab. Tab only appears if that type has rows.

Columns shown in each tab: Subscription, Recommendation, Annual Savings.
Resource Name / Resource ID are NOT shown to avoid leaking customer
infrastructure detail in shared documents.

Two ways to use this file:

  Standalone CLI:
    py simple_recommendations.py --advisor "Data\\Schuman_Advisor.csv" --customer "Schuman Cheese"
    py simple_recommendations.py --advisor "Data\\Schuman_Advisor.csv" --customer "Schuman Cheese" --types "Savings Plans,Fabric Reservations"

  Imported by build_tam_dashboard:
    from simple_recommendations import add_simple_recommendations_sheets
    add_simple_recommendations_sheets(wb, customer_name, advisor_csv_path,
                                      position=5, config=CONFIG)

Self contained. Does NOT import from or modify build_tam_dashboard,
optimization, reservations, or retirements.
"""

from __future__ import annotations

import sys
import re
import csv
import argparse
from pathlib import Path
from datetime import datetime
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


CATEGORY_PATTERNS = [
    ("savings plan",          "Savings Plans"),
    ("sql paas",              "SQL Reservations"),
    ("app service reserved",  "App Service Reservations"),
    ("redis",                 "Redis Reservations"),
    ("fabric",                "Fabric Reservations"),
]

SUPPORTED_CATEGORIES = [
    "Savings Plans",
    "Fabric Reservations",
    "SQL Reservations",
    "App Service Reservations",
    "Redis Reservations",
]

# Types offered as individual choices in the wizard. Anything else Advisor
# names falls under OTHER_TYPES, so it can be excluded as one group.
CHOOSABLE_TYPES = [
    "Savings Plans",
    "SQL Reservations",
    "App Service Reservations",
    "Storage Reservations",
    "Cosmos DB Reservations",
    "Redis Reservations",
    "Fabric Reservations",
]
OTHER_TYPES = "Other reservation types"
_NAMED_TYPES = set(CHOOSABLE_TYPES) | {"VM Reservations"}

SKU_COLUMNS = ["Sku", "SKU", "Recommended SKU", "Target Sku"]

# Per-recommendation drill-in exports (one CSV per Advisor cost
# recommendation) carry the detail the top-level summary export omits.
# Each entry: (display header, candidate source column names).
DETAIL_COLUMNS = [
    ("SKU", ["Sku", "SKU", "Recommended SKU", "Target Sku"]),
    ("Region", ["Region", "Location", "Recommended Region"]),
    ("Quantity", ["Recommended Quantity", "Quantity", "Recommended quantity"]),
    ("Term", ["Term", "Recommended Term", "Look-back period"]),
    ("Resource Group", ["Resource Group", "ResourceGroup"]),
    ("Resource", ["Resource Name", "Resource", "Instance Name"]),
    ("State", ["State", "Status"]),
]

# A file is treated as a drill-in export when it carries any of these.
DETAIL_MARKER_COLUMNS = ["Sku", "SKU", "Region", "Recommended Quantity",
                         "Recommended action 1"]

# Advisor writes these when a value does not apply. Printing them in a
# customer workbook reads as real data, so they are dropped.
PLACEHOLDER_VALUES = {
    "no resource group", "n/a", "na", "none", "not applicable",
    "not available", "-", "--",
}


def _clean_cell_text(value):
    """Strip Advisor's embedded spreadsheet formulas from free text.

    The drill-in action column ships literal =HYPERLINK("...","Buy a
    reservation") markup. Left in place it clutters the cell, and a value
    beginning with "=" would be evaluated as a formula by Excel.
    """
    v = (value or "").strip()
    if not v:
        return ""
    v = re.sub(r'=HYPERLINK\(\s*"[^"]*"\s*,\s*"([^"]*)"\s*\)', "", v,
               flags=re.IGNORECASE)
    v = re.sub(r"\s{2,}", " ", v).strip(" ,;")
    if v.startswith(("=", "+", "@")) or (v.startswith("-") and len(v) > 1
                                         and not v[1].isdigit()):
        v = "'" + v
    return v


def _is_placeholder(value):
    v = (value or "").strip()
    if not v or v.lower() in PLACEHOLDER_VALUES:
        return True
    # A bare GUID is Advisor echoing the subscription id, not a resource.
    if re.fullmatch(r"[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}"
                    r"-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}", v):
        return True
    return False


# Advisor reports savings on two different bases. Retail figures are the
# larger list-price number; cost figures are net of existing discounts.
# They must never be silently added together in a customer total.
RETAIL_SAVINGS_COLUMNS = {
    "Potential Annual Retail Cost Savings",
    "Potential Annual Retail Savings",
}
RECO_COLUMNS = [
    "Recommendation",
    "Short Description",
    "Recommendation Title",
    "Recommended action 1",
    "Recommended action 2",
    "Problem",
    "Description",
]
SAVINGS_COLUMNS = [
    "Potential Annual Cost Savings",
    "Potential Annual Retail Savings",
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
SUBSCRIPTION_COLUMNS = [
    "Subscription Name",
    "Subscription",
]

DEFAULT_STYLE = {
    "FONT_NAME": "Aptos",
    "TITLE_BANNER_FILL": "0F2744",
    "HEADER_FILL": "1F4E5F",
    "ACCENT_FILL": "E7EEF2",
    "GREY_FILL": "F6F8FA",
    "CURRENCY_FMT": '"$"#,##0.00',
}


def _style_from_config(config):
    style = dict(DEFAULT_STYLE)
    if not config:
        return style
    for key in DEFAULT_STYLE:
        value = config.get(key)
        if value:
            style[key] = value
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


# One classifier, shared with the Optimization tab. A second copy here is
# what previously let the summary tab and these detail tabs disagree: a
# Blob storage reservation was named correctly on Optimization but matched
# nothing here, so no Storage Reservations tab was ever built.
try:
    from optimization import classify_recommendation as _shared_classify
    from optimization import is_commitment_category as _is_commitment
    from optimization import STATE_COLUMNS as _STATE_COLUMNS
    from optimization import _is_active_row as _shared_is_active
    _SHARED_OK = True
except Exception:  # pragma: no cover - optimization.py should sit alongside
    _SHARED_OK = False
    _STATE_COLUMNS = ["State", "Recommendation State", "Status"]

    def _shared_is_active(row, state_col):
        if not state_col:
            return True
        return (row.get(state_col) or "").strip().lower() in ("active", "")


def _classify(text, sku=None):
    """Return a commitment category, or None when the row is not one."""
    if _SHARED_OK:
        bucket = _shared_classify(text, sku)
        return bucket if _is_commitment(bucket) else None
    # Fallback keeps this module usable standalone.
    if not text:
        return None
    t = text.lower()
    for pattern, bucket in CATEGORY_PATTERNS:
        if pattern in t:
            return bucket
    return None


def _is_commitment_name(name):
    return bool(name) and (name.endswith("Reservations") or name == "Savings Plans")


def _clean_subscription(value):
    """Strip trailing GUID in parentheses from a subscription label.

    Azure Advisor exports the Subscription Name column as
    'My Sub Name (xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx)'. We only want
    the human readable name. Do NOT show the GUID in customer reports.
    """
    if not value:
        return ""
    s = str(value).strip()
    paren = s.rfind("(")
    if paren > 0:
        s = s[:paren].strip()
    return s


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


def _resolve_csv_paths(csv_path):
    """Accept a single CSV, a folder of CSVs, or a list of either.

    Advisor makes you download one CSV per cost recommendation, so a real
    run is usually a folder or a list, not a single file.
    """
    if csv_path is None:
        return []
    candidates = csv_path if isinstance(csv_path, (list, tuple, set)) else [csv_path]
    out = []
    for c in candidates:
        p = Path(c)
        if p.is_dir():
            out.extend(sorted(p.glob("*.csv")))
        elif p.exists():
            out.append(p)
    # Preserve order, drop duplicates.
    seen = set()
    unique = []
    for p in out:
        key = str(p.resolve())
        if key not in seen:
            seen.add(key)
            unique.append(p)
    return unique


def _read_one_advisor_csv(csv_path):
    """Parse one Advisor export into classified records.

    Returns (records, currency_label, is_detail). A "detail" file is a
    per-recommendation drill-in export: it carries SKU/Region/Quantity but
    its Recommendation sentence is generic boilerplate, so the SKU and the
    recommended-action text do the classifying.
    """
    fieldnames, rows = _load_rows(csv_path)

    reco_col = _find_column(fieldnames, RECO_COLUMNS)
    savings_col = _find_column(fieldnames, SAVINGS_COLUMNS)
    currency_col = _find_column(fieldnames, CURRENCY_COLUMNS)
    subscription_col = _find_column(fieldnames, SUBSCRIPTION_COLUMNS)
    sku_col = _find_column(fieldnames, SKU_COLUMNS)
    state_col = _find_column(fieldnames, _STATE_COLUMNS)

    if reco_col is None:
        raise ValueError(
            "Could not find recommendation column in " + str(csv_path) +
            ". Looked for: " + str(RECO_COLUMNS) +
            ". Got headers: " + str(fieldnames)
        )

    is_detail = _find_column(fieldnames, DETAIL_MARKER_COLUMNS) is not None

    action_cols = [c for c in ("Recommended action 1", "Recommended action 2")
                   if c in fieldnames and c != reco_col]

    detail_map = []
    for label, candidates in DETAIL_COLUMNS:
        col = _find_column(fieldnames, candidates)
        if col:
            detail_map.append((label, col))

    currency_label = None
    if currency_col:
        for row in rows:
            v = (row.get(currency_col) or "").strip()
            if v:
                currency_label = v
                break

    records = []
    for row in rows:
        # Completed / postponed / dismissed recommendations are not
        # outstanding savings. Excluded here for the same reason as on the
        # Optimization tab, so the detail tabs and the summary agree.
        if not _shared_is_active(row, state_col):
            continue
        reco_text = (row.get(reco_col) or "").strip()
        action_text = " ".join(
            (row.get(c) or "").strip() for c in action_cols).strip()
        sku_value = (row.get(sku_col) or "").strip() if sku_col else ""
        if not reco_text and not action_text and not sku_value:
            continue

        bucket = _classify((reco_text + " " + action_text).strip(), sku_value)
        if bucket is None:
            continue

        details = {}
        for label, col in detail_map:
            v = (row.get(col) or "").strip()
            if v and not _is_placeholder(v):
                details[label] = _clean_cell_text(v)

        # On drill-in rows the sentence is boilerplate; the action text
        # ("Standard_D4lds_v5 virtual machines in centralus") is what a
        # reader actually wants to see.
        display = reco_text
        if is_detail and action_text:
            display = action_text
        display = _clean_cell_text(display)

        records.append({
            "category": bucket,
            "recommendation": display,
            "savings": _parse_money(row.get(savings_col)) if savings_col else 0.0,
            "subscription": (_clean_subscription(row.get(subscription_col))
                             if subscription_col else ""),
            "details": details,
            "source": Path(csv_path).name,
            "is_detail": is_detail,
            "savings_basis": ("retail" if savings_col in RETAIL_SAVINGS_COLUMNS
                              else "cost"),
        })

    return records, currency_label, is_detail


def _excluded(category, exclude_types):
    return category in exclude_types or (OTHER_TYPES in exclude_types
                                         and category not in _NAMED_TYPES)


def parse_simple_recommendations(csv_path, types_filter=None, exclude_types=None):
    """Parse one or more Advisor exports into per-category records.

    csv_path may be a single CSV, a folder of CSVs, or a list of either -
    Advisor requires a separate download per cost recommendation.
    exclude_types may include OTHER_TYPES to drop every type not in
    CHOOSABLE_TYPES (or VM Reservations).
    """
    paths = _resolve_csv_paths(csv_path)
    if not paths:
        raise ValueError("No Advisor CSV files found at: " + str(csv_path))

    all_records = []
    currency_label = "USD"
    sources = []
    errors = []
    for p in paths:
        try:
            recs, cur, _ = _read_one_advisor_csv(p)
        except ValueError as exc:
            # A stray non-Advisor CSV in the folder must not kill the run.
            errors.append(str(exc))
            continue
        if not recs:
            continue
        all_records.extend(recs)
        sources.append(p.name)
        if cur:
            currency_label = cur

    if not all_records and errors:
        raise ValueError(errors[0])

    # Azure Advisor lists the same recommendation twice when both a summary
    # export and a per-recommendation drill-in are supplied: once as a
    # one-line summary, and again per resource with the SKU and region. Both
    # carry savings, so counting both inflates the customer's total.
    # Where a category has drill-in rows, those replace the summary rows for
    # that category - same recommendations, with the detail attached.
    detail_cats = {r["category"] for r in all_records if r["is_detail"]}
    kept, superseded = [], defaultdict(float)
    for r in all_records:
        if r["category"] in detail_cats and not r["is_detail"]:
            superseded[r["category"]] += r["savings"]
            continue
        kept.append(r)

    # Some drill-in exports omit savings entirely (Advisor reports them only
    # at the summary level). Where that happens the published figure would
    # otherwise be lost, so it is carried onto the category total. It is
    # never divided across rows - any split would be an invented allocation.
    carried = {}
    for cat, amount in superseded.items():
        rows = [r for r in kept if r["category"] == cat]
        if rows and amount and not sum(r["savings"] for r in rows):
            carried[cat] = amount

    discovered = []
    for r in kept:
        if r["category"] not in discovered:
            discovered.append(r["category"])
    ordered = [c for c in SUPPORTED_CATEGORIES if c in discovered]
    ordered += sorted(c for c in discovered if c not in SUPPORTED_CATEGORIES)

    if types_filter is None:
        active = ordered
    else:
        active = [c for c in ordered if c in set(types_filter)]
    if exclude_types:
        active = [c for c in active if not _excluded(c, set(exclude_types))]
    active_set = set(active)

    by_category = defaultdict(list)
    totals = defaultdict(float)
    counts = defaultdict(int)
    for r in kept:
        if r["category"] not in active_set:
            continue
        by_category[r["category"]].append(r)
        totals[r["category"]] += r["savings"]
        counts[r["category"]] += 1
    for cat, amount in carried.items():
        if cat in active_set:
            totals[cat] = amount

    # Advisor reports some exports against retail (list) prices. The tab
    # says so rather than presenting a list-price figure as net savings.
    savings_basis = {}
    for cat, items in by_category.items():
        bases = {i.get("savings_basis", "cost") for i in items}
        savings_basis[cat] = "retail" if bases == {"retail"} else "cost"

    # Column set per category: only the detail columns actually populated.
    detail_headers = {}
    for cat, items in by_category.items():
        present = []
        for label, _ in DETAIL_COLUMNS:
            if any(i["details"].get(label) for i in items):
                present.append(label)
        detail_headers[cat] = present

    return {
        "currency_label": currency_label,
        "active_categories": active,
        "by_category": dict(by_category),
        "totals": dict(totals),
        "counts": dict(counts),
        "detail_headers": detail_headers,
        "savings_basis": savings_basis,
        "carried_totals": carried,
        "sources": sources,
        "warnings": errors,
    }


def _write_category_to_sheet(ws, customer_name, category_name, report_date,
                             source_filename, items, total_savings,
                             currency_label, style, detail_headers=None,
                             savings_basis="cost", carried_total=None):
    FN = style["FONT_NAME"]
    CURR = style["CURRENCY_FMT"]

    fill_dark = PatternFill("solid", fgColor=style["TITLE_BANNER_FILL"])
    fill_header = PatternFill("solid", fgColor=style["HEADER_FILL"])
    fill_light = PatternFill("solid", fgColor=style["ACCENT_FILL"])
    fill_grey = PatternFill("solid", fgColor=style["GREY_FILL"])

    title_font = Font(name=FN, size=16, color="FFFFFF", bold=True)
    subtitle_font = Font(name=FN, size=10, color="0F2744", italic=True)
    callout_font = Font(name=FN, size=12, color="000000", bold=True)
    white_bold = Font(name=FN, size=11, color="FFFFFF", bold=True)
    black_bold = Font(name=FN, size=11, color="000000", bold=True)
    normal = Font(name=FN, size=11, color="000000")

    thin = Side(style="thin", color="D5DDE3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    right = Alignment(horizontal="right", vertical="center")

    detail_headers = detail_headers or []
    # Subscription, Recommendation, <detail columns>, Annual Savings
    total_cols = 2 + len(detail_headers) + 1

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    c = ws.cell(row=1, column=1,
                value=customer_name + " - " + category_name + " Recommendations")
    c.font = title_font
    c.fill = fill_dark
    c.alignment = center
    ws.row_dimensions[1].height = 32

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=total_cols)
    c = ws.cell(row=2, column=1,
                value="Report date: " + report_date +
                      "   Source: " + source_filename)
    c.font = subtitle_font
    c.fill = fill_light
    c.alignment = center
    ws.row_dimensions[2].height = 18

    ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=total_cols)
    if items:
        plural = "s" if len(items) != 1 else ""
        basis_text = (" (Advisor retail-price basis)"
                      if savings_basis == "retail" else "")
        callout_text = (str(len(items)) + " " + category_name +
                        " recommendation" + plural +
                        " totaling $" + format(total_savings, ",.2f") +
                        " " + currency_label + " in potential annual savings" +
                        basis_text + ".")
    else:
        callout_text = "No " + category_name + " recommendations in this Advisor export."
    c = ws.cell(row=4, column=1, value=callout_text)
    c.font = callout_font
    c.fill = fill_grey
    c.alignment = Alignment(horizontal="left", vertical="center",
                            wrap_text=True, indent=1)
    ws.row_dimensions[4].height = 24

    if not items:
        ws.column_dimensions["A"].width = 80
        ws.sheet_view.showGridLines = False
        return

    header_row = 6
    headers = (["Subscription", "Recommendation"] + list(detail_headers) +
               ["Annual Savings"])
    savings_col_idx = len(headers)
    savings_col_letter = get_column_letter(savings_col_idx)
    for col_idx, header in enumerate(headers, start=1):
        c = ws.cell(row=header_row, column=col_idx, value=header)
        c.font = white_bold
        c.fill = fill_header
        c.alignment = center
        c.border = border
    ws.row_dimensions[header_row].height = 22

    items_sorted = sorted(items, key=lambda x: x["savings"], reverse=True)

    start_row = header_row + 1
    for row_idx, item in enumerate(items_sorted, start=start_row):
        c = ws.cell(row=row_idx, column=1, value=item["subscription"] or "(unspecified)")
        c.font = normal
        c.alignment = left
        c.border = border

        c = ws.cell(row=row_idx, column=2, value=item["recommendation"])
        c.font = normal
        c.alignment = left
        c.border = border

        item_details = item.get("details") or {}
        for offset, label in enumerate(detail_headers):
            c = ws.cell(row=row_idx, column=3 + offset,
                        value=item_details.get(label, ""))
            c.font = normal
            c.alignment = center if label in ("Quantity", "Region", "Term",
                                              "State") else left
            c.border = border

        if carried_total and not item["savings"]:
            # Advisor published this figure once for the whole
            # recommendation, not per resource. A "$0" here would read as
            # "this resource saves nothing", which is not what Advisor said.
            c = ws.cell(row=row_idx, column=savings_col_idx, value="\u2014")
            c.font = Font(name=FN, size=11, color="808080")
            c.alignment = right
        else:
            c = ws.cell(row=row_idx, column=savings_col_idx,
                        value=item["savings"])
            c.font = normal
            c.number_format = CURR
            c.alignment = right
        c.border = border

    last_data_row = start_row + len(items_sorted) - 1
    total_row = last_data_row + 1

    ws.merge_cells(start_row=total_row, start_column=1,
                   end_row=total_row, end_column=max(2, savings_col_idx - 1))
    c = ws.cell(row=total_row, column=1,
                value="Total Annual Savings (" + currency_label + ")")
    c.font = black_bold
    c.fill = fill_light
    c.alignment = Alignment(horizontal="right", vertical="center", indent=1)
    c.border = border

    if carried_total:
        total_value = carried_total
    else:
        total_value = ("=SUM(" + savings_col_letter + str(start_row) + ":" +
                       savings_col_letter + str(last_data_row) + ")")
    c = ws.cell(row=total_row, column=savings_col_idx, value=total_value)
    c.font = black_bold
    c.fill = fill_light
    c.number_format = CURR
    c.alignment = right
    c.border = border

    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 52 if detail_headers else 70
    DETAIL_WIDTHS = {"SKU": 24, "Region": 16, "Quantity": 12, "Term": 14,
                     "Resource Group": 28, "Resource": 30, "State": 14}
    for offset, label in enumerate(detail_headers):
        ws.column_dimensions[get_column_letter(3 + offset)].width = \
            DETAIL_WIDTHS.get(label, 18)
    ws.column_dimensions[savings_col_letter].width = 20

    notes = []
    if carried_total:
        notes.append(
            "Note: Azure Advisor reports the savings for this recommendation "
            "as a single published figure rather than per resource, so the "
            "individual rows show a dash. The total above is exactly the "
            "figure Advisor reported; the rows list the resources it covers.")
    if savings_basis == "retail":
        notes.append(
            "Note: Advisor reports these savings against retail (list) "
            "prices. Actual savings will be lower where discounted rates "
            "already apply.")
    for offset, note in enumerate(notes):
        note_row = total_row + 2 + offset
        ws.merge_cells(start_row=note_row, start_column=1,
                       end_row=note_row, end_column=total_cols)
        c = ws.cell(row=note_row, column=1, value=note)
        c.font = Font(name=FN, size=9, color="808080", italic=True)
        c.alignment = Alignment(horizontal="left", vertical="top",
                                wrap_text=True)
        ws.row_dimensions[note_row].height = 28

    ws.freeze_panes = "C" + str(header_row + 1) if detail_headers else \
        "A" + str(header_row + 1)
    ws.sheet_view.showGridLines = False


def add_simple_recommendations_sheets(wb, customer_name, advisor_csv_path,
                                      types=None, position=None, config=None,
                                      report_date=None, skip_existing=True,
                                      exclude_types=None):
    """Add one sheet per commitment type found in the Advisor export(s).

    skip_existing: when a tab for a category already exists - the dashboard
    builds a dedicated, richer VM Reservations tab from the VM inventory -
    skip it rather than adding a near-duplicate "(2)" tab.
    """
    if not advisor_csv_path:
        return []

    paths = _resolve_csv_paths(advisor_csv_path)
    if not paths:
        return []

    types_filter = list(types) if types is not None else None
    try:
        parsed = parse_simple_recommendations(paths, types_filter=types_filter,
                                              exclude_types=exclude_types)
    except ValueError:
        return []

    style = _style_from_config(config)
    if report_date is None:
        report_date = datetime.now().strftime("%B %d, %Y")
    sources = parsed.get("sources") or [p.name for p in paths]
    if len(sources) == 1:
        source_filename = sources[0]
    else:
        source_filename = ("%d Advisor exports (%s)"
                           % (len(sources), ", ".join(sources[:3]) +
                              ("..." if len(sources) > 3 else "")))
    currency_label = parsed["currency_label"]

    added = []
    insert_at = position

    for category in parsed["active_categories"]:
        items = parsed["by_category"].get(category, [])
        if not items:
            continue

        sheet_title = category
        existing = set(wb.sheetnames)
        if sheet_title in existing:
            if skip_existing:
                continue
            n = 2
            while (sheet_title + " (" + str(n) + ")") in existing:
                n += 1
            sheet_title = sheet_title + " (" + str(n) + ")"

        if insert_at is None:
            ws = wb.create_sheet(title=sheet_title)
        else:
            ws = wb.create_sheet(title=sheet_title, index=insert_at)
            insert_at += 1

        total = parsed["totals"].get(category, 0.0)
        _write_category_to_sheet(
            ws, customer_name, category, report_date,
            source_filename, items, total, currency_label, style,
            detail_headers=(parsed.get("detail_headers") or {}).get(category),
            savings_basis=(parsed.get("savings_basis") or {}).get(
                category, "cost"),
            carried_total=(parsed.get("carried_totals") or {}).get(category),
        )
        added.append(sheet_title)

    return added


def _print_terminal_summary(csv_path, customer_name, parsed):
    currency_label = parsed["currency_label"]
    print()
    print("=" * 78)
    print("Azure Advisor Simple Recommendations - " + customer_name)
    print("Report date : " + datetime.now().strftime("%B %d, %Y"))
    sources = parsed.get("sources") or [str(csv_path)]
    print("Source      : " + sources[0])
    for extra in sources[1:]:
        print("              " + extra)
    print("=" * 78)
    print("Currency              : " + currency_label)
    bases = parsed.get("savings_basis") or {}
    if any(b == "retail" for b in bases.values()):
        print("Savings basis         : retail (list price) for "
              + ", ".join(sorted(c for c, b in bases.items()
                                 if b == "retail")))
    for warning in (parsed.get("warnings") or []):
        print("SKIPPED: " + warning[:100])
    print()
    print("{:32} {:>7} {:>22}".format("Category", "Count", "Annual Savings"))
    print("-" * 78)
    grand_total = 0.0
    grand_count = 0
    for category in parsed["active_categories"]:
        count = parsed["counts"].get(category, 0)
        total = parsed["totals"].get(category, 0.0)
        grand_total += total
        grand_count += count
        marker = "" if count > 0 else "  (no data)"
        amt = "{:>18,.2f} {}".format(total, currency_label)
        print("{:32} {:>7} {}{}".format(category, count, amt, marker))
        detail = (parsed.get("detail_headers") or {}).get(category) or []
        if detail:
            print("{:32} {:>7}   detail: {}".format(
                "", "", ", ".join(detail)))
    print("-" * 78)
    grand_amt = "{:>18,.2f} {}".format(grand_total, currency_label)
    print("{:32} {:>7} {}".format("TOTAL", grand_count, grand_amt))
    print("=" * 78)


def _write_standalone_xlsx(csv_path, customer_name, parsed, style):
    csv_path = Path(csv_path)
    output_dir = csv_path.parent.parent / "Output"
    output_dir.mkdir(parents=True, exist_ok=True)
    safe_customer = customer_name.replace("/", "_").replace("\\", "_")
    out_path = output_dir / (safe_customer + " - Simple Recommendations.xlsx")

    wb = Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)

    report_date = datetime.now().strftime("%B %d, %Y")
    source_filename = csv_path.name
    currency_label = parsed["currency_label"]

    any_written = False
    for category in parsed["active_categories"]:
        items = parsed["by_category"].get(category, [])
        if not items:
            continue
        ws = wb.create_sheet(title=category)
        total = parsed["totals"].get(category, 0.0)
        _write_category_to_sheet(
            ws, customer_name, category, report_date,
            source_filename, items, total, currency_label, style,
            detail_headers=(parsed.get("detail_headers") or {}).get(category),
            savings_basis=(parsed.get("savings_basis") or {}).get(
                category, "cost"),
            carried_total=(parsed.get("carried_totals") or {}).get(category),
        )
        any_written = True

    if not any_written:
        ws = wb.create_sheet(title="No Recommendations")
        ws.cell(row=1, column=1,
                value="No simple recommendations found in " + source_filename)

    wb.save(out_path)
    return out_path


def main():
    parser = argparse.ArgumentParser(
        description="Azure Advisor Simple Reservation Recommendations "
                    "(Savings Plans, Fabric, SQL, App Service, Redis)")
    parser.add_argument("--advisor", required=True, nargs="+",
                        help="One or more Azure Advisor CSV exports, or a "
                             "folder containing them. Advisor requires a "
                             "separate download per cost recommendation, so "
                             "pass every drill-in CSV to get SKU, region, "
                             "quantity and subscription detail.")
    parser.add_argument("--customer", required=True,
                        help="Customer display name")
    parser.add_argument("--types", required=False, default=None,
                        help="Optional comma separated list of categories "
                             "to include. Common values: " +
                             ", ".join(SUPPORTED_CATEGORIES))
    args = parser.parse_args()

    csv_paths = _resolve_csv_paths(args.advisor)
    if not csv_paths:
        print("ERROR: no Advisor CSV files found at: " +
              ", ".join(str(a) for a in args.advisor))
        sys.exit(2)
    csv_path = csv_paths[0]
    if len(csv_paths) > 1:
        print("Reading %d Advisor exports:" % len(csv_paths))
        for p in csv_paths:
            print("   " + p.name)
        print()

    types_filter = None
    if args.types:
        requested = [t.strip() for t in args.types.split(",") if t.strip()]
        # Categories are discovered from the export, so a value outside the
        # familiar list is a warning, not a hard failure - it may simply be
        # a newer commitment type.
        unknown = [t for t in requested
                   if t not in SUPPORTED_CATEGORIES and not _is_commitment_name(t)]
        if unknown:
            print("ERROR: unknown --types value(s): " + ", ".join(unknown))
            print("Common values: " + ", ".join(SUPPORTED_CATEGORIES))
            print("Any '<Service> Reservations' name is also accepted.")
            sys.exit(2)
        types_filter = requested

    parsed = parse_simple_recommendations(csv_paths, types_filter=types_filter)
    _print_terminal_summary(csv_path, args.customer, parsed)

    style = _style_from_config(None)
    out_path = _write_standalone_xlsx(csv_path, args.customer, parsed, style)
    print()
    print("OK Saved: " + str(out_path))


if __name__ == "__main__":
    main()