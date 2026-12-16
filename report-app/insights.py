"""
insights.py - Azure TAM Cost Dashboard Toolkit
Extra report tabs: Executive Summary, Reservation Health, Savings Plan Health,
Waste, Cost Movers, Forecast, Hybrid Benefit, Budgets, Costs by Tag, Advisor
Score and Tag Compliance.

Each add_*_sheet() quietly does nothing when its input is missing or empty,
so the dashboard can call them unconditionally. Inputs are the CSVs written
by azure_cost_api (or, for Reservation Health, a portal Reservations export)
and the month / resource data the engine has already parsed.
"""
import csv
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path

from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

_FALLBACK_CONFIG = {
    "FONT_NAME": "Aptos",
    "TITLE_BANNER_FILL": "0F2744",
    "HEADER_FILL": "1F4E5F",
    "ACCENT_FILL": "E7EEF2",
    "CURRENCY_FMT": '"$"#,##0',
}
MONTH_NAMES_SHORT = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct",
                     "Nov", "Dec"]
UNDER_USED_PCT = 80
EXPIRING_DAYS = 90
TOP_N = 10
RED, ORANGE = "B42318", "C05621"


# ---- shared helpers ------------------------------------------------------

class _Style:
    def __init__(self, config):
        config = {**_FALLBACK_CONFIG, **(config or {})}
        fn = config["FONT_NAME"]
        self.currency = config["CURRENCY_FMT"]
        self.title_fill = PatternFill("solid", fgColor=config["TITLE_BANNER_FILL"])
        self.header_fill = PatternFill("solid", fgColor=config["HEADER_FILL"])
        self.accent_fill = PatternFill("solid", fgColor=config["ACCENT_FILL"])
        self.title = Font(name=fn, size=16, color="FFFFFF", bold=True)
        self.header = Font(name=fn, size=11, color="FFFFFF", bold=True)
        self.section = Font(name=fn, size=13, color="0F2744", bold=True)
        self.normal = Font(name=fn, size=10, color="1A2332")
        self.bold = Font(name=fn, size=10, color="1A2332", bold=True)
        self.note = Font(name=fn, size=10, color="5C6B73", italic=True)
        self.red = Font(name=fn, size=10, color=RED, bold=True)
        self.orange = Font(name=fn, size=10, color=ORANGE, bold=True)
        self.stripe = PatternFill("solid", fgColor="F6F8FA")
        thin = Side(style="thin", color="D5DDE3")
        self.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def _new_sheet(wb, title):
    if title in wb.sheetnames:
        del wb[title]
    ws = wb.create_sheet(title=title)
    ws.sheet_view.showGridLines = False
    return ws


def _banner(ws, st, text, subtitle, ncols):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(row=1, column=1, value=text)
    c.font, c.fill = st.title, st.title_fill
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32
    if subtitle:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
        s = ws.cell(row=2, column=1, value=subtitle)
        s.font = st.note
        s.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[2].height = 30
    return 4


def _section(ws, st, row, text):
    ws.cell(row=row, column=1, value=text).font = st.section
    return row + 1


def _table(ws, st, row, headers, rows, money=(), pct=(), fonts=None):
    """Write a header and rows; money/pct are column indexes. Returns the next free row."""
    for j, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=j, value=h)
        c.font, c.fill, c.border = st.header, st.header_fill, st.border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 22
    for i, values in enumerate(rows):
        r = row + 1 + i
        font = (fonts[i] if fonts else None) or st.normal
        for j, v in enumerate(values):
            c = ws.cell(row=r, column=j + 1, value=v)
            c.font, c.border = font, st.border
            if i % 2 == 1:
                c.fill = st.stripe
            if j in money and isinstance(v, (int, float)):
                c.number_format = st.currency
                c.alignment = Alignment(horizontal="right")
            elif j in pct and isinstance(v, (int, float)):
                c.number_format = '0.0"%"'
                c.alignment = Alignment(horizontal="right")
    return row + 1 + len(rows)


def _total_row(ws, st, row, label, values, money_cols):
    ws.cell(row=row, column=1, value=label)
    for j, v in values.items():
        ws.cell(row=row, column=j + 1, value=v)
    for j in range(1, max(values) + 2):
        c = ws.cell(row=row, column=j)
        c.font, c.fill, c.border = st.bold, st.accent_fill, st.border
        if j - 1 in money_cols:
            c.number_format = st.currency
    return row + 1


def _widths(ws, widths):
    for j, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(j)].width = w


def _read_csv(path):
    if not path or not Path(path).exists():
        return [], []
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            with open(path, newline="", encoding=enc) as fh:
                reader = csv.DictReader(fh)
                return reader.fieldnames or [], list(reader)
        except UnicodeDecodeError:
            continue
    return [], []


def _col(fieldnames, *candidates):
    lookup = {f.strip().lower(): f for f in fieldnames or [] if f}
    return next((lookup[c.lower()] for c in candidates if c.lower() in lookup), None)


def _num(value):
    try:
        return float(str(value).replace(",", "").replace("%", "").replace("$", "").strip())
    except (TypeError, ValueError):
        return None


def _date(value):
    text = str(value or "").strip()
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y", "%Y-%m-%dT%H:%M:%S"):
        try:
            return datetime.strptime(text[:19] if "T" in fmt else text[:10], fmt).date()
        except ValueError:
            continue
    return None


def _month_label(ym):
    year, month = str(ym).split("-")[:2]
    return f"{MONTH_NAMES_SHORT[int(month) - 1]} {year}"


def _short(resource):
    text = str(resource or "")
    return text.rstrip("/").rsplit("/", 1)[-1] if "/" in text else text


# ---- Reservation Health --------------------------------------------------

def _health_flags(util, expires, today):
    days = (expires - today).days if expires else None
    flags = []
    if util is not None and util < UNDER_USED_PCT:
        flags.append("Under-used")
    if days is not None and days <= EXPIRING_DAYS:
        flags.append("Expiring soon" if days >= 0 else "Expired")
    return days, ", ".join(flags)


def _active(status):
    """A commitment that is still in force.

    Azure reports a reservation or savings plan as Expiring while it is still
    active and within its renewal window. Those are the ones the health tab
    exists to surface. Expired and cancelled ones are left out.
    """
    status = (status or "").strip().lower()
    return status in ("succeeded", "active", "pending", "expiring", "")


def _reservation_items(existing_csv, today):
    fields, rows = _read_csv(existing_csv)
    name_c = _col(fields, "Name", "Reservation Name", "Display name")
    type_c = _col(fields, "Type", "Reservation Type", "Reserved resource type")
    sku_c = _col(fields, "Product name", "Sku", "SKU", "Product")
    region_c = _col(fields, "Region", "Location")
    qty_c = _col(fields, "Quantity", "Qty")
    status_c = _col(fields, "Status")
    util_c = _col(fields, "Utilization % 30 Day", "Utilization 30 Day", "30 day utilization",
                  "Utilization (30 days)")
    exp_c = _col(fields, "Expiration date", "Expiry date", "Expiration Date", "End date",
                 "Expires")
    items = []
    for r in rows:
        if status_c and not _active(r.get(status_c)):
            continue
        util = _num(r.get(util_c)) if util_c else None
        expires = _date(r.get(exp_c)) if exp_c else None
        days, flags = _health_flags(util, expires, today)
        items.append([r.get(name_c) or "" if name_c else "", r.get(type_c) or "" if type_c else "",
                      r.get(sku_c) or "" if sku_c else "", r.get(region_c) or "" if region_c else "",
                      _num(r.get(qty_c)) if qty_c else None, util,
                      expires.isoformat() if expires else "", days, flags])
    items.sort(key=lambda x: (0 if x[8] else 1, x[7] if x[7] is not None else 99999,
                              x[5] if x[5] is not None else 999))
    return items


def add_reservation_health_sheet(wb, existing_csv, config=None, today=None):
    """Under-used and soon-expiring reservations, from the existing reservations list."""
    items = _reservation_items(existing_csv, today or date.today())
    if not items:
        return
    ws = _new_sheet(wb, "Reservation Health")
    st = _Style(config)
    under = sum(1 for x in items if "Under-used" in x[8])
    expiring = sum(1 for x in items if "Expiring" in x[8] or "Expired" in x[8])
    headers = ["Reservation", "Type", "SKU", "Region", "Qty", "Utilization (30 days)",
               "Expires", "Days left", "Flag"]
    row = _banner(ws, st, "Reservation Health",
                  f"{len(items)} active reservation(s): {under} under {UNDER_USED_PCT}% utilized, "
                  f"{expiring} expiring within {EXPIRING_DAYS} days. Under-used reservations "
                  "may be exchangeable; expiring ones need a renew-or-let-lapse decision.",
                  len(headers))
    fonts = [st.red if "Expir" in x[8] else st.orange if x[8] else None for x in items]
    _table(ws, st, row, headers, items, pct={5}, fonts=fonts)
    _widths(ws, [34, 18, 24, 14, 7, 14, 12, 10, 24])
    ws.freeze_panes = ws.cell(row=row + 1, column=1).coordinate


# ---- Waste ---------------------------------------------------------------

def add_waste_sheet(wb, waste_csv, config=None):
    fields, rows = _read_csv(waste_csv)
    if not rows:
        return
    ws = _new_sheet(wb, "Waste")
    st = _Style(config)
    by_cat = defaultdict(lambda: [0, 0.0])
    for r in rows:
        by_cat[r["Category"]][0] += 1
        by_cat[r["Category"]][1] += _num(r.get("Last month cost")) or 0.0
    headers = ["Category", "Resource", "Subscription", "Resource Group", "Location",
               "SKU / Size", "Detail", "Last month cost"]
    row = _banner(ws, st, "Waste & Idle Resources",
                  "Resources that are billed but doing no work. Last month cost is taken from "
                  "the cost data where the resource could be matched; confirm with the owner "
                  "before deleting anything.", len(headers))
    row = _section(ws, st, row, "Summary")
    summary = sorted(([c, n, round(cost, 2)] for c, (n, cost) in by_cat.items()),
                     key=lambda x: -x[2])
    row = _table(ws, st, row, ["Category", "Count", "Last month cost"], summary, money={2})
    row = _total_row(ws, st, row, "Total", {1: sum(x[1] for x in summary),
                                            2: round(sum(x[2] for x in summary), 2)}, {2})
    row = _section(ws, st, row + 1, "Details")
    detail = sorted(([r["Category"], r["Resource Name"], r["Subscription"], r["Resource Group"],
                      r["Location"], r["SKU / Size"], r["Detail"],
                      _num(r.get("Last month cost"))] for r in rows),
                    key=lambda x: (x[0], -(x[7] or 0)))
    _table(ws, st, row, headers, detail, money={7})
    _widths(ws, [30, 34, 24, 26, 13, 18, 34, 15])


# ---- Cost Movers ---------------------------------------------------------

def add_movers_sheet(wb, months, resource_rows, config=None, top_n=TOP_N):
    """Biggest month-over-month changes by category and by resource."""
    if len(months) < 2:
        return
    prev, latest = months[-2], months[-1]
    ws = _new_sheet(wb, "Cost Movers")
    st = _Style(config)
    headers = ["Category", prev.label, latest.label, "Change", "Change %"]
    row = _banner(ws, st, f"Cost Movers: {prev.label} to {latest.label}",
                  "The biggest increases and decreases between the last two months in the "
                  "report. If the latest month is still in progress, decreases are expected.",
                  6)

    def change_rows(pairs):
        out = []
        for label, a, b in pairs:
            diff = b - a
            out.append([label, round(a, 2), round(b, 2), round(diff, 2),
                        round(diff / a * 100, 1) if a else None])
        return out

    cats = set(prev.categories) | set(latest.categories)
    cat_rows = change_rows((c, prev.categories.get(c, 0.0), latest.categories.get(c, 0.0))
                           for c in cats)
    cat_rows = [r for r in cat_rows if abs(r[3]) >= 1]
    cat_rows.sort(key=lambda r: -abs(r[3]))
    row = _section(ws, st, row, "By category")
    fonts = [st.red if r[3] > 0 else None for r in cat_rows]
    row = _table(ws, st, row, headers, cat_rows, money={1, 2, 3}, pct={4}, fonts=fonts)
    row = _total_row(ws, st, row, "Total", {1: round(prev.computed_total, 2),
                                            2: round(latest.computed_total, 2),
                                            3: round(latest.computed_total - prev.computed_total, 2),
                                            4: None}, {1, 2, 3})

    per_resource = []
    for r in resource_rows or []:
        costs = r.get("monthly_costs") or {}
        a, b = costs.get(prev.label, 0.0), costs.get(latest.label, 0.0)
        if abs(b - a) >= 1:
            per_resource.append((r, a, b))
    res_headers = ["Resource", "Subscription", "Resource Group", prev.label, latest.label,
                   "Change"]
    for title, picked in (("Top increases by resource",
                           sorted((p for p in per_resource if p[2] > p[1]),
                                  key=lambda p: p[1] - p[2])[:top_n]),
                          ("Top decreases by resource",
                           sorted((p for p in per_resource if p[2] < p[1]),
                                  key=lambda p: p[2] - p[1])[:top_n])):
        if not picked:
            continue
        row = _section(ws, st, row + 1, title)
        row = _table(ws, st, row, res_headers,
                     [[_short(r.get("resource")), r.get("subscription") or "",
                       r.get("resource_group") or "", round(a, 2), round(b, 2), round(b - a, 2)]
                      for r, a, b in picked], money={3, 4, 5})
    _widths(ws, [40, 24, 26, 14, 14, 14])


# ---- Forecast ------------------------------------------------------------

def add_forecast_sheet(wb, forecast_csv, months, config=None):
    _, rows = _read_csv(forecast_csv)
    if not rows:
        return
    ws = _new_sheet(wb, "Forecast")
    st = _Style(config)
    headers = ["Month", "Actual", "Forecast", "Projected total"]
    row = _banner(ws, st, "Spend Forecast",
                  "Azure Cost Management's forecast for the current month and the next "
                  "months, based on recent usage. The last three months of actual spend are "
                  "shown for comparison.", len(headers))
    future = [[_month_label(r["Month"]), _num(r["Actual"]) or 0.0, _num(r["Forecast"]) or 0.0,
               _num(r["Projected total"]) or 0.0] for r in rows]
    labels = {f[0] for f in future}
    history = [[m.label, round(m.computed_total, 2), None, round(m.computed_total, 2)]
               for m in months if m.label not in labels][-3:]
    table = history + future
    fonts = [None] * len(history) + [st.bold] * (len(table) - len(history))
    start = row
    row = _table(ws, st, row, headers, table, money={1, 2, 3}, fonts=fonts)
    chart = BarChart()
    chart.type, chart.style = "col", 10
    chart.title, chart.y_axis.title = "Actual and projected spend", None
    chart.y_axis.numFmt = st.currency
    chart.legend = None
    chart.add_data(Reference(ws, min_col=4, min_row=start, max_row=row - 1), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=start + 1, max_row=row - 1))
    chart.height, chart.width = 7.5, 16
    ws.add_chart(chart, ws.cell(row=row + 1, column=1).coordinate)
    _widths(ws, [16, 15, 15, 17])


# ---- Hybrid Benefit ------------------------------------------------------

def add_hybrid_benefit_sheet(wb, ahb_csv, config=None):
    _, rows = _read_csv(ahb_csv)
    if not rows:
        return
    ws = _new_sheet(wb, "Hybrid Benefit")
    st = _Style(config)
    headers = ["Resource type", "Name", "Subscription", "Resource Group", "Location",
               "Size / SKU", "License setting"]
    row = _banner(ws, st, "Azure Hybrid Benefit Coverage",
                  "Windows Server and SQL Server resources, and whether they use Azure Hybrid "
                  "Benefit. Turning it on only applies where the customer owns eligible "
                  "licenses with Software Assurance or subscription licenses.", len(headers))
    counts = defaultdict(lambda: [0, 0])
    for r in rows:
        counts[r["Resource type"]][0 if r["Hybrid Benefit"] == "Yes" else 1] += 1
    summary = [[t, on + off, on, off, round(on / (on + off) * 100, 1)]
               for t, (on, off) in sorted(counts.items())]
    row = _section(ws, st, row, "Coverage")
    row = _table(ws, st, row, ["Resource type", "Total", "Using AHB", "Not using AHB",
                               "Coverage %"], summary, pct={4})
    missing = [[r["Resource type"], r["Name"], r["Subscription"], r["Resource Group"],
                r["Location"], r["Size / SKU"], r["License setting"]]
               for r in rows if r["Hybrid Benefit"] != "Yes"]
    if missing:
        row = _section(ws, st, row + 1, "Not using Hybrid Benefit")
        _table(ws, st, row, headers, sorted(missing))
    _widths(ws, [26, 34, 24, 26, 13, 24, 18])


# ---- Budgets -------------------------------------------------------------

def add_budgets_sheet(wb, budgets_csv, config=None):
    _, rows = _read_csv(budgets_csv)
    if not rows:
        return
    ws = _new_sheet(wb, "Budgets")
    st = _Style(config)
    headers = ["Subscription", "Budget", "Period", "Amount", "Current spend", "Used %",
               "Forecast spend", "Forecast %", "Start", "End"]
    table, fonts = [], []
    for r in rows:
        used, fc = _num(r.get("Used %")), _num(r.get("Forecast %"))
        table.append([r["Subscription"], r["Budget"], r["Period"], _num(r["Amount"]),
                      _num(r["Current spend"]), used, _num(r.get("Forecast spend")), fc,
                      r["Start"], r["End"]])
        fonts.append(st.red if (used or 0) >= 100 else st.orange if (fc or 0) >= 100 else None)
    over = sum(1 for f in fonts if f is st.red)
    heading = (f"{len(table)} budget(s); {over} already over. Orange rows are forecast to go "
               "over this period.")
    row = _banner(ws, st, "Budgets vs Actual", heading, len(headers))
    _table(ws, st, row, headers, table, money={3, 4, 6}, pct={5, 7}, fonts=fonts)
    _widths(ws, [26, 26, 12, 14, 15, 10, 15, 11, 12, 12])


# ---- Costs by Tag --------------------------------------------------------

def add_tag_costs_sheet(wb, tags_csv, tag_key, config=None):
    fields, rows = _read_csv(tags_csv)
    if not rows:
        return
    month_cols = [f for f in fields if f != "Tag value"]
    labels = [_month_label(m) for m in month_cols]
    table = []
    for r in rows:
        values = [_num(r.get(m)) or 0.0 for m in month_cols]
        table.append([r["Tag value"]] + [round(v, 2) for v in values] + [round(sum(values), 2)])
    table.sort(key=lambda x: -x[-1])
    title = f"Costs by Tag - {tag_key}"[:31]
    ws = _new_sheet(wb, "Costs by Tag")
    st = _Style(config)
    headers = [tag_key] + labels + ["Total"]
    row = _banner(ws, st, title,
                  f"Monthly cost grouped by the '{tag_key}' tag. '(untagged)' is spend on "
                  "resources without this tag.", len(headers))
    money = set(range(1, len(headers)))
    row = _table(ws, st, row, headers, table, money=money)
    totals = {j: round(sum(t[j] for t in table), 2) for j in money}
    _total_row(ws, st, row, "Total", totals, money)
    _widths(ws, [32] + [13] * len(labels) + [15])
    ws.freeze_panes = ws.cell(row=row - len(table), column=2).coordinate


# ---- Savings Plan Health -------------------------------------------------

def _savings_plan_items(sp_csv, today):
    _, rows = _read_csv(sp_csv)
    items = []
    for r in rows:
        if not _active(r.get("Status")):
            continue
        util = _num(r.get("Utilization % 30 Day"))
        expires = _date(r.get("Expiration date"))
        days, flags = _health_flags(util, expires, today)
        hourly = _num(r.get("Hourly commitment")) or 0.0
        items.append([r.get("Name") or "", r.get("Term") or "", r.get("Scope") or "",
                      round(hourly, 2), round(hourly * 24 * 365, 2),
                      _num(r.get("Utilization % 7 Day")), util,
                      expires.isoformat() if expires else "", days, flags])
    items.sort(key=lambda x: (0 if x[9] else 1, x[8] if x[8] is not None else 99999,
                              x[6] if x[6] is not None else 999))
    return items


def add_savings_plan_health_sheet(wb, sp_csv, config=None, today=None):
    """Savings plan utilization and expiry, flagged like Reservation Health."""
    items = _savings_plan_items(sp_csv, today or date.today())
    if not items:
        return
    ws = _new_sheet(wb, "Savings Plan Health")
    st = _Style(config)
    under = sum(1 for x in items if "Under-used" in x[9])
    expiring = sum(1 for x in items if "Expir" in x[9])
    headers = ["Savings plan", "Term", "Scope", "Hourly commitment", "Annual commitment",
               "Utilization (7 days)", "Utilization (30 days)", "Expires", "Days left", "Flag"]
    row = _banner(ws, st, "Savings Plan Health",
                  f"{len(items)} active savings plan(s): {under} under {UNDER_USED_PCT}% "
                  f"utilized, {expiring} expiring within {EXPIRING_DAYS} days. Unused "
                  "commitment is still billed; a broader scope often raises utilization.",
                  len(headers))
    fonts = [st.red if "Expir" in x[9] else st.orange if x[9] else None for x in items]
    row = _table(ws, st, row, headers, items, money={3, 4}, pct={5, 6}, fonts=fonts)
    _total_row(ws, st, row, "Total", {3: round(sum(x[3] for x in items), 2),
                                      4: round(sum(x[4] for x in items), 2)}, {3, 4})
    _widths(ws, [34, 10, 16, 15, 16, 13, 13, 12, 10, 24])
    ws.freeze_panes = ws.cell(row=row - len(items), column=1).coordinate


# ---- Advisor Score -------------------------------------------------------

SCORE_ORDER = ["Overall", "Cost", "Reliability", "Security", "Operational excellence",
               "Performance"]


def _weighted(rows, field):
    """Average of field across subscriptions, weighted by consumption units when present."""
    weights = [(_num(r.get("Consumption units")) or 0.0, _num(r.get(field))) for r in rows]
    weights = [(w, v) for w, v in weights if v is not None]
    if not weights:
        return None
    total = sum(w for w, _ in weights)
    if total > 0:
        return round(sum(w * v for w, v in weights) / total, 1)
    return round(sum(v for _, v in weights) / len(weights), 1)


def advisor_scores(score_csv):
    """{category: tenant-wide score} from the latest Advisor score rows."""
    _, rows = _read_csv(score_csv)
    by_cat = defaultdict(list)
    for r in rows:
        by_cat[r["Category"]].append(r)
    return {c: _weighted(by_cat[c], "Score") for c in SCORE_ORDER if c in by_cat}, by_cat


def add_advisor_score_sheet(wb, score_csv, history_csv=None, config=None):
    scores, by_cat = advisor_scores(score_csv)
    if not scores:
        return
    ws = _new_sheet(wb, "Advisor Score")
    st = _Style(config)
    cats = [c for c in SCORE_ORDER if c in scores]
    row = _banner(ws, st, "Azure Advisor Score",
                  "Advisor's 0-100 score per pillar: how much of the recommended practice is "
                  "in place. Tenant figures are weighted by each subscription's spend. "
                  "Potential increase is how far the score rises if every recommendation is "
                  "done.", max(len(cats) + 1, 4))
    row = _section(ws, st, row, "Tenant")
    summary = [[c, scores[c], _weighted(by_cat[c], "Potential increase"),
                int(sum(_num(r.get("Impacted resources")) or 0 for r in by_cat[c]))]
               for c in cats]
    row = _table(ws, st, row, ["Pillar", "Score", "Potential increase", "Impacted resources"],
                 summary, pct={1, 2})

    per_sub = defaultdict(dict)
    for c in cats:
        for r in by_cat[c]:
            per_sub[r["Subscription"]][c] = _num(r.get("Score"))
    row = _section(ws, st, row + 1, "By subscription")
    sub_rows = [[sub] + [scores_.get(c) for c in cats]
                for sub, scores_ in sorted(per_sub.items(),
                                           key=lambda kv: (kv[1].get("Cost") or 999, kv[0]))]
    row = _table(ws, st, row, ["Subscription"] + cats, sub_rows,
                 pct=set(range(1, len(cats) + 1)))

    _, history = _read_csv(history_csv)
    if history:
        points = defaultdict(lambda: defaultdict(list))
        for h in history:
            value = _num(h.get("Score"))
            if value is not None and h.get("Date"):
                points[h["Date"][:7]][h["Category"]].append(value)
        recent = sorted(points)[-6:]
        if len(recent) > 1:
            row = _section(ws, st, row + 1, "Trend (average across subscriptions)")
            trend = [[_month_label(ym)] + [round(sum(points[ym][c]) / len(points[ym][c]), 1)
                                           if points[ym][c] else None for c in cats]
                     for ym in recent]
            _table(ws, st, row, ["Month"] + cats, trend, pct=set(range(1, len(cats) + 1)))
    _widths(ws, [34] + [14] * len(cats))


# ---- Tag Compliance ------------------------------------------------------

_COMPLIANCE_BASE = ["Resource", "Subscription", "Resource Group", "Resource type", "Period cost"]


def tag_compliance(compliance_csv):
    """(required tags, rows) where each row gains 'missing' (the required tags it lacks)."""
    fields, rows = _read_csv(compliance_csv)
    tags = [f for f in fields if f not in _COMPLIANCE_BASE]
    for r in rows:
        r["cost"] = _num(r.get("Period cost")) or 0.0
        r["missing"] = [t for t in tags if not (r.get(t) or "").strip()]
    return tags, rows


def add_tag_compliance_sheet(wb, compliance_csv, months, config=None, top_n=TOP_N):
    tags, rows = tag_compliance(compliance_csv)
    if not rows or not tags:
        return
    ws = _new_sheet(wb, "Tag Compliance")
    st = _Style(config)
    covered = sum(r["cost"] for r in rows)
    period = sum(m.computed_total for m in months)
    row = _banner(ws, st, "Tag Compliance",
                  f"Share of spend on resources carrying each required tag ({', '.join(tags)}). "
                  f"Covers ${covered:,.0f} of the period's ${period:,.0f}: resources that still "
                  "exist. Deleted resources, purchases and marketplace charges aren't included.",
                  6)
    summary = []
    for t in tags + [None]:
        missing = [r for r in rows if (t in r["missing"] if t else r["missing"])]
        untagged = sum(r["cost"] for r in missing)
        summary.append([t or "All required tags", round(covered - untagged, 2),
                        round(untagged, 2),
                        round((covered - untagged) / covered * 100, 1) if covered else None,
                        len(missing)])
    fonts = [None] * len(tags) + [st.bold]
    row = _section(ws, st, row, "Coverage by spend")
    row = _table(ws, st, row, ["Tag", "Tagged spend", "Untagged spend", "Tagged %",
                               "Resources missing it"], summary, money={1, 2}, pct={3},
                 fonts=fonts)
    worst = sorted((r for r in rows if r["missing"]), key=lambda r: -r["cost"])[:top_n]
    if worst:
        row = _section(ws, st, row + 1, f"Top {len(worst)} costliest resources missing a tag")
        _table(ws, st, row, ["Resource", "Subscription", "Resource Group", "Resource type",
                             "Period cost", "Missing"],
               [[_short(r["Resource"]), r["Subscription"], r["Resource Group"],
                 r["Resource type"], round(r["cost"], 2), ", ".join(r["missing"])]
                for r in worst], money={4})
    _widths(ws, [36, 24, 26, 34, 14, 30])


# ---- Executive Summary ---------------------------------------------------

def _money_text(value):
    return f"-${-value:,.0f}" if value < 0 else f"${value:,.0f}"


def _paths(value):
    if not value:
        return []
    return [value] if isinstance(value, (str, Path)) else list(value)


def _advisor_savings(advisor_csv):
    total, count = 0.0, 0
    for path in _paths(advisor_csv):
        fields, rows = _read_csv(path)
        col = _col(fields, "Potential Annual Cost Savings", "Potential yearly savings",
                   "Annual savings", "Potential annual savings")
        if not col:
            continue
        for r in rows:
            value = _num(r.get(col))
            if value:
                total += value
                count += 1
    return total, count


def _upcoming_retirements(retirements_csv, today):
    """(upcoming features, upcoming resources, passed features, passed resources).

    Upcoming is a date in the next 12 months. Passed is a date already gone;
    those rows stay in the report and are counted here so the summary can say so.
    """
    fields, rows = _read_csv(retirements_csv)
    date_c = _col(fields, "Retirement Date", "Retirement date")
    count_c = _col(fields, "# Resources", "Resources", "Resource count")
    features, resources, passed, passed_resources = 0, 0, 0, 0
    for r in rows:
        when = _date(r.get(date_c)) if date_c else None
        if not when:
            continue
        count = int(_num(r.get(count_c)) or 0) if count_c else 0
        days = (when - today).days
        if days < 0:
            passed += 1
            passed_resources += count
        elif days <= 365:
            features += 1
            resources += count
    return features, resources, passed, passed_resources


def add_executive_summary_sheet(wb, months, resource_rows, inputs, config=None, top_n=TOP_N,
                                today=None):
    """Front tab: headline figures and talking points drawn from every other input.

    inputs holds the same CSV paths the other tabs use (keys: advisor_csv,
    existing_csv, savings_plans_csv, waste_csv, hybrid_benefit_csv, forecast_csv,
    budgets_csv, retirements_csv, advisor_score_csv, tag_compliance_csv).
    Anything missing is simply left out.
    """
    if not months:
        return
    today = today or date.today()
    st = _Style(config)
    latest = months[-1]
    in_progress = tuple(latest.sort_key)[:2] == (today.year, today.month)
    period_total = sum(m.computed_total for m in months)
    points = []  # (area, talking point, tab)

    avg = period_total / len(months)
    points.append(("Spend", f"{_money_text(period_total)} over {len(months)} month(s), "
                            f"averaging {_money_text(avg)} a month.", "Monthly Costs"))
    if len(months) > 1:
        prev = months[-2]
        diff = latest.computed_total - prev.computed_total
        pct = f" ({diff / prev.computed_total * 100:+.1f}%)" if prev.computed_total else ""
        note = (" The month is still in progress, so the drop is expected."
                if in_progress and diff < 0 else
                " The month is still in progress." if in_progress else "")
        points.append(("Trend", f"{latest.label} was {_money_text(latest.computed_total)}, "
                                f"{'up' if diff >= 0 else 'down'} {_money_text(abs(diff))}{pct} "
                                f"on {prev.label}.{note}", "Cost Movers"))
        cats = set(prev.categories) | set(latest.categories)
        change = max(cats, key=lambda c: latest.categories.get(c, 0) - prev.categories.get(c, 0),
                     default=None)
        if change:
            up = latest.categories.get(change, 0) - prev.categories.get(change, 0)
            if up >= 1:
                points.append(("Trend", f"Biggest increase: {change}, up {_money_text(up)} on "
                                        f"{prev.label}.", "Cost Movers"))
    cat_totals = defaultdict(float)
    for m in months:
        for c, v in m.categories.items():
            cat_totals[c] += v
    top = sorted(cat_totals.items(), key=lambda kv: -kv[1])[:3]
    if top and period_total:
        share = sum(v for _, v in top) / period_total * 100
        points.append(("Spend", f"Top categories: {', '.join(c for c, _ in top)} - "
                                f"{share:.0f}% of spend together.", "Executive Dashboard"))

    _, forecast_rows = _read_csv(inputs.get("forecast_csv"))
    if forecast_rows:
        ahead = forecast_rows[1:] or forecast_rows
        text = ", ".join(f"{_month_label(r['Month'])} {_money_text(_num(r['Projected total']) or 0)}"
                         for r in ahead)
        points.append(("Forecast", f"Forecast: {text}.", "Forecast"))

    _, budgets = _read_csv(inputs.get("budgets_csv"))
    if budgets:
        over = sum(1 for b in budgets if (_num(b.get("Used %")) or 0) >= 100)
        heading = sum(1 for b in budgets if (_num(b.get("Used %")) or 0) < 100
                      and (_num(b.get("Forecast %")) or 0) >= 100)
        points.append(("Budgets", f"{len(budgets)} budget(s): {over} already over, {heading} "
                                  "forecast to go over this period.", "Budgets"))

    savings, recs = _advisor_savings(inputs.get("advisor_csv"))
    if recs:
        points.append(("Savings", f"Advisor lists {recs} cost recommendation(s) worth up to "
                                  f"{_money_text(savings)} a year at retail prices.",
                       "Optimization"))
    _, waste = _read_csv(inputs.get("waste_csv"))
    if waste:
        cost = sum(_num(w.get("Last month cost")) or 0 for w in waste)
        points.append(("Savings", f"{len(waste)} idle or orphaned resource(s) cost "
                                  f"{_money_text(cost)} last month.", "Waste"))
    _, ahb = _read_csv(inputs.get("hybrid_benefit_csv"))
    not_using = sum(1 for a in ahb if a.get("Hybrid Benefit") != "Yes")
    if not_using:
        points.append(("Savings", f"{not_using} Windows or SQL resource(s) aren't using Azure "
                                  "Hybrid Benefit; worth checking if the customer owns "
                                  "licenses.", "Hybrid Benefit"))

    ris = _reservation_items(inputs.get("existing_csv"), today)
    if ris:
        under = sum(1 for x in ris if "Under-used" in x[8])
        expiring = sum(1 for x in ris if "Expir" in x[8])
        points.append(("Commitments", f"{len(ris)} reservation(s): {under} under "
                                      f"{UNDER_USED_PCT}% used, {expiring} expiring within "
                                      f"{EXPIRING_DAYS} days.", "Reservation Health"))
    plans = _savings_plan_items(inputs.get("savings_plans_csv"), today)
    if plans:
        under = sum(1 for x in plans if "Under-used" in x[9])
        expiring = sum(1 for x in plans if "Expir" in x[9])
        points.append(("Commitments", f"{len(plans)} savings plan(s): {under} under "
                                      f"{UNDER_USED_PCT}% used, {expiring} expiring within "
                                      f"{EXPIRING_DAYS} days.", "Savings Plan Health"))

    features, affected, passed, passed_resources = _upcoming_retirements(
        inputs.get("retirements_csv"), today)
    if passed:
        points.append(("Risk", f"{passed} service retirement(s) with the date passed"
                               + (f", still listing {passed_resources} resource(s)."
                                  if passed_resources else "."),
                       "Service Retirements"))
    if features:
        points.append(("Risk", f"{features} service retirement(s) in the next 12 months"
                               + (f", affecting {affected} resource(s)." if affected else "."),
                       "Service Retirements"))
    scores, _ = advisor_scores(inputs.get("advisor_score_csv"))
    if scores:
        parts = [f"{c.lower()} {scores[c]:.0f}" for c in ("Overall", "Cost") if c in scores]
        low = min(((c, v) for c, v in scores.items() if c != "Overall" and v is not None),
                  key=lambda kv: kv[1], default=None)
        text = "Advisor score: " + ", ".join(parts)
        if low:
            text += f"; lowest pillar is {low[0].lower()} at {low[1]:.0f}"
        points.append(("Health", text + ".", "Advisor Score"))
    tags, compliance = tag_compliance(inputs.get("tag_compliance_csv"))
    if compliance and tags:
        covered = sum(r["cost"] for r in compliance)
        ok = sum(r["cost"] for r in compliance if not r["missing"])
        if covered:
            points.append(("Governance", f"{ok / covered * 100:.0f}% of spend carries every "
                                         f"required tag ({', '.join(tags)}).", "Tag Compliance"))

    ws = _new_sheet(wb, "Executive Summary")
    wb.move_sheet(ws, offset=-wb.index(ws))
    wb.active = 0
    for sheet in wb.worksheets[1:]:
        sheet.sheet_view.tabSelected = False
    row = _banner(ws, st, "Executive Summary",
                  f"{months[0].label} to {latest.label}. Talking points for the cadence call. "
                  "The contents list and the tab names below open that tab.", 3)
    row = _section(ws, st, row, "Talking points")
    row = _table(ws, st, row, ["Area", "Talking point", "Detail in tab"],
                 [list(p) for p in points])
    for r in range(row - len(points), row):
        ws.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical="top")

    costs = defaultdict(float)
    info = {}
    for r in resource_rows or []:
        cost = (r.get("monthly_costs") or {}).get(latest.label, 0.0)
        if cost > 0 and r.get("resource"):
            costs[r["resource"]] += cost
            info[r["resource"]] = r
    biggest = sorted(costs.items(), key=lambda kv: -kv[1])[:top_n]
    if biggest:
        row = _section(ws, st, row + 1, f"Top {len(biggest)} resources in {latest.label}")
        _table(ws, st, row, ["Resource", "Subscription / Resource Group", "Cost"],
               [[_short(rid), " / ".join(x for x in (info[rid].get("subscription"),
                                                      info[rid].get("resource_group")) if x),
                 round(cost, 2)] for rid, cost in biggest], money={2})
    _widths(ws, [30, 90, 22])
    _link_sheet_names(ws)


# ---- tab order and contents ----------------------------------------------

# Workbook order, grouped by what a cadence call walks through.
# Names that only sometimes exist (the two breakdown titles, recommendation
# tabs, per-feature retirement tabs) are filled in by arrange_workbook.
_TAB_GROUPS = [
    ("Overview", ["Executive Summary", "Executive Dashboard", "Monthly Costs",
                  "Quarterly Summary"]),
    ("Spend", ["Subscription Breakdown", "Resource Group Breakdown", "Resource Groups",
               "Cost Movers", "Costs by Tag", "Tag Compliance"]),
    ("Outlook", ["Forecast", "Budgets"]),
    ("Savings", ["Optimization"]),
    ("Commitments", ["VM Reservations", "Reservation Health", "Savings Plan Health"]),
    ("Idle resources", ["Waste", "Hybrid Benefit"]),
    ("Health and risk", ["Advisor Score", "Service Retirements"]),
]
_LINK = "1A5276"
_TAB_COLORS = {
    "Overview": "0F2744",
    "Spend": "1F4E5F",
    "Outlook": "3D6B7A",
    "Savings": "1F6B4A",
    "Commitments": "3E5C76",
    "Idle resources": "A15C2F",
    "Health and risk": "7A3E55",
    "More": "5C6B73",
}


def _tab_groups(recommendation_tabs=(), retirement_tabs=()):
    groups = [(label, list(names)) for label, names in _TAB_GROUPS]
    by_label = dict(groups)
    by_label["Savings"].extend(recommendation_tabs or [])
    by_label["Health and risk"].extend(retirement_tabs or [])
    return groups


def _sheet_target(name):
    return "'" + name.replace("'", "''") + "'!A1"


def _hyperlink(cell, sheet, font):
    cell.hyperlink = "#" + _sheet_target(sheet)
    cell.font = font
    cell.value = sheet


def _link_font(st):
    return Font(name=st.normal.name, size=st.normal.size, color=_LINK, underline="single")


def _link_sheet_names(ws):
    """Turn any cell whose text is another tab's name into a link to that tab."""
    names = set(ws.parent.sheetnames) - {ws.title}
    font = _link_font(_Style(None))
    # The summary passes its own style through the cells already written; a
    # matching name is enough, and the link font stays readable on the banner.
    for row in ws.iter_rows(min_row=3):
        for cell in row:
            if isinstance(cell.value, str) and cell.value in names:
                _hyperlink(cell, cell.value, font)


def arrange_workbook(wb, recommendation_tabs=(), retirement_tabs=(), config=None):
    """Put the tabs in topic order and add a clickable contents list to the summary.

    Hidden sheets (the ones whose names start with an underscore) stay at the
    end and stay hidden. A visible sheet this list doesn't know about is kept,
    after the sheet it belongs nearest to, and listed under More.
    """
    groups = _tab_groups(recommendation_tabs, retirement_tabs)
    known = {name for _, names in groups for name in names}
    hidden = [ws.title for ws in wb.worksheets if ws.sheet_state != "visible"]
    leftovers = [ws.title for ws in wb.worksheets
                 if ws.title not in known and ws.sheet_state == "visible"]
    if leftovers:
        groups.append(("More", leftovers))

    ordered, seen = [], set()
    for _, names in groups:
        for name in names:
            if name in wb.sheetnames and name not in seen and name not in hidden:
                ordered.append(name)
                seen.add(name)
    ordered.extend(name for name in hidden if name in wb.sheetnames)
    for label, names in groups:
        color = _TAB_COLORS.get(label)
        if not color:
            continue
        for name in names:
            if name in wb.sheetnames and wb[name].sheet_state == "visible":
                wb[name].sheet_properties.tabColor = color
    for index, name in enumerate(ordered):
        current = wb.sheetnames.index(name)
        if current != index:
            wb.move_sheet(name, offset=index - current)

    if "Executive Summary" in wb.sheetnames:
        _add_contents(wb["Executive Summary"], groups, config)
        wb.active = wb.sheetnames.index("Executive Summary")
    else:
        wb.active = 0
    active = wb.active.title
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == active


def _add_contents(ws, groups, config):
    """Insert a topic-grouped, clickable list of the other tabs under the banner."""
    lines = []
    for label, names in groups:
        tabs = [name for name in names if name in ws.parent.sheetnames and name != ws.title
                and ws.parent[name].sheet_state == "visible"]
        for index, name in enumerate(tabs):
            lines.append((label if index == 0 else "", name))
    if not lines:
        return
    st = _Style(config)
    link = _link_font(st)
    ws.insert_rows(4, len(lines) + 2)
    ws.cell(row=4, column=1, value="Contents").font = st.section
    for offset, (label, name) in enumerate(lines):
        row = 5 + offset
        ws.cell(row=row, column=1, value=label).font = st.bold
        _hyperlink(ws.cell(row=row, column=2, value=name), name, link)
    _link_sheet_names(ws)
