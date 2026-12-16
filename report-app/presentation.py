"""A self-contained slide deck for a cadence review, saved next to the workbook.

The deck is one slide at a time, with an agenda and charts
drawn from the same cost data as the Excel report. Branding uses the CDW logo
files unchanged: the white logo on the dark title and closing slides, the red
logo on the white slides.
"""
import base64
import html
from collections import defaultdict
from datetime import date
from pathlib import Path

from insights import _col, _date, _money_text, _num, _read_csv

_LOGO_DIR = (Path(__file__).resolve().parent.parent / "cdw-c-2023-logos-dl-all"
             / "cdw-c-2023-logos-dl-png")
RED = "#CC0000"
INK = "#2B2B2B"
PREVIEW_ROWS = 8


def _logo(name):
    path = _LOGO_DIR / name
    if not path.is_file():
        return ""
    encoded = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:image/png;base64,{encoded}"


def _esc(value):
    return html.escape("" if value is None else str(value), quote=True)


def _money(value):
    return _money_text(value or 0)


def _slug(text):
    keep = []
    for ch in (text or "").lower():
        keep.append(ch if ch.isalnum() else "-")
    slug = "".join(keep).strip("-")
    while "--" in slug:
        slug = slug.replace("--", "-")
    return slug or "slide"


def _short_name(value):
    text = str(value or "").strip().rstrip("/")
    if "/" in text:
        text = text.split("/")[-1]
    return text or "(unnamed)"


def _bars(pairs, width=520, label_w=180, bar_max=250, row_h=28, value_fmt=None):
    """Horizontal bars. pairs are (label, number)."""
    pairs = [(label, float(value or 0)) for label, value in pairs if value]
    if not pairs:
        return ""
    top = max(abs(v) for _, v in pairs) or 1
    height = 16 + len(pairs) * row_h
    value_fmt = value_fmt or (lambda v: _money(v))
    parts = [f'<svg class="chart" viewBox="0 0 {width} {height}" width="{width}" '
             f'height="{height}" role="img" xmlns="http://www.w3.org/2000/svg">']
    for i, (label, value) in enumerate(pairs):
        y = 8 + i * row_h
        length = max(2, abs(value) / top * bar_max)
        shown = label if len(label) <= 28 else label[:26] + "…"
        parts.append(f'<text x="{label_w - 8}" y="{y + 15}" class="hl" text-anchor="end">'
                     f'<title>{_esc(label)}</title>{_esc(shown)}</text>')
        parts.append(f'<rect x="{label_w}" y="{y}" width="{length:.1f}" height="{row_h - 8}" '
                     f'fill="{RED}" rx="2"><title>{_esc(label)}: {_esc(value_fmt(value))}</title></rect>')
        parts.append(f'<text x="{label_w + length + 6:.1f}" y="{y + 15}" class="vl">'
                     f'{_esc(value_fmt(value))}</text>')
    parts.append("</svg>")
    return "".join(parts)


def _vbars(pairs, width=420, height=280):
    pairs = list(pairs)
    if not pairs:
        return ""
    top = max((float(v or 0) for _, v in pairs), default=0) or 1
    left, right, bottom, top_pad = 64, 16, 36, 16
    plot_w = width - left - right
    plot_h = height - bottom - top_pad
    gap = plot_w / max(len(pairs), 1)
    bar_w = min(36, gap * 0.6)
    parts = [f'<svg class="chart" viewBox="0 0 {width} {height}" width="{width}" '
             f'height="{height}" role="img" xmlns="http://www.w3.org/2000/svg">']
    for step in range(4):
        val = top * step / 3
        y = top_pad + plot_h - (val / top) * plot_h
        parts.append(f'<line x1="{left}" x2="{width - right}" y1="{y:.1f}" y2="{y:.1f}" class="grid"/>')
        parts.append(f'<text x="{left - 6}" y="{y + 4:.1f}" class="ax" text-anchor="end">'
                     f'{_esc(_money(val))}</text>')
    for i, (label, value) in enumerate(pairs):
        value = float(value or 0)
        h = (value / top) * plot_h
        x = left + i * gap + (gap - bar_w) / 2
        y = top_pad + plot_h - h
        parts.append(f'<rect x="{x:.1f}" y="{y:.1f}" width="{bar_w:.1f}" height="{max(h, 1):.1f}" '
                     f'fill="{RED}"><title>{_esc(label)}: {_esc(_money(value))}</title></rect>')
        parts.append(f'<text x="{x + bar_w / 2:.1f}" y="{height - 14}" class="ax" text-anchor="middle">'
                     f'{_esc(label)}</text>')
    parts.append("</svg>")
    return "".join(parts)


def _table(headers, rows, numeric=None, preview=PREVIEW_ROWS):
    numeric = set(numeric or [])
    body = []
    for i, row in enumerate(rows):
        extra = ' class="more"' if i >= preview else ""
        cells = []
        for j, cell in enumerate(row):
            cls = ' class="n"' if j in numeric else ""
            cells.append(f"<td{cls}>{_esc(cell)}</td>")
        body.append(f"<tr{extra}>{''.join(cells)}</tr>")
    head = "".join(f'<th class="{"n" if i in numeric else ""}">{_esc(h)}</th>'
                   for i, h in enumerate(headers))
    table = (f'<table class="dt"><thead><tr>{head}</tr></thead>'
             f'<tbody>{"".join(body)}</tbody></table>')
    if len(rows) <= preview:
        return f'<div class="tbl-wrap">{table}</div>'
    ident = "t" + str(abs(hash((tuple(headers), len(rows)))) % 100000)
    return (f'<div class="tbl-wrap" id="{ident}">{table}'
            f'<button type="button" class="more-btn" data-for="{ident}" data-n="{len(rows)}">'
            f'Show all {len(rows)} rows</button></div>')


class _Deck:
    def __init__(self, customer, period):
        self.customer = customer
        self.period = period
        self.slides = []
        self._ids = set()

    def add(self, title, kicker, body, group, subtitle="", blocks=None):
        base = _slug(title)
        sid, n = base, 2
        while sid in self._ids:
            sid = f"{base}-{n}"
            n += 1
        self._ids.add(sid)
        self.slides.append({"id": sid, "title": title, "kicker": kicker, "body": body,
                            "group": group, "subtitle": subtitle, "blocks": blocks or []})
        return sid


def _talking_points(months, resource_rows, extras, today):
    if not months:
        return []
    latest = months[-1]
    total = sum(m.computed_total for m in months)
    points = [("Spend", f"{_money(total)} over {len(months)} month(s), averaging "
                        f"{_money(total / len(months))} a month.", "monthly-costs")]
    if len(months) > 1:
        prev = months[-2]
        diff = latest.computed_total - prev.computed_total
        pct = f" ({diff / prev.computed_total * 100:+.1f}%)" if prev.computed_total else ""
        in_progress = tuple(latest.sort_key)[:2] == (today.year, today.month)
        note = (" The month is still in progress, so a drop is expected."
                if in_progress and diff < 0 else
                " The month is still in progress." if in_progress else "")
        points.append(("Trend", f"{latest.label} was {_money(latest.computed_total)}, "
                                f"{'up' if diff >= 0 else 'down'} {_money(abs(diff))}{pct} "
                                f"on {prev.label}.{note}", "cost-movers"))
    cats = defaultdict(float)
    for month in months:
        for name, value in month.categories.items():
            cats[name] += value
    top = sorted(cats.items(), key=lambda kv: -kv[1])[:3]
    if top and total:
        share = sum(v for _, v in top) / total * 100
        points.append(("Spend", "Top categories: " + ", ".join(name for name, _ in top)
                                + f" — {share:.0f}% of spend together.", "categories"))
    latest_rows = []
    for row in resource_rows:
        cost = row.get("monthly_costs", {}).get(latest.label, 0) or 0
        if cost:
            latest_rows.append((cost, row))
    if latest_rows:
        cost, row = max(latest_rows, key=lambda item: item[0])
        points.append(("Spend", f"Largest resource in {latest.label}: "
                                f"{_short_name(row.get('resource'))} at {_money(cost)}.",
                       "top-resources"))
    for area, text, goto in extras:
        points.append((area, text, goto))
    return points


def _fits_column(blocks):
    """A chart or table is short enough to share a slide with another one."""
    weight = 0
    for block in blocks or []:
        kind = block.get("type")
        if kind == "table":
            count = len(block.get("rows") or [])
            if count > 10:
                return False
            weight += count
        elif kind in ("bars", "vbars"):
            count = len(block.get("pairs") or [])
            if count > 10:
                return False
            weight += count
        elif kind in ("lede", "kpi"):
            weight += 1
        else:
            return False
    return weight > 0


def _pair_slides(items):
    """Place two short slides from the same section side by side."""
    paired, index = [], 0
    while index < len(items):
        current = items[index]
        nxt = items[index + 1] if index + 1 < len(items) else None
        if nxt and current[2] == nxt[2] and _fits_column(current[5]) and _fits_column(nxt[5]):
            sid, title, kicker, body, _subtitle, blocks = current
            sid2, title2, _kicker, body2, _subtitle2, blocks2 = nxt
            html = (f'<div class="split"><div><div class="cap">{_esc(title)}</div>{body}</div>'
                    f'<div><div class="cap" id="{_esc(sid2)}">{_esc(title2)}</div>{body2}</div></div>')
            paired.append((sid, f"{title} and {title2}", kicker, html, "", [{
                "type": "columns", "left_title": title, "right_title": title2,
                "left": blocks, "right": blocks2}]))
            index += 2
        else:
            paired.append(current)
            index += 1
    return paired


def _csv_rows(path):
    fields, rows = _read_csv(path)
    return fields or [], rows or []


def _build_slides(customer, period_label, months, resource_rows, today=None,
                  forecast_csv=None, budgets_csv=None, savings_plans_csv=None,
                  existing_csv=None, waste_csv=None, hybrid_benefit_csv=None,
                  tag_compliance_csv=None, advisor_score_csv=None,
                  retirements_csv=None, advisor_csv=None, top_n=10):
    """Return the ordered slides, or None when there is no cost data."""
    if not months:
        return None
    today = today or date.today()
    top_n = top_n or 10
    deck = _Deck(customer, period_label)
    white = _logo("cdw-c-2023-white.png")

    latest = months[-1]
    total = sum(m.computed_total for m in months)
    cats = defaultdict(float)
    for month in months:
        for name, value in month.categories.items():
            cats[name] += value
    top_cat = max(cats.items(), key=lambda kv: kv[1])[0] if cats else ""

    # Optional slides are recorded first so the summary can link to them.
    extras = []
    optional = []
    savings_kpi = None

    fields, rows = _csv_rows(forecast_csv)
    if rows:
        actual = _col(fields, "Actual")
        forecast = _col(fields, "Forecast", "Projected total")
        month_c = _col(fields, "Month")
        pairs = []
        for row in rows:
            value = _num(row.get(forecast)) if forecast else None
            if value is None and actual:
                value = _num(row.get(actual))
            if month_c and value:
                pairs.append((row.get(month_c) or "", value))
        shown = [(label, value, _money(value)) for label, value in pairs[-8:]]
        lede = "Azure's forecast for the open month and the months ahead, beside recent actual spend."
        body = f'<div class="lede">{_esc(lede)}</div>' + _bars(pairs[-8:])
        optional.append(("forecast", "Forecast", "Outlook", body, "Spend forecast", [
            {"type": "lede", "text": lede},
            {"type": "bars", "pairs": shown}]))
        if pairs:
            extras.append(("Forecast", "Forecast: " + ", ".join(
                f"{label} {_money(value)}" for label, value in pairs[:4]) + ".", "forecast"))

    fields, rows = _csv_rows(budgets_csv)
    if rows:
        name_c = _col(fields, "Budget", "Name")
        used_c = _col(fields, "Used %")
        pairs = [(row.get(name_c) or "Budget", _num(row.get(used_c)) or 0) for row in rows]
        ranked = sorted(pairs, key=lambda kv: -kv[1])[:10]
        lede = "Each budget beside the share of it already used."
        budget_headers = ["Budget", "Amount", "Current spend", "Used %", "Forecast %"]
        budget_rows = [[row.get("Budget") or "", _money(_num(row.get("Amount"))),
                        _money(_num(row.get("Current spend"))),
                        f"{_num(row.get('Used %')) or 0:.0f}%",
                        f"{_num(row.get('Forecast %')) or 0:.0f}%"] for row in rows]
        body = (f'<div class="lede">{_esc(lede)}</div>'
                + _bars(ranked, value_fmt=lambda v: f"{v:.0f}%")
                + _table(budget_headers, budget_rows, numeric={1, 2, 3, 4}))
        optional.append(("budgets", "Budgets", "Outlook", body, "Budgets vs actual", [
            {"type": "lede", "text": lede},
            {"type": "bars", "pairs": [(label, value, f"{value:.0f}%") for label, value in ranked]},
            {"type": "table", "headers": budget_headers, "rows": budget_rows, "numeric": [1, 2, 3, 4]}]))
        over = sum(1 for row in rows if (_num(row.get("Used %")) or 0) >= 100)
        extras.append(("Budgets", f"{len(rows)} budget(s): {over} already over.", "budgets"))

    fields, rows = _csv_rows(advisor_csv if isinstance(advisor_csv, (str, Path)) else None)
    if not rows and isinstance(advisor_csv, (list, tuple)):
        total_save, count = 0.0, 0
        for one in advisor_csv:
            f, r = _csv_rows(one)
            col = _col(f, "Potential Annual Cost Savings", "Annual savings",
                       "Potential annual savings")
            if not col:
                continue
            for row in r:
                value = _num(row.get(col))
                if value:
                    total_save += value
                    count += 1
        if count:
            sub = f"{count} Advisor recommendation(s)"
            savings_kpi = ("Potential annual savings", _money(total_save), sub, "")
            extras.append(("Savings", f"Advisor lists {count} cost recommendation(s) worth up to "
                                      f"{_money(total_save)} a year.", "optimization"))
    elif rows:
        col = _col(fields, "Potential Annual Cost Savings", "Annual savings",
                   "Potential annual savings")
        total_save = sum(_num(row.get(col)) or 0 for row in rows) if col else 0
        if total_save:
            sub = f"{len(rows)} Advisor recommendation(s)"
            savings_kpi = ("Potential annual savings", _money(total_save), sub, "")
            extras.append(("Savings", f"Advisor lists {len(rows)} cost recommendation(s) worth up to "
                                      f"{_money(total_save)} a year.", "optimization"))

    fields, rows = _csv_rows(savings_plans_csv)
    if rows:
        headers = ["Savings plan", "Term", "Hourly commitment", "Utilization 30 day", "Expires"]
        table_rows = [[row.get("Name") or "", row.get("Term") or "",
                       _money(_num(row.get("Hourly commitment"))),
                       row.get("Utilization % 30 Day") or "",
                       row.get("Expiration date") or ""] for row in rows]
        body = _table(headers, table_rows, numeric={2, 3})
        optional.append(("savings-plans", "Savings plans", "Savings", body, "Utilization and expiry", [
            {"type": "table", "headers": headers, "rows": table_rows, "numeric": [2, 3]}]))

    fields, rows = _csv_rows(existing_csv)
    if rows:
        headers = ["Reservation", "Type", "Region", "Quantity", "Utilization 30 day", "Expires"]
        table_rows = [[row.get("Name") or "", row.get("Type") or "", row.get("Region") or "",
                       row.get("Quantity") or "", row.get("Utilization % 30 Day") or "",
                       row.get("Expiration date") or ""] for row in rows]
        body = _table(headers, table_rows, numeric={3, 4})
        optional.append(("reservations", "Reservations", "Savings", body, "Current coverage", [
            {"type": "table", "headers": headers, "rows": table_rows, "numeric": [3, 4]}]))

    fields, rows = _csv_rows(waste_csv)
    if rows:
        cost = sum(_num(row.get("Last month cost")) or 0 for row in rows)
        lede = f"{len(rows)} idle or orphaned resource(s) cost {_money(cost)} last month."
        headers = ["Category", "Resource", "Subscription", "Last month"]
        table_rows = [[row.get("Category") or "", row.get("Resource Name") or "",
                       row.get("Subscription") or "", _money(_num(row.get("Last month cost")))]
                      for row in rows]
        body = f'<div class="lede">{_esc(lede)}</div>' + _table(headers, table_rows, numeric={3})
        optional.append(("waste", "Waste", "Savings", body, "Idle and orphaned resources", [
            {"type": "lede", "text": lede},
            {"type": "table", "headers": headers, "rows": table_rows, "numeric": [3]}]))
        extras.append(("Savings", f"{len(rows)} idle or orphaned resource(s) cost {_money(cost)} "
                                  "last month.", "waste"))

    fields, rows = _csv_rows(hybrid_benefit_csv)
    if rows:
        missing = [row for row in rows if (row.get("Hybrid Benefit") or "") != "Yes"]
        lede = f"{len(missing)} of {len(rows)} Windows or SQL resource(s) are not using Hybrid Benefit."
        headers = ["Type", "Name", "Subscription", "Hybrid Benefit"]
        table_rows = [[row.get("Resource type") or "", row.get("Name") or "",
                       row.get("Subscription") or "", row.get("Hybrid Benefit") or ""]
                      for row in rows]
        body = f'<div class="lede">{_esc(lede)}</div>' + _table(headers, table_rows)
        optional.append(("hybrid-benefit", "Hybrid Benefit", "Savings", body, "", [
            {"type": "lede", "text": lede},
            {"type": "table", "headers": headers, "rows": table_rows}]))

    fields, rows = _csv_rows(tag_compliance_csv)
    if rows:
        cost_c = _col(fields, "Period cost")
        known = {"Resource", "Subscription", "Resource Group", "Resource type", "Period cost"}
        tags = [name for name in fields if name not in known]
        covered = sum(_num(row.get(cost_c)) or 0 for row in rows) if cost_c else 0
        shares = []
        for tag in tags:
            tagged = sum(_num(row.get(cost_c)) or 0 for row in rows if str(row.get(tag) or "").strip())
            if covered:
                shares.append((tag, tagged / covered * 100))
        lede = ("Share of spend on resources that still exist"
                + (f", {_money(covered)} of {_money(total)}." if covered else "."))
        body = (f'<div class="lede">{_esc(lede)}</div>'
                + _bars(shares, value_fmt=lambda v: f"{v:.0f}%"))
        optional.append(("tag-compliance", "Tag compliance", "Spend", body, "Required tags", [
            {"type": "lede", "text": lede},
            {"type": "bars", "pairs": [(label, value, f"{value:.0f}%") for label, value in shares]}]))

    fields, rows = _csv_rows(advisor_score_csv)
    if rows:
        headers = ["Subscription", "Category", "Score", "Potential increase"]
        table_rows = [[row.get("Subscription") or "", row.get("Category") or "",
                       row.get("Score") or "", row.get("Potential increase") or ""]
                      for row in rows]
        body = _table(headers, table_rows, numeric={2, 3})
        optional.append(("advisor-score", "Advisor score", "Health", body, "", [
            {"type": "table", "headers": headers, "rows": table_rows, "numeric": [2, 3]}]))

    fields, rows = _csv_rows(retirements_csv)
    if rows:
        headers = ["Service", "Feature", "Retirement date", "Resources"]
        table_rows = []
        for row in rows:
            when = row.get("Retirement Date") or ""
            parsed = _date(when)
            if parsed and parsed < today:
                when = f"{parsed.isoformat()} (date passed)"
            table_rows.append([row.get("Service Name") or "", row.get("Retiring Feature") or "",
                               when, row.get("# Resources") or ""])
        body = _table(headers, table_rows, numeric={3})
        optional.append(("retirements", "Service retirements", "Health", body, "", [
            {"type": "table", "headers": headers, "rows": table_rows, "numeric": [3]}]))

    points = _talking_points(months, resource_rows, extras, today)
    items = []
    for area, text, goto in points:
        klass = {"Spend": "a-spend", "Trend": "a-trend", "Forecast": "a-forecast",
                 "Budgets": "a-budgets", "Savings": "a-savings"}.get(area, "a-risk")
        items.append(f'<li><span class="area {klass}">{_esc(area)}</span>'
                     f'<span class="tp">{_esc(text)}</span>'
                     f'<a class="goto" href="#{_esc(goto)}" data-goto="{_esc(goto)}">Open →</a></li>')
    summary_html = f'<ul class="talking">{"".join(items)}</ul>'
    summary_blocks = [{"type": "points", "items": [{"area": area, "text": text} for area, text, _ in points]}]
    deck.add("Executive summary", "Executive summary", summary_html,
             "Executive summary", period_label, summary_blocks)

    resource_pairs = []
    for row in resource_rows:
        cost = row.get("monthly_costs", {}).get(latest.label, 0) or 0
        if cost:
            where = " / ".join(part for part in (row.get("subscription"), row.get("resource_group"))
                               if part)
            resource_pairs.append((cost, _short_name(row.get("resource")), where))
    resource_pairs.sort(reverse=True)
    if resource_pairs:
        shown = resource_pairs[:top_n]
        headers = ["Resource", "Subscription / resource group", latest.label]
        table_rows = [[name, where, _money(cost)] for cost, name, where in shown]
        table_html = _table(headers, table_rows, numeric={2})
        table_block = {"type": "table", "headers": headers, "rows": table_rows, "numeric": [2]}
        caption = f"Top {len(shown)} resources in {latest.label}"
        # A short list sits beside the talking points. A long one keeps its own slide.
        if len(shown) <= 12:
            deck.slides[-1]["body"] = (
                f'<div class="split"><div>{summary_html}</div>'
                f'<div><div class="cap" id="top-resources">{_esc(caption)}</div>{table_html}</div></div>')
            deck.slides[-1]["blocks"] = [{"type": "columns", "left_title": "",
                                          "right_title": caption, "left": summary_blocks,
                                          "right": [table_block]}]
            deck._ids.add("top-resources")
        else:
            deck.add(caption, "Executive summary", table_html, "Executive summary",
                     blocks=[table_block])
            deck.slides[-1]["id"] = "top-resources"
            deck._ids.add("top-resources")

    first = months[0]
    growth = ((latest.computed_total - first.computed_total) / first.computed_total * 100
              if len(months) > 1 and first.computed_total else None)
    kpis = [
        ("Latest monthly cost", _money(latest.computed_total), latest.label, ""),
        ("Total spend", _money(total), "Full reporting period", ""),
        ("Average per month", _money(total / len(months)), f"{len(months)} months", ""),
    ]
    if growth is not None:
        kpis.insert(1, ("Change since first month", f"{'↑' if growth >= 0 else '↓'} {abs(growth):.1f}%",
                        f"vs. {first.label}", "up" if growth > 0 else "down" if growth < 0 else ""))
    if top_cat:
        kpis.append(("Top category", top_cat, _money(cats[top_cat]), ""))
    if savings_kpi:
        kpis.append(savings_kpi)
    cards = []
    for label, value, sub, klass in kpis:
        anchor = ' id="optimization"' if label == "Potential annual savings" else ""
        cards.append(f'<div class="kpi {klass}"{anchor}><div class="kpi-l">{_esc(label)}</div>'
                     f'<div class="kpi-v">{_esc(value)}</div><div class="kpi-s">{_esc(sub)}</div></div>')
    month_pairs = [(m.label.replace(" 20", " "), m.computed_total) for m in months]
    cat_pairs = sorted(cats.items(), key=lambda kv: -kv[1])[:10]
    month_block = {"type": "vbars", "caption": "Total by month",
                   "pairs": [(label, value, _money(value)) for label, value in month_pairs]}
    cat_block = {"type": "bars", "caption": "Top categories for the period",
                 "pairs": [(label, value, _money(value)) for label, value in cat_pairs]}
    charts = (
        '<div class="split">'
        '<div class="panel"><div class="cap" id="monthly-costs">Total by month</div>'
        + _vbars(month_pairs, width=540, height=280) + "</div>"
        '<div class="panel"><div class="cap" id="categories">Top categories for the period</div>'
        + _bars(cat_pairs, width=520, label_w=150, bar_max=220) + "</div></div>")
    deck.add("Executive dashboard", "Overview",
             f'<div class="kpi-grid">{"".join(cards)}</div>{charts}',
             "Overview", f"Reporting period: {period_label}",
             [{"type": "kpis", "cards": [{"label": label, "value": value, "sub": sub, "tone": klass}
                                         for label, value, sub, klass in kpis]},
              {"type": "columns", "left_title": "Total by month",
               "right_title": "Top categories for the period",
               "left": [month_block], "right": [cat_block]}])
    deck._ids.update(("monthly-costs", "categories", "optimization"))

    by_sub = defaultdict(float)
    by_group = defaultdict(lambda: defaultdict(float))
    for row in resource_rows:
        sub = row.get("subscription") or "(unspecified)"
        group = row.get("resource_group") or "(unspecified)"
        cost = sum(row.get("monthly_costs", {}).values())
        by_sub[sub] += cost
        by_group[sub][group] += cost
    if by_sub:
        sub_pairs = sorted(by_sub.items(), key=lambda kv: -kv[1])[:10]
        sub_html = ('<div class="panel"><div class="cap">Top subscriptions for the period</div>'
                    + _bars(sub_pairs, width=520, label_w=150, bar_max=220) + "</div>")
        sub_block = {"type": "bars", "caption": "Top subscriptions for the period",
                     "pairs": [(label, value, _money(value)) for label, value in sub_pairs]}
        group_rows = []
        for sub, _cost in sorted(by_sub.items(), key=lambda kv: -kv[1])[:12]:
            group_rows.append(("grp", [sub, _money(by_sub[sub])]))
            groups = sorted(by_group[sub].items(), key=lambda kv: -kv[1])[:8]
            for name, cost in groups:
                group_rows.append(("", [name, _money(cost)]))
        headers = ["Subscription / resource group", "Period total"]
        html_rows = list(group_rows)
        # custom table so subscription rows stay bold
        rendered = []
        for i, (kind, cells) in enumerate(html_rows):
            extra = " more" if i >= PREVIEW_ROWS else ""
            cls = f' class="grp{extra}"' if kind == "grp" else (f' class="{extra.strip()}"' if extra else "")
            rendered.append("<tr" + cls + ">" + "".join(
                f'<td class="{"n" if j else ""}">{_esc(cell)}</td>' for j, cell in enumerate(cells))
                            + "</tr>")
        ident = "resource-groups"
        table = (f'<div class="tbl-wrap" id="{ident}"><table class="dt"><thead><tr>'
                 + "".join(f'<th class="{"n" if i else ""}">{_esc(h)}</th>' for i, h in enumerate(headers))
                 + f'</tr></thead><tbody>{"".join(rendered)}</tbody></table>')
        if len(html_rows) > PREVIEW_ROWS:
            table += (f'<button type="button" class="more-btn" data-for="{ident}" '
                      f'data-n="{len(html_rows)}">Show all {len(html_rows)} rows</button>')
        table += "</div>"
        group_block = {"type": "table", "headers": headers,
                       "rows": [cells for _, cells in html_rows], "numeric": [1],
                       "bold": [i for i, (kind, _) in enumerate(html_rows) if kind == "grp"]}
        # A short group list shares the subscription chart. A long one needs the full slide.
        if len(html_rows) <= 10:
            deck.add("Subscriptions and resource groups", "Spend",
                     f'<div class="split"><div>{sub_html}</div><div>{table}</div></div>',
                     "Spend", "Spend by subscription, then resource group",
                     [{"type": "columns", "left_title": "Top subscriptions",
                       "right_title": "Resource groups", "left": [sub_block],
                       "right": [group_block]}])
            deck.slides[-1]["id"] = "subscriptions"
            deck._ids.add("resource-groups")
        else:
            deck.add("Subscriptions", "Spend", sub_html, "Spend",
                     blocks=[sub_block])
            deck.slides[-1]["id"] = "subscriptions"
            deck.add("Resource groups", "Spend", table, "Spend",
                     "Spend by subscription, then resource group", [group_block])
            deck.slides[-1]["id"] = "resource-groups"

    if len(months) > 1:
        prev = months[-2]
        names = set(prev.categories) | set(latest.categories)
        changes = []
        for name in names:
            delta = latest.categories.get(name, 0) - prev.categories.get(name, 0)
            if abs(delta) >= 1:
                changes.append((delta, name))
        changes.sort(key=lambda item: -abs(item[0]))
        increases = [(name, delta) for delta, name in changes if delta > 0][:6]
        decreases = [(name, abs(delta)) for delta, name in changes if delta < 0][:6]
        lede = (f"The biggest category changes between {prev.label} and {latest.label}. "
                "If the latest month is still open, decreases are expected.")
        body = (f'<div class="lede">{_esc(lede)}</div>'
                '<div class="split"><div class="panel"><div class="cap">Increases</div>'
                + (_bars(increases) or "<p>No increases.</p>")
                + '</div><div class="panel"><div class="cap">Decreases</div>'
                + (_bars(decreases) or "<p>No decreases.</p>") + "</div></div>")
        deck.add("Cost movers", "Spend", body, "Spend", f"{prev.label} to {latest.label}",
                 [{"type": "split", "lede": lede,
                   "left_title": "Increases", "left_empty": "No increases.",
                   "left": [(label, value, _money(value)) for label, value in increases],
                   "right_title": "Decreases", "right_empty": "No decreases.",
                   "right": [(label, value, _money(value)) for label, value in decreases]}])
        deck.slides[-1]["id"] = "cost-movers"

    for sid, title, kicker, body, subtitle, blocks in _pair_slides(optional):
        deck.add(title, kicker, body, kicker if kicker != "Savings" else "Savings", subtitle, blocks)
        deck.slides[-1]["id"] = sid

    # Title, agenda and close wrap the story.
    logo_white = (f'<img class="logo logo-light" src="{white}" alt="CDW">' if white else "")
    title_body = (
        f'<div class="title-wrap"><div class="brand">{logo_white}'
        f'<div class="brand-t">Cloud TAM</div></div>'
        f'<div class="t-kicker">Azure TAM Cadence Review</div>'
        f'<h1 class="t-cust">{_esc(customer)}</h1>'
        f'<div class="t-meta"><div><span>Period</span><b>{_esc(period_label)}</b></div>'
        f'<div><span>Prepared</span><b>{_esc(today.strftime("%d %b %Y"))}</b></div></div>'
        f'<div class="t-foot">Walk the agenda, then open the workbook for the full tables.</div></div>')
    title = {"id": "title", "title": f"{customer} Azure TAM Cadence Review", "kicker": "",
             "body": title_body, "group": "Open", "subtitle": "", "kind": "title", "blocks": [],
             "customer": customer, "period": period_label,
             "prepared": today.strftime("%d %b %Y"),
             "foot": "Walk the agenda, then open the workbook for the full tables."}
    groups = []
    for slide in deck.slides:
        if not groups or groups[-1][0] != slide["group"]:
            groups.append((slide["group"], []))
        groups[-1][1].append(slide)
    cards = []
    for index, (group, members) in enumerate(groups, start=1):
        links = "".join(f'<li><a href="#{_esc(s["id"])}" data-goto="{_esc(s["id"])}">'
                        f'{_esc(s["title"])}</a></li>' for s in members)
        cards.append(f'<div class="ag-card"><div class="ag-n">{index:02d}</div>'
                     f'<div class="ag-t"><a href="#{_esc(members[0]["id"])}" '
                     f'data-goto="{_esc(members[0]["id"])}">{_esc(group)}</a></div>'
                     f'<ul>{links}</ul></div>')
    agenda = {"id": "agenda", "title": "Agenda", "kicker": "Azure TAM Cadence Review",
              "body": f'<div class="agenda">{"".join(cards)}</div>', "group": "Open",
              "subtitle": "", "kind": "",
              "blocks": [{"type": "agenda", "groups": [
                  {"name": group, "items": [s["title"] for s in members]}
                  for group, members in groups]}]}
    close = {"id": "close", "title": "Close", "kicker": "",
             "body": (f'<div class="title-wrap"><div class="brand">{logo_white}</div>'
                      f'<h1 class="t-cust">Thank you</h1>'
                      f'<div class="t-meta"><div><span>Customer</span><b>{_esc(customer)}</b></div>'
                      f'<div><span>Period</span><b>{_esc(period_label)}</b></div></div></div>'),
             "group": "Close", "subtitle": "", "kind": "title", "blocks": [],
             "closing": True, "customer": customer, "period": period_label}
    return [title, agenda, *deck.slides, close]


def _emit_html(path, ordered, customer):
    raw = _logo("cdw-c-2023-rgb.png")
    logo_red = f'<img class="logo logo-red" src="{raw}" alt="CDW">' if raw else ""
    frames, menu = [], []
    for index, slide in enumerate(ordered, start=1):
        kind = slide.get("kind") or ""
        if kind == "title":
            inner = slide["body"]
            section = f'<section class="slide" aria-label="Slide {index}: {_esc(slide["title"])}">{inner}</section>'
        else:
            sub = f'<div class="s-sub">{_esc(slide["subtitle"])}</div>' if slide.get("subtitle") else ""
            brand = f'<div class="head-logo">{logo_red}</div>' if logo_red else ""
            section = (
                f'<section class="slide" aria-label="Slide {index}: {_esc(slide["title"])}">'
                f'<header class="s-head"><div class="kicker">{_esc(slide["kicker"])}</div>'
                f'<h2 class="s-title">{_esc(slide["title"])}</h2>{sub}{brand}</header>'
                f'<div class="s-body">{slide["body"]}</div>'
                f'<footer class="s-foot"><span>{_esc(customer)}</span>'
                f'<span>{index} / {len(ordered)}</span></footer></section>')
        frames.append(f'<div class="frame{" title-slide" if kind == "title" else ""}" '
                      f'id="{_esc(slide["id"])}" data-title="{_esc(slide["title"])}">{section}</div>')
        menu.append(f'<a href="#{_esc(slide["id"])}" data-goto="{_esc(slide["id"])}">'
                    f'{index:02d}  {_esc(slide["title"])}</a>')
    page = (_PAGE
            .replace("{title}", _esc(f"{customer} Azure TAM Cadence Review"))
            .replace("{customer}", _esc(customer))
            .replace("{frames}", "\n".join(frames))
            .replace("{menu}", "\n".join(menu))
            .replace("{red}", RED)
            .replace("{ink}", INK)
            .replace("{{", "{")
            .replace("}}", "}"))
    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(page, encoding="utf-8")
    return out


def write_presentation(path, customer, period_label, months, resource_rows, **kwargs):
    """Write the web review. Returns the path, or None when there is no cost data."""
    ordered = _build_slides(customer, period_label, months, resource_rows, **kwargs)
    if not ordered:
        return None
    return _emit_html(path, ordered, customer)


def write_reviews(path, customer, period_label, months, resource_rows, formats, **kwargs):
    """Write the selected review files next to path. Returns {format: Path}."""
    import logging
    log = logging.getLogger("dashboard")
    wanted = set(formats or [])
    ordered = _build_slides(customer, period_label, months, resource_rows, **kwargs)
    if not ordered:
        return {}
    stem = Path(path).with_suffix("")
    made = {}
    if "web" in wanted:
        try:
            log.info("  Building the web review...")
            made["web"] = _emit_html(stem.with_suffix(".html"), ordered, customer)
        except Exception:
            log.exception("  The web review could not be built.")
    office = wanted & {"pdf", "pptx"}
    if office:
        from office_deck import write_pdf, write_pptx
        if "pdf" in office:
            try:
                log.info("  Building the PDF...")
                made["pdf"] = write_pdf(stem.with_suffix(".pdf"), ordered, customer)
            except Exception:
                log.exception("  The PDF could not be built.")
        if "pptx" in office:
            try:
                log.info("  Building the PowerPoint...")
                made["pptx"] = write_pptx(stem.with_suffix(".pptx"), ordered, customer)
            except Exception:
                log.exception("  The PowerPoint could not be built.")
    return made


_PAGE = """<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'; img-src data:; base-uri 'none'; form-action 'none'">
<title>{title}</title>
<style>
*{{box-sizing:border-box}}
html,body{{margin:0;padding:0;background:#1b1b1d;color:#222;font-family:"Segoe UI",Calibri,"Helvetica Neue",Arial,sans-serif}}
a{{color:{red}}}
.frame{{margin:24px auto;width:1280px}}
.slide{{position:relative;width:1280px;height:720px;background:#fff;overflow:hidden;display:flex;flex-direction:column;box-shadow:0 10px 40px rgba(0,0,0,.35)}}
.js .frame{{display:none;margin:0;width:auto}}
.js .frame.active{{display:block;position:fixed;inset:0}}
.js .frame .slide{{position:absolute;left:50%;top:50%;transform:translate(-50%,-50%) scale(var(--s,1));transform-origin:50% 50%}}
.s-head{{padding:22px 44px 10px;border-bottom:1px solid #eee;flex:0 0 auto;position:relative}}
.s-head:before{{content:"";position:absolute;left:0;top:22px;width:8px;height:52px;background:{red}}}
.head-logo{{position:absolute;right:44px;top:16px}}
.logo{{display:block;height:auto}}
.logo-red{{width:96px}}
.logo-light{{width:168px}}
.kicker{{font-size:13px;letter-spacing:.14em;text-transform:uppercase;color:{red};font-weight:700}}
.s-title{{font-size:30px;font-weight:700;color:{ink};margin:2px 0 0;line-height:1.15;max-width:980px}}
.s-sub{{font-size:15px;color:#666;margin-top:3px}}
.s-body{{flex:1 1 auto;overflow:auto;padding:14px 44px 12px;font-size:14px}}
.s-foot{{flex:0 0 auto;height:34px;display:flex;align-items:center;justify-content:space-between;padding:0 44px;font-size:11.5px;color:#888;border-top:1px solid #eee}}
.lede{{background:#faf3f3;border-left:4px solid {red};padding:8px 14px;margin:0 0 12px;font-size:15px;color:#333}}
.cap{{font-weight:700;color:{ink};margin:6px 0 6px;font-size:14px}}
.panel{{background:#fafafa;border:1px solid #eee;border-radius:6px;padding:10px 12px;margin-bottom:12px}}
.split{{display:grid;grid-template-columns:1fr 1fr;gap:18px;align-items:start}}
.split > *{{min-width:0}}
.split .talking li{{grid-template-columns:88px minmax(0,1fr) 64px;gap:8px;font-size:13px}}
.split .talking .tp{{min-width:0}}
.split .talking .goto{{white-space:nowrap}}
table.dt{{border-collapse:collapse;width:100%;font-size:12.5px}}
table.dt th{{background:{ink};color:#fff;text-align:left;padding:6px 8px;font-weight:600;white-space:nowrap}}
table.dt td{{padding:5px 8px;border-bottom:1px solid #eee;vertical-align:top}}
table.dt tbody tr:nth-child(even){{background:#fafafa}}
table.dt tr.grp td{{font-weight:700;background:#f6f6f6}}
.n{{text-align:right;white-space:nowrap;font-variant-numeric:tabular-nums}}
tr.more{{display:none}}
.tbl-wrap.expanded tr.more{{display:table-row}}
.more-btn{{margin-top:6px;background:#fff;border:1px solid {red};color:{red};border-radius:14px;padding:4px 14px;font-size:12px;cursor:pointer}}
.more-btn:hover{{background:{red};color:#fff}}
.kpi-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:10px;margin-bottom:12px}}
.kpi{{background:#fff;border:1px solid #e6e6e6;border-top:4px solid {red};border-radius:6px;padding:9px 12px}}
.kpi-l{{font-size:11.5px;text-transform:uppercase;letter-spacing:.06em;color:#777;font-weight:600}}
.kpi-v{{font-size:24px;font-weight:700;color:{ink};margin-top:2px}}
.kpi-s{{font-size:11.5px;color:#888}}
.kpi.up .kpi-v{{color:#B00000}}.kpi.down .kpi-v{{color:#1E7B34}}
svg.chart{{display:block;max-width:100%;height:auto}}
svg .grid{{stroke:#e6e6e6;stroke-width:1}}
svg .ax{{font-size:11px;fill:#777}}
svg .hl{{font-size:12px;fill:#333}}
svg .vl{{font-size:11.5px;fill:#222;font-weight:600}}
.talking{{list-style:none;margin:0;padding:0}}
.talking li{{display:grid;grid-template-columns:120px 1fr 90px;gap:12px;align-items:center;padding:7px 0;border-bottom:1px solid #eee;font-size:15px}}
.talking .area{{font-size:11.5px;font-weight:700;text-transform:uppercase;letter-spacing:.06em;background:{ink};color:#fff;border-radius:3px;padding:3px 8px;text-align:center}}
.talking .a-spend,.talking .a-trend{{background:{red}}}
.talking .a-savings{{background:#1E7B34}}
.talking .a-forecast,.talking .a-budgets{{background:#5B6770}}
.goto{{font-size:12.5px;text-decoration:none;font-weight:600;color:{red}}}
.agenda{{display:grid;grid-template-columns:repeat(4,1fr);gap:14px}}
.ag-card{{border:1px solid #eee;border-top:4px solid {red};border-radius:6px;padding:10px 14px;background:#fff}}
.ag-n{{font-size:12px;color:{red};font-weight:800}}
.ag-t a{{font-size:17px;font-weight:700;color:{ink};text-decoration:none}}
.ag-card ul{{margin:6px 0 0;padding-left:16px;font-size:12.5px;line-height:1.55}}
.ag-card ul a{{color:#444;text-decoration:none}}
.title-slide .slide{{background:{ink}}}
.title-wrap{{padding:70px 80px;color:#fff;height:100%;display:flex;flex-direction:column}}
.brand{{display:flex;align-items:center;gap:18px}}
.brand-t{{font-size:16px;letter-spacing:.12em;text-transform:uppercase;opacity:.9}}
.t-kicker{{margin-top:70px;font-size:18px;letter-spacing:.14em;text-transform:uppercase;color:#ffb3b3;font-weight:700}}
.t-cust{{font-size:54px;margin:8px 0 26px;line-height:1.05;max-width:900px}}
.t-meta{{display:flex;gap:46px}}
.t-meta span{{display:block;font-size:12px;text-transform:uppercase;letter-spacing:.12em;opacity:.7}}
.t-meta b{{font-size:18px}}
.t-foot{{margin-top:auto;font-size:13px;opacity:.7}}
.chrome{{display:none}}
.js .chrome{{display:flex}}
#progress{{position:fixed;left:0;top:0;height:4px;background:{red};z-index:50}}
#controls{{position:fixed;right:14px;top:10px;z-index:60;gap:6px;align-items:center;background:rgba(30,30,32,.82);padding:6px 8px;border-radius:22px;color:#fff;font-size:13px}}
#controls button{{background:transparent;border:0;color:#fff;font-size:15px;cursor:pointer;padding:4px 9px;border-radius:14px}}
#controls button:hover{{background:{red}}}
#counter{{min-width:64px;text-align:center;font-variant-numeric:tabular-nums}}
#menu{{position:fixed;top:0;left:0;bottom:0;width:320px;background:#fff;z-index:70;flex-direction:column;box-shadow:4px 0 30px rgba(0,0,0,.4);transform:translateX(-105%);transition:transform .2s;overflow:auto;padding:18px}}
#menu.open{{transform:none;display:flex}}
#menu a{{display:block;color:{ink};text-decoration:none;padding:6px 4px;border-bottom:1px solid #f2f2f2;font-size:14px}}
#menu a.cur{{color:{red};font-weight:700}}
.mclose{{align-self:flex-end;border:0;background:{red};color:#fff;border-radius:14px;padding:4px 10px;cursor:pointer}}
.js body.overview{{overflow:auto}}
.js body.overview .frame{{display:block;position:relative;margin:12px;transform:scale(.28);transform-origin:0 0;width:1280px;height:720px}}
</style></head>
<body data-deck="{customer}">
<div id="progress"></div>
<div id="controls" class="chrome">
  <button type="button" id="b-menu" title="Contents">☰</button>
  <button type="button" id="b-prev" title="Previous">‹</button>
  <span id="counter">1 / 1</span>
  <button type="button" id="b-next" title="Next">›</button>
</div>
<nav id="menu"><button type="button" class="mclose">Close</button>{menu}</nav>
<div id="deck">
{frames}
</div>
<script>
(function(){{
  var d=document, root=d.documentElement; root.classList.add('js');
  var frames=[].slice.call(d.querySelectorAll('.frame')), cur=0, W=1280, H=720;
  var counter=d.getElementById('counter'), bar=d.getElementById('progress'), menu=d.getElementById('menu');
  var links=[].slice.call(menu.querySelectorAll('a[data-goto]'));
  function fit(){{ var s=Math.min(innerWidth/W, innerHeight/H)*0.96; root.style.setProperty('--s', s); }}
  function idx(id){{
    if(!id) return -1;
    for(var i=0;i<frames.length;i++){{
      if(frames[i].id===id) return i;
      if(/^[A-Za-z0-9_-]+$/.test(id) && frames[i].querySelector('#'+id)) return i;
    }}
    return -1;
  }}
  function show(i){{
    i=Math.max(0, Math.min(frames.length-1, i));
    frames[cur].classList.remove('active');
    cur=i; frames[cur].classList.add('active');
    counter.textContent=(cur+1)+' / '+frames.length;
    bar.style.width=((cur+1)/frames.length*100)+'%';
    links.forEach(function(a){{ a.classList.toggle('cur', a.getAttribute('data-goto')===frames[cur].id); }});
    var h='#'+frames[cur].id;
    if(location.hash!==h){{ try{{ history.replaceState(null,'',h); }}catch(e){{}} }}
    d.title=frames[cur].getAttribute('data-title');
  }}
  d.addEventListener('keydown', function(e){{
    if(e.ctrlKey||e.metaKey||e.altKey) return;
    var k=e.key;
    if(k==='ArrowRight'||k==='ArrowDown'||k==='PageDown'||k===' '){{ e.preventDefault(); show(cur+1); }}
    else if(k==='ArrowLeft'||k==='ArrowUp'||k==='PageUp'||k==='Backspace'){{ e.preventDefault(); show(cur-1); }}
    else if(k==='Home'){{ e.preventDefault(); show(0); }}
    else if(k==='End'){{ e.preventDefault(); show(frames.length-1); }}
    else if(k==='m'||k==='M'||k==='Escape'){{ menu.classList.toggle('open'); }}
  }});
  d.addEventListener('click', function(e){{
    var a=e.target.closest('[data-goto]');
    if(a){{ e.preventDefault(); menu.classList.remove('open'); show(idx(a.getAttribute('data-goto'))); return; }}
    var b=e.target.closest('.more-btn');
    if(b){{ var w=d.getElementById(b.getAttribute('data-for')); var on=!w.classList.contains('expanded');
      w.classList.toggle('expanded', on);
      b.textContent=on?'Show fewer rows':'Show all '+b.getAttribute('data-n')+' rows'; }}
  }});
  d.getElementById('b-prev').onclick=function(){{ show(cur-1); }};
  d.getElementById('b-next').onclick=function(){{ show(cur+1); }};
  d.getElementById('b-menu').onclick=function(){{ menu.classList.toggle('open'); }};
  menu.querySelector('.mclose').onclick=function(){{ menu.classList.remove('open'); }};
  addEventListener('resize', fit);
  addEventListener('hashchange', function(){{ var i=idx(location.hash.slice(1)); if(i>=0) show(i); }});
  fit(); var start=idx(decodeURIComponent(location.hash.slice(1))); show(start<0?0:start);
}})();
</script>
</body></html>
"""
