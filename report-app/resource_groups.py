"""
resource_groups.py - Azure TAM Cost Dashboard Toolkit
Collapsible "Resource Groups" sheet (v1.12.0, Deliverable 2).

One summary row per subscription with a native Excel [+]/[-] outline button
that expands to reveal that subscription's resource groups. Only rendered when
the source provides a real Subscription -> Resource Group hierarchy (the Azure
Vantage "All Resources" detailed export).
"""
from collections import defaultdict

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

_FALLBACK_CONFIG = {
    "FONT_NAME": "Aptos",
    "TITLE_BANNER_FILL": "0F2744",
    "HEADER_FILL": "1F4E5F",
    "ACCENT_FILL": "E7EEF2",
    "CURRENCY_FMT": '"$"#,##0',
}


def add_resource_groups_sheet(wb, months, resource_rows, config=None):
    config = config or _FALLBACK_CONFIG
    month_labels = [m.label for m in months]

    hierarchy = defaultdict(lambda: defaultdict(lambda: defaultdict(float)))
    subs_with_rg = set()
    for rrow in resource_rows:
        sub = rrow.get("subscription") or "(unspecified)"
        rg = rrow.get("resource_group") or "(unspecified)"
        if sub == "(unspecified)":
            continue
        if rg and rg not in ("(unspecified)", "(no resource group)"):
            subs_with_rg.add(sub)
        for label, cost in rrow.get("monthly_costs", {}).items():
            hierarchy[sub][rg][label] += cost

    if len(hierarchy) < 1 or not subs_with_rg:
        return

    sheet_title = "Resource Groups"
    if sheet_title in wb.sheetnames:
        del wb[sheet_title]
    ws = wb.create_sheet(title=sheet_title)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.outlinePr.summaryBelow = False

    FN = config["FONT_NAME"]
    CURR = config["CURRENCY_FMT"]
    fill_dark = PatternFill("solid", fgColor=config["TITLE_BANNER_FILL"])
    fill_header = PatternFill("solid", fgColor=config["HEADER_FILL"])
    fill_light = PatternFill("solid", fgColor=config["ACCENT_FILL"])
    fill_sub = PatternFill("solid", fgColor="D5E4EC")
    title_font = Font(name=FN, size=16, color="FFFFFF", bold=True)
    white_bold = Font(name=FN, size=11, color="FFFFFF", bold=True)
    black_bold = Font(name=FN, size=11, color="000000", bold=True)
    sub_font = Font(name=FN, size=11, color="000000", bold=True)
    normal_font = Font(name=FN, size=10, color="000000")
    other_font = Font(name=FN, size=10, color="595959", italic=True)
    thin = Side(style="thin", color="D5DDE3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center")
    right = Alignment(horizontal="right", vertical="center")

    label_col = 2
    first_month_col = 3
    total_col = first_month_col + len(month_labels)
    ncols = total_col

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(row=1, column=1, value="Resource Groups by Subscription")
    c.font = title_font
    c.fill = fill_dark
    c.alignment = center
    ws.row_dimensions[1].height = 32

    hdr = 3
    ws.cell(row=hdr, column=label_col, value="Subscription / Resource Group")
    for j, lbl in enumerate(month_labels):
        ws.cell(row=hdr, column=first_month_col + j, value=lbl)
    ws.cell(row=hdr, column=total_col, value="Total")
    for cc in range(1, ncols + 1):
        x = ws.cell(row=hdr, column=cc)
        x.font = white_bold
        x.fill = fill_header
        x.alignment = center if cc >= first_month_col else left
        x.border = border
    ws.row_dimensions[hdr].height = 22

    r = hdr + 1
    grand = defaultdict(float)
    sub_totals = {s: sum(sum(rgm.values()) for rgm in hierarchy[s].values()) for s in hierarchy}
    for sub in sorted(hierarchy.keys(), key=lambda s: sub_totals[s], reverse=True):
        rg_map = hierarchy[sub]
        x = ws.cell(row=r, column=label_col, value=sub)
        x.font = sub_font
        x.fill = fill_sub
        x.alignment = left
        x.border = border
        sub_month = {lbl: sum(rg_map[rg].get(lbl, 0.0) for rg in rg_map) for lbl in month_labels}
        for j, lbl in enumerate(month_labels):
            v = round(sub_month[lbl], 2)
            grand[lbl] += v
            xc = ws.cell(row=r, column=first_month_col + j, value=v)
            xc.font = sub_font
            xc.fill = fill_sub
            xc.number_format = CURR
            xc.alignment = right
            xc.border = border
        xt = ws.cell(row=r, column=total_col, value=round(sum(sub_month.values()), 2))
        xt.font = sub_font
        xt.fill = fill_sub
        xt.number_format = CURR
        xt.alignment = right
        xt.border = border
        sub_row = r
        r += 1

        def _rg_sort_key(rg):
            is_other = rg.lower().startswith("all other")
            return (1 if is_other else 0, -sum(rg_map[rg].values()))

        for rg in sorted(rg_map.keys(), key=_rg_sort_key):
            is_other = rg.lower().startswith("all other")
            x = ws.cell(row=r, column=label_col, value=rg)
            x.font = other_font if is_other else normal_font
            x.alignment = left
            x.border = border
            rtot = 0.0
            for j, lbl in enumerate(month_labels):
                v = round(rg_map[rg].get(lbl, 0.0), 2)
                rtot += v
                xc = ws.cell(row=r, column=first_month_col + j, value=v)
                xc.font = other_font if is_other else normal_font
                xc.number_format = CURR
                xc.alignment = right
                xc.border = border
            xt = ws.cell(row=r, column=total_col, value=round(rtot, 2))
            xt.font = other_font if is_other else normal_font
            xt.number_format = CURR
            xt.alignment = right
            xt.border = border
            ws.row_dimensions[r].outline_level = 1
            ws.row_dimensions[r].hidden = True
            r += 1
        ws.row_dimensions[sub_row].collapsed = True

    x = ws.cell(row=r, column=label_col, value="GRAND TOTAL")
    x.font = black_bold
    x.fill = fill_light
    x.alignment = left
    x.border = border
    for j, lbl in enumerate(month_labels):
        xc = ws.cell(row=r, column=first_month_col + j, value=round(grand[lbl], 2))
        xc.font = black_bold
        xc.fill = fill_light
        xc.number_format = CURR
        xc.alignment = right
        xc.border = border
    xt = ws.cell(row=r, column=total_col, value=round(sum(grand.values()), 2))
    xt.font = black_bold
    xt.fill = fill_light
    xt.number_format = CURR
    xt.alignment = right
    xt.border = border

    ws.column_dimensions["A"].width = 3
    ws.column_dimensions[get_column_letter(label_col)].width = 42
    for j in range(len(month_labels)):
        ws.column_dimensions[get_column_letter(first_month_col + j)].width = 13
    ws.column_dimensions[get_column_letter(total_col)].width = 15
    ws.freeze_panes = ws.cell(row=hdr + 1, column=first_month_col).coordinate