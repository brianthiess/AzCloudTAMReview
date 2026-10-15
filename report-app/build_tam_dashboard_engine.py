#!/usr/bin/env python3
"""
build_tam_dashboard.py - Azure Cost Executive Dashboard Generator
Author:  Zach Allen (TAM - Azure) cadence reporting
Version: 1.12.0  (Multi-cloud, Quarterly Summary, collapsible Resource Groups,
         Reservations-by-Type, stacked category chart, "Cloud" branding,
         generate_dashboard() library entry point for the Web App)
"""
from __future__ import annotations
import argparse
import csv
import logging
import os
import re
import sys
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
import openpyxl
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from optimization import add_optimization_sheet
from reservations import add_reservations_sheet
from simple_recommendations import add_simple_recommendations_sheets
from retirements import add_retirements_sheet, add_retirements_detail_sheets
from resource_groups import add_resource_groups_sheet
import insights

log = logging.getLogger("dashboard")
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.data_source import NumFmt
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText, Text
from openpyxl.chart.title import Title
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import (
    CharacterProperties,
    ListStyle,
    Paragraph,
    ParagraphProperties,
    RegularTextRun,
    RichTextProperties,
)

CONFIG = {
    "BAR_COLOR": "0F2744",
    "FONT_NAME": "Aptos",
    "TITLE_BANNER_FILL": "0F2744",
    "HEADER_FILL": "1F4E5F",
    "ACCENT_FILL": "E7EEF2",
    "GREY_FILL": "F6F8FA",
    "SOURCE_NUMBER_COLOR": "1A5276",
    "FORMULA_COLOR": "1A2332",
    "CROSS_SHEET_COLOR": "0E7C5A",
    "CURRENCY_FMT": '"$"#,##0',
    "PERCENT_FMT": "0.0%",
}

NS_TO_CATEGORY = {
    "microsoft.avs": "Compute",
    "microsoft.compute": "Compute",
    "microsoft.web": "Compute",
    "microsoft.containerinstance": "Containers",
    "microsoft.containerregistry": "Containers",
    "microsoft.containerservice": "Containers",
    "microsoft.network": "Networking",
    "microsoft.storage": "Storage",
    "microsoft.recoveryservices": "Storage",
    "microsoft.sql": "Databases",
    "microsoft.dbformysql": "Databases",
    "microsoft.dbforpostgresql": "Databases",
    "microsoft.documentdb": "Databases",
    "microsoft.eventhub": "Analytics",
    "microsoft.datafactory": "Analytics",
    "microsoft.synapse": "Analytics",
    "microsoft.powerbidedicated": "Analytics",
    "microsoft.fabric": "Analytics",
    "microsoft.operationalinsights": "Management and Governance",
    "microsoft.insights": "Management and Governance",
    "microsoft.monitor": "Management and Governance",
    "microsoft.automation": "Management and Governance",
    "microsoft.management": "Management and Governance",
    "microsoft.keyvault": "Security",
    "microsoft.security": "Security",
    "microsoft.botservice": "AI + Machine Learning",
    "microsoft.cognitiveservices": "AI + Machine Learning",
    "microsoft.machinelearningservices": "AI + Machine Learning",
    "microsoft.visualstudio": "Developer Tools",
    "microsoft.devops": "Developer Tools",
    "microsoft.apimanagement": "Integration",
    "microsoft.servicebus": "Integration",
    "microsoft.logic": "Integration",
    "microsoft.saas": "Other",
}
DEFAULT_CATEGORY = "Other"

DASH    = chr(45)
UNDER   = chr(95)
DELTA   = chr(916)
ARROW_U = chr(8593)
ARROW_D = chr(8595)
EM_DASH = chr(8212)

DELTA_RED   = "B42318"
DELTA_GREEN = "0E7C5A"
DELTA_GRAY  = "5C6B73"

NOISE_THRESHOLD = 0.50

RESOURCE_SHEET_NAME = "_ResourceData"

YEAR_MONTH_PATTERN = re.compile(r"^(\d{4})" + DASH + r"(\d{1,2})$")
FILENAME_DATE_PATTERNS = [
    re.compile(r"\((\d{2})[" + UNDER + DASH + r"](\d{2})[" + UNDER + DASH + r"](\d{4})\s+to\s+\d{2}[" + UNDER + DASH + r"]\d{2}[" + UNDER + DASH + r"]\d{4}\)"),
    re.compile(r"(?<!\d)(\d{2})[" + UNDER + DASH + r"](\d{2})[" + UNDER + DASH + r"](\d{4})(?!\d)"),
    re.compile(r"(?<!\d)(\d{4})" + DASH + r"(\d{2})(?!\d)"),
]
MONTH_NAMES_SHORT = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
                     "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
MONTH_NAMES_FULL = ["January", "February", "March", "April", "May", "June",
                    "July", "August", "September", "October", "November", "December"]
MONTH_INDEX = {n.lower(): i + 1 for i, n in enumerate(MONTH_NAMES_SHORT)}
MONTH_INDEX.update({n.lower(): i + 1 for i, n in enumerate(MONTH_NAMES_FULL)})


@dataclass
class MonthData:
    label: str
    sort_key: tuple
    categories: dict = field(default_factory=dict)
    source_total: float = None
    source_file: str = ""
    reservation_detail: list = field(default_factory=list)
    savings_plan_detail: list = field(default_factory=list)
    excluded_commit: float = 0.0

    @property
    def computed_total(self):
        return sum(self.categories.values())

    @property
    def reconciliation_delta(self):
        if self.source_total is None:
            return 0.0
        return self.computed_total - self.source_total


def compute_delta(prior, current):
    prior = float(prior or 0.0)
    current = float(current or 0.0)
    delta = current - prior

    if prior == 0.0 and current >= NOISE_THRESHOLD:
        label = "$" + format(current, ",.2f") + " " + ARROW_U + " NEW"
        return {"label": label, "color": DELTA_RED, "is_new": True}

    if abs(delta) < NOISE_THRESHOLD:
        return {"label": EM_DASH, "color": DELTA_GRAY, "is_new": False}

    if delta > 0:
        label = "$" + format(delta, ",.2f") + " " + ARROW_U
        return {"label": label, "color": DELTA_RED, "is_new": False}

    label = "-$" + format(abs(delta), ",.2f") + " " + ARROW_D
    return {"label": label, "color": DELTA_GREEN, "is_new": False}


def _csv_first_rows(path, n=3):
    rows = []
    with path.open("r", newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        for i, row in enumerate(reader):
            if i >= n:
                break
            rows.append([c.strip() for c in row])
    return rows


def _looks_like_year_month(s):
    if not isinstance(s, str):
        return False
    m = YEAR_MONTH_PATTERN.match(s.strip())
    if not m:
        return False
    year = int(m.group(1))
    month = int(m.group(2))
    return 2000 <= year <= 2100 and 1 <= month <= 12


def detect_format(path):
    suffix = path.suffix.lower()
    if suffix == ".csv":
        first_rows = _csv_first_rows(path, n=2)
        if not first_rows:
            raise ValueError(path.name + ": file is empty")
        headers = [h.lower() for h in first_rows[0]]
        has_subscription = any("subscription" in h for h in headers)
        has_resource = any(h in {"resource", "resource id", "resourceid"} for h in headers)
        ym_count = sum(1 for h in first_rows[0] if _looks_like_year_month(h))
        if has_subscription and has_resource and ym_count >= 1:
            return "inscape_wide"
        has_cost = any(h == "cost" for h in headers)
        if has_resource and has_cost:
            return "inscape_long"
        raise ValueError(
            path.name + ": CSV format not recognized. Headers: " + str(first_rows[0])
        )
    if suffix in {".xlsx", ".xls"}:
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        sample = []
        ym_count = 0
        for r in range(1, 6):
            for c in range(1, min(ws.max_column or 1, 40) + 1):
                v = ws.cell(row=r, column=c).value
                if isinstance(v, str):
                    sv = v.strip()
                    sample.append(sv.lower())
                    if _looks_like_year_month(sv):
                        ym_count += 1
        wb.close()
        if any("sum of cost" in s for s in sample):
            return "pivot"
        if any("subscription" in s for s in sample) and ym_count >= 1:
            return "inscape_wide"
        if any("resource id" in s or s == "resource" for s in sample):
            return "inscape_long"
        raise ValueError(path.name + ": could not detect format.")
    raise ValueError(path.name + ": unsupported file type (" + suffix + ")")


def _parse_month_header_pair(row2_cell, row3_cell):
    if row2_cell is None or row3_cell is None:
        return None
    m_name = str(row2_cell).strip()
    y = row3_cell
    if not m_name or m_name.lower() not in MONTH_INDEX:
        return None
    try:
        year = int(y)
    except (TypeError, ValueError):
        return None
    m_idx = MONTH_INDEX[m_name.lower()]
    label = MONTH_NAMES_SHORT[m_idx - 1] + " " + str(year)
    return label, (year, m_idx)


def _resource_data_sheet_names(wb):
    """_ResourceData, then _ResourceData (2), (3), ... in part order."""
    names = [RESOURCE_SHEET_NAME] if RESOURCE_SHEET_NAME in wb.sheetnames else []
    extras = []
    prefix = re.escape(RESOURCE_SHEET_NAME) + r" \((\d+)\)"
    for name in wb.sheetnames:
        match = re.fullmatch(prefix, name)
        if match:
            extras.append((int(match.group(1)), name))
    names.extend(name for _, name in sorted(extras))
    return names


def _read_one_resource_sheet(ws):
    rows = list(ws.iter_rows(values_only=True))
    if not rows or len(rows) < 2:
        return []
    headers = [str(h).strip() if h is not None else "" for h in rows[0]]
    if len(headers) < 4:
        return []
    month_col_positions = []
    for i, h in enumerate(headers[3:], start=3):
        if re.fullmatch(r"\d{4}-\d{2}", h):
            month_col_positions.append((i, h))
    resource_rows = []
    for row in rows[1:]:
        if not row or all(v in (None, "") for v in row):
            continue
        sub = str(row[0]).strip() if row[0] is not None else "(unspecified)"
        rg = str(row[1]).strip() if len(row) > 1 and row[1] is not None else "(unspecified)"
        rid = str(row[2]).strip() if len(row) > 2 and row[2] is not None else ""
        monthly_costs = {}
        for col_idx, ym_label in month_col_positions:
            if col_idx >= len(row):
                continue
            raw = row[col_idx]
            if raw in (None, ""):
                continue
            try:
                cost = float(raw)
            except (TypeError, ValueError):
                continue
            year, month = ym_label.split("-")
            label = MONTH_NAMES_SHORT[int(month) - 1] + " " + year
            monthly_costs[label] = cost
        resource_rows.append({
            "subscription": sub or "(unspecified)",
            "resource_group": rg or "(unspecified)",
            "resource": rid,
            "monthly_costs": monthly_costs,
        })
    return resource_rows


def _read_resource_data_sheet(wb, path_name):
    resource_rows = []
    for name in _resource_data_sheet_names(wb):
        resource_rows.extend(_read_one_resource_sheet(wb[name]))
    return resource_rows


def _read_reservation_detail(wb, sheet_name="_ReservationDetail"):
    """Read the hidden _ReservationDetail sheet written by inscape_to_pivot.
    Returns (per_type_rows, excluded_commit_total). per_type_rows is a list of
    {"label": str, "monthly": {short_label: cost}}."""
    SHEET = sheet_name
    if SHEET not in wb.sheetnames:
        return [], 0.0
    ws = wb[SHEET]
    rows = list(ws.iter_rows(values_only=True))
    if not rows or len(rows) < 2:
        return [], 0.0
    headers = [str(h).strip() if h is not None else "" for h in rows[0]]
    month_positions = []
    excl_col = None
    for i, h in enumerate(headers):
        if re.fullmatch(r"\d{4}-\d{2}", h):
            month_positions.append((i, h))
        if h == "ExcludedCommitmentTotal":
            excl_col = i
    per_type = []
    for row in rows[1:]:
        if not row:
            continue
        label = str(row[0]).strip() if row[0] is not None else ""
        if not label:
            continue
        monthly = {}
        for col_idx, ym in month_positions:
            if col_idx < len(row) and row[col_idx] not in (None, ""):
                try:
                    cost = float(row[col_idx])
                except (TypeError, ValueError):
                    continue
                y, mo = ym.split("-")
                monthly[MONTH_NAMES_SHORT[int(mo) - 1] + " " + y] = cost
        if monthly:
            per_type.append({"label": label, "monthly": monthly})
    excluded_total = 0.0
    if excl_col is not None and len(rows) > 1 and excl_col < len(rows[1]):
        try:
            excluded_total = float(rows[1][excl_col] or 0.0)
        except (TypeError, ValueError):
            excluded_total = 0.0
    return per_type, excluded_total


def parse_pivot_format(path):
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    label_cols = []
    month_labels = []
    for col in range(1, ws.max_column + 1):
        v2 = ws.cell(row=2, column=col).value
        if isinstance(v2, str) and v2.strip().lower() in MONTH_INDEX:
            v3 = ws.cell(row=3, column=col).value
            parsed = _parse_month_header_pair(v2, v3)
            if parsed is None:
                parsed = _parse_month_header_pair(v2, ws.cell(row=2, column=col + 1).value)
            if parsed:
                for try_col in (col, col + 1):
                    v_try = ws.cell(row=3, column=try_col).value
                    if isinstance(v_try, str) and v_try.strip().lower() == "row labels":
                        label_cols.append(try_col)
                        month_labels.append(parsed)
                        break
    if not label_cols:
        wb.close()
        raise ValueError(path.name + ": could not locate month/Row Labels columns")
    months = []
    for (label, sort_key), lc in zip(month_labels, label_cols):
        vc = lc + 1
        md = MonthData(label=label, sort_key=sort_key, source_file=path.name)
        for r in range(4, ws.max_row + 1):
            label_cell = ws.cell(row=r, column=lc)
            val_cell = ws.cell(row=r, column=vc)
            lbl = label_cell.value
            val = val_cell.value
            if lbl is None:
                continue
            lbl_str = str(lbl).strip()
            if lbl_str.lower() == "grand total":
                try:
                    md.source_total = float(val) if val is not None else 0.0
                except (TypeError, ValueError):
                    pass
                continue
            indent = (label_cell.alignment.indent or 0.0) if label_cell.alignment else 0.0
            if indent == 0.0:
                try:
                    fval = float(val) if val is not None else 0.0
                except (TypeError, ValueError):
                    fval = 0.0
                md.categories[lbl_str] = fval
        months.append(md)
    resource_rows = _read_resource_data_sheet(wb, path.name)
    reservation_detail, excluded_commit = _read_reservation_detail(wb)
    savings_plan_detail, _ = _read_reservation_detail(wb, "_SavingsPlanDetail")
    wb.close()
    for _m in months:
        _m.reservation_detail = reservation_detail
        _m.savings_plan_detail = savings_plan_detail
        _m.excluded_commit = excluded_commit
    return months, resource_rows


def parse_resource_id(rid):
    if not isinstance(rid, str):
        return (None, None)
    s = rid.lower()
    if "/providers/" not in s:
        return (None, None)
    tail = s.split("/providers/", 1)[1]
    parts = tail.split("/")
    if len(parts) < 2:
        return (None, None)
    return (parts[0], parts[1])


def extract_month_from_filename(path):
    name = path.name
    for pat in FILENAME_DATE_PATTERNS:
        m = pat.search(name)
        if not m:
            continue
        groups = m.groups()
        if len(groups) == 3 and len(groups[0]) == 2:
            month = int(groups[0])
            year = int(groups[2])
        elif len(groups) == 2:
            year = int(groups[0])
            month = int(groups[1])
        else:
            continue
        if 1 <= month <= 12 and 2000 <= year <= 2100:
            return (MONTH_NAMES_SHORT[month - 1] + " " + str(year), (year, month))
    return None


def parse_inscape_long_format(path, override_month=None):
    rows = []
    if path.suffix.lower() == ".csv":
        with path.open("r", newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            reader.fieldnames = [h.strip() for h in (reader.fieldnames or [])]
            for r in reader:
                rows.append({k.strip(): (v.strip() if isinstance(v, str) else v)
                             for k, v in r.items()})
    else:
        wb = load_workbook(path, data_only=True, read_only=True)
        ws = wb.active
        headers = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
        for row in ws.iter_rows(min_row=2, values_only=True):
            rec = {}
            for h, v in zip(headers, row):
                if isinstance(v, str):
                    v = v.strip()
                rec[h] = v
            rows.append(rec)
        wb.close()
    if not rows:
        raise ValueError(path.name + ": no data rows found")
    sample_keys = list(rows[0].keys())
    cost_key = next((k for k in sample_keys if k.lower() == "cost"), None)
    rid_key = next((k for k in sample_keys if k.lower() in
                    {"resource id", "resourceid", "resource"}), None)
    if cost_key is None or rid_key is None:
        raise ValueError(path.name + ": missing required columns.")
    month_info = override_month or extract_month_from_filename(path)
    if month_info is None:
        raise ValueError(path.name + ": could not determine month.")
    label, sort_key = month_info
    md = MonthData(label=label, sort_key=sort_key, source_file=path.name)
    raw_total = 0.0
    for r in rows:
        rid = r.get(rid_key, "")
        try:
            cost = float(r.get(cost_key, 0) or 0)
        except (TypeError, ValueError):
            continue
        raw_total += cost
        ns, _rt = parse_resource_id(rid)
        cat = NS_TO_CATEGORY.get(ns, DEFAULT_CATEGORY) if ns else DEFAULT_CATEGORY
        md.categories[cat] = md.categories.get(cat, 0.0) + cost
    md.source_total = raw_total
    return md


def _parse_ym_label(s):
    m = YEAR_MONTH_PATTERN.match(s.strip())
    if not m:
        return None
    year = int(m.group(1))
    month = int(m.group(2))
    if not (2000 <= year <= 2100 and 1 <= month <= 12):
        return None
    return (MONTH_NAMES_SHORT[month - 1] + " " + str(year), (year, month))


def parse_inscape_wide_format(path):
    if path.suffix.lower() == ".csv":
        with path.open("r", newline="", encoding="utf-8-sig") as f:
            reader = csv.reader(f)
            all_rows = list(reader)
    else:
        wb = load_workbook(path, data_only=True, read_only=True)
        ws = wb.active
        all_rows = []
        for row in ws.iter_rows(values_only=True):
            all_rows.append([
                str(c).strip() if c is not None and not isinstance(c, (int, float))
                else c
                for c in row
            ])
        wb.close()
    if not all_rows:
        raise ValueError(path.name + ": file is empty")
    headers = [str(h).strip() if h is not None else "" for h in all_rows[0]]
    headers_lower = [h.lower() for h in headers]

    def find_col(*candidates):
        for cand in candidates:
            for i, h in enumerate(headers_lower):
                if h == cand.lower():
                    return i
        return None

    sub_name_idx = find_col("Subscription name", "Subscription Name", "Subscription")
    rg_idx = find_col("Resource group name", "Resource Group Name",
                      "Resource group", "ResourceGroup")
    resource_idx = find_col("Resource", "Resource Id", "ResourceId")
    if resource_idx is None:
        raise ValueError(path.name + ": no 'Resource' column found.")
    month_columns = []
    for i, h in enumerate(headers):
        parsed = _parse_ym_label(h) if h else None
        if parsed:
            label, sort_key = parsed
            month_columns.append((i, label, sort_key))
    if not month_columns:
        raise ValueError(path.name + ": no monthly columns found.")
    month_columns.sort(key=lambda x: x[2])
    month_data = {}
    for col_idx, label, sort_key in month_columns:
        month_data[sort_key] = MonthData(label=label, sort_key=sort_key,
                                         source_file=path.name)
    raw_totals = {sk: 0.0 for _, _, sk in month_columns}
    resource_rows = []
    for row in all_rows[1:]:
        if not row or all(v in (None, "") for v in row):
            continue
        while len(row) < len(headers):
            row.append(None)
        rid = row[resource_idx]
        if not rid:
            continue
        rid_str = str(rid).strip()
        ns, _ = parse_resource_id(rid_str)
        category = NS_TO_CATEGORY.get(ns, DEFAULT_CATEGORY) if ns else DEFAULT_CATEGORY
        subscription = ""
        if sub_name_idx is not None and sub_name_idx < len(row):
            subscription = str(row[sub_name_idx] or "").strip()
        resource_group = ""
        if rg_idx is not None and rg_idx < len(row):
            resource_group = str(row[rg_idx] or "").strip()
        monthly_costs = {}
        for col_idx, label, sort_key in month_columns:
            if col_idx >= len(row):
                continue
            raw_val = row[col_idx]
            if raw_val in (None, ""):
                continue
            try:
                cost = float(raw_val)
            except (TypeError, ValueError):
                continue
            md = month_data[sort_key]
            md.categories[category] = md.categories.get(category, 0.0) + cost
            raw_totals[sort_key] += cost
            monthly_costs[label] = cost
        resource_rows.append({
            "subscription": subscription or "(unspecified)",
            "resource_group": resource_group or "(unspecified)",
            "resource": rid_str,
            "monthly_costs": monthly_costs,
        })
    for sk, md in month_data.items():
        md.source_total = raw_totals[sk]
    months = [month_data[sk] for _, _, sk in month_columns]
    return months, resource_rows


def combine_months(month_data_lists):
    flat = []
    for lst in month_data_lists:
        flat.extend(lst)
    flat.sort(key=lambda m: m.sort_key)
    return flat


def reconcile(months, tolerance=0.01):
    warnings = []
    errors = []
    for m in months:
        delta = m.reconciliation_delta
        msg = ("  " + m.label + ": categories=$" + ("%0.2f" % m.computed_total) +
               "  source=$" + ("%0.2f" % (m.source_total or 0)) +
               "  diff=$" + ("%+0.4f" % delta))
        if abs(delta) > tolerance:
            errors.append(msg + "  X FAILED")
        else:
            warnings.append(msg + "  OK")
    if errors:
        raise ValueError("Reconciliation failed:\n" + "\n".join(errors))
    return warnings


QUARTER_OF_MONTH = {1: 1, 2: 1, 3: 1, 4: 2, 5: 2, 6: 2,
                    7: 3, 8: 3, 9: 3, 10: 4, 11: 4, 12: 4}


def _quarter_label(qkey):
    return "Q" + str(qkey[1]) + " " + str(qkey[0])


def _half_label(hkey):
    return "H" + str(hkey[1]) + " " + str(hkey[0])


def _pct_change_label(prior, curr):
    """Return (label, color) for a quarter/half over quarter/half % change.
    Cost increase is red (concerning); decrease is green (savings)."""
    prior = float(prior or 0.0)
    curr = float(curr or 0.0)
    if prior == 0.0 and curr == 0.0:
        return (EM_DASH, DELTA_GRAY)
    if prior == 0.0 and curr > 0.0:
        return ("NEW " + ARROW_U, DELTA_RED)
    change = (curr - prior) / prior
    if abs(change) < 0.0005:
        return (EM_DASH, DELTA_GRAY)
    if change > 0:
        return ("+" + format(change * 100, ",.1f") + "% " + ARROW_U, DELTA_RED)
    return (format(change * 100, ",.1f") + "% " + ARROW_D, DELTA_GREEN)


def add_quarterly_summary_sheet(wb, months, config=CONFIG, position=None):
    """Quarterly rollup by category with QoQ % change, plus a half-year
    (H1/H2) comparison when at least two half-years of data are present.
    Calendar quarters: Q1=Jan-Mar, Q2=Apr-Jun, Q3=Jul-Sep, Q4=Oct-Dec."""
    if not months:
        return

    FN = config["FONT_NAME"]
    CURR = config["CURRENCY_FMT"]
    fill_dark = PatternFill("solid", fgColor=config["TITLE_BANNER_FILL"])
    fill_header = PatternFill("solid", fgColor=config["HEADER_FILL"])
    fill_light = PatternFill("solid", fgColor=config["ACCENT_FILL"])
    title_font = Font(name=FN, size=16, color="FFFFFF", bold=True)
    white_bold = Font(name=FN, size=11, color="FFFFFF", bold=True)
    black_bold = Font(name=FN, size=11, color="000000", bold=True)
    normal_font = Font(name=FN, size=11, color="000000")
    thin = Side(style="thin", color="D5DDE3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    top_thick = Side(style="medium", color="0F2744")
    top_border = Border(left=thin, right=thin, top=top_thick, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    right = Alignment(horizontal="right", vertical="center")

    quarter_totals = defaultdict(lambda: defaultdict(float))
    quarter_months = defaultdict(set)
    for m in months:
        year, mon = m.sort_key
        qk = (year, QUARTER_OF_MONTH[mon])
        quarter_months[qk].add(mon)
        for cat, val in m.categories.items():
            quarter_totals[qk][cat] += float(val)
    # Show only complete calendar quarters (all three of the quarter's months
    # present). A partial quarter at the edge of the reporting window would
    # otherwise be compared against full quarters and read as a false ~2/3 drop.
    quarters = sorted(qk for qk in quarter_totals
                      if len(quarter_months[qk]) == 3)

    grand = defaultdict(float)
    for qk in quarters:
        for cat, val in quarter_totals[qk].items():
            grand[cat] += val
    cat_order = sorted(grand.keys(), key=lambda c: grand[c], reverse=True)

    sheet_title = "Quarterly Summary"
    if sheet_title in wb.sheetnames:
        del wb[sheet_title]
    ws = wb.create_sheet(title=sheet_title)
    ws.sheet_view.showGridLines = False

    if not quarters:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
        c = ws.cell(row=1, column=1,
                    value=sheet_title + " " + EM_DASH + " Cloud Cost by Category")
        c.font = title_font
        c.fill = fill_dark
        c.alignment = center
        ws.row_dimensions[1].height = 32
        note = ws.cell(row=3, column=1,
                       value="Quarterly trend will appear once a full calendar "
                             "quarter (three months) of data is available.")
        note.font = normal_font
        ws.column_dimensions["A"].width = 60
        return

    col_seq = []
    for i, qk in enumerate(quarters):
        col_seq.append(("q", qk))
        if i > 0:
            col_seq.append(("d", (quarters[i - 1], qk)))
    total_col = 1 + len(col_seq) + 1

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_col)
    c = ws.cell(row=1, column=1, value=sheet_title + " " + EM_DASH + " Cloud Cost by Category")
    c.font = title_font
    c.fill = fill_dark
    c.alignment = center
    ws.row_dimensions[1].height = 32

    hdr = 3
    ws.cell(row=hdr, column=1, value="Category")
    col = 2
    for kind, key in col_seq:
        if kind == "q":
            label = _quarter_label(key)
            if key == quarters[0]:
                label += " (Baseline)"
        else:
            label = DELTA
        ws.cell(row=hdr, column=col, value=label)
        col += 1
    ws.cell(row=hdr, column=total_col, value="Total")
    for cc_col in range(1, total_col + 1):
        cc = ws.cell(row=hdr, column=cc_col)
        cc.font = white_bold
        cc.fill = fill_header
        cc.alignment = center
        cc.border = border
    ws.row_dimensions[hdr].height = 30

    start = hdr + 1
    for ri, cat in enumerate(cat_order):
        r = start + ri
        cc = ws.cell(row=r, column=1, value=cat)
        cc.font = normal_font
        cc.alignment = left
        cc.border = border
        col = 2
        rowtotal = 0.0
        for kind, key in col_seq:
            if kind == "q":
                v = round(quarter_totals[key][cat], 2)
                rowtotal += v
                cc = ws.cell(row=r, column=col, value=v)
                cc.font = normal_font
                cc.number_format = CURR
                cc.alignment = right
                cc.border = border
            else:
                prev_qk, cur_qk = key
                label, color = _pct_change_label(
                    quarter_totals[prev_qk][cat], quarter_totals[cur_qk][cat])
                cc = ws.cell(row=r, column=col, value=label)
                cc.font = Font(name=FN, size=11, color=color)
                cc.alignment = right
                cc.border = border
            col += 1
        cc = ws.cell(row=r, column=total_col, value=round(rowtotal, 2))
        cc.font = black_bold
        cc.fill = fill_light
        cc.number_format = CURR
        cc.alignment = right
        cc.border = border

    last_data = start + len(cat_order) - 1
    gr = last_data + 1
    cc = ws.cell(row=gr, column=1, value="Grand Total")
    cc.font = black_bold
    cc.fill = fill_light
    cc.alignment = left
    cc.border = top_border
    qgrand = {qk: sum(quarter_totals[qk].values()) for qk in quarters}
    col = 2
    for kind, key in col_seq:
        L = get_column_letter(col)
        if kind == "q":
            formula = "=SUM(" + L + str(start) + ":" + L + str(last_data) + ")"
            cc = ws.cell(row=gr, column=col, value=formula)
            cc.font = black_bold
            cc.fill = fill_light
            cc.number_format = CURR
            cc.alignment = right
            cc.border = top_border
        else:
            prev_qk, cur_qk = key
            label, color = _pct_change_label(qgrand[prev_qk], qgrand[cur_qk])
            cc = ws.cell(row=gr, column=col, value=label)
            cc.font = Font(name=FN, size=11, color=color, bold=True)
            cc.fill = fill_light
            cc.alignment = right
            cc.border = top_border
        col += 1
    Ltot = get_column_letter(total_col)
    cc = ws.cell(row=gr, column=total_col,
                 value="=SUM(" + Ltot + str(start) + ":" + Ltot + str(last_data) + ")")
    cc.font = black_bold
    cc.fill = fill_light
    cc.number_format = CURR
    cc.alignment = right
    cc.border = top_border

    halves = defaultdict(lambda: defaultdict(float))
    half_qcount = defaultdict(int)
    for qk in quarters:
        y, qn = qk
        hk = (y, 1 if qn <= 2 else 2)
        half_qcount[hk] += 1
        for cat, val in quarter_totals[qk].items():
            halves[hk][cat] += val
    # A half-year is only shown once both of its quarters are complete.
    hkeys = sorted(hk for hk in halves if half_qcount[hk] == 2)

    if len(hkeys) >= 2:
        hstart = gr + 3
        hcol_seq = []
        for i, hk in enumerate(hkeys):
            hcol_seq.append(("h", hk))
            if i > 0:
                hcol_seq.append(("d", (hkeys[i - 1], hk)))
        h_last_col = 1 + len(hcol_seq)
        ws.merge_cells(start_row=hstart, start_column=1, end_row=hstart, end_column=h_last_col)
        c = ws.cell(row=hstart, column=1, value="Half-Year Comparison")
        c.font = title_font
        c.fill = fill_dark
        c.alignment = center
        ws.row_dimensions[hstart].height = 24
        hhdr = hstart + 1
        ws.cell(row=hhdr, column=1, value="Category")
        ws.row_dimensions[hhdr].height = 30
        col = 2
        for kind, key in hcol_seq:
            if kind == "h":
                label = _half_label(key)
                if key == hkeys[0]:
                    label += " (Baseline)"
            else:
                label = DELTA
            ws.cell(row=hhdr, column=col, value=label)
            col += 1
        for cc_col in range(1, h_last_col + 1):
            cc = ws.cell(row=hhdr, column=cc_col)
            cc.font = white_bold
            cc.fill = fill_header
            cc.alignment = center
            cc.border = border
        hdata = hhdr + 1
        for ri, cat in enumerate(cat_order):
            r = hdata + ri
            cc = ws.cell(row=r, column=1, value=cat)
            cc.font = normal_font
            cc.alignment = left
            cc.border = border
            col = 2
            for kind, key in hcol_seq:
                if kind == "h":
                    v = round(halves[key][cat], 2)
                    cc = ws.cell(row=r, column=col, value=v)
                    cc.font = normal_font
                    cc.number_format = CURR
                    cc.alignment = right
                    cc.border = border
                else:
                    pk, ck = key
                    label, color = _pct_change_label(halves[pk][cat], halves[ck][cat])
                    cc = ws.cell(row=r, column=col, value=label)
                    cc.font = Font(name=FN, size=11, color=color)
                    cc.alignment = right
                    cc.border = border
                col += 1
        hlast = hdata + len(cat_order) - 1
        hgr = hlast + 1
        cc = ws.cell(row=hgr, column=1, value="Grand Total")
        cc.font = black_bold
        cc.fill = fill_light
        cc.alignment = left
        cc.border = top_border
        hgrand = {hk: sum(halves[hk].values()) for hk in hkeys}
        col = 2
        for kind, key in hcol_seq:
            L = get_column_letter(col)
            if kind == "h":
                formula = "=SUM(" + L + str(hdata) + ":" + L + str(hlast) + ")"
                cc = ws.cell(row=hgr, column=col, value=formula)
                cc.font = black_bold
                cc.fill = fill_light
                cc.number_format = CURR
                cc.alignment = right
                cc.border = top_border
            else:
                pk, ck = key
                label, color = _pct_change_label(hgrand[pk], hgrand[ck])
                cc = ws.cell(row=hgr, column=col, value=label)
                cc.font = Font(name=FN, size=11, color=color, bold=True)
                cc.fill = fill_light
                cc.alignment = right
                cc.border = top_border
            col += 1

    ws.column_dimensions["A"].width = 30
    for ci in range(2, total_col + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 13
    # First quarter column carries the "(Baseline)" tag; widen so it wraps to
    # a clean two lines like the Monthly Costs baseline column.
    ws.column_dimensions["B"].width = 16
    ws.freeze_panes = "B4"


def add_breakdown_sheet(wb, months, resource_rows):
    month_labels = [m.label for m in months]
    unique_subs = set()
    for rrow in resource_rows:
        sub = rrow.get("subscription")
        if sub and sub != "(unspecified)":
            unique_subs.add(sub)
    use_resource_groups = len(unique_subs) <= 1
    if use_resource_groups:
        group_key = "resource_group"
        sheet_title = "Resource Group Breakdown"
        header_label = "Resource Group"
        empty_msg = "No resource group data available for this source format."
    else:
        group_key = "subscription"
        sheet_title = "Subscription Breakdown"
        header_label = "Subscription"
        empty_msg = "No subscription-level data available for this source format."
    grouped_data = defaultdict(lambda: defaultdict(float))
    for rrow in resource_rows:
        key = rrow.get(group_key) or "(unspecified)"
        for label, cost in rrow.get("monthly_costs", {}).items():
            grouped_data[key][label] += cost
    if sheet_title in wb.sheetnames:
        del wb[sheet_title]
    if "Subscription Trends" in wb.sheetnames:
        del wb["Subscription Trends"]
    ws = wb.create_sheet(title=sheet_title)
    FN = CONFIG["FONT_NAME"]
    CURR = CONFIG["CURRENCY_FMT"]
    fill_dark = PatternFill("solid", fgColor=CONFIG["TITLE_BANNER_FILL"])
    fill_header = PatternFill("solid", fgColor=CONFIG["HEADER_FILL"])
    fill_light = PatternFill("solid", fgColor=CONFIG["ACCENT_FILL"])
    title_font = Font(name=FN, size=16, color="FFFFFF", bold=True)
    white_bold = Font(name=FN, size=11, color="FFFFFF", bold=True)
    black_bold = Font(name=FN, size=11, color="000000", bold=True)
    normal_font = Font(name=FN, size=11, color="000000")
    thin = Side(style="thin", color="D5DDE3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    right = Alignment(horizontal="right", vertical="center")
    total_col = 1 + len(month_labels) + 1
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_col)
    c = ws.cell(row=1, column=1, value=sheet_title)
    c.font = title_font
    c.fill = fill_dark
    c.alignment = center
    ws.row_dimensions[1].height = 32
    headers_list = [header_label] + month_labels + ["Total"]
    for col_idx, header in enumerate(headers_list, start=1):
        c = ws.cell(row=3, column=col_idx, value=header)
        c.font = white_bold
        c.fill = fill_header
        c.alignment = center
        c.border = border
    ws.row_dimensions[3].height = 22
    if not grouped_data:
        ws.cell(row=5, column=1, value=empty_msg)
        ws.cell(row=5, column=1).font = normal_font
        ws.cell(row=5, column=1).alignment = left
        ws.column_dimensions["A"].width = 60
        return
    start_row = 4
    sorted_keys = sorted(
        grouped_data.keys(),
        key=lambda s: -sum(grouped_data[s].values())
    )
    for row_idx, key in enumerate(sorted_keys, start=start_row):
        c = ws.cell(row=row_idx, column=1, value=key)
        c.font = normal_font
        c.alignment = left
        c.border = border
        running_total = 0.0
        for month_idx, label in enumerate(month_labels, start=2):
            val = round(grouped_data[key].get(label, 0.0), 2)
            running_total = round(running_total + val, 2)
            c = ws.cell(row=row_idx, column=month_idx, value=val)
            c.font = normal_font
            c.number_format = CURR
            c.alignment = right
            c.border = border
        c = ws.cell(
            row=row_idx,
            column=total_col,
            value=round(running_total, 2)
        )
        c.font = black_bold
        c.fill = fill_light
        c.number_format = CURR
        c.alignment = right
        c.border = border
    last_row = start_row + len(sorted_keys) - 1
    grand_row = last_row + 1
    c = ws.cell(row=grand_row, column=1, value="Grand Total")
    c.font = black_bold
    c.fill = fill_light
    c.alignment = left
    c.border = border
    for month_idx in range(2, len(month_labels) + 2):
        col_letter = get_column_letter(month_idx)
        formula = "=SUM(" + col_letter + str(start_row) + ":" + col_letter + str(last_row) + ")"
        c = ws.cell(row=grand_row, column=month_idx, value=formula)
        c.font = black_bold
        c.fill = fill_light
        c.number_format = CURR
        c.alignment = right
        c.border = border
    total_letter = get_column_letter(total_col)
    formula = "=SUM(" + total_letter + str(start_row) + ":" + total_letter + str(last_row) + ")"
    c = ws.cell(
    row=grand_row,
    column=total_col,
    value=formula
    )
    c.font = black_bold
    c.fill = fill_light
    c.number_format = CURR
    c.alignment = right
    c.border = border
    ws.column_dimensions["A"].width = 42
    for col_idx in range(2, total_col + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 13
    ws.freeze_panes = "B4"
    ws.sheet_view.showGridLines = False


def _horiz_axis_txt():
    return RichText(
        bodyPr=RichTextProperties(rot=0, vert="horz"),
        lstStyle=ListStyle(),
        p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties()))],
    )


def _lowered_x_title(text, y_edge=0.95):
    rt = RichText(
        bodyPr=RichTextProperties(rot=0, vert="horz"),
        lstStyle=ListStyle(),
        p=[Paragraph(
            pPr=ParagraphProperties(defRPr=CharacterProperties(b=True)),
            r=[RegularTextRun(rPr=CharacterProperties(b=True), t=text)],
        )],
    )
    t = Title(tx=Text(rich=rt), overlay=False)
    t.layout = Layout(manualLayout=ManualLayout(
        xMode="edge", yMode="edge", x=0.45, y=y_edge))
    return t


def _y_axis_title(text):
    rt = RichText(
        bodyPr=RichTextProperties(rot=-5400000, vert="horz"),
        lstStyle=ListStyle(),
        p=[Paragraph(
            pPr=ParagraphProperties(defRPr=CharacterProperties(b=True)),
            r=[RegularTextRun(rPr=CharacterProperties(b=True), t=text)],
        )],
    )
    return Title(tx=Text(rich=rt), overlay=False)


def _pie_title(text):
    rt = RichText(
        bodyPr=RichTextProperties(rot=0, vert="horz"),
        lstStyle=ListStyle(),
        p=[Paragraph(
            pPr=ParagraphProperties(defRPr=CharacterProperties(b=True, sz=1400)),
            r=[RegularTextRun(rPr=CharacterProperties(b=True, sz=1400), t=text)],
        )],
    )
    t = Title(tx=Text(rich=rt), overlay=False)
    t.layout = Layout(manualLayout=ManualLayout(
        xMode="edge", yMode="edge", x=0.20, y=0.01))
    return t


def build_workbook(customer, period_label, months, source_filenames):
    all_cats = {}
    for m in months:
        for c, v in m.categories.items():
            all_cats[c] = all_cats.get(c, 0.0) + v
    cat_order = sorted(all_cats.keys(), key=lambda c: all_cats[c], reverse=True)

    FN = CONFIG["FONT_NAME"]
    CURR = CONFIG["CURRENCY_FMT"]
    PCT = CONFIG["PERCENT_FMT"]

    BLUE_SRC = Font(name=FN, size=11, color=CONFIG["SOURCE_NUMBER_COLOR"])
    BLACK_FORMULA = Font(name=FN, size=11, color=CONFIG["FORMULA_COLOR"])
    BLACK_BOLD = Font(name=FN, size=11, color="000000", bold=True)
    GREEN_LINK = Font(name=FN, size=11, color=CONFIG["CROSS_SHEET_COLOR"])
    WHITE_BOLD = Font(name=FN, size=11, color="FFFFFF", bold=True)
    TITLE_FONT = Font(name=FN, size=16, color="FFFFFF", bold=True)
    SUBTITLE_FONT = Font(name=FN, size=10, color="0F2744", italic=True)
    DASH_TITLE = Font(name=FN, size=20, color="FFFFFF", bold=True)
    KPI_LBL = Font(name=FN, size=10, color="FFFFFF", bold=True)
    KPI_VAL = Font(name=FN, size=16, color=CONFIG["CROSS_SHEET_COLOR"], bold=True)
    KPI_CAP = Font(name=FN, size=9, color="5C6B73", italic=True)
    FOOTER_FONT = Font(name=FN, size=9, color="5C6B73", italic=True)
    FILL_DARK = PatternFill("solid", fgColor=CONFIG["TITLE_BANNER_FILL"])
    FILL_HEADER = PatternFill("solid", fgColor=CONFIG["HEADER_FILL"])
    FILL_LIGHT = PatternFill("solid", fgColor=CONFIG["ACCENT_FILL"])
    FILL_GREY = PatternFill("solid", fgColor=CONFIG["GREY_FILL"])
    thin = Side(style="thin", color="D5DDE3")
    BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
    top_thick = Side(style="medium", color="0F2744")
    TOP_BORDER = Border(left=thin, right=thin, top=top_thick, bottom=thin)
    CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
    LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
    RIGHT = Alignment(horizontal="right", vertical="center")

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Monthly Costs"

    n_months = len(months)

    month_value_cols = {}
    delta_cols = {}
    column_sequence = []
    sk_index = {m.sort_key: i for i, m in enumerate(months)}

    col_cursor = 2
    for i, m in enumerate(months):
        month_value_cols[m.sort_key] = col_cursor
        column_sequence.append(("month", m.sort_key, col_cursor))
        col_cursor += 1
        if i > 0:
            delta_cols[m.sort_key] = col_cursor
            column_sequence.append(("delta", m.sort_key, col_cursor))
            col_cursor += 1

    mc_last_data_col = col_cursor - 1
    mc_total_col = col_cursor
    mc_total_col_letter = get_column_letter(mc_total_col)

    month_col_letters = [get_column_letter(month_value_cols[m.sort_key]) for m in months]
    first_month_letter = month_col_letters[0]
    last_month_letter = month_col_letters[-1]

    ed_last_data_col = 1 + n_months
    ed_last_data_col_letter = get_column_letter(ed_last_data_col)
    ed_total_col = ed_last_data_col + 1
    ed_total_col_letter = get_column_letter(ed_total_col)

    ws1.merge_cells(start_row=1, start_column=1, end_row=1, end_column=mc_total_col)
    c = ws1.cell(row=1, column=1, value=customer + " - Monthly Cloud Cost by Category")
    c.font = TITLE_FONT
    c.fill = FILL_DARK
    c.alignment = CENTER
    ws1.row_dimensions[1].height = 32

    ws1.merge_cells(start_row=2, start_column=1, end_row=2, end_column=mc_total_col)
    c = ws1.cell(row=2, column=1, value="Reporting Period: " + period_label)
    c.font = SUBTITLE_FONT
    c.fill = FILL_LIGHT
    c.alignment = CENTER
    ws1.row_dimensions[2].height = 18

    ws1.cell(row=4, column=1, value="Category")
    for kind, sk, col in column_sequence:
        if kind == "month":
            m = months[sk_index[sk]]
            label = m.label + " (Baseline)" if sk_index[sk] == 0 else m.label
            ws1.cell(row=4, column=col, value=label)
        else:
            ws1.cell(row=4, column=col, value=DELTA)
    ws1.cell(row=4, column=mc_total_col, value="Row Total")

    for col in range(1, mc_total_col + 1):
        cc = ws1.cell(row=4, column=col)
        cc.font = WHITE_BOLD
        cc.fill = FILL_HEADER
        cc.alignment = CENTER
        cc.border = BORDER
    ws1.row_dimensions[4].height = 24

    first_data_row = 5
    for i, cat in enumerate(cat_order):
        r = first_data_row + i
        cc = ws1.cell(row=r, column=1, value=cat)
        cc.font = Font(name=FN, size=11)
        cc.alignment = LEFT
        cc.border = BORDER
        for kind, sk, col in column_sequence:
            if kind == "month":
                m = months[sk_index[sk]]
                v = float(m.categories.get(cat, 0.0))
                vc = ws1.cell(row=r, column=col, value=v)
                vc.font = BLUE_SRC
                vc.number_format = CURR
                vc.alignment = RIGHT
                vc.border = BORDER
            else:
                idx = sk_index[sk]
                prev_v = float(months[idx - 1].categories.get(cat, 0.0))
                curr_v = float(months[idx].categories.get(cat, 0.0))
                d = compute_delta(prev_v, curr_v)
                dc = ws1.cell(row=r, column=col, value=d["label"])
                dc.font = Font(name=FN, size=11, color=d["color"])
                dc.alignment = RIGHT
                dc.border = BORDER
        row_total_formula = "=" + "+".join(letter + str(r) for letter in month_col_letters)
        tc = ws1.cell(row=r, column=mc_total_col, value=row_total_formula)
        tc.font = BLACK_FORMULA
        tc.number_format = CURR
        tc.alignment = RIGHT
        tc.border = BORDER

    last_cat_row = first_data_row + len(cat_order) - 1
    total_row = last_cat_row + 1

    cc = ws1.cell(row=total_row, column=1, value="Total")
    cc.font = BLACK_BOLD
    cc.fill = FILL_LIGHT
    cc.alignment = LEFT
    cc.border = TOP_BORDER

    total_by_sk = {m.sort_key: sum(m.categories.values()) for m in months}

    for kind, sk, col in column_sequence:
        cL = get_column_letter(col)
        if kind == "month":
            formula = "=SUM(" + cL + str(first_data_row) + ":" + cL + str(last_cat_row) + ")"
            cc = ws1.cell(row=total_row, column=col, value=formula)
            cc.font = BLACK_BOLD
            cc.fill = FILL_LIGHT
            cc.number_format = CURR
            cc.alignment = RIGHT
            cc.border = TOP_BORDER
        else:
            idx = sk_index[sk]
            prev_total = total_by_sk[months[idx - 1].sort_key]
            curr_total = total_by_sk[months[idx].sort_key]
            d = compute_delta(prev_total, curr_total)
            cc = ws1.cell(row=total_row, column=col, value=d["label"])
            cc.font = Font(name=FN, size=11, color=d["color"], bold=True)
            cc.fill = FILL_LIGHT
            cc.alignment = RIGHT
            cc.border = TOP_BORDER

    grand_formula = ("=SUM(" + mc_total_col_letter + str(first_data_row) +
                     ":" + mc_total_col_letter + str(last_cat_row) + ")")
    cc = ws1.cell(row=total_row, column=mc_total_col, value=grand_formula)
    cc.font = BLACK_BOLD
    cc.fill = FILL_LIGHT
    cc.number_format = CURR
    cc.alignment = RIGHT
    cc.border = TOP_BORDER

    # --- Reservations by Type breakout (Monthly Costs only) ---
    # Expands the single "Reserved Instances" line into per-type rows using the
    # hidden _ReservationDetail sheet. The main table above keeps the single
    # rolled-up line, so the Executive Dashboard bar/pie and Quarterly Summary
    # are unaffected. This section is informational (not summed into the total).
    reservation_detail = months[0].reservation_detail if months else []
    excluded_commit = months[0].excluded_commit if months else 0.0
    breakout_end_row = total_row
    if reservation_detail:
        sec_row = total_row + 2
        ws1.merge_cells(start_row=sec_row, start_column=1,
                        end_row=sec_row, end_column=mc_total_col)
        hc = ws1.cell(row=sec_row, column=1, value="Reservations by Type")
        hc.font = WHITE_BOLD
        hc.fill = FILL_HEADER
        hc.alignment = LEFT
        hc.border = BORDER
        ws1.row_dimensions[sec_row].height = 20

        rt_header_row = sec_row + 1
        ws1.cell(row=rt_header_row, column=1, value="Reservation Type")
        for kind, sk, col in column_sequence:
            if kind == "month":
                m = months[sk_index[sk]]
                ws1.cell(row=rt_header_row, column=col, value=m.label)
            else:
                ws1.cell(row=rt_header_row, column=col, value=DELTA)
        ws1.cell(row=rt_header_row, column=mc_total_col, value="Row Total")
        for col in range(1, mc_total_col + 1):
            hcc = ws1.cell(row=rt_header_row, column=col)
            hcc.font = WHITE_BOLD
            hcc.fill = FILL_HEADER
            hcc.alignment = CENTER
            hcc.border = BORDER

        rt_first = rt_header_row + 1
        for di, det in enumerate(reservation_detail):
            r = rt_first + di
            lc = ws1.cell(row=r, column=1, value=det["label"])
            lc.font = Font(name=FN, size=11)
            lc.alignment = LEFT
            lc.border = BORDER
            monthly = det["monthly"]
            mletters = []
            for kind, sk, col in column_sequence:
                cL = get_column_letter(col)
                if kind == "month":
                    m = months[sk_index[sk]]
                    v = float(monthly.get(m.label, 0.0))
                    vc = ws1.cell(row=r, column=col, value=v)
                    vc.font = BLUE_SRC
                    vc.number_format = CURR
                    vc.alignment = RIGHT
                    vc.border = BORDER
                    mletters.append(cL)
                else:
                    idx = sk_index[sk]
                    pv = float(monthly.get(months[idx - 1].label, 0.0))
                    cvv = float(monthly.get(months[idx].label, 0.0))
                    d = compute_delta(pv, cvv)
                    dc = ws1.cell(row=r, column=col, value=d["label"])
                    dc.font = Font(name=FN, size=11, color=d["color"])
                    dc.alignment = RIGHT
                    dc.border = BORDER
            rtf = "=" + "+".join(L + str(r) for L in mletters)
            tc = ws1.cell(row=r, column=mc_total_col, value=rtf)
            tc.font = BLACK_FORMULA
            tc.number_format = CURR
            tc.alignment = RIGHT
            tc.border = BORDER

        rt_last = rt_first + len(reservation_detail) - 1
        sub_r = rt_last + 1
        sc = ws1.cell(row=sub_r, column=1, value="Total Reservations")
        sc.font = BLACK_BOLD
        sc.fill = FILL_LIGHT
        sc.alignment = LEFT
        sc.border = TOP_BORDER
        for kind, sk, col in column_sequence:
            cL = get_column_letter(col)
            if kind == "month":
                f = "=SUM(" + cL + str(rt_first) + ":" + cL + str(rt_last) + ")"
                sub_c = ws1.cell(row=sub_r, column=col, value=f)
                sub_c.font = BLACK_BOLD
                sub_c.fill = FILL_LIGHT
                sub_c.number_format = CURR
                sub_c.alignment = RIGHT
                sub_c.border = TOP_BORDER
            else:
                sub_c = ws1.cell(row=sub_r, column=col, value="")
                sub_c.fill = FILL_LIGHT
                sub_c.border = TOP_BORDER
        tcL = mc_total_col_letter
        f = "=SUM(" + tcL + str(rt_first) + ":" + tcL + str(rt_last) + ")"
        sub_t = ws1.cell(row=sub_r, column=mc_total_col, value=f)
        sub_t.font = BLACK_BOLD
        sub_t.fill = FILL_LIGHT
        sub_t.number_format = CURR
        sub_t.alignment = RIGHT
        sub_t.border = TOP_BORDER
        breakout_end_row = sub_r

    # --- Savings Plans breakout (Monthly Costs only) ---
    savings_plan_detail = months[0].savings_plan_detail if months else []
    if savings_plan_detail:
        sec_row = breakout_end_row + 2
        ws1.merge_cells(start_row=sec_row, start_column=1, end_row=sec_row, end_column=mc_total_col)
        hc = ws1.cell(row=sec_row, column=1, value="Savings Plans")
        hc.font = WHITE_BOLD
        hc.fill = FILL_HEADER
        hc.alignment = LEFT
        hc.border = BORDER
        ws1.row_dimensions[sec_row].height = 20
        hdr = sec_row + 1
        ws1.cell(row=hdr, column=1, value="Savings Plan")
        for kind, sk, col in column_sequence:
            if kind == "month":
                ws1.cell(row=hdr, column=col, value=months[sk_index[sk]].label)
            else:
                ws1.cell(row=hdr, column=col, value="MoM")
        ws1.cell(row=hdr, column=mc_total_col, value="Total")
        for c in range(1, mc_total_col + 1):
            cell = ws1.cell(row=hdr, column=c)
            cell.font = WHITE_BOLD; cell.fill = FILL_HEADER; cell.border = BORDER
            cell.alignment = LEFT if c == 1 else RIGHT
        first = hdr + 1
        for i, det in enumerate(savings_plan_detail):
            r = first + i
            lc = ws1.cell(row=r, column=1, value=det["label"])
            lc.font = BLUE_SRC
            lc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            lc.border = BORDER
            # Customer-facing long Savings Plan names must remain fully visible.
            # Give each detail row enough height for a clean two-line wrap.
            ws1.row_dimensions[r].height = 32
            monthly = det["monthly"]; month_letters = []
            for kind, sk, col in column_sequence:
                if kind == "month":
                    m = months[sk_index[sk]]; v = float(monthly.get(m.label, 0.0))
                    c = ws1.cell(row=r, column=col, value=v); c.font = BLUE_SRC; c.number_format = CURR; c.alignment = RIGHT; c.border = BORDER
                    month_letters.append(get_column_letter(col))
                else:
                    idx = sk_index[sk]; d = compute_delta(float(monthly.get(months[idx-1].label,0.0)), float(monthly.get(months[idx].label,0.0)))
                    c = ws1.cell(row=r, column=col, value=d["label"]); c.font = Font(name=FN,size=11,color=d["color"]); c.alignment=RIGHT; c.border=BORDER
            c = ws1.cell(row=r, column=mc_total_col, value="=" + "+".join(L+str(r) for L in month_letters)); c.font=BLACK_FORMULA; c.number_format=CURR; c.alignment=RIGHT; c.border=BORDER
        last = first + len(savings_plan_detail) - 1
        totalr = last + 1
        c=ws1.cell(row=totalr,column=1,value="Total Savings Plans"); c.font=BLACK_BOLD; c.fill=FILL_LIGHT; c.alignment=LEFT; c.border=TOP_BORDER
        for kind, sk, col in column_sequence:
            c=ws1.cell(row=totalr,column=col)
            if kind == "month": c.value=f"=SUM({get_column_letter(col)}{first}:{get_column_letter(col)}{last})"; c.font=BLACK_BOLD; c.number_format=CURR; c.alignment=RIGHT
            c.fill=FILL_LIGHT; c.border=TOP_BORDER
        c=ws1.cell(row=totalr,column=mc_total_col,value=f"=SUM({mc_total_col_letter}{first}:{mc_total_col_letter}{last})"); c.font=BLACK_BOLD; c.fill=FILL_LIGHT; c.number_format=CURR; c.alignment=RIGHT; c.border=TOP_BORDER
        breakout_end_row = totalr

    if excluded_commit and excluded_commit > 0:
        note_row = breakout_end_row + 2
        ws1.merge_cells(start_row=note_row, start_column=1,
                        end_row=note_row, end_column=mc_total_col)
        nc = ws1.cell(row=note_row, column=1,
                      value=("Note: Excludes $" + format(excluded_commit, ",.2f") +
                             " Databricks Commitment (one-time spend block). "
                             "Run with --include-commitments to show it."))
        nc.font = Font(name=FN, size=10, italic=True, color="595959")
        nc.alignment = LEFT
        breakout_end_row = note_row

    helper_label_row = total_row + 2
    helper_value_row = total_row + 3
    helper_base_col = 100

    ws1.cell(row=helper_label_row, column=helper_base_col, value="__chart_labels__")
    ws1.cell(row=helper_value_row, column=helper_base_col, value="__chart_values__")
    for i, m in enumerate(months):
        ws1.cell(row=helper_label_row, column=helper_base_col + 1 + i, value=m.label)
        vc = ws1.cell(row=helper_value_row, column=helper_base_col + 1 + i,
                      value=float(total_by_sk[m.sort_key]))
        vc.number_format = CURR

    # Category matrix for the stacked monthly chart: categories down rows,
    # months across columns. Contiguous + numeric so the chart never depends
    # on formula evaluation.
    cat_matrix_col = helper_base_col + n_months + 3
    cat_matrix_header_row = helper_label_row
    cat_matrix_first_row = helper_label_row + 1

    # Chart categories: ranked by the LATEST month (what the pie shows) so the
    # bar legend, the pie legend and the colour order all read top-spend first.
    # Beyond CHART_TOP_N the tail is rolled into a single "Other categories"
    # slice -- 40+ slices exhausts the palette, repeats colours and makes both
    # charts unreadable. The detail table below still lists every category.
    CHART_TOP_N = 15
    _latest = months[-1]
    # Commitment purchases remain in Monthly Costs and in all KPI totals, but
    # are intentionally excluded from the Executive Dashboard category views.
    # The customer-facing dashboard shows operational Azure service categories;
    # reservation and savings-plan detail belongs on Monthly Costs.
    _executive_excluded = {"Savings Plans", "Reserved Instances"}
    _executive_cat_order = [c for c in cat_order if c not in _executive_excluded]
    # Preserve the established Tactile ordering: categories are ranked from
    # largest to smallest by TOTAL spend across the full reporting period.
    # The same fixed order is used by both the stacked bar and pie charts.
    _period_total = {
        c: sum(float(m.categories.get(c, 0.0)) for m in months)
        for c in _executive_cat_order
    }
    _ranked = sorted(_executive_cat_order,
                     key=lambda c: _period_total[c],
                     reverse=True)
    _top = [c for c in _ranked if _period_total[c] > 0][:CHART_TOP_N]
    _tail = [c for c in _executive_cat_order if c not in set(_top)]
    # Only add the roll-up slice when the tail actually carries spend in some
    # month; an always-zero "Other categories" entry is just legend noise.
    _tail_has_spend = any(
        sum(float(_m.categories.get(_c, 0.0)) for _c in _tail) > 0.005
        for _m in months
    )
    chart_cats = list(_top) + (["Other categories"] if (_tail and _tail_has_spend) else [])

    # The bar's series are written in rank order (largest first) so the stack
    # itself is unchanged. Excel draws a stacked chart's LEGEND in reverse
    # series order, so the legend sequence is corrected separately below via
    # each series' "order" attribute -- which controls legend position only
    # and leaves the plotted stack alone.
    bar_cats = list(chart_cats)

    # Colour is keyed to the CATEGORY (not the row position) so a category
    # keeps the same colour in both charts even though their series orders
    # are mirrored.
    _CHART_PALETTE = ["1F4E5F", "E07A3D", "3D8B6E", "E3B23C", "6B5B95",
                      "C4524A", "4AA3C7", "8E9AA3", "1B3A4B", "C47B4A",
                      "2F6B4F", "3E6B8A"]
    cat_colors = {c: _CHART_PALETTE[i % len(_CHART_PALETTE)]
                  for i, c in enumerate(chart_cats)}

    for _j, _m in enumerate(months):
        ws1.cell(row=cat_matrix_header_row, column=cat_matrix_col + 1 + _j, value=_m.label)
    for _i, _cat in enumerate(bar_cats):
        _r = cat_matrix_first_row + _i
        ws1.cell(row=_r, column=cat_matrix_col, value=_cat)
        for _j, _m in enumerate(months):
            if _cat == "Other categories":
                _v = sum(float(_m.categories.get(_c, 0.0)) for _c in _tail)
            else:
                _v = float(_m.categories.get(_cat, 0.0))
            ws1.cell(row=_r, column=cat_matrix_col + 1 + _j, value=_v)
    cat_matrix_last_row = cat_matrix_first_row + len(bar_cats) - 1

    ws1.column_dimensions["A"].width = 44
    for kind, sk, col in column_sequence:
        letter = get_column_letter(col)
        if kind == "month":
            ws1.column_dimensions[letter].width = 12
        else:
            ws1.column_dimensions[letter].width = 16
    ws1.column_dimensions[mc_total_col_letter].width = 14
    ws1.freeze_panes = "B5"
    ws1.sheet_view.showGridLines = False

    ws2 = wb.create_sheet("Executive Dashboard")
    ws2.sheet_view.showGridLines = False
    ws2.merge_cells("A1:K2")
    c = ws2["A1"]
    c.value = customer + " - Cloud TAM Cadence Report"
    c.font = DASH_TITLE
    c.fill = FILL_DARK
    c.alignment = CENTER
    ws2.row_dimensions[1].height = 36
    ws2.row_dimensions[2].height = 28
    ws2.merge_cells("A3:K3")
    c = ws2["A3"]
    c.value = "Reporting Period: " + period_label
    c.font = SUBTITLE_FONT
    c.fill = FILL_LIGHT
    c.alignment = CENTER
    ws2.row_dimensions[3].height = 20

    for cl, w in [("A", 14), ("B", 14), ("C", 14), ("D", 14), ("E", 14), ("F", 14),
                  ("G", 14), ("H", 14), ("I", 14), ("J", 2),
                  ("K", 12), ("L", 12), ("M", 12), ("N", 14)]:
        ws2.column_dimensions[cl].width = w

    mc = "'Monthly Costs'"
    first_label = months[0].label
    last_label = months[-1].label

    avg_terms = ",".join(mc + "!" + ml + str(total_row) for ml in month_col_letters)

    kpi_defs = [
        ("Latest Monthly Cost",
         "=" + mc + "!" + last_month_letter + str(total_row), CURR, last_label),
        ("Growth Since First Month",
         "=(" + mc + "!" + last_month_letter + str(total_row) + "-" +
         mc + "!" + first_month_letter + str(total_row) + ")/" +
         mc + "!" + first_month_letter + str(total_row),
         PCT, "vs. " + first_label + " baseline"),
        ("Total Spend",
         "=" + mc + "!" + mc_total_col_letter + str(total_row), CURR, "Full reporting period"),
        ("Average per Month",
         "=AVERAGE(" + avg_terms + ")",
         CURR, "Monthly average"),
        ("Top Cost Category",
         "=INDEX(" + mc + "!A" + str(first_data_row) + ":A" + str(last_cat_row) + ","
         "MATCH(MAX(" + mc + "!" + mc_total_col_letter + str(first_data_row) + ":" + mc_total_col_letter + str(last_cat_row) + "),"
         + mc + "!" + mc_total_col_letter + str(first_data_row) + ":" + mc_total_col_letter + str(last_cat_row) + ",0))",
         "General", "Largest period spend"),
        ("Top Category Spend",
         "=MAX(" + mc + "!" + mc_total_col_letter + str(first_data_row) + ":" + mc_total_col_letter + str(last_cat_row) + ")",
         CURR, "Across reporting period"),
    ]

    card_positions = [(5, 1, 2), (5, 3, 7), (5, 8, 11), (8, 1, 2), (8, 3, 7), (8, 8, 11)]
    for (sr, sc, ec), (label, formula, numfmt, caption) in zip(card_positions, kpi_defs):
        sL = get_column_letter(sc)
        eL = get_column_letter(ec)
        ws2.merge_cells(sL + str(sr) + ":" + eL + str(sr))
        c = ws2.cell(row=sr, column=sc, value=label)
        c.font = KPI_LBL
        c.fill = FILL_HEADER
        c.alignment = CENTER
        ws2.row_dimensions[sr].height = 20
        ws2.merge_cells(sL + str(sr + 1) + ":" + eL + str(sr + 1))
        c = ws2.cell(row=sr + 1, column=sc, value=formula)
        c.font = KPI_VAL
        c.fill = FILL_GREY
        c.alignment = CENTER
        if numfmt != "General":
            c.number_format = numfmt
        ws2.row_dimensions[sr + 1].height = 36
        ws2.merge_cells(sL + str(sr + 2) + ":" + eL + str(sr + 2))
        c = ws2.cell(row=sr + 2, column=sc, value=caption)
        c.font = KPI_CAP
        c.fill = FILL_GREY
        c.alignment = CENTER
        ws2.row_dimensions[sr + 2].height = 18
        for rr in range(sr, sr + 3):
            for cc_col in range(sc, ec + 1):
                ws2.cell(row=rr, column=cc_col).border = BORDER
    ws2.row_dimensions[11].height = 8

    bar = BarChart()
    bar.type = "col"
    bar.grouping = "stacked"
    bar.overlap = 100
    bar.title = "Monthly Cloud Cost by Category"

    values_ref = Reference(ws1,
                           min_col=cat_matrix_col,
                           max_col=cat_matrix_col + n_months,
                           min_row=cat_matrix_first_row, max_row=cat_matrix_last_row)
    cats_ref = Reference(ws1,
                         min_col=cat_matrix_col + 1,
                         max_col=cat_matrix_col + n_months,
                         min_row=cat_matrix_header_row, max_row=cat_matrix_header_row)
    bar.add_data(values_ref, from_rows=True, titles_from_data=True)
    bar.set_categories(cats_ref)
    bar.x_axis.delete = False
    bar.y_axis.delete = False
    bar.x_axis.tickLblPos = "low"
    bar.y_axis.tickLblPos = "nextTo"
    bar.y_axis.scaling.min = 0
    bar.y_axis.numFmt = NumFmt(formatCode=CURR, sourceLinked=False)
    # Remove horizontal gridlines for a cleaner executive look
    bar.y_axis.majorGridlines = None
    bar.y_axis.title = _y_axis_title("Cost (USD)")
    bar.x_axis.title = _lowered_x_title("Month", 0.95)
    bar.x_axis.txPr = _horiz_axis_txt()
    bar.y_axis.txPr = _horiz_axis_txt()
    bar.layout = Layout(manualLayout=ManualLayout(
        layoutTarget="inner", xMode="edge", yMode="edge",
        x=0.09, y=0.10, w=0.66, h=0.78))
    bar.width = 33
    bar.height = 17
    # Distinct hue per category (12-color qualitative palette). The SAME
    # palette, in the SAME order, is applied to the pie below so a category
    # keeps one colour across both charts.
    for _idx, _s in enumerate(bar.series):
        _col = cat_colors.get(bar_cats[_idx], "A6A6A6") if _idx < len(bar_cats) else "A6A6A6"
        _gp = GraphicalProperties(solidFill=_col)
        _gp.line = LineProperties(solidFill=_col)
        _s.graphicalProperties = _gp
        # "idx" fixes the series' data/stacking slot; "order" drives where it
        # appears in the legend. Excel lists a stacked chart's legend in
        # reverse order, so inverting only "order" flips the legend to read
        # highest -> lowest while the plotted stack stays exactly as built.
    # A stacked column chart stacks series bottom-up, so Excel renders its
    # legend bottom-up too -- the exact reverse of the pie's top-down legend.
    # Reversing the plot order makes the largest category sit at the TOP of
    # each column and makes both legends read in the same order.
    bar.legend.position = "r"
    bar.legend.overlay = False
    # Explicit small legend font: without a set size the many category entries
    # render with no line spacing and overlap each other on the right.
    bar.legend.txPr = RichText(
        bodyPr=RichTextProperties(rot=0, vert="horz", anchor="ctr"),
        p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties(sz=900)),
                     endParaRPr=CharacterProperties(sz=900))],
    )
    ws2.add_chart(bar, "A12")

    pie = PieChart()
    pie.title = _pie_title("Latest Month Cost Composition (" + last_label + ")")
    # Same ranked category matrix as the bar chart, latest-month column, so the
    # two charts always show the same categories in the same order.
    # Dedicated top-down (highest -> lowest) block for the pie. The bar matrix
    # above is stored smallest-first for its stacked legend, so the pie gets
    # its own copy in rank order rather than sharing that range.
    pie_matrix_col = cat_matrix_col + n_months + 2
    pie_first_row = cat_matrix_first_row
    for _i, _cat in enumerate(chart_cats):
        _r = pie_first_row + _i
        ws1.cell(row=_r, column=pie_matrix_col, value=_cat)
        if _cat == "Other categories":
            _v = sum(float(months[-1].categories.get(_c, 0.0)) for _c in _tail)
        else:
            _v = float(months[-1].categories.get(_cat, 0.0))
        ws1.cell(row=_r, column=pie_matrix_col + 1, value=_v)
    pie_last_row = pie_first_row + len(chart_cats) - 1

    pie_vals = Reference(ws1, min_col=pie_matrix_col + 1, max_col=pie_matrix_col + 1,
                         min_row=pie_first_row, max_row=pie_last_row)
    pie_cats = Reference(ws1, min_col=pie_matrix_col, max_col=pie_matrix_col,
                         min_row=pie_first_row, max_row=pie_last_row)
    pie.add_data(pie_vals, titles_from_data=False)
    pie.set_categories(pie_cats)
    pdlbl = DataLabelList(showPercent=True, showVal=False, showCatName=False,
                         showSerName=False, showLegendKey=False)
    pdlbl.numFmt = PCT
    pie.dataLabels = pdlbl
    if pie.legend is not None:
        pie.legend.position = "r"
        pie.legend.overlay = False
        # Explicit small legend font so the category entries don't overlap.
        pie.legend.txPr = RichText(
            bodyPr=RichTextProperties(rot=0, vert="horz", anchor="ctr"),
            p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties(sz=900)),
                         endParaRPr=CharacterProperties(sz=900))],
        )
    # Per-slice colours matching the bar chart, so "Storage Accounts" is the
    # same colour in both. Without this Excel auto-colours the pie from a
    # different scheme and the two charts appear to disagree.
    if pie.series:
        _pt_series = pie.series[0]
        _pt_series.data_points = []
        for _idx, _cat in enumerate(chart_cats):
            _col = cat_colors.get(_cat, "A6A6A6")
            _dp = DataPoint(idx=_idx)
            _gp = GraphicalProperties(solidFill=_col)
            _gp.line = LineProperties(solidFill="FFFFFF", w=12700)
            _dp.graphicalProperties = _gp
            _pt_series.data_points.append(_dp)
    pie.layout = Layout(manualLayout=ManualLayout(
        layoutTarget="inner", xMode="edge", yMode="edge",
        x=0.02, y=0.14, w=0.62, h=0.82))
    pie.width = 33
    pie.height = 17
    ws2.add_chart(pie, "A45")

    detail_start = 80
    ws2.cell(row=detail_start, column=1, value="Category")
    for i, m in enumerate(months):
        ws2.cell(row=detail_start, column=2 + i, value=m.label)
    ws2.cell(row=detail_start, column=ed_total_col, value="Row Total")
    for col in range(1, ed_total_col + 1):
        cc = ws2.cell(row=detail_start, column=col)
        cc.font = WHITE_BOLD
        cc.fill = FILL_HEADER
        cc.alignment = CENTER
        cc.border = BORDER
    ws2.row_dimensions[detail_start].height = 22

    executive_detail_cats = [c for c in cat_order if c not in _executive_excluded]
    for i, cat in enumerate(executive_detail_cats):
        src_row = first_data_row + cat_order.index(cat)
        r = detail_start + 1 + i
        cc = ws2.cell(row=r, column=1, value="=" + mc + "!A" + str(src_row))
        cc.font = GREEN_LINK
        cc.alignment = LEFT
        cc.border = BORDER
        for j, m in enumerate(months):
            src_col_letter = month_col_letters[j]
            cc = ws2.cell(row=r, column=2 + j,
                          value="=" + mc + "!" + src_col_letter + str(src_row))
            cc.font = GREEN_LINK
            cc.number_format = CURR
            cc.alignment = RIGHT
            cc.border = BORDER
        formula = "=SUM(B" + str(r) + ":" + ed_last_data_col_letter + str(r) + ")"
        cc = ws2.cell(row=r, column=ed_total_col, value=formula)
        cc.font = BLACK_FORMULA
        cc.number_format = CURR
        cc.alignment = RIGHT
        cc.border = BORDER

    detail_last_row = detail_start + len(executive_detail_cats)
    detail_total_row = detail_last_row + 1
    cc = ws2.cell(row=detail_total_row, column=1, value="Total")
    cc.font = BLACK_BOLD
    cc.fill = FILL_LIGHT
    cc.alignment = LEFT
    cc.border = TOP_BORDER
    for j in range(n_months):
        cL = get_column_letter(2 + j)
        formula = "=SUM(" + cL + str(detail_start + 1) + ":" + cL + str(detail_last_row) + ")"
        cc = ws2.cell(row=detail_total_row, column=2 + j, value=formula)
        cc.font = BLACK_BOLD
        cc.fill = FILL_LIGHT
        cc.number_format = CURR
        cc.alignment = RIGHT
        cc.border = TOP_BORDER
    formula = "=SUM(" + ed_total_col_letter + str(detail_start + 1) + ":" + ed_total_col_letter + str(detail_last_row) + ")"
    cc = ws2.cell(row=detail_total_row, column=ed_total_col, value=formula)
    cc.font = BLACK_BOLD
    cc.fill = FILL_LIGHT
    cc.number_format = CURR
    cc.alignment = RIGHT
    cc.border = TOP_BORDER

    footer_row = detail_total_row + 2
    ws2.merge_cells(start_row=footer_row, start_column=1,
                    end_row=footer_row, end_column=ed_total_col)
    note_text = ("Note: All KPI cards, charts, and tables on this Executive "
                 "Dashboard recalculate automatically when figures on the "
                 "'Monthly Costs' tab are updated.")
    cc = ws2.cell(row=footer_row, column=1, value=note_text)
    cc.font = FOOTER_FONT
    cc.fill = FILL_GREY
    cc.alignment = Alignment(horizontal="left", vertical="center",
                             wrap_text=True, indent=1)
    ws2.row_dimensions[footer_row].height = 22

    wb.move_sheet("Executive Dashboard", offset=-1)
    wb.active = wb.sheetnames.index("Executive Dashboard")
    return wb


def parse_args(argv=None):
    p = argparse.ArgumentParser(description="Build an Azure cost executive dashboard.")
    p.add_argument("--customer", required=True)
    p.add_argument("--sources", required=True, nargs="+")
    p.add_argument("--output-dir", default=".")
    p.add_argument("--period-start")
    p.add_argument("--period-end")
    p.add_argument("--color", default="#" + CONFIG["BAR_COLOR"])
    p.add_argument("--avs-handling", choices=["rollup", "separate"], default="rollup")
    p.add_argument("--advisor", default=None, nargs="+",
                   help="Optional Azure Advisor CSV(s) for the Optimization "
                        "and per-type recommendation sheets. Accepts several "
                        "files or a folder: Advisor requires a separate "
                        "download per cost recommendation, and those drill-in "
                        "exports carry the SKU, region, quantity and "
                        "subscription detail the summary export omits.")
    p.add_argument("--vmadvisor", default=None,
                   help="Optional path to Advisor VM Reservations CSV.")
    p.add_argument("--vms", default=None,
                   help="Optional path to Azure VM inventory CSV.")
    p.add_argument("--existing", default=None,
                   help="Optional path to existing Reserved Instances CSV.")
    p.add_argument("--types", default=None,
                   help="Optional comma separated list of simple recommendation types.")
    p.add_argument("--retirements", default=None,
                   help="Optional path to Azure Service Retirements CSV.")
    p.add_argument("--retirementsdetail", default=None,
                   help="Optional path to Retirements Detail CSV for per-retirement tabs.")
    p.add_argument("--month")
    return p.parse_args(argv)


REPORT_SECTIONS = ("executive_summary", "resource_groups", "movers", "tags", "forecast",
                   "budgets", "optimization", "vm_reservations", "reservation_health",
                   "savings_plans", "recommendations", "waste", "hybrid_benefit",
                   "tag_compliance", "advisor_score", "retirements")


def generate_dashboard(customer, source_paths, output_path, avs_handling="separate",
                       period_start=None, period_end=None, override_month=None,
                       advisor_csv=None, vmadvisor_csv=None, vms_csv=None,
                       existing_csv=None, retirements_csv=None,
                       retirementsdetail_csv=None, types=None, config=None,
                       exclude_types=None, sections=None, waste_csv=None,
                       hybrid_benefit_csv=None, forecast_csv=None, budgets_csv=None,
                       tags_csv=None, tag_key=None, savings_plans_csv=None,
                       advisor_score_csv=None, advisor_score_history_csv=None,
                       tag_compliance_csv=None, top_n=None, outputs=None):
    """Library entry point mirroring main(). Callable by the Azure Function.

    Builds a Cloud TAM Cadence Report from one or more cloud cost source files
    (pivot XLSX, Inscape wide/long CSV, Vantage/GCP/AWS pivot XLSX) and adds all
    v1.12.0 sheets. Optional CSVs default to None -> their sheets are cleanly
    skipped (each add_*_sheet degrades gracefully on a missing/None path).

    Args:
        customer:              Customer display name (title + KPIs).
        source_paths:          List of Path/str to source files.
        output_path:           Path/str where the report XLSX is saved.
        avs_handling:          'rollup' or 'separate' (default 'separate').
        period_start/end:      Optional reporting-period label overrides.
        override_month:        Optional (label, sort_key) for long-format input.
        advisor_csv:           Optional Advisor CSV (Optimization + Simple Recs).
        vmadvisor_csv/vms_csv/existing_csv: Optional VM Reservations inputs.
        retirements_csv:       Optional Service Retirements CSV.
        retirementsdetail_csv: Optional Retirements Detail CSV.
        types:                 Optional list or comma-string of simple-rec types.
        config:                Optional style dict; defaults to module CONFIG.
        exclude_types:         Optional simple-rec types to leave out.
        sections:              Optional subset of REPORT_SECTIONS to build;
                               None builds all. The cost summary is always built.
        waste_csv/hybrid_benefit_csv/forecast_csv/budgets_csv/tags_csv:
                               Optional azure_cost_api outputs for the insight tabs;
                               tag_key names the tag behind tags_csv.
        savings_plans_csv/advisor_score_csv/advisor_score_history_csv/tag_compliance_csv:
                               Optional azure_cost_api outputs for those tabs.
        top_n:                 Rows in the ranked lists (movers, tag compliance,
                               executive summary); default insights.TOP_N.

    Returns:
        dict: customer, output_path, period_label, month_count, total_spend,
        source_filenames, reconciliation (list of log lines).

    Raises:
        FileNotFoundError: if a source file is missing.
        ValueError:        if no months parse, or reconciliation fails.
    """
    if avs_handling == "separate":
        NS_TO_CATEGORY["microsoft.avs"] = "AVS"
    cfg = config if config is not None else CONFIG
    out_path = Path(output_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    log.info("  Reading the cost data...")
    all_lists = []
    source_filenames = []
    all_resource_rows = []
    for src in source_paths:
        path = Path(src).resolve()
        if not path.exists():
            raise FileNotFoundError(f"Source file not found: {path}")
        source_filenames.append(path.name)
        fmt = detect_format(path)
        if fmt == "pivot":
            months, resource_rows = parse_pivot_format(path)
            all_resource_rows.extend(resource_rows)
        elif fmt == "inscape_wide":
            months, resource_rows = parse_inscape_wide_format(path)
            all_resource_rows.extend(resource_rows)
        else:
            md = parse_inscape_long_format(path, override_month=override_month)
            months = [md]
        all_lists.append(months)

    months = combine_months(all_lists)
    if not months:
        raise ValueError("No months parsed from any source.")
    reconciliation_lines = reconcile(months)

    start_label = period_start or months[0].label
    end_label = period_end or months[-1].label
    period_label = start_label + " to " + end_label

    if isinstance(types, str):
        types_list = [t.strip() for t in types.split(",") if t.strip()]
    elif types:
        types_list = list(types)
    else:
        types_list = None

    wanted = set(REPORT_SECTIONS) if sections is None else set(sections)
    excluded = list(exclude_types or [])
    if "vm_reservations" not in wanted:
        # Otherwise the plain VM tab fills in for the skipped coverage tab.
        excluded.append("VM Reservations")

    log.info("  Building the report tabs (%d month(s), %s resource row(s))...",
             len(months), f"{len(all_resource_rows):,}")
    wb = build_workbook(customer, period_label, months, source_filenames)
    add_breakdown_sheet(wb, months, all_resource_rows)
    if "resource_groups" in wanted:
        add_resource_groups_sheet(wb, months, all_resource_rows, config=cfg)
    add_quarterly_summary_sheet(wb, months, config=cfg)
    top_n = top_n or insights.TOP_N
    if "movers" in wanted:
        insights.add_movers_sheet(wb, months, all_resource_rows, config=cfg, top_n=top_n)
    if "tags" in wanted and tag_key:
        insights.add_tag_costs_sheet(wb, tags_csv, tag_key, config=cfg)
    if "forecast" in wanted:
        insights.add_forecast_sheet(wb, forecast_csv, months, config=cfg)
    if "budgets" in wanted:
        insights.add_budgets_sheet(wb, budgets_csv, config=cfg)
    if "optimization" in wanted:
        add_optimization_sheet(
            wb, customer_name=customer, advisor_csv_path=advisor_csv,
            position=None, config=cfg,
        )
    if "vm_reservations" in wanted:
        add_reservations_sheet(
            wb, customer_name=customer, vmadvisor_csv_path=vmadvisor_csv,
            vms_csv_path=vms_csv, existing_csv_path=existing_csv,
            position=None, config=cfg,
        )
    if "reservation_health" in wanted:
        insights.add_reservation_health_sheet(wb, existing_csv, config=cfg)
    if "savings_plans" in wanted:
        insights.add_savings_plan_health_sheet(wb, savings_plans_csv, config=cfg)
    recommendation_tabs = []
    if "recommendations" in wanted:
        recommendation_tabs = add_simple_recommendations_sheets(
            wb, customer_name=customer, advisor_csv_path=advisor_csv,
            types=types_list, position=None, config=cfg, exclude_types=excluded,
        ) or []
    if "waste" in wanted:
        insights.add_waste_sheet(wb, waste_csv, config=cfg)
    if "hybrid_benefit" in wanted:
        insights.add_hybrid_benefit_sheet(wb, hybrid_benefit_csv, config=cfg)
    if "tag_compliance" in wanted:
        insights.add_tag_compliance_sheet(wb, tag_compliance_csv, months, config=cfg,
                                          top_n=top_n)
    if "advisor_score" in wanted:
        insights.add_advisor_score_sheet(wb, advisor_score_csv, advisor_score_history_csv,
                                         config=cfg)
    retirement_tabs = []
    if "retirements" in wanted:
        add_retirements_sheet(
            wb, customer_name=customer, retirements_csv_path=retirements_csv,
            position=None, config=cfg,
        )
        retirement_tabs = [ws.title for ws in (add_retirements_detail_sheets(
            wb, customer_name=customer, detail_csv_path=retirementsdetail_csv,
            position=None, config=cfg,
        ) or [])]
    if "executive_summary" in wanted:
        def kept(name, path):
            return path if name in wanted else None
        insights.add_executive_summary_sheet(
            wb, months, all_resource_rows, config=cfg, top_n=top_n, inputs={
                "advisor_csv": kept("optimization", advisor_csv),
                "existing_csv": kept("reservation_health", existing_csv),
                "savings_plans_csv": kept("savings_plans", savings_plans_csv),
                "waste_csv": kept("waste", waste_csv),
                "hybrid_benefit_csv": kept("hybrid_benefit", hybrid_benefit_csv),
                "forecast_csv": kept("forecast", forecast_csv),
                "budgets_csv": kept("budgets", budgets_csv),
                "retirements_csv": kept("retirements", retirements_csv),
                "advisor_score_csv": kept("advisor_score", advisor_score_csv),
                "tag_compliance_csv": kept("tag_compliance", tag_compliance_csv)})
    insights.arrange_workbook(wb, recommendation_tabs, retirement_tabs, config=cfg)
    log.info("  Saving the report workbook...")
    wb.save(out_path)
    chosen_outputs = set(outputs or ["xlsx", "web", "pdf", "pptx"])
    html_path = pdf_path = pptx_path = None
    if chosen_outputs & {"web", "pdf", "pptx"}:
        try:
            from presentation import write_reviews
            made = write_reviews(
                out_path, customer, period_label, months, all_resource_rows,
                formats=chosen_outputs, top_n=top_n,
                forecast_csv=forecast_csv if "forecast" in wanted else None,
                budgets_csv=budgets_csv if "budgets" in wanted else None,
                savings_plans_csv=savings_plans_csv if "savings_plans" in wanted else None,
                existing_csv=existing_csv if "reservation_health" in wanted or "vm_reservations" in wanted else None,
                waste_csv=waste_csv if "waste" in wanted else None,
                hybrid_benefit_csv=hybrid_benefit_csv if "hybrid_benefit" in wanted else None,
                tag_compliance_csv=tag_compliance_csv if "tag_compliance" in wanted else None,
                advisor_score_csv=advisor_score_csv if "advisor_score" in wanted else None,
                retirements_csv=retirements_csv if "retirements" in wanted else None,
                advisor_csv=advisor_csv if "optimization" in wanted else None)
            html_path = made.get("web")
            pdf_path = made.get("pdf")
            pptx_path = made.get("pptx")
        except Exception:
            log.exception("  The review deck could not be built. The workbook was still saved.")

    total = sum(m.computed_total for m in months)
    return {
        "customer": customer,
        "output_path": out_path,
        "period_label": period_label,
        "month_count": len(months),
        "total_spend": total,
        "source_filenames": source_filenames,
        "reconciliation": reconciliation_lines,
        "html_path": html_path,
        "pdf_path": pdf_path,
        "pptx_path": pptx_path,
    }


def main(argv=None):
    args = parse_args(argv)
    color_hex = args.color.lstrip("#").upper()
    if len(color_hex) != 6 or not all(ch in "0123456789ABCDEF" for ch in color_hex):
        print("ERROR: --color must be a 6-digit hex code", file=sys.stderr)
        return 2
    CONFIG["BAR_COLOR"] = color_hex
    if args.avs_handling == "separate":
        NS_TO_CATEGORY["microsoft.avs"] = "AVS"
    out_dir = Path(args.output_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    override_month = None
    if args.month:
        m = re.match(r"^([A-Za-z]+)\s+(\d{4})$", args.month.strip())
        if not m:
            print("ERROR: --month must look like 'May 2026'", file=sys.stderr)
            return 2
        mname = m.group(1).lower()
        if mname not in MONTH_INDEX:
            print("ERROR: unknown month in --month", file=sys.stderr)
            return 2
        midx = MONTH_INDEX[mname]
        yr = int(m.group(2))
        override_month = (MONTH_NAMES_SHORT[midx - 1] + " " + str(yr), (yr, midx))
    out_name = args.customer + " Cloud TAM Cadence Report.xlsx"
    out_path = out_dir / out_name
    try:
        result = generate_dashboard(
            customer=args.customer,
            source_paths=args.sources,
            output_path=out_path,
            avs_handling=args.avs_handling,
            period_start=args.period_start,
            period_end=args.period_end,
            override_month=override_month,
            advisor_csv=args.advisor,
            vmadvisor_csv=args.vmadvisor,
            vms_csv=args.vms,
            existing_csv=args.existing,
            retirements_csv=args.retirements,
            retirementsdetail_csv=args.retirementsdetail,
            types=args.types,
            config=CONFIG,
        )
    except FileNotFoundError as e:
        print("ERROR: " + str(e), file=sys.stderr)
        return 2
    except ValueError as e:
        print("ERROR: " + str(e), file=sys.stderr)
        return 3
    for src in result["source_filenames"]:
        print("[" + src + "] processed")
    print("\nReconciliation:")
    for w in result["reconciliation"]:
        print(w)
    print("\nSaved: " + str(result["output_path"]))
    print("  Reporting period: " + result["period_label"])
    print("  Months processed: " + str(result["month_count"]))
    print("  Total spend:      $" + ("%0.2f" % result["total_spend"]))
    print("  Sources:          " + ", ".join(result["source_filenames"]))
    return 0


if __name__ == "__main__":
    sys.exit(main())
