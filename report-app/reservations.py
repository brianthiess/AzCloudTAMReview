"""
reservations.py
Azure TAM Cost Dashboard Toolkit - VM Reservations (standalone)

Reads Azure Advisor "Consider virtual machine reserved instance"
recommendations plus Azure Portal VM inventory, joins them by SKU and
region, and optionally cross checks against existing Reserved Instances.

Produces a customer ready XLSX in the format Zach uses today:
one row per matching VM, grouped by recommendation, with savings, qty,
SKU, and region listed only on the first row of each group.

Self contained. Does NOT modify build_tam_dashboard or optimization.

Usage:
    py reservations.py --advisor "Data\\SchumanCheese_VMReservationsAdvisor.csv" --vms "Data\\SchumanCheese_VirtualMachines.csv" --existing "Data\\SchumanCheese_ReservedInstances.csv" --customer "Schuman Cheese"

The --existing flag is optional. Without it, the Existing RIs column is omitted.
"""

from __future__ import annotations

import sys
import argparse
import csv
from pathlib import Path
from datetime import datetime
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


# Column candidates (case insensitive). First match wins.
ADVISOR_SKU_COLUMNS = ["Sku", "SKU"]
ADVISOR_REGION_COLUMNS = ["Region", "Location"]
ADVISOR_QUANTITY_COLUMNS = ["Recommended Quantity", "Quantity"]
ADVISOR_SAVINGS_COLUMNS = [
    "Potential Annual Retail Cost Savings",
    "Potential Annual Retail Savings",
    "Potential Annual Cost Savings",
    "Potential Annual Savings",
    "Annual Savings",
    "Savings",
]
ADVISOR_CURRENCY_COLUMNS = [
    "Potential Cost Savings Currency",
    "Savings Currency",
    "Currency",
]
ADVISOR_STATE_COLUMNS = ["State", "Status"]
# Advisor scopes reservation recommendations per subscription -- its own
# wording is "Savings are estimated per subscription." Two subscriptions can
# therefore each get a recommendation for the same SKU in the same region,
# and they are separate purchases. Matching on SKU+region alone collapses
# them into one and loses the others.
ADVISOR_SUB_COLUMNS = ["Subscription Name", "Subscription", "Subscription ID"]

VM_NAME_COLUMNS = ["NAME", "Name", "VM Name", "Resource Name"]
VM_SIZE_COLUMNS = ["SIZE", "Size", "VM Size", "Sku", "SKU"]
VM_LOCATION_COLUMNS = ["LOCATION", "Location", "Region"]
VM_STATUS_COLUMNS = ["STATUS", "Status", "Power State"]
VM_SUB_COLUMNS = ["SUBSCRIPTION", "Subscription", "Subscription Name"]

EXISTING_SKU_COLUMNS = ["Product name", "Sku", "SKU", "Product"]
EXISTING_REGION_COLUMNS = ["Region", "Location"]
EXISTING_QTY_COLUMNS = ["Quantity", "Qty"]
EXISTING_STATUS_COLUMNS = ["Status"]
EXISTING_UTIL_COLUMNS = ["Utilization % 30 Day", "Utilization 30 Day",
                        "Utilization % 7 Day", "Utilization % 1 Day"]
EXISTING_TYPE_COLUMNS = ["Type", "Reservation Type"]
EXISTING_NAME_COLUMNS = ["Name", "Reservation Name"]

# Utilization threshold (anything below = "underutilized")
LOW_UTIL_THRESHOLD = 60.0


DEFAULT_STYLE = {
    "FONT_NAME": "Aptos",
    "TITLE_BANNER_FILL": "0F2744",
    "HEADER_FILL": "1F4E5F",
    "ACCENT_FILL": "E7EEF2",
    "GROUP_FILL": "F6F8FA",
    "CURRENCY_FMT": '"$"#,##0.00',
    "WARN_COLOR": "C00000",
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


def _parse_money(value):
    if value is None:
        return 0.0
    s = str(value).strip()
    if not s:
        return 0.0
    for junk in ("$", "USD", "usd", ",", "\u00a0"):
        s = s.replace(junk, "")
    try:
        return float(s)
    except ValueError:
        return 0.0


def _parse_int(value):
    if value is None:
        return 0
    s = str(value).strip()
    if not s:
        return 0
    for junk in ("$", "USD", "usd", ",", "\u00a0"):
        s = s.replace(junk, "")
    try:
        return int(float(s))
    except ValueError:
        return 0


def _parse_pct(value):
    if value is None:
        return 0.0
    s = str(value).strip().replace("%", "").replace(",", "")
    if not s:
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def _normalize_region(value):
    if not value:
        return ""
    return str(value).lower().replace(" ", "").strip()


def _normalize_sku(value):
    if not value:
        return ""
    return str(value).strip().lower()


def _normalize_sub(value):
    """Normalize a subscription name for matching.

    Advisor appends the subscription id in parentheses. The portal VM
    inventory uses the name alone. Drop the trailing id so the two line up.
    """
    if not value:
        return ""
    text = str(value).strip()
    if " (" in text:
        text = text.split(" (")[0]
    return text.strip().lower()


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


def parse_advisor_vm_reservations(csv_path):
    fieldnames, rows = _load_rows(csv_path)
    if not rows:
        return [], "USD", "(empty file)"

    sku_col = _find_column(fieldnames, ADVISOR_SKU_COLUMNS)
    region_col = _find_column(fieldnames, ADVISOR_REGION_COLUMNS)
    qty_col = _find_column(fieldnames, ADVISOR_QUANTITY_COLUMNS)
    sav_col = _find_column(fieldnames, ADVISOR_SAVINGS_COLUMNS)
    cur_col = _find_column(fieldnames, ADVISOR_CURRENCY_COLUMNS)
    state_col = _find_column(fieldnames, ADVISOR_STATE_COLUMNS)
    sub_col = _find_column(fieldnames, ADVISOR_SUB_COLUMNS)

    if not sku_col or not region_col or not sav_col:
        missing = []
        if not sku_col:
            missing.append("SKU")
        if not region_col:
            missing.append("Region")
        if not sav_col:
            missing.append("Savings")
        return [], "USD", f"Missing columns: {', '.join(missing)}. Headers: {fieldnames}"

    recs = []
    currencies = set()
    for row in rows:
        sku = (row.get(sku_col) or "").strip()
        region = (row.get(region_col) or "").strip()
        if not sku or not region:
            continue
        # Only Active recommendations count toward potential savings. Azure marks
        # already-handled recs "Completed" (and "Dismissed"/"Postponed"); the
        # portal excludes those from the potential-savings figure, so we do too.
        if state_col:
            state = (row.get(state_col) or "").strip().lower()
            if state and state != "active":
                continue
        sub_raw = (row.get(sub_col) or "").strip() if sub_col else ""
        # "prod (00000000-...)" -> "prod"
        sub_name = sub_raw.split(" (")[0].strip() if sub_raw else ""
        recs.append({
            "sku": sku,
            "region": region,
            "subscription": sub_name,
            "quantity": _parse_int(row.get(qty_col)) if qty_col else 0,
            "savings": _parse_money(row.get(sav_col)),
        })
        if cur_col:
            cur = (row.get(cur_col) or "").strip()
            if cur:
                currencies.add(cur)

    currency_label = "/".join(sorted(currencies)) if currencies else "USD"
    return recs, currency_label, ""


def parse_vm_inventory(csv_path):
    fieldnames, rows = _load_rows(csv_path)
    if not rows:
        return []

    name_col = _find_column(fieldnames, VM_NAME_COLUMNS)
    size_col = _find_column(fieldnames, VM_SIZE_COLUMNS)
    loc_col = _find_column(fieldnames, VM_LOCATION_COLUMNS)
    status_col = _find_column(fieldnames, VM_STATUS_COLUMNS)
    sub_col = _find_column(fieldnames, VM_SUB_COLUMNS)

    if not name_col or not size_col or not loc_col:
        missing = []
        if not name_col:
            missing.append("Name")
        if not size_col:
            missing.append("Size")
        if not loc_col:
            missing.append("Location")
        raise ValueError(
            f"VM inventory missing columns: {', '.join(missing)}. Headers: {fieldnames}"
        )

    vms = []
    for row in rows:
        name = (row.get(name_col) or "").strip()
        size = (row.get(size_col) or "").strip()
        loc = (row.get(loc_col) or "").strip()
        if not name or not size or not loc:
            continue
        status = (row.get(status_col) or "").strip() if status_col else ""
        sub = (row.get(sub_col) or "").strip() if sub_col else ""
        vms.append({
            "name": name,
            "size": size,
            "location": loc,
            "status": status,
            "subscription": sub,
            "size_key": _normalize_sku(size),
            "region_key": _normalize_region(loc),
        })
    return vms


def parse_existing_reservations(csv_path):
    """Return a list of dicts: sku, region, quantity, status, util_30d."""
    fieldnames, rows = _load_rows(csv_path)
    if not rows:
        return []

    sku_col = _find_column(fieldnames, EXISTING_SKU_COLUMNS)
    region_col = _find_column(fieldnames, EXISTING_REGION_COLUMNS)
    qty_col = _find_column(fieldnames, EXISTING_QTY_COLUMNS)
    status_col = _find_column(fieldnames, EXISTING_STATUS_COLUMNS)
    util_col = _find_column(fieldnames, EXISTING_UTIL_COLUMNS)
    type_col = _find_column(fieldnames, EXISTING_TYPE_COLUMNS)
    name_col = _find_column(fieldnames, EXISTING_NAME_COLUMNS)

    if not sku_col or not region_col:
        return []

    existing = []
    for row in rows:
        sku = (row.get(sku_col) or "").strip()
        region = (row.get(region_col) or "").strip()
        if not sku or not region:
            continue
        status = (row.get(status_col) or "").strip() if status_col else ""
        # Expiring is still in force; Azure uses it for the renewal window.
        if status and status.lower() not in ("succeeded", "active", "pending", "expiring"):
            continue
        res_type = (row.get(type_col) or "").strip() if type_col else ""
        name = (row.get(name_col) or "").strip() if name_col else ""
        existing.append({
            "sku": sku,
            "region": region,
            "quantity": _parse_int(row.get(qty_col)) if qty_col else 1,
            "status": status,
            "util_30d": _parse_pct(row.get(util_col)) if util_col else 0.0,
            "sku_key": _normalize_sku(sku),
            "region_key": _normalize_region(region),
            "res_type": res_type,
            "name": name,
        })
    return existing


def is_vm_reservation(res):
    """True if an existing reservation covers virtual machines (vs Fabric/SQL/etc.)."""
    t = (res.get("res_type") or "").lower().replace(" ", "")
    if t:
        return "virtualmachine" in t
    # No Type column: infer from the product name (VM SKUs look like Standard_*).
    return res.get("sku", "").lower().startswith("standard_")


def split_existing_reservations(existing):
    """Return (vm_reservations, non_vm_reservations)."""
    vm, non_vm = [], []
    for r in existing or []:
        (vm if is_vm_reservation(r) else non_vm).append(r)
    return vm, non_vm


def _print_terminal_summary(customer_name, summary, currency_label,
                            advisor_path, vm_path, existing_path):
    print()
    print("=" * 84)
    print("VM Reservations & Coverage - " + customer_name)
    print("Report date  : " + datetime.now().strftime("%B %d, %Y"))
    if advisor_path:
        print("Advisor file : " + str(advisor_path))
    print("VM file      : " + str(vm_path))
    if existing_path:
        print("Existing RIs : " + str(existing_path))
    print("=" * 84)
    rec_total = summary["recommended"] + summary.get("recommended_off", 0)
    print("VMs in inventory       : " + str(summary["total"]))
    print("  Reserved             : " + str(summary["reserved"]))
    print("  Recommended for RI   : " + str(rec_total) +
          "  (" + currency_label + " " + format(summary["vm_rec_savings"], ",.2f") +
          "/yr; " + str(summary.get("recommended_off", 0)) + " deallocated)")
    print("  No recommendation    : " + str(summary["no_rec"]))
    print("  Deallocated          : " + str(summary["deallocated"]))
    if summary.get("covered_count"):
        print("  Already covered      : " + str(summary["covered_count"]) +
              " rec(s) (" + currency_label + " " +
              format(summary["covered_savings"], ",.2f") +
              "/yr) match VMs an existing reservation already covers; "
              "excluded here (Advisor refresh lag).")
    if summary.get("phantom_count"):
        print("  No matching VM       : " + str(summary["phantom_count"]) +
              " rec(s) (" + currency_label + " " +
              format(summary["phantom_savings"], ",.2f") +
              "/yr) reference VMs not in inventory (removed/resized); "
              "excluded here, counted on Optimization.")
    if summary.get("offscope_count"):
        print("  Sub not in inventory : " + str(summary["offscope_count"]) +
              " rec(s) (" + currency_label + " " +
              format(summary["offscope_savings"], ",.2f") +
              "/yr) for subscription(s) missing from the VM inventory "
              "export: " + ", ".join(summary.get("offscope_subs") or []))
    print("=" * 84)


def _write_standalone_xlsx(customer_name, classified, summary,
                           advisor_path, vm_path, existing_path):
    base = Path(vm_path)
    output_dir = base.parent.parent / "Output"
    output_dir.mkdir(parents=True, exist_ok=True)
    safe_customer = customer_name.replace("/", "_").replace("\\", "_")
    out_path = output_dir / (safe_customer + " - VM Reservations.xlsx")

    wb = Workbook()
    ws = wb.active
    ws.title = "VM Reservations"

    style = _style_from_config(None)
    report_date = datetime.now().strftime("%B %d, %Y")

    _write_vm_coverage_sheet(
        ws=ws,
        customer_name=customer_name,
        report_date=report_date,
        vm_source_filename=base.name,
        advisor_source_filename=(Path(advisor_path).name if advisor_path else ""),
        existing_source_filename=(Path(existing_path).name if existing_path else ""),
        classified=classified,
        summary=summary,
        style=style,
    )
    wb.save(out_path)
    return out_path


# ---------------------------------------------------------------------------
# Inventory-centric VM coverage view (every VM tagged with a coverage bucket).
# ---------------------------------------------------------------------------
BUCKET_RESERVED        = "Reserved"
BUCKET_RECOMMENDED     = "Recommended for RI"
BUCKET_RECOMMENDED_OFF = "Recommended (deallocated)"
BUCKET_NO_REC          = "No recommendation"
BUCKET_DEALLOCATED     = "Deallocated"

# Per-bucket cell colors: (fill, text). No red -- none of these states is an alarm.
BUCKET_COLORS = {
    BUCKET_RESERVED:        ("E2EFDA", "1E7145"),  # green
    BUCKET_RECOMMENDED:     ("FFF2CC", "9C6500"),  # amber / gold
    BUCKET_RECOMMENDED_OFF: ("FCE4D6", "9C6500"),  # lighter peach (rec, but off)
    BUCKET_NO_REC:          ("FFFFFF", "595959"),  # neutral
    BUCKET_DEALLOCATED:     ("F2F2F2", "A6A6A6"),  # gray
}

# Bucket display order (Reserved first, Deallocated last).
BUCKET_ORDER = {BUCKET_RESERVED: 0, BUCKET_RECOMMENDED: 1,
                BUCKET_RECOMMENDED_OFF: 2, BUCKET_NO_REC: 3, BUCKET_DEALLOCATED: 4}


def classify_vms(vms, recs, existing, currency_label="USD"):
    """Tag every VM with a coverage bucket and flag phantom recommendations.

      Reserved                    - covered by an existing VM reservation for its
                                    SKU+region (existing RI quantity allocated
                                    across matching VMs; RIs float by usage, so
                                    per-VM coverage is an allocation).
      Recommended for RI          - Azure Advisor flagged its SKU+region (running).
      Recommended (deallocated)   - same, VM currently powered off. Advisor uses a
                                    usage look-back, so a cycling machine
                                    (dev / AVD / test) can still be a valid RI
                                    candidate when the snapshot shows it stopped.
      No recommendation           - uncovered, no Advisor recommendation.
      Deallocated                 - powered off and NOT recommended.

    Savings come from Azure Advisor verbatim; the VM inventory only drives the
    estate display and the phantom cross-check.

    Cross-check: a recommendation whose SKU+region matches NO VM in inventory
    (running or deallocated) is a *phantom* -- Advisor still lists a VM that has
    since been removed or resized. Phantoms are excluded from this tab's counts
    and subtotal and reported separately; the full Advisor total still lives on
    the Optimization tab.
    """
    recs_list = list(recs or [])
    for rec in recs_list:
        rec["_sku_key"] = _normalize_sku(rec["sku"])
        rec["_region_key"] = _normalize_region(rec["region"])
        rec["_sub_key"] = _normalize_sub(rec.get("subscription"))

    vm_subs = {_normalize_sub(vm.get("subscription")) for vm in vms}
    vm_subs.discard("")

    # Advisor scopes per subscription, so subscription belongs in the match
    # key. Only use it when the two exports actually name subscriptions the
    # same way -- some inventory exports carry ids or no subscription at all,
    # and matching on a name that never lines up would strand every
    # recommendation. One overlapping name is enough to prove compatibility.
    use_sub = bool(vm_subs) and any(
        r["_sub_key"] in vm_subs for r in recs_list if r["_sub_key"])

    def _rec_key(rec):
        if use_sub and rec["_sub_key"]:
            return (rec["_sku_key"], rec["_region_key"], rec["_sub_key"])
        return (rec["_sku_key"], rec["_region_key"], None)

    def _vm_key3(vm):
        return (vm["size_key"], vm["region_key"],
                _normalize_sub(vm.get("subscription")))

    def _vm_key2(vm):
        return (vm["size_key"], vm["region_key"], None)

    # A VM is recommendable when Advisor flagged its SKU+region anywhere.
    # Subscription decides which recommendation a row is credited with, but
    # deliberately NOT whether the recommendation is real: Advisor refreshed
    # these recommendations today and left them Active, so a missing VM in
    # that subscription is not proof the opportunity is stale.
    rec_sku_region = {(r["_sku_key"], r["_region_key"]) for r in recs_list}

    # Ordering ranks, used only to lay out the sheet. A reservation is bought
    # for one SKU in one region, so SKU+region is the unit a reader acts on
    # and every such block must be contiguous. Ranking on SKU+region alone
    # would split one SKU's regions apart when another SKU's savings fall
    # between them, so rank by the SKU's total first and by the region's
    # savings inside it: SKUs stay together, regions stay together within.
    sku_region_rank = defaultdict(float)
    sku_rank = defaultdict(float)
    for r in recs_list:
        sku_region_rank[(r["_sku_key"], r["_region_key"])] += r["savings"]
        sku_rank[r["_sku_key"]] += r["savings"]

    # Recommendations sharing a match key are one purchase decision for the
    # reader, so their savings and quantities are pooled. Keeping the key
    # (rather than the last rec, as before) is what stops a second
    # subscription's recommendation from overwriting the first.
    group_savings = defaultdict(float)
    group_qty = defaultdict(int)
    group_subs = defaultdict(set)
    for rec in recs_list:
        k = _rec_key(rec)
        group_savings[k] += rec["savings"]
        group_qty[k] += int(rec.get("quantity") or 0)
        if rec["_sub_key"]:
            group_subs[k].add(rec["subscription"])

    cover_remaining = defaultdict(int)
    for e in existing or []:
        cover_remaining[(e["sku_key"], e["region_key"])] += int(e["quantity"])
    covered_keys_seen = set()

    ordered = sorted(vms, key=lambda v: (v["region_key"], v["size_key"],
                                         v["name"].lower()))

    counts = {BUCKET_RESERVED: 0, BUCKET_RECOMMENDED: 0, BUCKET_RECOMMENDED_OFF: 0,
              BUCKET_NO_REC: 0, BUCKET_DEALLOCATED: 0}
    classified = []
    for vm in ordered:
        cover_key = (vm["size_key"], vm["region_key"])
        status_lc = (vm.get("status") or "").lower()
        deallocated = ("deallocated" in status_lc) or ("stopped" in status_lc)

        if cover_remaining.get(cover_key, 0) > 0 and not deallocated:
            cover_remaining[cover_key] -= 1
            bucket = BUCKET_RESERVED
        elif cover_key in rec_sku_region:
            bucket = BUCKET_RECOMMENDED_OFF if deallocated else BUCKET_RECOMMENDED
        elif deallocated:
            bucket = BUCKET_DEALLOCATED
        else:
            bucket = BUCKET_NO_REC

        counts[bucket] += 1
        out = dict(vm)
        out["bucket"] = bucket
        out["rec_key"] = None
        out["rec_full"] = 0.0
        # Every VM of a SKU+region shares this rank so the block stays
        # together on the sheet. The displayed figure sits on one row of the
        # block, so ranking on that value alone would scatter the rest.
        out["rec_sort"] = sku_region_rank.get(cover_key, 0.0)
        out["sku_sort"] = sku_rank.get(vm["size_key"], 0.0)
        out["_sub_key"] = _normalize_sub(vm.get("subscription"))
        classified.append(out)

    # Credit each recommendation group to one VM row, so the savings column
    # sums to the total instead of one group silently overwriting another.
    # Prefer a VM in the recommendation's own subscription; fall back to any
    # VM of that SKU+region, and say so rather than passing the mismatch off
    # as an exact attribution.
    open_rows = [v for v in classified
                 if v["bucket"] in (BUCKET_RECOMMENDED, BUCKET_RECOMMENDED_OFF)]
    taken = set()
    group_rows = defaultdict(list)
    actionable_keys, covered_keys, phantom_keys, offscope_keys = [], [], [], []
    crossed_subs = []

    def _claim(key, exact_only):
        for i, v in enumerate(open_rows):
            if i in taken:
                continue
            if v["size_key"] != key[0] or v["region_key"] != key[1]:
                continue
            if exact_only and key[2] and v["_sub_key"] != key[2]:
                continue
            taken.add(i)
            v["rec_key"] = key
            v["rec_full"] = group_savings[key]
            v["rec_qty"] = group_qty[key]
            return True
        return False

    def _tally(key, exact_only):
        """Record which VM rows a recommendation plausibly covers.

        Advisor prices a quantity, not named machines, and a reservation
        floats across matching VMs by usage -- so this is the set the
        purchase would apply to, not an allocation to specific VMs.
        """
        for v in open_rows:
            if v["size_key"] != key[0] or v["region_key"] != key[1]:
                continue
            if exact_only and key[2] and v["_sub_key"] != key[2]:
                continue
            group_rows[key].append(v)

    covered_sr = {k for k in group_savings
                  if not any(v["size_key"] == k[0] and v["region_key"] == k[1]
                             for v in open_rows)
                  and any(v["size_key"] == k[0] and v["region_key"] == k[1]
                          for v in classified if v["bucket"] == BUCKET_RESERVED)}
    for key in sorted(group_savings, key=lambda k: -group_savings[k]):
        if key in covered_sr:
            # Every VM of this SKU+region is already served by an existing
            # reservation. Advisor refreshes on a lag, so a reservation
            # bought days ago is still listed; counting it would present the
            # customer's own purchase back to them as an opportunity.
            covered_keys.append(key)
        elif _claim(key, exact_only=True):
            actionable_keys.append(key)
            _tally(key, exact_only=True)
        elif _claim(key, exact_only=False):
            actionable_keys.append(key)
            crossed_subs.append(key)
            _tally(key, exact_only=False)
        elif use_sub and key[2] and key[2] not in vm_subs:
            offscope_keys.append(key)
        else:
            phantom_keys.append(key)

    # Stamp each head row with how many VMs its quantity would spread over,
    # so a reader can see "buy 8, and these 10 machines are what it would
    # apply to" instead of inferring a 1:1 that does not exist.
    for key, rows_for_key in group_rows.items():
        for v in rows_for_key:
            if v.get("rec_key") == key:
                v["rec_covers"] = len(rows_for_key)
                break

    def _sum(keys):
        return sum(group_savings[k] for k in keys)

    summary = {
        "total": len(vms),
        "reserved": counts[BUCKET_RESERVED],
        "recommended": counts[BUCKET_RECOMMENDED],
        "recommended_off": counts[BUCKET_RECOMMENDED_OFF],
        "no_rec": counts[BUCKET_NO_REC],
        "deallocated": counts[BUCKET_DEALLOCATED],
        # Advisor figures verbatim, limited to recommendations still open.
        "vm_rec_savings": _sum(actionable_keys),
        "rec_quantity": sum(group_qty[k] for k in actionable_keys),
        "phantom_count": len(phantom_keys),
        "phantom_savings": _sum(phantom_keys),
        "covered_count": len(covered_keys),
        "covered_savings": _sum(covered_keys),
        "covered_skus": sorted({k[0] for k in covered_keys}),
        "offscope_count": len(offscope_keys),
        "offscope_savings": _sum(offscope_keys),
        "offscope_subs": sorted({(group_subs[k] and sorted(group_subs[k])[0])
                                 or k[2] for k in offscope_keys}),
        "crossed_count": len(crossed_subs),
        "crossed_savings": _sum(crossed_subs),
        "crossed_subs": sorted({(group_subs[k] and sorted(group_subs[k])[0])
                                or (k[2] or "") for k in crossed_subs}),
        "matched_by_subscription": use_sub,
        "currency": currency_label or "USD",
    }
    return classified, summary


def _write_vm_coverage_sheet(ws, customer_name, report_date,
                             vm_source_filename, advisor_source_filename,
                             existing_source_filename, classified, summary, style):
    FN = style["FONT_NAME"]
    CURR = style["CURRENCY_FMT"]
    ws.sheet_view.showGridLines = False

    thin = Side(style="thin", color="D5DDE3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center")
    right = Alignment(horizontal="right", vertical="center")

    ws.merge_cells("A1:H1")
    c = ws["A1"]
    c.value = customer_name + " \u2014 VM Reservations & Coverage"
    c.font = Font(name=FN, size=16, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=style["TITLE_BANNER_FILL"])
    c.alignment = center
    ws.row_dimensions[1].height = 32

    parts = ["Report date: " + report_date, "Inventory: " + vm_source_filename]
    if advisor_source_filename:
        parts.append("Advisor: " + advisor_source_filename)
    if existing_source_filename:
        parts.append("Existing RIs: " + existing_source_filename)
    ws.merge_cells("A2:H2")
    c = ws["A2"]
    c.value = "   |   ".join(parts)
    c.font = Font(name=FN, size=9, italic=True, color="0F2744")
    c.alignment = left

    cur = summary.get("currency", "USD")
    rec_total = summary["recommended"] + summary.get("recommended_off", 0)
    strip = [
        ("TOTAL VMs", str(summary["total"]),
         style["TITLE_BANNER_FILL"], "FFFFFF", 1),
        ("RESERVED", str(summary["reserved"]),
         BUCKET_COLORS[BUCKET_RESERVED][0], BUCKET_COLORS[BUCKET_RESERVED][1], 1),
        # VMs and reservations are different units: several VMs of one size
        # sit behind a single recommendation for a smaller quantity. Showing
        # both stops the count from looking like it contradicts the dollars.
        ("RECOMMENDED (" + cur + " " + format(summary["vm_rec_savings"], ",.0f") +
         "/yr from " + str(summary.get("rec_quantity", 0)) + " reservations)",
         str(rec_total),
         BUCKET_COLORS[BUCKET_RECOMMENDED][0], BUCKET_COLORS[BUCKET_RECOMMENDED][1], 2),
        ("NO RECOMMENDATION", str(summary["no_rec"]),
         BUCKET_COLORS[BUCKET_NO_REC][0], BUCKET_COLORS[BUCKET_NO_REC][1], 2),
        ("DEALLOCATED", str(summary["deallocated"]),
         BUCKET_COLORS[BUCKET_DEALLOCATED][0], BUCKET_COLORS[BUCKET_DEALLOCATED][1], 1),
    ]
    col = 1
    for lab, val, fill, txt, span in strip:
        ec = col + span - 1
        ws.merge_cells(start_row=4, start_column=col, end_row=4, end_column=ec)
        ws.merge_cells(start_row=5, start_column=col, end_row=5, end_column=ec)
        a = ws.cell(4, col, value=lab)
        a.fill = PatternFill("solid", fgColor=fill)
        a.font = Font(name=FN, size=9, bold=True, color=txt)
        a.alignment = center
        a.border = border
        b = ws.cell(5, col, value=val)
        b.fill = PatternFill("solid", fgColor=fill)
        b.font = Font(name=FN, size=20, bold=True, color=txt)
        b.alignment = center
        b.border = border
        col = ec + 1
    ws.row_dimensions[4].height = 18
    ws.row_dimensions[5].height = 30

    # Cross-check flags: every Advisor recommendation excluded from the
    # headline above, and why. Each is stated rather than silently dropped.
    notes = []
    if summary.get("covered_count"):
        skus = summary.get("covered_skus") or []
        sku_text = (" (" + ", ".join(skus) + ")") if skus else ""
        notes.append(
            "Already covered: " + str(summary["covered_count"]) +
            " Advisor recommendation(s) totaling " + cur + " " +
            format(summary["covered_savings"], ",.0f") + "/yr" + sku_text +
            " match VMs an existing reservation already covers. Advisor "
            "refreshes on a lag and still lists these, so they are excluded "
            "from the figure above; counting them would present the "
            "customer's own reservation back to them as an opportunity.")
    if summary.get("phantom_count"):
        notes.append(
            "No matching VM: " + str(summary["phantom_count"]) +
            " recommendation(s) totaling " + cur + " " +
            format(summary["phantom_savings"], ",.0f") +
            "/yr reference SKU/region combinations with no matching VM in "
            "inventory (VM likely removed or resized) and are excluded here.")
    if summary.get("crossed_count"):
        subs = summary.get("crossed_subs") or []
        sub_text = (" (" + ", ".join(subs) + ")") if subs else ""
        notes.append(
            "Attributed across subscriptions: " + str(summary["crossed_count"]) +
            " recommendation(s) totaling " + cur + " " +
            format(summary["crossed_savings"], ",.0f") + "/yr are raised by "
            "Advisor against subscription(s)" + sub_text + " that hold no VM "
            "of that size in the inventory export. They are still counted "
            "(Advisor refreshed them and left them Active) but the savings "
            "are shown on a matching VM in another subscription -- verify "
            "these against the portal before quoting them per subscription.")
    if summary.get("offscope_count"):
        subs = summary.get("offscope_subs") or []
        sub_text = (" (" + ", ".join(subs) + ")") if subs else ""
        notes.append(
            "Subscription not in inventory: " + str(summary["offscope_count"]) +
            " recommendation(s) totaling " + cur + " " +
            format(summary["offscope_savings"], ",.0f") + "/yr are for "
            "subscription(s)" + sub_text + " absent from the VM inventory "
            "export, so coverage cannot be checked. Re-export the inventory "
            "with those subscriptions selected to include them.")
    if notes:
        notes.append("Excluded amounts remain in the full Advisor total on "
                     "the Optimization tab.")
        ws.merge_cells("A6:H6")
        cc = ws.cell(6, 1, value="   ".join(notes))
        cc.font = Font(name=FN, size=8, italic=True, color="C00000")
        cc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[6].height = 12 * max(2, len(notes) * 2)

    headers = ["VM Name", "Subscription", "SKU (Size)", "Region",
               "Power State", "RI Status", "Rec. Qty",
               "Potential Annual Savings"]
    hr = 7
    for i, h in enumerate(headers, 1):
        c = ws.cell(hr, i, value=h)
        c.font = Font(name=FN, size=11, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=style["HEADER_FILL"])
        c.alignment = center
        c.border = border
    ws.row_dimensions[hr].height = 26

    # Lay the sheet out the way a reservation is actually purchased: one SKU,
    # in one region, bought against a scope. So the grouping is SKU, then
    # region, then subscription -- region is NOT optional here, because
    # Standard_D4as_v5 in East US and in East US 2 are two separate purchases
    # and must never interleave. Largest opportunity leads at each level.
    rows_sorted = sorted(
        classified,
        key=lambda v: (BUCKET_ORDER.get(v["bucket"], 9),
                       -v.get("sku_sort", 0.0),
                       v.get("size_key", ""),
                       -v.get("rec_sort", 0.0),
                       v.get("region_key", ""),
                       (v.get("subscription") or "").lower(),
                       -v.get("rec_full", 0.0),
                       v["name"].lower()))
    r = hr + 1
    seen_recs = set()
    for vm in rows_sorted:
        fill, txt = BUCKET_COLORS[vm["bucket"]]
        # Advisor prices a reservation *purchase*, not a machine: one figure
        # covers a recommended quantity across several VMs. So the figure is
        # shown once, at the head of the VMs it covers, and the rest of that
        # block carries an em-dash. A per-VM split would be a number Advisor
        # never published, and a $0 would read as "this VM saves nothing".
        rk = vm.get("rec_key")
        if rk is not None and rk not in seen_recs:
            seen_recs.add(rk)
            disp_sav = vm.get("rec_full", 0.0)
            # The quantity Advisor tells you to buy. It is usually smaller
            # than the number of VMs beneath it: the reservation floats
            # across matching machines by usage rather than binding to any
            # one of them, so the VM list is the set the purchase would
            # apply to, not a per-machine allocation.
            disp_qty = vm.get("rec_qty") or 0
        elif vm["bucket"] in (BUCKET_RECOMMENDED, BUCKET_RECOMMENDED_OFF):
            disp_sav = "\u2014"
            disp_qty = "\u2014"
        else:
            disp_sav = ""
            disp_qty = ""
        vals = [vm["name"], vm.get("subscription", ""), vm.get("size", ""),
                vm.get("location", ""), vm.get("status") or "-",
                vm["bucket"], disp_qty, disp_sav]
        for i, v in enumerate(vals, 1):
            c = ws.cell(r, i, value=(v if v != "" else None))
            c.fill = PatternFill("solid", fgColor=fill)
            c.font = Font(name=FN, size=10, bold=(i in (6, 7)),
                          color=(txt if i in (5, 6, 7) else "000000"))
            if i == 8:
                c.alignment = right
                if isinstance(v, (int, float)):
                    c.number_format = CURR
            elif i in (4, 5, 6, 7):
                c.alignment = center
            else:
                c.alignment = left
            c.border = border
        r += 1

    # Total Annual Savings row (VM-reservation recommendations that map to a
    # real VM; reconciles to the Optimization tab minus any phantom recs).
    total_fill = PatternFill("solid", fgColor=style["ACCENT_FILL"])
    lab = ws.cell(r, 1, value="Total reservations to purchase / annual savings")
    lab.font = Font(name=FN, size=11, bold=True, color="000000")
    lab.alignment = left
    for i in range(1, 8):
        cc = ws.cell(r, i)
        cc.fill = total_fill
        cc.border = border
    qty_tot = ws.cell(r, 7, value=summary.get("rec_quantity", 0))
    qty_tot.font = Font(name=FN, size=11, bold=True, color="000000")
    qty_tot.fill = total_fill
    qty_tot.alignment = center
    qty_tot.border = border
    tot = ws.cell(r, 8, value=round(summary.get("vm_rec_savings", 0.0), 2))
    tot.font = Font(name=FN, size=11, bold=True, color="000000")
    tot.fill = total_fill
    tot.number_format = CURR
    tot.alignment = right
    tot.border = border
    r += 1

    note = ("Notes: 'Reserved' = a matching existing VM reservation (SKU + region) "
            "covers this VM family; existing RI quantity is allocated across "
            "matching VMs and floats by usage. 'Recommended (deallocated)' = "
            "Advisor recommends a reservation but the VM is currently powered off "
            "(cycling dev / AVD / test machines still qualify on Advisor's usage "
            "look-back). 'No recommendation' = Advisor did not flag savings and is "
            "not a claim of ineligibility. 'Rec. Qty' is the number of "
            "reservations Azure Advisor recommends purchasing, shown once with "
            "its savings at the head of the VMs that purchase would apply to; "
            "the rest of each block shows an em-dash, so both columns sum to "
            "the totals. Rec. Qty is normally SMALLER than the number of VMs "
            "listed beneath it -- a reservation floats across matching machines "
            "by usage rather than binding to a named VM, so the VM list is the "
            "estate the purchase would cover, not a per-machine allocation. "
            "Splitting a figure across VMs would report a number Advisor never "
            "published. This total is what is still open to act on and excludes "
            "anything listed in the cross-check above; the full Advisor total "
            "is on the Optimization tab.")
    ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=8)
    c = ws.cell(r + 1, 1, value=note)
    c.font = Font(name=FN, size=8, italic=True, color="808080")
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[r + 1].height = 46

    for col_letter, w in zip("ABCDEFGH", [22, 20, 18, 16, 14, 20, 10, 22]):
        ws.column_dimensions[col_letter].width = w
    ws.freeze_panes = "A8"


def add_reservations_sheet(wb, customer_name, vmadvisor_csv_path,
                            vms_csv_path, existing_csv_path=None,
                            position=None, config=None,
                            sheet_title="VM Reservations"):
    """
    Add a VM Reservations & Coverage sheet to an existing openpyxl Workbook.

    Inventory-centric: every VM in the inventory is listed and tagged with a
    coverage bucket (Reserved / Recommended for RI / No recommendation /
    Deallocated). Requires the VM inventory CSV; the Advisor and existing-RI
    CSVs are optional and only enrich the tags and savings when present.

    Returns the new worksheet, or None if the VM inventory is missing
    (graceful degradation).
    """
    if not vms_csv_path:
        return None
    vms_path = Path(vms_csv_path)
    if not vms_path.exists():
        print("  WARN: VM Reservations sheet skipped. VM inventory not found.")
        return None

    vms = parse_vm_inventory(vms_path)
    if not vms:
        print("  WARN: VM Reservations sheet skipped. VM inventory is empty.")
        return None

    recs, currency_label = [], "USD"
    vmadvisor_path = Path(vmadvisor_csv_path) if vmadvisor_csv_path else None
    if vmadvisor_path and vmadvisor_path.exists():
        recs, currency_label, err = parse_advisor_vm_reservations(vmadvisor_path)
        if err:
            print("  WARN: VM Advisor file ignored (" + err + ").")
            recs, currency_label = [], "USD"

    existing = []
    existing_path = Path(existing_csv_path) if existing_csv_path else None
    if existing_path and existing_path.exists():
        existing = parse_existing_reservations(existing_path)
    else:
        existing_path = None

    vm_existing, _ = split_existing_reservations(existing)
    classified, summary = classify_vms(vms, recs, vm_existing, currency_label)

    style = _style_from_config(config)
    report_date = datetime.now().strftime("%B %d, %Y")

    if sheet_title in wb.sheetnames:
        del wb[sheet_title]
    if position is None:
        ws = wb.create_sheet(title=sheet_title)
    else:
        ws = wb.create_sheet(title=sheet_title, index=position)

    _write_vm_coverage_sheet(
        ws=ws,
        customer_name=customer_name,
        report_date=report_date,
        vm_source_filename=vms_path.name,
        advisor_source_filename=(vmadvisor_path.name
                                 if (vmadvisor_path and vmadvisor_path.exists()) else ""),
        existing_source_filename=(existing_path.name if existing_path else ""),
        classified=classified,
        summary=summary,
        style=style,
    )
    return ws


def main():
    parser = argparse.ArgumentParser(
        description="Azure VM Reservations Recommendations")
    parser.add_argument("--advisor", required=True,
                        help="Path to Advisor VM Reservations CSV")
    parser.add_argument("--vms", required=True,
                        help="Path to Azure VM inventory CSV")
    parser.add_argument("--existing", required=False, default=None,
                        help="Optional path to existing Reserved Instances CSV")
    parser.add_argument("--customer", required=True,
                        help="Customer display name")
    args = parser.parse_args()

    advisor_path = Path(args.advisor)
    vm_path = Path(args.vms)
    existing_path = Path(args.existing) if args.existing else None

    if not advisor_path.exists():
        print(f"File not found: {advisor_path}")
        sys.exit(1)
    if not vm_path.exists():
        print(f"File not found: {vm_path}")
        sys.exit(1)
    if existing_path and not existing_path.exists():
        print(f"File not found: {existing_path}")
        sys.exit(1)

    recs, currency_label, err = parse_advisor_vm_reservations(advisor_path)
    if err:
        print(f"WARNING: Advisor file ignored ({err}). "
              f"Building coverage view without recommendations.")
        recs, currency_label = [], "USD"

    vms = parse_vm_inventory(vm_path)
    if not vms:
        print("No VMs found in inventory file.")
        sys.exit(1)

    existing = []
    if existing_path:
        existing = parse_existing_reservations(existing_path)
    vm_existing, _ = split_existing_reservations(existing)

    classified, summary = classify_vms(vms, recs, vm_existing, currency_label)

    _print_terminal_summary(args.customer, summary, currency_label,
                            advisor_path, vm_path, existing_path)

    out_path = _write_standalone_xlsx(args.customer, classified, summary,
                                       advisor_path, vm_path, existing_path)
    print(f"Saved: {out_path}")
    print()


if __name__ == "__main__":
    main()