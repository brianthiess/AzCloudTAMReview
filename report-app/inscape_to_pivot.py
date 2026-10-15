"""inscape_to_pivot.py - wide Inscape CSV to MS Cost Management pivot XLSX.
   Optionally folds in Reserved Instances from a separate Inscape RI export.
   v1.1 - Also writes a hidden _ResourceData sheet so the dashboard's
          Resource Group Breakdown tab can populate."""
import argparse, csv, logging, re, sys
from collections import defaultdict
from pathlib import Path

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment
except ImportError:
    print("ERROR: openpyxl not installed. Run: py -m pip install openpyxl")
    sys.exit(1)

SERVICE_NAME_MAP = {
    "microsoft.compute/virtualmachines": "Virtual Machines",
    "microsoft.compute/disks": "Managed Disks",
    "microsoft.compute/snapshots": "Snapshots",
    "microsoft.compute/virtualmachinescalesets": "VM Scale Sets",
    "microsoft.storage/storageaccounts": "Storage Accounts",
    "microsoft.network/virtualnetworks": "Virtual Networks",
    "microsoft.network/networkinterfaces": "Network Interfaces",
    "microsoft.network/publicipaddresses": "Public IP Addresses",
    "microsoft.network/networksecuritygroups": "Network Security Groups",
    "microsoft.network/loadbalancers": "Load Balancers",
    "microsoft.network/applicationgateways": "Application Gateways",
    "microsoft.network/azurefirewalls": "Azure Firewall",
    "microsoft.network/virtualnetworkgateways": "VPN/ER Gateways",
    "microsoft.network/expressroutecircuits": "ExpressRoute",
    "microsoft.network/bastionhosts": "Azure Bastion",
    "microsoft.network/privateendpoints": "Private Endpoints",
    "microsoft.network/frontdoors": "Front Door",
    "microsoft.sql/servers": "SQL Servers",
    "microsoft.sql/servers/databases": "SQL Databases",
    "microsoft.sql/managedinstances": "SQL Managed Instance",
    "microsoft.dbforpostgresql": "PostgreSQL",
    "microsoft.dbformysql": "MySQL",
    "microsoft.documentdb/databaseaccounts": "Cosmos DB",
    "microsoft.web/sites": "App Service",
    "microsoft.web/serverfarms": "App Service Plans",
    "microsoft.containerservice/managedclusters": "AKS",
    "microsoft.containerregistry/registries": "Container Registry",
    "microsoft.keyvault/vaults": "Key Vault",
    "microsoft.recoveryservices/vaults": "Backup/Recovery Vaults",
    "microsoft.operationalinsights/workspaces": "Log Analytics",
    "microsoft.insights/components": "Application Insights",
    "microsoft.automation/automationaccounts": "Automation Accounts",
    "microsoft.cognitiveservices/accounts": "Cognitive Services",
    "microsoft.machinelearningservices/workspaces": "Machine Learning",
    "microsoft.eventhub/namespaces": "Event Hubs",
    "microsoft.servicebus/namespaces": "Service Bus",
    "microsoft.apimanagement/service": "API Management",
    "microsoft.avs/privateclouds": "Azure VMware Solution",
    "microsoft.desktopvirtualization/hostpools": "Azure Virtual Desktop",
    "microsoft.cdn/profiles": "CDN",
    "microsoft.batch/batchaccounts": "Batch",
    "microsoft.datafactory/factories": "Data Factory",
    "microsoft.synapse/workspaces": "Synapse Analytics",
}

MONTH_FULL = ["January","February","March","April","May","June",
              "July","August","September","October","November","December"]

RI_CATEGORY_NAME = "Reserved Instances"
RESOURCE_SHEET_NAME = "_ResourceData"
# Excel refuses a cell past this row. A larger resource list continues on
# "_ResourceData (2)", "(3)", and so on. The dashboard reads every part.
EXCEL_MAX_ROW = 1048576
SP_CATEGORY_NAME = "Savings Plans"
COMMIT_CATEGORY_NAME = "Databricks Commitment"
RESERVATION_DETAIL_SHEET = "_ReservationDetail"
SAVINGS_PLAN_DETAIL_SHEET = "_SavingsPlanDetail"

RI_TYPE_LABELS = {
    "virtualmachines": "VM Reservations",
    "sqldatabase": "SQL Reservations",
    "sql": "SQL Reservations",
    "sqlmanagedinstance": "SQL MI Reservations",
    "cosmosdb": "Cosmos DB Reservations",
    "documentdb": "Cosmos DB Reservations",
    "storage": "Storage Reservations",
    "blobstorage": "Storage Reservations",
    "appservice": "App Service Reservations",
    "redis": "Redis Reservations",
    "rediscache": "Redis Reservations",
    "postgresql": "PostgreSQL Reservations",
    "mysql": "MySQL Reservations",
    "synapse": "Synapse Reservations",
    "databricks": "Databricks Reservations",
    "fabric": "Fabric Reservations",
    "fabriccapacity": "Fabric Reservations",
    "powerbi": "Fabric Reservations",
    "powerbiembedded": "Fabric Reservations",
}


def _ri_type_label(type_token):
    key = re.sub(r"[^a-z0-9]", "", (type_token or "").lower())
    return RI_TYPE_LABELS.get(key, (type_token or "Other") + " Reservations")


def _classify_arn(arn):
    if not arn:
        return None, None
    arn = arn.strip()
    m = re.match(r"^([A-Za-z0-9]+)_(RI|SavingsPlan|SP|Plan)_", arn)
    if not m:
        # Capacity-style reservations (notably Fabric) are named
        # "<Type>_<MM-DD-YYYY>_<HH-MM>" with no RI/SavingsPlan token. Treat the
        # leading token as the reservation type so it gets its own category
        # rather than collapsing into the generic "Reserved Instances" row.
        m2 = re.match(r"^([A-Za-z0-9]+)_\d{2}-\d{2}-\d{4}", arn)
        if m2:
            return m2.group(1), "RI"
        return None, None
    typ, tok = m.group(1), m.group(2)
    if tok == "RI":
        return typ, "RI"
    if tok in ("SavingsPlan", "SP"):
        return typ, "SavingsPlan"
    return typ, "Commitment"


def parse_reservation_file(path):
    res = {
        "ri_type_month": defaultdict(lambda: defaultdict(float)),
        "ri_sub_month": defaultdict(lambda: defaultdict(float)),
        "ri_total": 0.0,
        "sp_month": defaultdict(float),
        "sp_plan_month": defaultdict(lambda: defaultdict(float)),
        "sp_sub_month": defaultdict(lambda: defaultdict(float)),
        "sp_total": 0.0,
        "commit_month": defaultdict(float),
        "commit_sub_month": defaultdict(lambda: defaultdict(float)),
        "commit_total": 0.0,
    }
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        try:
            headers = next(reader)
        except StopIteration:
            return res
        first_data = next(reader, None)
        if first_data is None:
            return res
        sub_pos = arn_pos = None
        for idx, header in enumerate(headers):
            h = (header or "").strip().lower()
            if h in ("subscription name", "subscription", "subscriptionname") and sub_pos is None:
                sub_pos = idx
            if h == "arn":
                arn_pos = idx
        month_header_positions = [
            (i, h.strip()) for i, h in enumerate(headers)
            if re.fullmatch(r"\d{4}-\d{2}", h.strip())
        ]
        if not month_header_positions:
            return res
        offset = len(headers) - len(first_data)
        month_data_positions = []
        for hpos, hname in month_header_positions:
            dp = hpos - offset
            if 0 <= dp < len(first_data):
                month_data_positions.append((dp, hname))
        sub_dp = (sub_pos - offset) if sub_pos is not None else None
        arn_dp = (arn_pos - offset) if arn_pos is not None else None

        def consume(row):
            sub_name = "(unspecified)"
            if sub_dp is not None and 0 <= sub_dp < len(row):
                sub_name = (row[sub_dp] or "").strip() or "(unspecified)"
            arn = ""
            if arn_dp is not None and 0 <= arn_dp < len(row):
                arn = (row[arn_dp] or "").strip()
            typ, kind = _classify_arn(arn)
            for dp, mname in month_data_positions:
                if dp >= len(row):
                    continue
                raw = (row[dp] or "").strip().replace(",", "").replace("$", "")
                if not raw:
                    continue
                try:
                    cost = float(raw)
                except ValueError:
                    continue
                if kind == "RI":
                    res["ri_type_month"][_ri_type_label(typ)][mname] += cost
                    res["ri_sub_month"][sub_name][mname] += cost
                    res["ri_total"] += cost
                elif kind == "SavingsPlan":
                    res["sp_month"][mname] += cost
                    res["sp_plan_month"][arn or SP_CATEGORY_NAME][mname] += cost
                    res["sp_sub_month"][sub_name][mname] += cost
                    res["sp_total"] += cost
                elif kind == "Commitment":
                    res["commit_month"][mname] += cost
                    res["commit_sub_month"][sub_name][mname] += cost
                    res["commit_total"] += cost
                else:
                    res["ri_type_month"][RI_CATEGORY_NAME][mname] += cost
                    res["ri_sub_month"][sub_name][mname] += cost
                    res["ri_total"] += cost

        consume(first_data)
        for row in reader:
            consume(row)
    return res



def parse_service_type(resource_id):
    if not resource_id:
        return "Other / Unknown"
    rid = resource_id.lower().strip()
    m = re.search(r"/providers/([^/]+)/([^/]+)(?:/[^/]+/([^/]+))?", rid)
    if not m:
        return "Other / Unknown"
    ns, rtype, subtype = m.group(1), m.group(2), m.group(3)
    if subtype:
        key = ns + "/" + rtype + "/" + subtype
        if key in SERVICE_NAME_MAP:
            return SERVICE_NAME_MAP[key]
    key = ns + "/" + rtype
    if key in SERVICE_NAME_MAP:
        return SERVICE_NAME_MAP[key]
    if ns in SERVICE_NAME_MAP:
        return SERVICE_NAME_MAP[ns]
    return ns.replace("microsoft.", "").title() + " / " + rtype.title()


def parse_reservations_csv(path):
    """Parse an Inscape Reserved Instances CSV. Returns {yyyy-mm: total_cost}.

    The Inscape RI export has a header row that includes a phantom 'ARN' column,
    but the actual data rows do NOT include that field. So we read by raw
    position (csv.reader), skip the first 2 columns (Subscription name + ID),
    and treat everything else as month / total columns based on header detection.
    """
    monthly_totals = defaultdict(float)
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        try:
            headers = next(reader)
        except StopIteration:
            return monthly_totals

        first_data = next(reader, None)
        if first_data is None:
            return monthly_totals

        month_header_positions = [
            (i, h.strip()) for i, h in enumerate(headers)
            if re.fullmatch(r"\d{4}-\d{2}", h.strip())
        ]
        if not month_header_positions:
            print(f"WARNING: no month columns found in {path.name} headers")
            return monthly_totals

        offset = len(headers) - len(first_data)
        month_data_positions = []
        for hpos, hname in month_header_positions:
            data_pos = hpos - offset
            if 0 <= data_pos < len(first_data):
                month_data_positions.append((data_pos, hname))

        for row in [first_data] + list(reader):
            for data_pos, month_label in month_data_positions:
                if data_pos < len(row):
                    raw = row[data_pos].strip().replace(",", "").replace("$", "")
                    if raw:
                        try:
                            monthly_totals[month_label] += float(raw)
                        except ValueError:
                            pass
    return monthly_totals



def parse_reservations_by_subscription(path):
    """
    Parse an Inscape Reserved Instances CSV and preserve subscription ownership.

    Returns {subscription_name: {yyyy-mm: total_cost}}.
    """
    by_subscription = defaultdict(lambda: defaultdict(float))

    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        try:
            headers = next(reader)
        except StopIteration:
            return by_subscription

        first_data = next(reader, None)
        if first_data is None:
            return by_subscription

        sub_pos = None
        for idx, header in enumerate(headers):
            h = (header or "").strip().lower()
            if h in ("subscription name", "subscription", "subscriptionname"):
                sub_pos = idx
                break

        if sub_pos is None:
            return by_subscription

        month_header_positions = [
            (i, h.strip()) for i, h in enumerate(headers)
            if re.fullmatch(r"\d{4}-\d{2}", h.strip())
        ]

        if not month_header_positions:
            return by_subscription

        offset = len(headers) - len(first_data)

        month_data_positions = []
        for hpos, hname in month_header_positions:
            data_pos = hpos - offset
            if 0 <= data_pos < len(first_data):
                month_data_positions.append((data_pos, hname))

        sub_data_pos = sub_pos - offset

        def consume(row):
            if not (0 <= sub_data_pos < len(row)):
                sub_name = "(unspecified)"
            else:
                sub_name = (row[sub_data_pos] or "").strip() or "(unspecified)"

            for data_pos, month_name in month_data_positions:
                if data_pos >= len(row):
                    continue
                raw = (row[data_pos] or "").strip().replace(",", "").replace("$", "")
                if not raw:
                    continue
                try:
                    cost = float(raw)
                except ValueError:
                    continue
                by_subscription[sub_name][month_name] += cost

        consume(first_data)
        for row in reader:
            consume(row)

    return by_subscription


def resource_data_sheet_name(part):
    """part 1 is _ResourceData; later parts are _ResourceData (2), (3), ..."""
    if part <= 1:
        return RESOURCE_SHEET_NAME
    return f"{RESOURCE_SHEET_NAME} ({part})"


def write_resource_data_sheets(wb, resource_rows, month_cols, max_rows=EXCEL_MAX_ROW):
    """Write resource rows onto hidden sheets, continuing onto the next sheet
    once a sheet reaches Excel's row limit. Returns how many sheets were used."""
    headers = ["Subscription", "ResourceGroup", "Resource"] + list(month_cols)
    capacity = max(1, max_rows - 1)  # row 1 is the header
    part = 0
    written = capacity  # force the first sheet to be created
    ws = None
    total = len(resource_rows)
    if total:
        logging.getLogger("dashboard").info(
            "  Writing %s resource rows into the workbook...", f"{total:,}")
    logged = 0
    for index, rr in enumerate(resource_rows, start=1):
        if written >= capacity:
            part += 1
            ws = wb.create_sheet(title=resource_data_sheet_name(part))
            ws.append(headers)
            ws.sheet_state = "hidden"
            written = 0
        costs = rr["monthly_costs"]
        ws.append([rr["subscription"], rr["resource_group"], rr["resource"]] + [
            float(costs[mc]) if costs.get(mc) is not None else None for mc in month_cols])
        written += 1
        if index - logged >= 100_000:
            logged = index
            logging.getLogger("dashboard").info(
                "  Wrote %s of %s resource rows...", f"{index:,}", f"{total:,}")
    if ws is None:
        ws = wb.create_sheet(title=RESOURCE_SHEET_NAME)
        ws.append(headers)
        ws.sheet_state = "hidden"
        part = 1
    if part > 1:
        logging.getLogger("dashboard").info(
            "  Resource detail is %d rows, past Excel's %d-row sheet limit, "
            "so it is split across %d hidden sheets.",
            len(resource_rows), max_rows, part)
    return part


def convert_inscape_to_pivot(input_path, output_path, reservations_path=None,
                             savingsplan_path=None, include_commitments=False):
    """Library entry point mirroring main(). Callable by the Azure Function.

    Converts a wide-format Inscape CSV into a MS Cost Management pivot XLSX,
    optionally folding in Reserved Instances / Savings Plans / (one-time)
    commitments from separate Inscape exports (ARN-routed), and writing the
    hidden _ResourceData and _ReservationDetail sheets the dashboard reads.

    Args:
        input_path:          Path (or str) to the Inscape Resources CSV.
        output_path:         Path (or str) where the pivot XLSX is saved.
        reservations_path:   Optional Path (or str) to an Inscape reservation
                             export (ARN-routed into RI / SP / commitment).
        savingsplan_path:    Optional second Path (or str) to a dedicated
                             Savings Plan export.
        include_commitments: If True, include one-time prepaid commitments
                             (e.g. Databricks). Default False (excluded; the
                             excluded total is carried on _ReservationDetail).

    Returns:
        dict with keys: row_count, category_count, month_count, grand_total,
        ri_total, sp_total, commit_total, excluded_commit_total,
        resource_row_count, output_path.

    Raises:
        FileNotFoundError: if the input or a named reservation file is missing.
        ValueError:        if no month (yyyy-mm) columns are found.
    """
    in_path = Path(input_path)
    out_path = Path(output_path)
    if not in_path.exists():
        raise FileNotFoundError(f"Input file not found: {in_path}")

    with open(in_path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        headers = reader.fieldnames or []
        month_cols = sorted([h for h in headers if re.fullmatch(r"\d{4}-\d{2}", h.strip())])
        if not month_cols:
            raise ValueError("No month columns (yyyy-mm) found in input CSV.")
        agg = defaultdict(lambda: defaultdict(float))
        # Capture resource-level rows for the dashboard's breakdown sheet
        resource_rows = []
        row_count = 0
        for row in reader:
            row_count += 1
            # New Inscape wide format renamed "Resource Id" to just "Resource"
            rid = (row.get("Resource Id") or row.get("Resource ID")
                   or row.get("Resource") or row.get("resource") or "")
            svc = parse_service_type(rid)
            if svc == "Other / Unknown":
                svc = (row.get("Service category") or "").strip() or svc
            # Capture metadata for the resource-level breakdown sheet
            sub_name = ""
            for key in ("Subscription name", "Subscription Name", "Subscription"):
                if row.get(key):
                    sub_name = str(row[key]).strip()
                    break
            rg_name = ""
            for key in ("Resource group name", "Resource Group Name",
                        "Resource group", "ResourceGroup"):
                if row.get(key):
                    rg_name = str(row[key]).strip()
                    break
            monthly_costs = {}
            for mc in month_cols:
                raw = (row.get(mc) or "").strip().replace(",", "").replace("$", "")
                if not raw:
                    continue
                try:
                    cost = float(raw)
                except ValueError:
                    continue
                agg[svc][mc] += cost
                monthly_costs[mc] = cost
            resource_rows.append({
                "subscription": sub_name or "(unspecified)",
                "resource_group": rg_name or "(unspecified)",
                "resource": rid,
                "monthly_costs": monthly_costs,
            })

    ri_total = 0.0
    sp_total = 0.0
    commit_total = 0.0
    ri_type_month = defaultdict(lambda: defaultdict(float))
    sp_plan_month = defaultdict(lambda: defaultdict(float))
    excluded_commit_total = 0.0

    reservation_sources = []
    if reservations_path:
        reservation_sources.append(Path(reservations_path))
    if savingsplan_path:
        reservation_sources.append(Path(savingsplan_path))

    for res_path in reservation_sources:
        if not res_path.exists():
            raise FileNotFoundError(f"Reservation file not found: {res_path}")
        rd = parse_reservation_file(res_path)

        if rd["ri_total"] > 0:
            for label, months in rd["ri_type_month"].items():
                for mc, v in months.items():
                    ri_type_month[label][mc] += v
                    agg[RI_CATEGORY_NAME][mc] += v
                    ri_total += v
                    if mc not in month_cols:
                        month_cols.append(mc)
            for sub_name, months in rd["ri_sub_month"].items():
                if months:
                    resource_rows.append({
                        "subscription": sub_name or "(unspecified)",
                        "resource_group": RI_CATEGORY_NAME,
                        "resource": "Reserved Instance Cost Allocation",
                        "monthly_costs": dict(months),
                    })

        if rd["sp_total"] > 0:
            for label, months in rd["sp_plan_month"].items():
                for mc, v in months.items():
                    sp_plan_month[label][mc] += v
            for mc, v in rd["sp_month"].items():
                agg[SP_CATEGORY_NAME][mc] += v
                sp_total += v
                if mc not in month_cols:
                    month_cols.append(mc)
            for sub_name, months in rd["sp_sub_month"].items():
                if months:
                    resource_rows.append({
                        "subscription": sub_name or "(unspecified)",
                        "resource_group": SP_CATEGORY_NAME,
                        "resource": "Savings Plan Cost Allocation",
                        "monthly_costs": dict(months),
                    })

        if rd["commit_total"] > 0:
            if include_commitments:
                for mc, v in rd["commit_month"].items():
                    agg[COMMIT_CATEGORY_NAME][mc] += v
                    commit_total += v
                    if mc not in month_cols:
                        month_cols.append(mc)
                for sub_name, months in rd["commit_sub_month"].items():
                    if months:
                        resource_rows.append({
                            "subscription": sub_name or "(unspecified)",
                            "resource_group": COMMIT_CATEGORY_NAME,
                            "resource": "Databricks Commitment (one-time)",
                            "monthly_costs": dict(months),
                        })
            else:
                excluded_commit_total += rd["commit_total"]

    month_cols = sorted(set(month_cols))
    # Library function stays silent; the CLI shell (main) prints from the
    # returned result dict so console output isn't duplicated and Azure
    # Function logs aren't cluttered.

    svc_totals = {svc: sum(months.values()) for svc, months in agg.items()}
    sorted_svcs = sorted(svc_totals.keys(), key=lambda s: svc_totals[s], reverse=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Pivot"
    ws.cell(row=1, column=1, value="Sum of Cost")

    for block_idx, mc in enumerate(month_cols):
        base_col = 1 + block_idx * 3
        y, m = mc.split("-")
        ws.cell(row=2, column=base_col, value=MONTH_FULL[int(m)-1])
        ws.cell(row=2, column=base_col + 1, value=int(y))
        ws.cell(row=3, column=base_col, value="Row Labels")
        ws.cell(row=3, column=base_col + 1, value="Sum of Cost")
        grand_total = 0.0
        r = 4
        for svc in sorted_svcs:
            v = round(agg[svc].get(mc, 0.0), 2)
            if v == 0.0:
                continue
            cell_lbl = ws.cell(row=r, column=base_col, value=svc)
            cell_lbl.alignment = Alignment(indent=0)
            ws.cell(row=r, column=base_col + 1, value=v)
            grand_total += v
            r += 1
        gt_lbl = ws.cell(row=r, column=base_col, value="Grand Total")
        gt_lbl.alignment = Alignment(indent=0)
        ws.cell(row=r, column=base_col + 1, value=round(grand_total, 2))

    # Hidden _ResourceData sheet(s). Raw resource rows, so the dashboard's
    # Resource Group Breakdown can populate even though Pivot is aggregated
    # by service category. Layout:
    # Subscription | ResourceGroup | Resource | <yyyy-mm> ... | <yyyy-mm>
    write_resource_data_sheets(wb, resource_rows, month_cols)

    # Hidden _ReservationDetail sheet: per-type reservation breakdown so the
    # dashboard's Monthly Costs sheet can expand the single "Reserved Instances"
    # line into VM/SQL/etc. rows. Also carries the excluded commitment total.
    if ri_type_month or excluded_commit_total:
        wsr = wb.create_sheet(title=RESERVATION_DETAIL_SHEET)
        det_headers = ["Reservation Type"] + list(month_cols)
        for ci, h in enumerate(det_headers, start=1):
            wsr.cell(row=1, column=ci, value=h)
        r = 2
        for label in sorted(ri_type_month,
                            key=lambda L: sum(ri_type_month[L].values()), reverse=True):
            wsr.cell(row=r, column=1, value=label)
            for mi, mc in enumerate(month_cols, start=2):
                wsr.cell(row=r, column=mi, value=round(ri_type_month[label].get(mc, 0.0), 2))
            r += 1
        note_col = len(det_headers) + 2
        wsr.cell(row=1, column=note_col, value="ExcludedCommitmentTotal")
        wsr.cell(row=2, column=note_col, value=round(excluded_commit_total, 2))
        wsr.sheet_state = "hidden"

    # Hidden Savings Plan detail, one row per ARN/plan.
    if sp_plan_month:
        wssp = wb.create_sheet(title=SAVINGS_PLAN_DETAIL_SHEET)
        for ci, h in enumerate(["Savings Plan"] + list(month_cols), start=1):
            wssp.cell(row=1, column=ci, value=h)
        r = 2
        for label in sorted(sp_plan_month, key=lambda L: sum(sp_plan_month[L].values()), reverse=True):
            wssp.cell(row=r, column=1, value=label)
            for mi, mc in enumerate(month_cols, start=2):
                wssp.cell(row=r, column=mi, value=round(sp_plan_month[label].get(mc, 0.0), 2))
            r += 1
        wssp.sheet_state = "hidden"

    out_path.parent.mkdir(parents=True, exist_ok=True)
    logging.getLogger("dashboard").info("  Saving the cost workbook...")
    wb.save(out_path)

    total_spend = sum(svc_totals.values())
    return {
        "row_count": row_count,
        "category_count": len(sorted_svcs),
        "month_count": len(month_cols),
        "grand_total": total_spend,
        "ri_total": ri_total,
        "sp_total": sp_total,
        "commit_total": commit_total,
        "excluded_commit_total": excluded_commit_total,
        "resource_row_count": len(resource_rows),
        "output_path": out_path,
    }


def main():
    """CLI entry point. Thin shell over convert_inscape_to_pivot()."""
    print(">>> main() started")
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True)
    ap.add_argument("--output", required=True)
    ap.add_argument("--reservations", required=False, default=None,
                    help="Optional path to an Inscape Reserved Instances CSV.")
    ap.add_argument("--savingsplan", required=False, default=None,
                    help="Optional path to an Inscape Savings Plan CSV.")
    ap.add_argument("--include-commitments", action="store_true",
                    help="Include one-time prepaid commitments (e.g. Databricks). Default OFF.")
    args = ap.parse_args()

    try:
        result = convert_inscape_to_pivot(
            input_path=args.input,
            output_path=args.output,
            reservations_path=args.reservations,
            savingsplan_path=args.savingsplan,
            include_commitments=args.include_commitments,
        )
    except (FileNotFoundError, ValueError) as e:
        print("ERROR:", e)
        sys.exit(1)

    print("OK Converted", result["row_count"], "resource rows ->",
          result["category_count"], "categories")
    print("OK Months emitted:", result["month_count"])
    if result["ri_total"]:
        print(f"OK Reserved Instances total: ${result['ri_total']:,.2f}")
    if result["sp_total"]:
        print(f"OK Savings Plans total: ${result['sp_total']:,.2f}")
    if result["commit_total"]:
        print(f"OK Databricks Commitment INCLUDED: ${result['commit_total']:,.2f}")
    if result["excluded_commit_total"]:
        print(f"NOTE: Excluded ${result['excluded_commit_total']:,.2f} Databricks "
              f"Commitment (one-time). Add --include-commitments to show it.")
    print("OK Grand total: $%.2f" % result["grand_total"])
    print(f"OK Wrote {result['resource_row_count']} resource rows to hidden "
          f"{RESOURCE_SHEET_NAME} sheet")
    print("OK Saved:", result["output_path"])


if __name__ == "__main__":
    main()
