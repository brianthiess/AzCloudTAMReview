"""
aws_to_pivot.py
Azure TAM Cost Dashboard Toolkit - AWS Cost Explorer Export Converter

Reads an AWS Cost Explorer "Cost and Usage" CSV export (services as columns,
months as rows) and writes the same pivot XLSX shape that
build_tam_dashboard (1).py already consumes.
"""

import argparse
import re
from pathlib import Path
from collections import defaultdict

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill


AWS_SERVICE_CATEGORY_MAP = {
    # Compute
    "EC2-Instances": "Compute",
    "EC2-Other": "Compute",
    "Elastic Container Service": "Compute",
    "Lambda": "Compute",
    "Savings Plans for Compute usage": "Compute",
    # Databases
    "Relational Database Service": "Databases",
    "DynamoDB": "Databases",
    "ElastiCache": "Databases",
    "DMS": "Databases",
    "RDS Optimize CPU License Included Third Party Fees": "Databases",
    # Storage
    "S3": "Storage",
    "Glacier": "Storage",
    "S3 Glacier Deep Archive": "Storage",
    # Networking
    "VPC": "Networking",
    "Elastic Load Balancing": "Networking",
    "Route 53": "Networking",
    "CloudFront": "Networking",
    "Global Accelerator": "Networking",
    "API Gateway": "Networking",
    "Data Transfer": "Networking",
    "Location Service": "Networking",
    # Security
    "GuardDuty": "Security",
    "Security Hub": "Security",
    "WAF": "Security",
    "Key Management Service": "Security",
    "Secrets Manager": "Security",
    "Certificate Manager": "Security",
    "Directory Service": "Security",
    "Payment Cryptography": "Security",
    "Cognito": "Security",
    "TrendAI Cloud One": "Security",
    "Trend Cloud One": "Security",
    # Management and Governance
    "CloudWatch": "Management and Governance",
    "CloudWatch Events": "Management and Governance",
    "Config": "Management and Governance",
    "CloudTrail": "Management and Governance",
    "Systems Manager": "Management and Governance",
    "Service Catalog": "Management and Governance",
    "CloudFormation": "Management and Governance",
    "DevOps Guru": "Management and Governance",
    "X-Ray": "Management and Governance",
    # Analytics
    "Kinesis": "Analytics",
    "Kinesis Firehose": "Analytics",
    "Glue": "Analytics",
    "Step Functions": "Analytics",
    # Messaging and Integration
    "SNS": "Messaging and Integration",
    "SQS": "Messaging and Integration",
    "SES": "Messaging and Integration",
    "Simple Workflow Service": "Messaging and Integration",
    # Developer Tools
    "Amplify": "Developer Tools",
    "EC2 Container Registry (ECR)": "Developer Tools",
    "CloudShell": "Developer Tools",
    # AI + Machine Learning
    "SageMaker": "AI + Machine Learning",
    "Bedrock": "AI + Machine Learning",
    "Comprehend": "AI + Machine Learning",
    "Rekognition": "AI + Machine Learning",
    "Textract": "AI + Machine Learning",
    "Polly": "AI + Machine Learning",
    "Lex": "AI + Machine Learning",
    "Transcribe": "AI + Machine Learning",
    "Translate": "AI + Machine Learning",
    "Kendra": "AI + Machine Learning",
    "Q": "AI + Machine Learning",
    "Personalize": "AI + Machine Learning",
    "Forecast": "AI + Machine Learning",
    # Other
    "OCBManagedServices": "Other",
    "Support (Business)": "Other",
    "Tax": "Other",
    "Refund": "Other",
}

NON_CATEGORY_COLUMNS = {"service", "total costs"}
DEFAULT_CATEGORY = "Other"

MONTH_FULL = {
    "01": "January", "02": "February", "03": "March", "04": "April",
    "05": "May", "06": "June", "07": "July", "08": "August",
    "09": "September", "10": "October", "11": "November", "12": "December",
}


def clean_header(name):
    if name is None:
        return ""
    text = str(name).strip()
    if text.endswith("($)"):
        text = text[:-3]
    text = text.replace("\u2122", "").replace("\u00ae", "")
    text = re.sub(r"\s+", " ", text).strip()
    return text


def clean_money(value):
    if pd.isna(value):
        return 0.0
    text = str(value).strip()
    if not text:
        return 0.0
    text = text.replace("$", "").replace(",", "")
    try:
        return float(text)
    except ValueError:
        return 0.0


def category_for(clean_name):
    if clean_name.lower() in NON_CATEGORY_COLUMNS:
        return None
    if clean_name in AWS_SERVICE_CATEGORY_MAP:
        return AWS_SERVICE_CATEGORY_MAP[clean_name]
    lower_lookup = {k.lower(): v for k, v in AWS_SERVICE_CATEGORY_MAP.items()}
    return lower_lookup.get(clean_name.lower(), DEFAULT_CATEGORY)


def parse_aws_cost(input_path, include_current_month=False):
    df = pd.read_csv(input_path, dtype=str)
    label_col = df.columns[0]

    header_map = {}
    for col in df.columns[1:]:
        header_map[col] = clean_header(col)

    total_costs_col = None
    for col, clean in header_map.items():
        if clean.lower() == "total costs":
            total_costs_col = col
            break

    category_month_totals = defaultdict(lambda: defaultdict(float))
    monthly_totals = defaultdict(float)
    source_monthly_totals = {}
    other_services = set()
    all_months = []

    for _, row in df.iterrows():
        label = str(row[label_col]).strip()
        if label.lower() == "service total":
            continue
        m = re.match(r"^(\d{4})-(\d{2})-\d{2}$", label)
        if not m:
            continue
        month_key = m.group(1) + "-" + m.group(2)
        all_months.append(month_key)

        for col, clean in header_map.items():
            if col == total_costs_col:
                continue
            cat = category_for(clean)
            if cat is None:
                continue
            cost = clean_money(row[col])
            if cost == 0.0:
                continue
            category_month_totals[cat][month_key] += cost
            monthly_totals[month_key] += cost
            if cat == DEFAULT_CATEGORY and clean.lower() not in NON_CATEGORY_COLUMNS:
                other_services.add(clean)

        if total_costs_col is not None:
            source_monthly_totals[month_key] = clean_money(row[total_costs_col])

    all_months = sorted(set(all_months))

    dropped_months = []
    months = list(all_months)
    if not include_current_month and months:
        dropped_months.append(months[-1])
        months = months[:-1]

    return {
        "months": months,
        "dropped_months": dropped_months,
        "category_month_totals": category_month_totals,
        "monthly_totals": monthly_totals,
        "source_monthly_totals": source_monthly_totals,
        "other_services": sorted(other_services),
    }


def write_dashboard_pivot(output_path, data):
    months = data["months"]
    category_month_totals = data["category_month_totals"]

    wb = Workbook()
    ws = wb.active
    ws.title = "Pivot"

    category_totals = {}
    for category, month_values in category_month_totals.items():
        category_totals[category] = sum(month_values.get(mk, 0.0) for mk in months)
    sorted_categories = sorted(category_totals.keys(),
                               key=lambda category: category_totals[category],
                               reverse=True)

    ws.cell(row=1, column=1, value="Sum of Cost")
    for block_index, month_key in enumerate(months):
        base_col = 1 + block_index * 3
        year, month_num = month_key.split("-")
        month_name = MONTH_FULL[month_num]
        ws.cell(row=2, column=base_col, value=month_name)
        ws.cell(row=2, column=base_col + 1, value=int(year))
        ws.cell(row=3, column=base_col, value="Row Labels")
        ws.cell(row=3, column=base_col + 1, value="Sum of Cost")

        grand_total = 0.0
        row_number = 4
        for category in sorted_categories:
            value = round(category_month_totals[category].get(month_key, 0.0), 2)
            if value == 0:
                continue
            ws.cell(row=row_number, column=base_col, value=category)
            ws.cell(row=row_number, column=base_col + 1, value=value)
            grand_total += value
            row_number += 1
        ws.cell(row=row_number, column=base_col, value="Grand Total")
        ws.cell(row=row_number, column=base_col + 1, value=round(grand_total, 2))

    rd = wb.create_sheet("_ResourceData")
    rd.sheet_state = "hidden"
    headers = ["Subscription", "Resource Group", "Resource"] + months
    for col_num, header in enumerate(headers, start=1):
        cell = rd.cell(row=1, column=col_num, value=header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="E7EEF2")
        cell.alignment = Alignment(horizontal="center")

    rd.cell(row=2, column=1, value="(unspecified)")
    rd.cell(row=2, column=2, value="AWS Account")
    rd.cell(row=2, column=3, value="AWS Cost Explorer")
    for idx, month_key in enumerate(months):
        month_col = idx + 4
        month_total = round(sum(category_month_totals[cat].get(month_key, 0.0)
                                for cat in category_month_totals), 2)
        rd.cell(row=2, column=month_col, value=month_total)

    note_col = len(headers) + 3
    rd.cell(row=1, column=note_col, value="Other Category Contents")
    rd.cell(row=1, column=note_col).font = Font(bold=True)
    if data["other_services"]:
        for idx, service in enumerate(data["other_services"], start=2):
            rd.cell(row=idx, column=note_col, value=service)
    else:
        rd.cell(row=2, column=note_col, value="None")

    wb.save(output_path)


def print_summary(data):
    months = data["months"]
    dropped = data["dropped_months"]
    category_month_totals = data["category_month_totals"]
    monthly_totals = data["monthly_totals"]
    source_monthly_totals = data["source_monthly_totals"]

    print()
    print("Category Totals (kept months)")
    print("-" * 40)
    category_totals = {cat: sum(mv.get(mk, 0.0) for mk in months)
                       for cat, mv in category_month_totals.items()}
    for cat in sorted(category_totals, key=lambda c: category_totals[c], reverse=True):
        print(f"  {cat:32} ${category_totals[cat]:>14,.2f}")

    print()
    print("Other Category Contents")
    print("-" * 40)
    if data["other_services"]:
        for service in data["other_services"]:
            print("  -", service)
    else:
        print("  - None")

    print()
    print("Monthly Reconciliation (mapped vs AWS 'Total costs')")
    print("-" * 60)
    for mk in months:
        mapped = round(monthly_totals.get(mk, 0.0), 2)
        source = round(source_monthly_totals.get(mk, 0.0), 2)
        diff = round(mapped - source, 2)
        flag = "OK" if abs(diff) < 0.01 else f"DIFF ${diff:,.2f}"
        print(f"  {mk}:  mapped ${mapped:>13,.2f}  |  source ${source:>13,.2f}  |  {flag}")

    if dropped:
        print()
        print("Dropped partial month(s):", ", ".join(dropped))
        print("  (use --include-current-month to keep the newest month)")


def convert_aws_to_pivot(input_path, output_path, include_current_month=True):
    """Library entry point mirroring main(). Callable by the Azure Function.

    Converts an AWS Cost Explorer CSV export into the toolkit pivot XLSX shape
    (Pivot sheet + hidden _ResourceData) that build_tam_dashboard consumes.

    Args:
        input_path:          Path (or str) to the AWS Cost Explorer CSV.
        output_path:         Path (or str) where the pivot XLSX is saved.
        include_current_month: If True (default for the Web App), keep every
                             month present in the file (user controls the date
                             range at the source). If False, drop the newest
                             month as a partial current month (CLI default).

    Returns:
        dict: months, dropped_months, category_count, grand_total, output_path.

    Raises:
        FileNotFoundError: if the input file is missing.
    """
    in_path = Path(input_path)
    out_path = Path(output_path)
    if not in_path.exists():
        raise FileNotFoundError(f"Input file not found: {in_path}")

    data = parse_aws_cost(in_path, include_current_month=include_current_month)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    write_dashboard_pivot(out_path, data)

    total_cost = round(sum(data["monthly_totals"].get(mk, 0.0) for mk in data["months"]), 2)
    return {
        "months": data["months"],
        "dropped_months": data["dropped_months"],
        "category_count": len(data["category_month_totals"]),
        "grand_total": total_cost,
        "output_path": out_path,
    }


def main():
    parser = argparse.ArgumentParser(
        description="Convert an AWS Cost Explorer CSV export into toolkit pivot format.")
    parser.add_argument("--input", required=True, help="Path to AWS Cost Explorer CSV export")
    parser.add_argument("--output", required=False, default=None,
                        help="Optional output pivot path. Defaults to Data\\<input_stem>_Pivot.xlsx")
    parser.add_argument("--include-current-month", action="store_true",
                        help="Keep the newest month instead of dropping it as a partial current month")
    args = parser.parse_args()

    input_path = Path(args.input)
    if args.output:
        output_path = Path(args.output)
    else:
        output_path = input_path.parent / (input_path.stem + "_Pivot.xlsx")

    print(f"Loading: {input_path}")
    data = parse_aws_cost(input_path, include_current_month=args.include_current_month)
    print_summary(data)
    write_dashboard_pivot(output_path, data)

    total_cost = round(sum(data["monthly_totals"].get(mk, 0.0) for mk in data["months"]), 2)
    print()
    print(f"Saved: {output_path}")
    print(f"Months kept: {len(data['months'])} ({', '.join(data['months'])})")
    print(f"Total Cost (kept months): ${total_cost:,.2f}")
    print("AWS dashboard-compatible pivot created successfully.")


if __name__ == "__main__":
    main()
