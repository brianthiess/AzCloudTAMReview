import argparse
from pathlib import Path
from collections import defaultdict

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill


GCP_SERVICE_CATEGORY_MAP = {

    # Compute
    "Compute Engine": "Compute",
    "Cloud Run": "Compute",
    "Cloud Run Functions": "Compute",
    "App Engine": "Compute",

    # Databases
    "Cloud SQL": "Databases",
    "Cloud Spanner": "Databases",
    "Spanner": "Databases",
    "Firestore": "Databases",

    # Analytics
    "BigQuery": "Analytics",
    "BigQuery Reservation API": "Analytics",
    "BigQuery Storage API": "Analytics",
    "Datastream": "Analytics",
    "Dataplex": "Analytics",
    "Databricks": "Analytics",
    "Dataflow": "Analytics",

    # Storage
    "Cloud Storage": "Storage",

    # Networking
    "Networking": "Networking",
    "Cloud DNS": "Networking",
    "VPC": "Networking",
    "Google Maps Platform - Routes": "Networking",
    "Maps API": "Networking",
    "Places API": "Networking",
    "Places API (New)": "Networking",
    "Geocoding API": "Networking",
    "Directions API": "Networking",
    "Street View Static API": "Networking",

    # Security
    "Security Command Center": "Security",
    "Cloud Data Loss Prevention": "Security",
    "Cloud Key Management Service (KMS)": "Security",
    "Secret Manager": "Security",
    "Certificate Manager": "Security",
    "FortiGate Next-Generation Firewall (BYOL)": "Security",

    # Management and Governance
    "Cloud Logging": "Management and Governance",
    "Cloud Monitoring": "Management and Governance",
    "VM Manager": "Management and Governance",
    "Cloud Scheduler": "Management and Governance",
    "Commvault Cloud Windows Access Node BYOL": "Management and Governance",

    # Integration
    "Pub/Sub": "Integration",
    "Database Migration": "Integration",

    # AI + Machine Learning
    "Vertex AI": "AI + Machine Learning",
    "Cloud Document AI API": "AI + Machine Learning",
    "Gemini API": "AI + Machine Learning",
    "Vertex AI Search": "AI + Machine Learning",
    "Claude Opus 4.6": "AI + Machine Learning",
    "Deep Learning VM": "AI + Machine Learning",

    # Developer Tools
    "Artifact Registry": "Developer Tools",
    "Cloud Build": "Developer Tools",
}


MONTH_FULL = {
    "01": "January",
    "02": "February",
    "03": "March",
    "04": "April",
    "05": "May",
    "06": "June",
    "07": "July",
    "08": "August",
    "09": "September",
    "10": "October",
    "11": "November",
    "12": "December",
}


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


def add_category_columns(df):
    df["Category"] = (
        df["Service description"]
        .map(GCP_SERVICE_CATEGORY_MAP)
        .fillna("Other")
    )

    df["Month"] = pd.to_datetime(
        df["Usage start date"],
        errors="coerce"
    ).dt.strftime("%Y-%m")

    df["CostClean"] = df["Cost ($)"].apply(clean_money)

    return df


def build_monthly_category(df):
    monthly_category = (
        df.groupby(["Month", "Category"])["CostClean"]
          .sum()
          .reset_index()
          .sort_values(["Month", "Category"])
    )

    return monthly_category


def build_monthly_project(df):

    monthly_project = (
        df.groupby(["Project name", "Month"])["CostClean"]
          .sum()
          .reset_index()
          .sort_values(["Project name", "Month"])
    )

    return monthly_project

def write_dashboard_pivot(output_path, monthly_category, monthly_project, other_services):
    wb = Workbook()
    ws = wb.active
    ws.title = "Pivot"

    months = sorted(monthly_category["Month"].dropna().unique())

    category_month_totals = defaultdict(lambda: defaultdict(float))

    for _, row in monthly_category.iterrows():
        month = row["Month"]
        category = row["Category"]
        cost = float(row["CostClean"] or 0.0)
        category_month_totals[category][month] += cost

    category_totals = {
        category: sum(month_values.values())
        for category, month_values in category_month_totals.items()
    }

    sorted_categories = sorted(
        category_totals.keys(),
        key=lambda category: category_totals[category],
        reverse=True
    )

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

    # Hidden resource data sheet for Resource Group Breakdown.
    rd = wb.create_sheet("_ResourceData")
    rd.sheet_state = "hidden"

    headers = ["Subscription", "Resource Group", "Resource"] + months

    for col_num, header in enumerate(headers, start=1):
        cell = rd.cell(row=1, column=col_num, value=header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="E7EEF2")
        cell.alignment = Alignment(horizontal="center")

    row_number = 2

    project_month_totals = defaultdict(lambda: defaultdict(float))

    for _, row in monthly_project.iterrows():
        project_name = str(
            row["Project name"]
        ).strip() or "(unspecified)"

        month = row["Month"]

        cost = round(
            float(row["CostClean"] or 0.0),
            2
        )

        project_month_totals[project_name][month] += cost

    for project_name in sorted(
        project_month_totals.keys(),
        key=lambda name: -sum(project_month_totals[name].values())
    ):
        project_total = sum(
        project_month_totals[project_name].values()
        )

        if round(project_total, 2) == 0:
            continue
        rd.cell(
            row=row_number,
            column=1,
            value="(unspecified)"
        )

        rd.cell(
            row=row_number,
            column=2,
            value=project_name
        )

        rd.cell(
            row=row_number,
            column=3,
            value="GCP Project"
        )

        for month in months:
            month_col = months.index(month) + 4

            cost = round(
                project_month_totals[project_name].get(month, 0.0),
                2
            )

            rd.cell(
                row=row_number,
                column=month_col,
                value=cost
            )

        row_number += 1

    # Other Category Contents note, placed to the right of the hidden table.
    note_col = len(headers) + 3

    rd.cell(row=1, column=note_col, value="Other Category Contents")
    rd.cell(row=1, column=note_col).font = Font(bold=True)

    if other_services:
        for idx, service in enumerate(other_services, start=2):
            rd.cell(row=idx, column=note_col, value=service)
    else:
        rd.cell(row=2, column=note_col, value="None")

    wb.save(output_path)

def convert_gcp_to_pivot(input_path, output_path):
    """Library entry point mirroring main(). Callable by the Azure Function.

    Converts a GCP Cost Table CSV export into the toolkit pivot XLSX shape
    (Pivot sheet + hidden _ResourceData) that build_tam_dashboard consumes.
    Keeps every month present in the file (the user controls the date range at
    the source; nothing is dropped).

    Args:
        input_path:  Path (or str) to the GCP Cost Table CSV.
        output_path: Path (or str) where the pivot XLSX is saved.

    Returns:
        dict: row_count, category_count, grand_total, other_services,
        output_path.

    Raises:
        FileNotFoundError: if the input file is missing.
    """
    in_path = Path(input_path)
    out_path = Path(output_path)
    if not in_path.exists():
        raise FileNotFoundError(f"Input file not found: {in_path}")

    df = pd.read_csv(in_path)
    df = add_category_columns(df)
    other_services = sorted(
        df.loc[df["Category"] == "Other", "Service description"].dropna().unique()
    )
    monthly_category = build_monthly_category(df)
    monthly_project = build_monthly_project(df)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    write_dashboard_pivot(
        output_path=out_path,
        monthly_category=monthly_category,
        monthly_project=monthly_project,
        other_services=other_services,
    )

    total_cost = round(float(df["CostClean"].sum()), 2)
    return {
        "row_count": len(df),
        "category_count": int(df["Category"].nunique()),
        "grand_total": total_cost,
        "other_services": list(other_services),
        "output_path": out_path,
    }


def main():
    parser = argparse.ArgumentParser(
        description="Convert GCP Cost Table export into toolkit pivot format."
    )

    parser.add_argument(
        "--input",
        required=True,
        help="Path to GCP Cost Table CSV export"
    )

    parser.add_argument(
        "--output",
        required=False,
        default=None,
        help="Optional output pivot path. Defaults to Data\\<input_stem>_Pivot.xlsx"
    )

    args = parser.parse_args()

    input_path = Path(args.input)

    if args.output:
        output_path = Path(args.output)
    else:
        output_path = input_path.parent / (input_path.stem + "_Pivot.xlsx")

    print(f"Loading: {input_path}")

    df = pd.read_csv(input_path)

    df = add_category_columns(df)

    other_services = sorted(
        df.loc[
            df["Category"] == "Other",
            "Service description"
        ]
        .dropna()
        .unique()
    )

    monthly_category = build_monthly_category(df)
    monthly_project = build_monthly_project(df)

    print()
    print("Top Categories by Cost")
    print("-" * 40)

    category_costs = (
        df.groupby("Category")["CostClean"]
          .sum()
          .sort_values(ascending=False)
    )

    print(category_costs)
    print()

    print("Other Category Contents")
    print("-" * 40)

    if other_services:
        for service in other_services:
            print(" -", service)
    else:
        print(" - None")

    print()
    print("Monthly Category Totals")
    print("-" * 40)
    print(monthly_category.head(50))

    print()
    print("Monthly Project Totals")
    print("-" * 40)
    print(monthly_project.head(50))

    write_dashboard_pivot(
        output_path=output_path,
        monthly_category=monthly_category,
        monthly_project=monthly_project,
        other_services=other_services
    )

    total_cost = round(float(df["CostClean"].sum()), 2)

    print()
    print(f"Saved: {output_path}")
    print(f"Rows: {len(df)}")
    print(f"Total Cost: ${total_cost:,.2f}")
    print("GCP dashboard-compatible pivot created successfully.")


if __name__ == "__main__":
    main()
