"""
Check a Cloud TAM Cadence Report folder.

Run this inside any copy of the report-app folder to see, at a glance, which files
are present and whether the known fixes are in them. It only reads files -
it never changes anything.

    python check_setup.py
"""

import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent

# (filename, required?, description)
FILES = [
    ("launch.py",                   True,  "Launcher setup (packages in a per-user venv)"),
    ("wizard.py",                   True,  "Desktop wizard (START HERE)"),
    ("server.py",                   True,  "Report pipeline + optional browser version"),
    ("requirements.txt",            True,  "Package list the launcher installs"),
    ("index.html",                  False, "Browser version's page"),
    ("build_tam_dashboard_engine.py", True, "Report engine"),
    ("inscape_to_pivot.py",         True,  "Azure Inscape converter"),
    ("vantage_to_pivot.py",         True,  "Vantage converter"),
    ("gcp_to_pivot.py",             True,  "GCP converter"),
    ("aws_to_pivot.py",             True,  "AWS converter"),
    ("reservations.py",             True,  "VM Reservations tab"),
    ("optimization.py",             True,  "Optimization tab"),
    ("simple_recommendations.py",   True,  "Recommendation tabs"),
    ("insights.py",                 True,  "Waste, forecast, budget and movers tabs"),
    ("retirements.py",              True,  "Retirements tabs"),
    ("resource_groups.py",          True,  "Resource Groups tab"),
    ("azure_cost_api.py",           False, "Pull from Azure (customer tenant)"),
]

# (label, filename, text that must appear, note when missing)
FIXES = [
    ("Quarterly summary shows whole quarters only",
     "build_tam_dashboard_engine.py", "Show only complete calendar quarters",
     "quarterly totals may show a false drop"),
    ("Quarterly delta sits after each quarter",
     "build_tam_dashboard_engine.py", 'label += " (Baseline)"',
     "delta column is in the old position"),
    ("Chart legends do not overlap",
     "build_tam_dashboard_engine.py", "bar.legend.txPr = RichText",
     "chart legends may overlap"),
    ("VM Reservations coverage view",
     "reservations.py", "def classify_vms",
     "older recommendation-only VM tab"),
    ("Advisor savings counts Active items only",
     "reservations.py", "ADVISOR_STATE_COLUMNS",
     "savings total may overstate vs the portal"),
    ("Fabric reservations get their own category",
     "inscape_to_pivot.py", "Fabric Reservations",
     "Fabric folds into generic Reserved Instances"),
]


def read(name):
    path = HERE / name
    if not path.exists():
        return None
    try:
        return path.read_text(encoding="utf-8", errors="replace")
    except Exception:
        return None


def main():
    print()
    print("=" * 66)
    print("  Cloud TAM Cadence Report - setup check")
    print("=" * 66)
    print(f"  Folder: {HERE}")
    print()

    # ---- Files -------------------------------------------------------------
    print("  FILES")
    missing_required = []
    for name, required, desc in FILES:
        path = HERE / name
        if path.exists():
            size = path.stat().st_size / 1024
            print(f"    present  {name:32} {desc} ({size:,.0f} KB)")
        elif required:
            missing_required.append(name)
            print(f"    MISSING  {name:32} {desc}   <-- required")
        else:
            print(f"    absent   {name:32} {desc}")

    # ---- Leftovers from the Azure Functions version -----------------------
    leftovers = [n for n in ("function_app.py", "host.json", "local.settings.json")
                 if (HERE / n).exists()]
    if leftovers:
        print()
        print("  LEFTOVERS")
        print("    Azure Functions files nothing uses any more - safe to delete:")
        for name in leftovers:
            print(f"      {name}")

    # ---- Known fixes -------------------------------------------------------
    print()
    print("  FIXES")
    stale = []
    for label, fname, needle, note in FIXES:
        text = read(fname)
        if text is None:
            print(f"    unknown  {label}")
            print(f"             ({fname} not found)")
            continue
        if needle in text:
            print(f"    yes      {label}")
        else:
            stale.append((label, note))
            print(f"    NO       {label}")
            print(f"             -> {note}")

    # ---- Safety checks -----------------------------------------------------
    print()
    print("  CHECKS")
    engine = read("build_tam_dashboard_engine.py")
    if engine is not None:
        # The real engine DEFINES generate_dashboard. A wrapper only imports or
        # loads it - dropping the wrong file in here is what causes a startup
        # crash, so test for the definition rather than for wrapper clues.
        defines_engine = "def generate_dashboard" in engine
        looks_like_wrapper = ("exec_module" in engine
                              or "BaseHTTPRequestHandler" in engine)
        if defines_engine and not looks_like_wrapper:
            print("    ok       Engine file looks like the engine.")
        elif looks_like_wrapper:
            print("    PROBLEM  build_tam_dashboard_engine.py contains web-server or")
            print("             loader code, not the engine. This is the wrong file")
            print("             and will fail on startup. Replace it with the engine.")
        else:
            print("    PROBLEM  build_tam_dashboard_engine.py does not define")
            print("             generate_dashboard. It is not the report engine.")
    legacy = HERE / "build_tam_dashboard (1).py"
    if legacy.exists():
        print("    note     'build_tam_dashboard (1).py' is still here. Nothing")
        print("             uses it now; it can be removed.")
    cache = HERE / "__pycache__"
    if cache.exists():
        print("    note     __pycache__ exists. Delete it after copying files in,")
        print("             so old code is not reused.")

    # ---- Bottom line -------------------------------------------------------
    print()
    print("=" * 66)
    if missing_required:
        print("  NOT READY - missing: " + ", ".join(missing_required))
    elif stale:
        print(f"  USABLE, but {len(stale)} fix(es) are not in this folder.")
        print("  Copy the newer files in to bring it up to date.")
    else:
        print("  READY - all files present and every known fix is in place.")
    print("=" * 66)
    print()
    return 1 if missing_required else 0


if __name__ == "__main__":
    sys.exit(main())
