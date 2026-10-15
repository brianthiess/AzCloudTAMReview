# Cloud TAM Cadence Report — Deploy Checklist

Last verified: 28 September 2026

The app runs as a desktop wizard (Back / Next) on the user's own machine.
There is no web server, no browser and nothing leaves the machine except
the optional pull from the customer's Azure tenant. Packages are installed
once per user into a private environment outside OneDrive; the launcher
does this on first run.

---

## 1. Copy these files into the report-app folder

Copy them into the folder that holds the Python files (`...\report-app\`).
On older copies this folder is called `function-app`; rename it to
`report-app` first, because the launchers only look for that name.

| File | Why |
|---|---|
| `launch.py` | **New** — checks Python, builds the per-user environment, opens the wizard |
| `wizard.py` | **New** — the desktop wizard |
| `azure_cost_api.py` | **New** — pulls cost, Advisor, VM, reservation, waste, forecast and budget data from the customer tenant |
| `insights.py` | **New** — the Executive Summary, Cost movers, Costs by Tag, Forecast, Budgets, Reservation health, Savings plan health, Waste, Hybrid Benefit, Tag Compliance and Advisor Score tabs |
| `build_tam_dashboard_engine.py` | **Changed** — tab checkboxes and the new tabs |
| `simple_recommendations.py` | **Changed** — commitment type checkboxes |
| `server.py` | Report pipeline (the wizard calls into it) |
| `requirements.txt` | Package list the launcher installs (`openpyxl`, `pandas`) |
| `inscape_to_pivot.py` | **Changed** — uses "Service category" when the resource type is unknown |
| `check_setup.py` | Folder health check (read-only) |

**Leave alone:** the other converters/tab modules are unchanged. `index.html` is only used by the optional browser version.

---

## 2. Put the launchers one level up

Next to `READ ME FIRST.txt`, in the folder **above** `report-app`:

- Windows: `START HERE - Cloud Dashboard.bat`
- Mac: `START HERE - Cloud Dashboard.command` (run `chmod +x` on it once
  if it will not open)

Also keep `Install-CloudDashboard.ps1` and `dependency Install.bat` there
for new Windows users.

---

## 3. Retire the old files

Rename rather than delete, so there is a way back:

| Old file | Rename to |
|---|---|
| Old top-level `START HERE - Cloud Dashboard.bat` | `OLD - START HERE.bat.txt` |
| `STOP-Cloud Dashboard.bat` | `OLD - STOP.bat.txt` |

Adding `.txt` makes them unclickable.

Safe to delete — nothing uses them: `function_app.py`, `host.json`,
`local.settings.json`, `build_tam_dashboard (1).py`, `run_dashboard.py`,
the `START HERE` launcher inside the report-app folder, and the old
`frontend` and `Backups` folders (already removed from the master copy).
`check_setup.py` lists any it finds under LEFTOVERS.

---

## 4. Clear the cache

Delete the **`__pycache__`** folder inside `report-app`.

Skipping this is the most common reason changes appear not to take effect.

---

## 5. Verify before launching

In `report-app`, click the address bar, type `cmd`, press Enter, then run:

    py check_setup.py

Look for:

- **FILES** — nothing marked MISSING
- **FIXES** — all six read `yes`
- No **LEFTOVERS** section
- Bottom line — "READY - all files present and every known fix is in place."

---

## 6. Launch

Double-click the launcher. The **first** run shows a window while it
installs packages (a minute or two); later runs go straight to the wizard.

Windows may warn about the `.bat` (More info → Run anyway). If packages
ever get into a bad state, run the launcher once with `--rebuild`.

To use **Pull from Azure**, the Azure CLI must be installed (the installer
offers it). The partner must have cost visibility enabled for the customer
in Partner Center, otherwise the pull returns no cost rows.

---

## 7. Confirm with real data

Generate a report for a recent customer and check:

- Category names look right — no large "Other / Unknown" bucket
- **Optimization tab** shows named reservation types (Storage, Cosmos DB,
  Savings Plans …) rather than a big "Other" line
- For a tenant pull, the notes at the end of the run list any subscriptions
  that were skipped for lack of access
- The report opens on **Executive Summary**, and each talking point names a
  tab that exists
- For a tenant pull, the new tabs appear where there's data: Cost movers,
  Spend forecast, Budgets (only if the customer
  has budgets), Reservation health, Savings plan health, Waste, Hybrid
  Benefit, Advisor Score, Costs by Tag when a tag was picked, and Tag
  Compliance when required tags were ticked
- Pick the same customer again on step 1: the tenant, subscriptions and
  tabs from the last run are filled in

---

## Rolling out to the shared folder

Once the test folder is confirmed working, copy the same files into the
shared folder (renaming `function-app` to `report-app`) and repeat steps 2–6.

Worth telling the team: **Azure Functions Core Tools and Node.js are no
longer required**, and each person's packages live in their own profile,
not in the shared folder.

---

## Known behaviour worth knowing before a customer call

- **"Other categories" on the charts is a display roll-up, not an unknown
  bucket.** It combines the smaller categories so the colours stay readable.
  The full list sits in the detail table below the charts.
- **The bar chart legend reads smallest to largest.** Excel ties a stacked
  column's legend direction to its stack order, so a largest-first legend
  would require moving the largest category to the top of each column.
  The current layout matches every prior report.
- **Tenant pulls are at pay-as-you-go prices.** A CSP customer tenant only
  sees retail rates, and reservation-covered usage shows as $0 with the
  purchase listed as a separate charge.
