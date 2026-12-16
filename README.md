# Cloud TAM Cadence Report

Desktop wizard that builds a Cloud TAM cadence report from a cost export (Azure Inscape, Vantage, GCP, or AWS) or from a customer's Azure tenant.

It runs on your own computer (Windows or Mac). Files stay on that machine. Nothing is uploaded. No Azure Functions, Node.js, or always-on web server is required.

The wizard can save four files, and you choose which ones on the Options step:

- **Excel workbook** — every selected tab and every row
- **Web review** — a browser slide deck for the cadence meeting
- **PDF** — the same review, one slide per page
- **PowerPoint** — the same review as an editable deck

Short charts and tables share a slide in the web review, PDF, and PowerPoint. A long table keeps the full slide.

## First-time setup

### Windows

1. Double-click `dependency Install.bat` and approve the security prompt if it appears. It installs Python and, optionally, the Azure CLI.
2. If you install Python yourself, use [python.org](https://www.python.org/downloads/) and check **Add python.exe to PATH**.
3. If Windows blocked the launcher, right-click `START HERE - Cloud Dashboard.bat`, open Properties, check **Unblock**, and click OK.

### Mac

1. Install Python from [python.org](https://www.python.org/downloads/macos/). Homebrew: `brew install python python-tk`. Apple's built-in Python is too old for the wizard, and the launcher skips it.
2. The first time, right-click `START HERE - Cloud Dashboard.command` and choose Open. If macOS will not run it:

```bash
chmod +x "START HERE - Cloud Dashboard.command"
```

### Both

The first START HERE spends about a minute installing the report's packages (openpyxl, pandas, python-pptx, reportlab, pillow). They go in a private folder, not in this shared folder:

- Windows: `%LOCALAPPDATA%\CloudTAMReport\venv`
- Mac: `~/Library/Application Support/CloudTAMReport/venv`

Later launches open the wizard directly. Setup runs again by itself when `report-app/requirements.txt` changes.

## Making a report

1. Double-click the launcher.
   - Windows: `START HERE - Cloud Dashboard.bat`
   - Mac: `START HERE - Cloud Dashboard.command`
2. The wizard has five steps. Use Next and Back.
   1. **Customer** — the customer's name. Pick a saved customer to reuse last time's settings.
   2. **Cost data** — a cost export, or an Azure pull. Leave Cloud source on Auto-detect. The file name does not matter; the columns do.
   3. **Extra files / Azure scope** — for a file, add optional Advisor, VM, reservation, and retirement exports. For Azure, choose subscriptions, actual or amortized cost, an optional cost tag, and the required tags for tag compliance.
   4. **Options** — which workbook tabs to include, Databricks commitments, how many rows the top lists show (default 10), which files to save, and the output folder (Downloads by default). Savings plans, waste, Hybrid Benefit, forecast, budgets, and Advisor score need an Azure pull, so they are unavailable for a cost file.
   5. **Review** — check the summary and click Generate report.
3. Cancel stops the run and saves nothing. When it finishes, open the workbook, web review, PDF, or PowerPoint, or show the folder. **Start another report** returns to step 1 and clears the status table.

Each customer's settings are saved on this computer in the CloudTAMReport folder above (`customers.json`). Forget on step 1 removes a customer.

Quit the wizard and start it again after replacing these files. A wizard that is already open keeps running the previous code.

### Workbook tabs

A tab with nothing to show is left out.

- Executive summary: contents, talking points, and the costliest resources in the latest month
- Cost summary and charts
- Resource groups
- Cost movers: biggest changes, last month versus the one before
- Costs by tag (Azure, when a tag is picked)
- Spend forecast: the open month and the next three (Azure)
- Budgets versus actual (Azure)
- Optimization summary and commitment recommendation tabs
- VM reservations and coverage
- Reservation health: under 80% used, or expiring within 90 days
- Savings plan health (Azure)
- Waste and idle resources (Azure): unattached disks and network cards, unused public IPs, empty App Service plans, snapshots older than 90 days, and VMs stopped but not deallocated
- Hybrid Benefit coverage (Azure)
- Tag compliance (Azure, when required tags are ticked)
- Advisor score (Azure)
- Service retirements

## Pulling costs from Azure

Install the Azure CLI once.

- Windows: [aka.ms/installazurecliwindows](https://aka.ms/installazurecliwindows) (`dependency Install.bat` can do this)
- Mac: `brew install azure-cli`

Before the first pull for a CSP customer:

- Partner Center, customer, Policies: cost visibility is Yes. Without it, costs come back empty.
- Your account in the customer tenant has Cost Management Reader (or Reader) on the subscriptions for costs, Advisor, VMs, and retirements.
- Reader on the subscriptions is what waste, Hybrid Benefit, Advisor score, and the tag checks use. Cost Management Reader alone cannot see resources.
- Reservations Reader, or Owner on each reservation, is what reads reservation utilization when reservations exist.
- Owner or Reader on each savings plan is what reads savings-plan utilization when plans exist. Subscription Owner does not include that. Reservations Reader does not list savings plans.

For a CSP customer that will not assign those roles, tick **Access through Azure Lighthouse** before Connect. The pull stays in your tenant and uses the subscriptions delegated for that customer. The delegated roles still need Cost Management Reader for costs and Reader for resources. Savings plan and reservation utilization are not delegated, so those tabs are left out and Partner Center is asked only whether any were purchased.

On Cost data, choose **Pull costs straight from the customer's Azure tenant**, enter the tenant ID (a GUID, not a domain name), and click Connect. Sign in with the partner account. The default period is the last 12 full months, up to 37.

On Azure scope, untick any subscriptions to leave out. Actual cost shows reservation purchases in the month they were bought. Amortized cost spreads them over the usage they cover.

If Azure lists no savings plans or reservations, the report asks Partner Center whether any were purchased. The status stays a checkmark when Partner Center confirms there are none. A skip is shown when Partner Center finds some that Azure did not return, or when Partner Center could not be asked.

Costs are the customer's pay-as-you-go view, the figures in their own portal, not the partner invoice. In the Actual view, usage covered by a reservation shows as $0 and the purchase appears as its own line.

A large tenant can take a few minutes. Anything that could not be read is listed under Worth checking. The rest of the report is still built.

## Troubleshooting

- **Windows: Python is not installed, or it isn't on PATH.** Finish setup, then double-click START HERE again.
- **Windows: Python was not found; run without arguments to install from the Microsoft Store.** Turn off the `python.exe` and `python3.exe` app execution aliases, then run START HERE again.
- **Windows: START HERE does nothing.** In `report-app`, run `py launch.py` and read the error.
- **Mac: No Python that can open the wizard window was found.** Install Python from python.org, or `brew install python-tk`.
- **Package setup failed, or the wizard broke after a Python update.** Rebuild the private package folder. On Windows, in `report-app`: `py launch.py --rebuild`. On Mac, from this folder: `./"START HERE - Cloud Dashboard.command" --rebuild`.
- **Windows still shows an old window title or old behavior after a file update.** Quit the wizard. Delete `report-app\__pycache__`, then start START HERE again. Python will keep a cached copy when the source file's timestamp is older than the cache.
- **Azure: Not signed in to tenant.** Click Connect again and finish the browser sign-in with the partner account.
- **Windows: the sign-in page says the account is a guest.** Connect turns off the Windows account broker, signs in the partner account, then opens the customer tenant with it. Quit the wizard, start it again, and click Connect. Pick the partner account, not a guest account.
- **Connected, but no subscriptions listed.** Use the tenant ID, not the domain, and confirm the account can see the customer's subscriptions.
- **No access to cost data.** Check the Partner Center cost visibility policy and Cost Management Reader on that subscription.
- **The report stops on an Advisor recommendations URL.** Update to this version and run the wizard again. Azure's next-page link can contain spaces; this version encodes them before the request is sent.

The optional browser page, from `report-app`: `py server.py` on Windows, or `python3 server.py` on Mac. It downloads the Excel workbook only.

## Questions

Contact Zach Allen (Technical Account Manager - Azure). A one-page cheat sheet is in the `Guide` folder.

Customer reports, workbooks, and exports are not part of this repository.
