# Cloud TAM Cadence Report — Cheat Sheet

One page. For setup and troubleshooting, see `READ ME FIRST.txt`.

---

## Start it

| Windows | Mac |
|---|---|
| Double-click `START HERE - Cloud Dashboard.bat` | Double-click `START HERE - Cloud Dashboard.command` |

The first launch spends about a minute installing packages. After that, the wizard opens straight away.

---

## The five steps

| Step | What to do |
|---|---|
| 1. Customer | Type the customer name, or **pick a saved customer** from the list to reuse their last settings. It's used in the report title and the file name. |
| 2. Cost data | Choose **a cost export file** *or* **Pull from Azure** (below). |
| 3. Extra files / Azure scope | Cost files: add any Advisor, VM, reservation or retirement exports. Azure: choose subscriptions, actual or amortized cost, an optional tag breakdown and the required tags for tag compliance. |
| 4. Options | Untick any tabs or commitment types you don't want (all are on by default). Set **Rows in top lists** (default 10). Choose where to save (Downloads by default). In Azure mode, unticked tabs are also skipped in the pull, which makes it faster. |
| 5. Review | Check the summary, then click **Generate report**. |

When it finishes: **Open report**, **Show in folder** or **Start another report**. **Cancel** appears while a report is being generated; it stops the Azure calls and saves nothing. The customer's settings (tenant, subscriptions, tabs, cost view, tags, top-list size, save folder) are remembered on this computer. **Forget** on step 1 removes them.

---

## Report tabs

| Tab | What it shows | Needs |
|---|---|---|
| Executive Summary | The first tab. A clickable contents list, then talking points, then the top resources last month | |
| Cost summary and charts | Monthly spend by category | Always included |
| Resource Groups | Spend by resource group | |
| Cost movers | Biggest increases and decreases, last month vs the month before, by category and resource | |
| Costs by Tag | Spend per value of the tag picked on step 3, plus untagged | Azure pull |
| Tag Compliance | Share of spend carrying each required tag, and the costliest resources missing one | Azure pull, required tags ticked on step 3 |
| Spend forecast | The next 3 months from Cost Management's forecast, next to recent actuals | Azure pull |
| Budgets vs actual | Each Azure budget, its spend so far and forecast, flagged when over | Azure pull |
| Optimization summary / recommendation tabs | Advisor cost recommendations | |
| VM Reservations & coverage | VMs by size and region against existing reservations | |
| Reservation health | Reservations used under 80%, and ones expiring within 90 days | Reservations Reader |
| Savings plan health | Savings plans used under 80% (7- and 30-day), their annual commitment, and ones expiring within 90 days | Azure pull, Savings plan Reader |
| Waste & idle resources | Unattached disks and NICs, unused public IPs, empty App Service plans, snapshots older than 90 days, VMs stopped but not deallocated | Azure pull |
| Hybrid Benefit coverage | Windows VMs and SQL resources without Azure Hybrid Benefit | Azure pull |
| Advisor Score | Advisor's 0-100 score per pillar (cost, reliability, security…), by subscription, with a 6-month trend | Azure pull |
| Service retirements | Retiring features and the resources they affect. One tab per feature follows this one | |

The tabs run in that order: overview, spend, outlook, savings, commitments, idle resources, then health and risk. The Executive Summary contents list links to each of them.

A tab with nothing to show is left out on its own.

---

## Pull from Azure (CSP customers)

**Before the first pull, check:**
- [ ] Partner Center → Customer → Policies: cost visibility is set to **Yes**
- [ ] You have **Cost Management Reader** (or Reader) on the customer's subscriptions
- [ ] Optional: **Reservations Reader**, so existing reservation coverage and Reservation health show
- [ ] Optional: **Savings plan Reader**, for Savings plan health
- [ ] Optional: **Reader**, for the waste, Hybrid Benefit, Advisor score and tag checks (Cost Management Reader alone doesn't see resources)
- [ ] The Azure CLI is installed (`dependency Install.bat` on Windows, `brew install azure-cli` on Mac)

**On step 2:**
1. Enter the **tenant ID (GUID)**. A domain name won't work.
   The ID is in Partner Center under the customer's account, or on the Entra ID Overview page.
2. Click **Connect** and sign in within the browser window that opens. Use the **partner** account. The customer tenant is opened with that account, which is what passes the CSP access. On Windows, Connect turns off the Azure account broker first; that broker was signing in as a guest and dropping the partner access.
3. Pick From / To months. The default is the last 12 full months; the maximum is 37.

**On step 3 (Azure scope):**
- **Subscriptions:** all are ticked. Untick any to leave out, or use Select all / Select none.
- **Cost view:** *Actual* shows reservation purchases in the month they were bought. *Amortized* spreads them over the usage they cover, which gives smoother months.
- **Tag (optional):** pick a tag such as CostCenter to add a Costs by Tag tab.
- **Required tags:** tick the tags every resource should carry. Common ones (Environment, Owner, CostCenter…) are pre-ticked the first time. Tick none to leave out the Tag Compliance tab.

**Pulled automatically, for the chosen subscriptions:**
- monthly costs by resource
- reservation and savings plan purchases
- Advisor cost recommendations
- the VM inventory
- existing reservations and their utilization
- service retirements
- idle resources, Hybrid Benefit usage, the spend forecast and budgets
- savings plans, Advisor score and tag compliance

**Keep in mind:**
- Costs are **pay-as-you-go retail**, what the customer sees in their portal, not the partner invoice.
- In the Actual view, usage covered by a reservation shows as **$0** and the purchase itself is its own line.
- The Waste tab's cost figures are last month's cost for each resource. Check with the customer before anything is deleted.
- Anything that couldn't be read is listed under **Worth checking** at the end, and the rest of the report is still built.

---

## Using export files instead

| File | Where to get it | Feeds |
|---|---|---|
| Cost export (required) | Inscape, Vantage, GCP, AWS or an Azure Portal pivot | Every cost tab |
| Advisor CSVs | Advisor → Cost → Download CSV, plus each recommendation's own download | Optimization and recommendation tabs |
| VM inventory | Portal → Virtual machines → Export to CSV | VM Reservations tab |
| Existing reservations | Portal → Reservations → Download | VM Reservations coverage |
| Service retirements | Advisor → Workbooks → Service Retirement (summary and detail) | Retirements tabs |
| Reservations / savings plan | Inscape reservation and savings plan exports | Reservation cost split |

Add all of these on step 3 in one go. Each file is recognised from its columns, so file names and order don't matter. The step shows what each file was recognised as before you generate.

---

## Before the customer call

- **"Other categories" on the charts** is a display roll-up of the smaller categories, not unknown spend. The full list is in the table below the charts.
- **The bar chart legend reads smallest to largest.** Excel ties the legend order to the stack order.
- **Advisor per-recommendation tabs use retail prices** (marked "Advisor retail-price basis"). Don't quote those figures as net savings.
- **Databricks commitments** are excluded by default. The excluded total is still noted in the report.

---

## Quick fixes

| Problem | Fix |
|---|---|
| Connected, but no subscriptions | Use the tenant **ID**, not the domain; check your access. |
| "Not signed in to tenant" | Click **Connect** again and finish the browser sign-in. |
| Guest user, or no access, on Windows | Sign in with the **partner** account, not as a guest in the customer tenant. Connect turns off the Windows account broker so that partner (CSP) access is passed through. Quit the wizard and click Connect again after updating. |
| "No access to cost data" | Check Partner Center cost visibility and your Cost Management Reader role. |
| Wizard broke after a Python update | Run the launcher with `--rebuild` (see READ ME). |
| Mac: "No Python that can open the wizard" | `brew install python-tk`, or install Python from python.org. |
