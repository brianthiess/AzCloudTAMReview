"""wizard.py - desktop wizard for the Cloud TAM Cadence Report.

Walks through the report inputs one step at a time and builds the workbook
with the same code the browser version (server.py) uses. No web server, no
browser. Runs on Windows and macOS. Start with: python wizard.py
"""
import importlib.util, json, logging, os, queue, shutil, subprocess, sys, tempfile, threading, time
import traceback
from contextlib import redirect_stdout
from datetime import date
from pathlib import Path

if sys.stdout is None:  # pythonw / pyw start without a console
    sys.stdout = sys.stderr = open(os.devnull, "w")

try:
    import tkinter as tk
    from tkinter import filedialog, font as tkfont, messagebox, ttk
except ImportError:
    sys.stderr.write(
        "This Python has no Tk support, so the wizard window can't open.\n"
        "  Mac: install Python from https://www.python.org/downloads/macos/\n"
        "       (or, with Homebrew: brew install python-tk)\n"
        "  Windows: re-run the Python installer and tick 'tcl/tk and IDLE'.\n")
    sys.exit(1)

HERE = Path(__file__).resolve().parent
APP_ICON = HERE / "app_icon.png"
sys.path.insert(0, str(HERE))
import console_log

# Row colors for the live subscription list. Same meanings as the log.
SUB_STATUS_COLORS = {
    "waiting": "#6B7785",
    "querying": console_log.WIDGET_COLORS["progress"],
    "reading": console_log.WIDGET_COLORS["progress"],
    "retry": console_log.WIDGET_COLORS["wait"],
    "done": console_log.WIDGET_COLORS["ok"],
    "skipped": console_log.WIDGET_COLORS["error"],
    "na": "#6B7785",
}


# One mark per status. The table cell shows the mark; the hover note carries the detail.
STATUS_ICON = {
    "waiting": "○",
    "querying": "●",
    "reading": "↓",
    "retry": "↻",
    "done": "✓",
    "skipped": "✕",
    "na": "—",
}
STATUS_BG = {
    "waiting": "#F4F6F8",
    "querying": "#E4EEF2",
    "reading": "#E4EEF2",
    "retry": "#FBF3E0",
    "done": "#E5F6EE",
    "skipped": "#FDECEC",
    "na": "#F4F6F8",
}


def step_status_note(state, detail):
    """Words behind a status icon, shown when the pointer rests on the cell."""
    detail = " ".join((detail or "").split())
    if len(detail) > 80:
        detail = detail[:77] + "..."
    if state == "waiting":
        return "Waiting"
    if state == "na":
        return "Not queried for this subscription"
    if state == "querying":
        return f"Querying {detail}" if detail else "Querying"
    if state == "reading":
        return f"Reading · {detail}" if detail else "Reading"
    if state == "retry":
        return detail or "Waiting on Azure"
    if state == "done":
        return f"Finished · {detail}" if detail else "Finished"
    if state == "skipped":
        return f"Skipped · {detail}" if detail else "Skipped"
    return detail or "Waiting"


REQUIRED_PACKAGES = ["openpyxl", "pandas"]
STEPS = ["Customer", "Cost data", "Extra files", "Options", "Review & generate"]
EXTRAS_STEP = STEPS.index("Extra files")
AZURE_STEP_NAME = "Azure scope"
SOURCE_CHOICES = [
    ("Auto-detect from the file's columns (recommended)", "auto"),
    ("Azure - Inscape CSV", "inscape"),
    ("Azure - Vantage CSV", "vantage"),
    ("GCP CSV", "gcp"),
    ("AWS CSV", "aws"),
    ("Azure Portal pivot (XLSX)", "xlsx"),
]
SOURCE_NAMES = {"inscape": "Azure - Inscape", "vantage": "Azure - Vantage", "gcp": "GCP",
                "aws": "AWS", "xlsx": "Azure Portal pivot"}
# (section key, label, needs an Azure pull). Costs by Tag and Tag Compliance
# are chosen on the Azure scope step instead, by picking tags.
# Same topic order as the workbook tabs.
REPORT_TABS = [
    ("executive_summary", "Executive summary", False),
    ("resource_groups", "Resource Groups", False),
    ("movers", "Cost movers", False),
    ("forecast", "Spend forecast", True),
    ("budgets", "Budgets vs actual", True),
    ("optimization", "Optimization summary", False),
    ("recommendations", "Commitment recommendation tabs", False),
    ("vm_reservations", "VM Reservations & coverage", False),
    ("reservation_health", "Reservation health", False),
    ("savings_plans", "Savings plan health", True),
    ("waste", "Waste & idle resources", True),
    ("hybrid_benefit", "Hybrid Benefit coverage", True),
    ("advisor_score", "Advisor score", True),
    ("retirements", "Service retirements", False),
]
# Hover text for the options page: what the report shows, and why it is worth including.
TAB_HELP = {
    "executive_summary":
        "The first tab. A clickable contents list, then the talking points for the cadence "
        "call (spend, trend, forecast, savings, and risk), then the costliest resources in "
        "the latest month. This is the page to walk through at the start of the meeting.",
    "resource_groups":
        "Monthly spend by subscription, with each subscription expanding to its resource "
        "groups. Use it when the conversation is about which team or application owns the "
        "bill, rather than which Azure service.",
    "movers":
        "The biggest increases and decreases between the last two months, by service "
        "category and then by resource. The resource lists use the top-list size. This is "
        "how you explain what changed since the last cadence. If the latest month is still "
        "in progress, decreases are expected.",
    "forecast":
        "Azure's forecast for the current month and the next three, beside the last few "
        "months of actual spend, with a chart. Use it to set expectations for the bill that "
        "is still open. Needs an Azure pull, so it is greyed out for an export file.",
    "budgets":
        "Each Azure budget beside its amount, spend so far, and forecast. Rows are flagged "
        "when the budget is already over, or forecast to go over this period. Use it to "
        "raise a breach before the period ends. Needs an Azure pull.",
    "optimization":
        "Advisor's cost recommendations rolled up by kind of saving, with the annual amount. "
        "The commitment tabs below break the same recommendations out one type at a time. "
        "Use this as the savings headline before opening a specific recommendation.",
    "recommendations":
        "One tab for each commitment type ticked below, listing Advisor's recommendations "
        "and the annual saving. Untick this to leave all of those tabs out. VM reservations "
        "stay on their own tab. A type with nothing to recommend is left out on its own.",
    "vm_reservations":
        "Every virtual machine by size and region, marked as already reserved, recommended "
        "for a reservation, not recommended, or deallocated. The recommended quantity is "
        "the purchase Advisor suggests, not one reservation per VM. Use it to see what is "
        "still open to buy after the coverage the customer already has.",
    "reservation_health":
        "Reservations used under 80% over the last 30 days, and ones expiring within 90 "
        "days. Under-used reservations may be exchangeable; expiring ones need a "
        "renew-or-let-lapse decision. From an export this needs the reservations file. An "
        "Azure pull needs Reservations Reader.",
    "savings_plans":
        "Each savings plan with its hourly and annual commitment, 7-day and 30-day "
        "utilization, and expiry. Plans under 80% utilized, or expiring within 90 days, "
        "are flagged. Unused commitment is still billed, and a broader scope often raises "
        "utilization. Needs an Azure pull.",
    "waste":
        "Resources billed while doing no work: unattached disks and network cards, unused "
        "public IPs, empty App Service plans, snapshots older than 90 days, and VMs stopped "
        "but not deallocated. Last month's cost is shown where it can be matched. Confirm "
        "with the owner before anything is deleted. Needs an Azure pull.",
    "hybrid_benefit":
        "Windows Server and SQL resources, and whether Azure Hybrid Benefit is on. The tab "
        "summarizes coverage and lists the ones not using it. Useful where the customer "
        "already owns licenses with Software Assurance and is paying for a license they may "
        "already have. Needs an Azure pull.",
    "advisor_score":
        "Advisor's score, from 0 to 100, for cost, reliability, security, operational "
        "excellence, and performance, by subscription, with a six-month trend. A health "
        "check that is broader than cost, and a way to see whether the score moved between "
        "cadences. Needs an Azure pull.",
    "retirements":
        "Azure features that are retiring, the date, and how many resources are affected. "
        "A tab for each feature follows, listing those resources. A retirement whose "
        "date has passed stays on the list and is marked date passed.",
}
TYPE_HELP = {
    "Savings Plans":
        "A tab of Advisor's compute savings plan recommendations and the annual saving. A "
        "savings plan covers many compute services at once, rather than one VM size.",
    "SQL Reservations":
        "A tab of Advisor's SQL reserved-capacity recommendations and the annual saving. "
        "Use it when SQL databases or managed instances are a steady part of the bill.",
    "App Service Reservations":
        "A tab of Advisor's App Service reservation recommendations and the annual saving. "
        "Use it when App Service plans run all month and are still on pay-as-you-go.",
    "Storage Reservations":
        "A tab of Advisor's storage reservation recommendations and the annual saving. "
        "Use it for storage that stays allocated and would cost less reserved.",
    "Cosmos DB Reservations":
        "A tab of Advisor's Cosmos DB reserved-capacity recommendations and the annual "
        "saving. Use it when throughput is steady enough to commit.",
    "Redis Reservations":
        "A tab of Advisor's Azure Cache for Redis reservation recommendations and the "
        "annual saving.",
    "Fabric Reservations":
        "A tab of Advisor's Fabric reservation recommendations and the annual saving.",
    "Other reservation types":
        "A tab for Advisor reservation recommendations that are not one of the types "
        "above, and not VM reservations (those have their own tab). Untick it to leave "
        "that catch-all tab out.",
}
COMMITMENTS_HELP = (
    "Adds one-time Databricks prepaid commitments into the monthly figures, in the month "
    "they were bought. Left off by default because one purchase can dwarf the rest of that "
    "month and hide the usage trend. The excluded total is still noted in the report. Turn "
    "it on when the customer wants that purchase included."
)
TOP_N_HELP = (
    "How many rows appear in the ranked lists: the biggest cost increases and decreases, "
    "the costliest resources on the executive summary, and the costliest resources missing "
    "a required tag. A shorter list keeps the cadence brief. Raise it when the customer "
    "wants more of the tail."
)
SAVINGS_PLAN_FILE_HELP = (
    "Optional, and only for an Azure Inscape cost export. A separate savings plan charge "
    "file to fold into the cost data. An Azure pull reads savings plans itself, so this "
    "is greyed out then. Leave it empty if you don't have the file."
)
OUTPUT_DIR_HELP = (
    "The folder the finished files are saved in. Each file name includes the customer "
    "name. If a file is already there, a new copy is written beside it."
)
OUTPUT_FORMATS = (
    ("xlsx", "Excel workbook",
     "The full workbook: every selected tab and every row. This is the file to leave "
     "with the customer when they want the numbers."),
    ("web", "Web review",
     "A slide deck that opens in a browser. Arrow keys move between slides, and the "
     "menu jumps to any section. Walk this in the meeting."),
    ("pdf", "PDF",
     "The same review, one slide per page, for someone who wants a file they can open "
     "without Excel or a browser slideshow."),
    ("pptx", "PowerPoint",
     "The same review as a PowerPoint deck, so you can present it or move slides into "
     "the customer's template."),
)
NO_TAG = "(none)"
# Pre-ticked as required tags when a customer has no saved choice.
COMMON_REQUIRED_TAGS = {"environment", "env", "owner", "costcenter", "cost center",
                        "cost-center", "application", "app", "project", "department"}
TOP_N_DEFAULT = 10
COST_VIEWS = [("Actual cost - reservation purchases shown when bought", "ActualCost"),
              ("Amortized cost - purchases spread over the usage they cover", "AmortizedCost")]
SIDE_BG, SIDE_FG = "#1F3B57", "#AFC4D6"
MONTH_NAMES = ["January", "February", "March", "April", "May", "June", "July",
               "August", "September", "October", "November", "December"]


# ---- start-up checks -----------------------------------------------------

def _enable_windows_dpi():
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass


def _ensure_packages(root):
    missing = [p for p in REQUIRED_PACKAGES if importlib.util.find_spec(p) is None]
    if not missing:
        return True
    messagebox.showerror(
        "Cloud TAM Cadence Report",
        f"This Python is missing packages the report needs: {', '.join(missing)}.\n\n"
        "Start the wizard with the START HERE launcher instead - it sets up the "
        "packages automatically.", parent=root)
    return False


# ---- small helpers -------------------------------------------------------

def _month_choices(today=None):
    """(label, (year, month)) from 36 months back to the current month."""
    today = today or date.today()
    out = []
    for back in range(36, -1, -1):
        idx = today.year * 12 + today.month - 1 - back
        ym = (idx // 12, idx % 12 + 1)
        label = f"{MONTH_NAMES[ym[1] - 1]} {ym[0]}"
        out.append((label + (" (so far)" if back == 0 else ""), ym))
    return out


class _HoverTip:
    """A short note shown while the pointer rests on a control."""

    def __init__(self, widget, text, font, delay=450):
        self.widget, self.text, self.font, self.delay = widget, text, font, delay
        self.win = self.job = None
        widget.bind("<Enter>", self._arm, add="+")
        widget.bind("<Leave>", self._clear, add="+")
        widget.bind("<ButtonPress>", self._clear, add="+")
        widget.bind("<Destroy>", self._clear, add="+")

    def _arm(self, _event):
        self._clear()
        self.job = self.widget.after(self.delay, self._show)

    def _show(self):
        self.job = None
        if self.win is not None or not self.widget.winfo_exists():
            return
        win = tk.Toplevel(self.widget)
        win.wm_overrideredirect(True)
        try:
            win.attributes("-topmost", True)
        except tk.TclError:
            pass
        tk.Label(win, text=self.text, justify="left", anchor="w", background="#1A2332",
                 foreground="#F4F7FA", padx=12, pady=8, wraplength=380,
                 font=self.font).pack()
        win.update_idletasks()
        x = self.widget.winfo_rootx()
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
        width, height = win.winfo_reqwidth(), win.winfo_reqheight()
        screen_w, screen_h = win.winfo_screenwidth(), win.winfo_screenheight()
        if x + width > screen_w - 8:
            x = max(8, screen_w - width - 8)
        if y + height > screen_h - 8:
            y = max(8, self.widget.winfo_rooty() - height - 6)
        win.wm_geometry(f"+{x}+{y}")
        self.win = win

    def _clear(self, _event=None):
        job, self.job = self.job, None
        if job is not None:
            try:
                self.widget.after_cancel(job)
            except Exception:
                pass
        if self.win is not None:
            try:
                self.win.destroy()
            except Exception:
                pass
            self.win = None


def _default_output_dir():
    downloads = Path.home() / "Downloads"
    return downloads if downloads.is_dir() else Path.home()


def _unique_path(folder, name):
    path = Path(folder) / name
    stem, suffix, n = path.stem, path.suffix, 2
    while path.exists():
        path = path.with_name(f"{stem} ({n}){suffix}")
        n += 1
    return path


def _profiles_path():
    """Saved customer settings, per user and outside the shared folder."""
    if sys.platform == "win32":
        base = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local")
    elif sys.platform == "darwin":
        base = Path.home() / "Library" / "Application Support"
    else:
        base = Path(os.environ.get("XDG_DATA_HOME") or Path.home() / ".local" / "share")
    return base / "CloudTAMReport" / "customers.json"


def _load_profiles():
    try:
        data = json.loads(_profiles_path().read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def _save_profiles(profiles):
    path = _profiles_path()
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.with_suffix(".tmp")
        tmp.write_text(json.dumps(profiles, indent=2, sort_keys=True), encoding="utf-8")
        os.replace(tmp, path)
    except OSError:
        pass  # remembering settings is a convenience; never fail a report over it


def _open_path(path, reveal=False):
    path = str(path)
    if sys.platform == "win32":
        if reveal:
            subprocess.run(["explorer", "/select,", path])
        else:
            os.startfile(path)
    elif sys.platform == "darwin":
        subprocess.run(["open", "-R", path] if reveal else ["open", path])
    else:
        subprocess.run(["xdg-open", str(Path(path).parent) if reveal else path])


class _QueueWriter:
    """File-like sink that forwards printed report progress to the window."""

    def __init__(self, events):
        self.events, self.buffer = events, ""

    def write(self, text):
        self.buffer += text
        while "\n" in self.buffer:
            line, self.buffer = self.buffer.split("\n", 1)
            self.events.put(("log", line))
        return len(text)

    def flush(self):
        if self.buffer:
            self.events.put(("log", self.buffer))
            self.buffer = ""


class _QueueHandler(logging.Handler):
    def __init__(self, events):
        super().__init__()
        self.events = events

    def emit(self, record):
        self.events.put(("log", self.format(record)))


# ---- the wizard ----------------------------------------------------------

class Wizard:
    def __init__(self, root, server):
        self.root, self.server, self.api = root, server, server.azure_api
        self.events = queue.Queue()
        self.busy = False
        self._hold_status = False  # keep the finished status table until a new report starts
        self._run_id = 0
        self.cancel_event = None
        self.step = 0

        self.customer = tk.StringVar()
        self.mode = tk.StringVar(value="file")
        self.cost_file = tk.StringVar()
        self.cloud_source = tk.StringVar(value=SOURCE_CHOICES[0][0])
        self.detected = tk.StringVar()
        self.tenant = tk.StringVar()
        self.via_lighthouse = tk.BooleanVar(value=False)
        self.connected_tenant = None
        self.connected_lighthouse = False
        self.connect_status = tk.StringVar(value="Not connected yet.")
        self.months = _month_choices()
        start, end = self.api.default_period()
        self.start_month = tk.StringVar(value=self._month_label(start))
        self.end_month = tk.StringVar(value=self._month_label(end))
        self.extra_files = []
        self.include_commitments = tk.BooleanVar()
        self.sections = {key: tk.BooleanVar(value=True) for key, _, _ in REPORT_TABS}
        self.rec_types = {}
        self.sp_file = tk.StringVar()
        self.output_dir = tk.StringVar(value=str(_default_output_dir()))
        self.outputs = {key: tk.BooleanVar(value=True) for key, _, _ in OUTPUT_FORMATS}
        self.last_files = {}
        self.subs = []
        self.excluded_subs = set()
        self._setting_subs = False
        self.cost_view = tk.StringVar(value=COST_VIEWS[0][0])
        self.tag_key = tk.StringVar(value=NO_TAG)
        self.tag_keys = []
        self.required_tags = None  # None: no saved choice, so suggest common tags
        self.top_n = tk.StringVar(value=str(TOP_N_DEFAULT))
        self.profiles = _load_profiles()
        self.saved_params = None

        self.cost_file.trace_add("write", lambda *_: self._update_detected())
        self.cloud_source.trace_add("write", lambda *_: self._update_detected())
        self.tenant.trace_add("write", lambda *_: self._tenant_changed())
        self.mode.trace_add("write", lambda *_: self._mode_changed())

        handler = _QueueHandler(self.events)
        handler.setFormatter(logging.Formatter("%(message)s"))
        logging.getLogger("dashboard").addHandler(handler)

        self._build_shell()
        self._tips = []
        self.pages = [self._page_customer(), self._page_cost(), self._page_step3(),
                      self._page_options(), self._page_review()]
        self._mode_changed()
        self._show(0)
        root.protocol("WM_DELETE_WINDOW", self._close)
        root.after(100, self._poll)

    # -- layout ----------------------------------------------------------

    def _build_shell(self):
        root = self.root
        root.title("Cloud TAM Cadence Report")
        root.geometry("920x660")
        root.minsize(800, 600)
        base = tkfont.nametofont("TkDefaultFont")
        self.font_base = base
        self.font_title = base.copy()
        self.font_title.configure(size=base.cget("size") + 7, weight="bold")
        self.font_bold = base.copy()
        self.font_bold.configure(weight="bold")
        self.font_hint = base.copy()
        self.font_hint.configure(size=max(base.cget("size") - 1, 8))
        style = ttk.Style(root)
        style.configure("Hint.TLabel", foreground="#6B7B8C", font=self.font_hint)
        style.configure("Error.TLabel", foreground="#C0102E")
        style.configure("Ok.TLabel", foreground="#2E7D32")

        root.columnconfigure(1, weight=1)
        root.rowconfigure(0, weight=1)
        # Plain tk widgets: the macOS ttk theme ignores background colours.
        side = tk.Frame(root, background=SIDE_BG, width=200)
        side.grid(row=0, column=0, sticky="nsw")
        side.pack_propagate(False)
        tk.Label(side, text="Cloud TAM\nCadence Report", justify="left", background=SIDE_BG,
                 foreground="#FFFFFF", font=self.font_bold, padx=18, pady=20).pack(anchor="w")
        self.side_labels = []
        for i, name in enumerate(STEPS):
            label = tk.Label(side, text=f"{i + 1}.  {name}", anchor="w", background=SIDE_BG,
                             foreground=SIDE_FG, padx=18, pady=7)
            label.pack(anchor="w", fill="x")
            self.side_labels.append(label)

        main = ttk.Frame(root, padding=(28, 22, 28, 16))
        main.grid(row=0, column=1, sticky="nsew")
        main.columnconfigure(0, weight=1)
        main.rowconfigure(2, weight=1)
        self.title = ttk.Label(main, font=self.font_title)
        self.title.grid(row=0, column=0, sticky="w")
        self.subtitle = ttk.Label(main, style="Hint.TLabel")
        self.subtitle.grid(row=1, column=0, sticky="w", pady=(2, 14))
        self.content = ttk.Frame(main)
        self.content.grid(row=2, column=0, sticky="nsew")
        self.content.columnconfigure(0, weight=1)
        self.content.rowconfigure(0, weight=1)

        nav = ttk.Frame(main)
        nav.grid(row=3, column=0, sticky="ew", pady=(14, 0))
        self.error = ttk.Label(nav, style="Error.TLabel", wraplength=420)
        self.error.pack(side="left")
        self.next_btn = ttk.Button(nav, text="Next  >", command=self._next)
        self.next_btn.pack(side="right")
        self.cancel_btn = ttk.Button(nav, text="Cancel", command=self._cancel)
        self.back_btn = ttk.Button(nav, text="<  Back", command=self._back)
        self.back_btn.pack(side="right", padx=(0, 8))

    def _page(self):
        frame = ttk.Frame(self.content)
        frame.grid(row=0, column=0, sticky="nsew")
        frame.columnconfigure(0, weight=1)
        return frame

    def _tip(self, widget, text):
        self._tips.append(_HoverTip(widget, text, self.font_hint))

    def _hint(self, parent, text, **grid):
        label = ttk.Label(parent, text=text, style="Hint.TLabel", wraplength=560, justify="left")
        label.grid(sticky="w", **grid)
        return label

    def _file_row(self, parent, row, var, title, types):
        box = ttk.Frame(parent)
        box.grid(row=row, column=0, sticky="ew", pady=(4, 0))
        box.columnconfigure(0, weight=1)
        ttk.Entry(box, textvariable=var).grid(row=0, column=0, sticky="ew")

        def browse():
            path = filedialog.askopenfilename(parent=self.root, title=title, filetypes=types)
            if path:
                var.set(path)
        button = ttk.Button(box, text="Browse...", command=browse)
        button.grid(row=0, column=1, padx=(8, 0))
        return box, button

    # -- step 1 ----------------------------------------------------------

    def _page_customer(self):
        page = self._page()
        ttk.Label(page, text="Customer name", font=self.font_bold).grid(row=0, column=0, sticky="w")
        row = ttk.Frame(page)
        row.grid(row=1, column=0, sticky="w", pady=(4, 0))
        entry = ttk.Combobox(row, textvariable=self.customer, width=48,
                             values=sorted(self.profiles, key=str.lower))
        entry.grid(row=0, column=0)
        entry.bind("<<ComboboxSelected>>", lambda _: self._apply_profile(self.customer.get()))
        self.forget_btn = ttk.Button(row, text="Forget", command=self._forget_profile)
        self.forget_btn.grid(row=0, column=1, padx=(8, 0))
        self._hint(page, "Used for the report title and the file name, e.g. Contoso Manufacturing.",
                   row=2, column=0, pady=(4, 0))
        self._hint(page, "Pick a customer from the list to reuse the settings from their last "
                   "report (tenant, subscriptions, tabs, save folder). Settings are remembered "
                   "each time a report is generated.", row=3, column=0, pady=(12, 0))
        self.profile_note = ttk.Label(page, style="Ok.TLabel")
        self.profile_note.grid(row=4, column=0, sticky="w", pady=(8, 0))
        self.customer_entry = entry
        self.customer.trace_add("write", lambda *_: self._customer_changed())
        self._customer_changed()
        return page

    def _customer_changed(self):
        known = self.customer.get().strip() in self.profiles
        self.forget_btn.configure(state="normal" if known else "disabled")
        if not known:
            self.profile_note.configure(text="")

    # -- saved customers ---------------------------------------------------

    def _profile_snapshot(self, p):
        return {"mode": p["mode"], "cloud_source": self.cloud_source.get(),
                "tenant": p["tenant"], "via_lighthouse": p["via_lighthouse"],
                "excluded_subs": sorted(self.excluded_subs),
                "cost_type": p["cost_type"], "tag_key": p["tag_key"],
                "required_tags": (p["required_tags"] if p["mode"] == "azure"
                                  else self.required_tags),
                "top_n": p["top_n"],
                "include_commitments": p["include_commitments"],
                "sections": {k: v.get() for k, v in self.sections.items()},
                "types": {k: v.get() for k, v in self.rec_types.items()},
                "outputs": {k: v.get() for k, v in self.outputs.items()},
                "output_dir": p["output_dir"], "saved": date.today().isoformat()}

    def _apply_profile(self, name):
        prof = self.profiles.get(name.strip())
        if not prof:
            return
        self.mode.set(prof.get("mode", "file"))
        if prof.get("cloud_source") in [label for label, _ in SOURCE_CHOICES]:
            self.cloud_source.set(prof["cloud_source"])
        self.tenant.set(prof.get("tenant", ""))
        self.via_lighthouse.set(bool(prof.get("via_lighthouse")))
        if (self.connected_tenant and
                self.connected_lighthouse != self.via_lighthouse.get()):
            self._reset_connection()
        self.excluded_subs = set(prof.get("excluded_subs") or [])
        if self.subs:
            self._apply_sub_choice()
        self.cost_view.set(next((label for label, value in COST_VIEWS
                                 if value == prof.get("cost_type")), COST_VIEWS[0][0]))
        self.tag_key.set(prof.get("tag_key") or NO_TAG)
        self.required_tags = prof.get("required_tags")
        if self.tag_keys:
            self._fill_required()
        self.top_n.set(str(prof.get("top_n") or TOP_N_DEFAULT))
        self.include_commitments.set(bool(prof.get("include_commitments")))
        for key, on in (prof.get("sections") or {}).items():
            if key in self.sections:
                self.sections[key].set(on)
        for key, on in (prof.get("types") or {}).items():
            if key in self.rec_types:
                self.rec_types[key].set(on)
        for key, on in (prof.get("outputs") or {}).items():
            if key in self.outputs:
                self.outputs[key].set(on)
        if prof.get("output_dir") and Path(prof["output_dir"]).is_dir():
            self.output_dir.set(prof["output_dir"])
        self._sections_changed()
        self.profile_note.configure(text=f"Loaded the settings from {prof.get('saved', 'last time')}."
                                         + (" Click Connect on the next step." if
                                            prof.get("mode") == "azure" else ""))

    def _forget_profile(self):
        name = self.customer.get().strip()
        if name in self.profiles and messagebox.askyesno(
                "Cloud TAM Cadence Report", f"Forget the saved settings for {name}?",
                parent=self.root):
            del self.profiles[name]
            _save_profiles(self.profiles)
            self.customer_entry.configure(values=sorted(self.profiles, key=str.lower))
            self._customer_changed()

    def _remember(self, p):
        self.profiles[p["customer"]] = self._profile_snapshot(p)
        _save_profiles(self.profiles)
        self.customer_entry.configure(values=sorted(self.profiles, key=str.lower))

    # -- step 2 ----------------------------------------------------------

    def _page_cost(self):
        page = self._page()
        ttk.Radiobutton(page, text="Use a cost export file (Inscape, Vantage, GCP, AWS or Azure Portal)",
                        variable=self.mode, value="file").grid(row=0, column=0, sticky="w")
        ttk.Radiobutton(page, text="Pull costs straight from the customer's Azure tenant",
                        variable=self.mode, value="azure").grid(row=1, column=0, sticky="w",
                                                                  pady=(4, 12))

        self.file_frame = ttk.LabelFrame(page, text="Cost export file", padding=14)
        self.file_frame.grid(row=2, column=0, sticky="ew")
        self.file_frame.columnconfigure(0, weight=1)
        self._file_row(self.file_frame, 0, self.cost_file, "Choose the cost export",
                       [("Cost exports", "*.csv *.xlsx *.xls"), ("All files", "*.*")])
        ttk.Label(self.file_frame, text="Cloud source").grid(row=1, column=0, sticky="w", pady=(12, 0))
        ttk.Combobox(self.file_frame, textvariable=self.cloud_source, state="readonly", width=48,
                     values=[label for label, _ in SOURCE_CHOICES]).grid(row=2, column=0, sticky="w",
                                                                         pady=(4, 0))
        ttk.Label(self.file_frame, textvariable=self.detected, style="Ok.TLabel").grid(
            row=3, column=0, sticky="w", pady=(6, 0))

        self.azure_frame = ttk.LabelFrame(page, text="Customer tenant", padding=14)
        self.azure_frame.grid(row=2, column=0, sticky="nsew")
        self.azure_frame.columnconfigure(0, weight=1)
        ttk.Label(self.azure_frame, text="Tenant ID (GUID)").grid(row=0, column=0, sticky="w")
        row = ttk.Frame(self.azure_frame)
        row.grid(row=1, column=0, sticky="ew", pady=(4, 0))
        row.columnconfigure(0, weight=1)
        ttk.Entry(row, textvariable=self.tenant).grid(row=0, column=0, sticky="ew")
        self.connect_btn = ttk.Button(row, text="Connect", command=self._connect)
        self.connect_btn.grid(row=0, column=1, padx=(8, 0))
        self._hint(self.azure_frame, "Signs in with the Azure CLI, using your partner account. "
                   "A Microsoft sign-in window opens in the browser the first time. On Windows "
                   "the account broker is turned off so that partner access reaches the "
                   "customer tenant.", row=2, column=0, pady=(4, 0))
        self.connect_label = ttk.Label(self.azure_frame, textvariable=self.connect_status,
                                       wraplength=560, justify="left")
        self.connect_label.grid(row=3, column=0, sticky="w", pady=(10, 4))
        ttk.Checkbutton(self.azure_frame, text="Access through Azure Lighthouse",
                        variable=self.via_lighthouse,
                        command=self._lighthouse_changed).grid(row=4, column=0, sticky="w")
        self._hint(self.azure_frame, "For a CSP customer that has not assigned roles on their "
                   "subscriptions. Connect stays in your tenant and lists only the subscriptions "
                   "delegated for this customer. Savings plan and reservation utilization cannot "
                   "be read this way.", row=5, column=0, pady=(2, 0))

        months = ttk.Frame(self.azure_frame)
        months.grid(row=6, column=0, sticky="w", pady=(12, 0))
        labels = [label for label, _ in self.months]
        ttk.Label(months, text="From").grid(row=0, column=0, sticky="w")
        ttk.Combobox(months, textvariable=self.start_month, values=labels, state="readonly",
                     width=20).grid(row=0, column=1, padx=(6, 18))
        ttk.Label(months, text="To").grid(row=0, column=2, sticky="w")
        ttk.Combobox(months, textvariable=self.end_month, values=labels, state="readonly",
                     width=20).grid(row=0, column=3, padx=(6, 0))
        self._hint(self.azure_frame, "Costs are at the pay-as-you-go rates the customer sees in "
                   "their own portal (not the partner invoice). Advisor recommendations, the VM "
                   "list, retirements, idle resources, forecast and budgets are pulled too. "
                   "Reservations and savings plans are included when this account can read them "
                   "in the customer tenant. You choose the subscriptions on the next step.",
                   row=7, column=0, pady=(8, 0))
        return page

    def _month_label(self, ym):
        return next((label for label, value in self.months if value == tuple(ym)),
                    self.months[-1][0])

    def _month_value(self, label):
        return next(value for l, value in self.months if l == label)

    def _source_value(self):
        return next(value for label, value in SOURCE_CHOICES if label == self.cloud_source.get())

    def _update_detected(self):
        path = self.cost_file.get().strip()
        if not path or not Path(path).is_file():
            self.detected.set("")
            return
        header = "" if self.server._is_excel(path) else self.server._header_of(path)
        kind = self.server._detect_source_type(self._source_value(), Path(path).name, header)
        self.detected.set("Will be read as: " + SOURCE_NAMES.get(kind, kind))

    def _mode_changed(self):
        azure = self.mode.get() == "azure"
        (self.azure_frame if azure else self.file_frame).grid()
        (self.file_frame if azure else self.azure_frame).grid_remove()
        if hasattr(self, "scope_page"):
            (self.scope_page if azure else self.extras_page).grid()
            (self.extras_page if azure else self.scope_page).grid_remove()
        if hasattr(self, "sp_entry"):
            state = "disabled" if azure else "normal"
            for widget in (self.sp_entry, self.sp_browse):
                widget.configure(state=state)
            for check in self.azure_checks:
                check.configure(state="normal" if azure else "disabled")
        if hasattr(self, "extras_tree"):
            self._refresh_extras()
        if hasattr(self, "side_labels"):
            self._paint_sidebar()

    def _step_name(self, index):
        if index == EXTRAS_STEP and self.mode.get() == "azure":
            return AZURE_STEP_NAME
        return STEPS[index]

    def _paint_sidebar(self):
        for i, label in enumerate(self.side_labels):
            on = i == self.step
            label.configure(text=f"{i + 1}.  {self._step_name(i)}",
                            foreground="#FFFFFF" if on else SIDE_FG,
                            font=self.font_bold if on else self.font_base)

    def _reset_connection(self):
        self.connected_tenant = None
        self.connected_lighthouse = False
        self.subs = []
        self._clear_subs()
        self.tag_box.configure(values=[NO_TAG])
        self.tag_key.set(NO_TAG)
        self.tag_keys = []
        self.req_list.delete(0, "end")
        self.tag_status.configure(text="")
        self._set_connect_status("Not connected yet.", "")

    def _tenant_changed(self):
        if self.connected_tenant and self.tenant.get().strip() != self.connected_tenant:
            self._reset_connection()

    def _lighthouse_changed(self):
        if self.connected_tenant and self.via_lighthouse.get() != self.connected_lighthouse:
            self._reset_connection()
            self._set_connect_status("Click Connect again. Lighthouse uses your tenant, "
                                     "not a sign-in inside the customer's.", "")

    def _set_connect_status(self, text, kind):
        self.connect_status.set(text)
        self.connect_label.configure(style={"ok": "Ok.TLabel", "error": "Error.TLabel"}.get(kind, "TLabel"))

    def _connect(self):
        tenant = self.tenant.get().strip()
        try:
            self.api.normalise_tenant(tenant)
        except ValueError as exc:
            self._set_connect_status(str(exc), "error")
            return
        self.connect_btn.configure(state="disabled")
        self._set_connect_status("Connecting... finish the sign-in in your browser if a window opens.", "")

        def work():
            via = self.via_lighthouse.get()
            try:
                session, subs = self.api.connect(tenant, via_lighthouse=via)
                self.events.put(("connected", tenant, subs, via))
            except ValueError as exc:
                self.events.put(("connect_failed", str(exc)))
                return
            except Exception as exc:
                self.events.put(("connect_failed", f"Couldn't connect to Azure: {exc}"))
                return
            try:
                keys = self.api.list_tag_keys(session, subs) if subs else []
            except Exception:
                keys = None
            self.events.put(("tag_keys", tenant, keys))
        threading.Thread(target=work, daemon=True).start()

    # -- step 3 ----------------------------------------------------------

    def _page_step3(self):
        page = self._page()
        page.rowconfigure(0, weight=1)
        self.extras_page = self._page_extras(page)
        self.scope_page = self._page_scope(page)
        return page

    def _subpage(self, parent):
        frame = ttk.Frame(parent)
        frame.grid(row=0, column=0, sticky="nsew")
        frame.columnconfigure(0, weight=1)
        return frame

    def _page_scope(self, parent):
        page = self._subpage(parent)
        page.rowconfigure(1, weight=1)
        ttk.Label(page, text="Subscriptions to include", font=self.font_bold).grid(
            row=0, column=0, sticky="w")
        box = ttk.Frame(page)
        box.grid(row=1, column=0, sticky="nsew", pady=(4, 0))
        box.columnconfigure(0, weight=1)
        box.rowconfigure(0, weight=1)
        self.sub_list = ttk.Treeview(box, columns=("name", "id", "type"), show="headings",
                                     selectmode="extended", height=8)
        self.sub_list.heading("name", text="Subscription")
        self.sub_list.heading("id", text="Subscription ID")
        self.sub_list.heading("type", text="Type")
        self.sub_list.column("name", width=240, minwidth=160, stretch=False, anchor="w")
        self.sub_list.column("id", width=280, minwidth=260, stretch=False, anchor="w")
        self.sub_list.column("type", width=200, minwidth=140, stretch=False, anchor="w")
        self.sub_list.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(box, command=self.sub_list.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        xscroll = ttk.Scrollbar(box, orient="horizontal", command=self.sub_list.xview)
        xscroll.grid(row=1, column=0, sticky="ew")
        self.sub_list.configure(yscrollcommand=scroll.set, xscrollcommand=xscroll.set)
        self.sub_list.bind("<<TreeviewSelect>>", lambda _: self._subs_picked())
        buttons = ttk.Frame(page)
        buttons.grid(row=2, column=0, sticky="w", pady=(6, 0))
        ttk.Button(buttons, text="Select all",
                   command=lambda: self._select_all_subs(True)).pack(side="left")
        ttk.Button(buttons, text="Select none",
                   command=lambda: self._select_all_subs(False)).pack(side="left", padx=8)
        self.sub_count = ttk.Label(buttons, style="Hint.TLabel")
        self.sub_count.pack(side="left", padx=(8, 0))

        ttk.Label(page, text="Cost view", font=self.font_bold).grid(
            row=3, column=0, sticky="w", pady=(14, 0))
        for i, (label, _) in enumerate(COST_VIEWS):
            ttk.Radiobutton(page, text=label, variable=self.cost_view, value=label).grid(
                row=4 + i, column=0, sticky="w", pady=(2, 0))

        tags = ttk.Frame(page)
        tags.grid(row=6, column=0, sticky="ew", pady=(14, 0))
        tags.columnconfigure(1, weight=1)
        ttk.Label(tags, text="Break costs down by tag", font=self.font_bold).grid(
            row=0, column=0, sticky="w")
        self.tag_box = ttk.Combobox(tags, textvariable=self.tag_key, state="readonly",
                                    width=28, values=[NO_TAG])
        self.tag_box.grid(row=1, column=0, sticky="nw", pady=(4, 0))
        self.tag_status = ttk.Label(tags, style="Hint.TLabel")
        self.tag_status.grid(row=2, column=0, sticky="nw", pady=(4, 0))
        self._hint(tags, "Optional. Adds a Costs by Tag tab.", row=3, column=0, pady=(2, 0))

        ttk.Label(tags, text="Required tags (tag compliance)", font=self.font_bold).grid(
            row=0, column=1, sticky="w", padx=(24, 0))
        req = ttk.Frame(tags)
        req.grid(row=1, column=1, rowspan=3, sticky="nsew", padx=(24, 0), pady=(4, 0))
        req.columnconfigure(0, weight=1)
        self.req_list = tk.Listbox(req, height=4, selectmode="multiple", exportselection=False,
                                   activestyle="none", highlightthickness=0, borderwidth=1,
                                   relief="solid")
        self.req_list.grid(row=0, column=0, sticky="ew")
        req_scroll = ttk.Scrollbar(req, command=self.req_list.yview)
        req_scroll.grid(row=0, column=1, sticky="ns")
        self.req_list.configure(yscrollcommand=req_scroll.set)
        self.req_list.bind("<<ListboxSelect>>", lambda _: self._required_picked())
        self._hint(req, "Adds a Tag Compliance tab: the share of spend carrying each ticked "
                   "tag. Tick none to leave it out.", row=1, column=0, columnspan=2,
                   pady=(2, 0)).configure(wraplength=320)
        return page

    def _required_picked(self):
        self.required_tags = [self.tag_keys[i] for i in self.req_list.curselection()]

    def _fill_required(self):
        self.req_list.delete(0, "end")
        saved = self.required_tags
        chosen = ({t.lower() for t in saved} if saved is not None else COMMON_REQUIRED_TAGS)
        for i, key in enumerate(self.tag_keys):
            self.req_list.insert("end", key)
            if key.lower() in chosen:
                self.req_list.selection_set(i)

    def _chosen_required(self):
        if self.mode.get() != "azure":
            return []
        return [self.tag_keys[i] for i in self.req_list.curselection()]

    def _clear_subs(self):
        rows = self.sub_list.get_children()
        if rows:
            self.sub_list.delete(*rows)

    def _selected_subs(self):
        chosen = set(self.sub_list.selection())
        return [sub for sub in self.subs if sub["id"] in chosen]

    def _subs_picked(self):
        if self._setting_subs:
            return
        chosen = {sub["id"] for sub in self._selected_subs()}
        self.excluded_subs = {sub["id"] for sub in self.subs if sub["id"] not in chosen}
        self.sub_count.configure(text=f"{len(chosen)} of {len(self.subs)} selected")

    def _select_all_subs(self, on):
        rows = self.sub_list.get_children()
        if not rows:
            return
        self._setting_subs = True
        try:
            if on:
                self.sub_list.selection_set(rows)
            else:
                self.sub_list.selection_remove(rows)
        finally:
            self._setting_subs = False
        self._subs_picked()

    def _apply_sub_choice(self):
        rows = self.sub_list.get_children()
        self._setting_subs = True
        try:
            if rows:
                self.sub_list.selection_remove(rows)
            for sub in self.subs:
                if sub["id"] not in self.excluded_subs:
                    self.sub_list.selection_add(sub["id"])
        finally:
            self._setting_subs = False
        self._subs_picked()

    def _cost_type(self):
        return next(value for label, value in COST_VIEWS if label == self.cost_view.get())

    def _chosen_tag(self):
        tag = self.tag_key.get()
        return "" if tag == NO_TAG else tag

    def _page_extras(self, parent):
        page = self._subpage(parent)
        page.rowconfigure(1, weight=1)
        self._hint(page, "Optional. Add anything else you exported - Advisor recommendations, VM "
                   "inventory, reservations, retirements. Each file is recognised from its columns, "
                   "so file names and order don't matter.", row=0, column=0, pady=(0, 8))
        tree = ttk.Treeview(page, columns=("what", "file"), show="headings", height=8)
        tree.heading("what", text="Recognised as")
        tree.heading("file", text="File")
        tree.column("what", width=260, anchor="w")
        tree.column("file", width=320, anchor="w")
        tree.grid(row=1, column=0, sticky="nsew")
        buttons = ttk.Frame(page)
        buttons.grid(row=2, column=0, sticky="w", pady=(8, 0))
        ttk.Button(buttons, text="Add files...", command=self._add_extras).pack(side="left")
        ttk.Button(buttons, text="Remove selected", command=self._remove_extras).pack(side="left", padx=8)
        ttk.Button(buttons, text="Clear all", command=self._clear_extras).pack(side="left")
        self.extras_tree = tree
        return page

    def _add_extras(self):
        paths = filedialog.askopenfilenames(parent=self.root, title="Add exports",
                                            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        for path in paths:
            if path not in self.extra_files:
                self.extra_files.append(path)
        self._refresh_extras()

    def _remove_extras(self):
        chosen = set(self.extras_tree.selection())
        self.extra_files = [p for i, p in enumerate(self.extra_files) if str(i) not in chosen]
        self._refresh_extras()

    def _clear_extras(self):
        self.extra_files = []
        self._refresh_extras()

    def _extras_labels(self):
        uploads = [self.server.UploadedFile(Path(p).name, p) for p in self.extra_files]
        routed, _ = self.server.route_uploads(uploads)
        labels = {}
        for role, group in routed.items():
            for n, upload in enumerate(group):
                text = self.server.ROLE_LABELS.get(role, role)
                if len(group) > 1:
                    text += f" ({n + 1} of {len(group)})"
                labels[upload.path] = text
        return labels

    def _refresh_extras(self):
        tree = self.extras_tree
        tree.delete(*tree.get_children())
        labels = self._extras_labels()
        for i, path in enumerate(self.extra_files):
            what = labels.get(path, "Not recognised or duplicate - ignored")
            tree.insert("", "end", iid=str(i), values=(what, Path(path).name))

    # -- step 4 ----------------------------------------------------------

    def _page_options(self):
        page = self._page()
        from simple_recommendations import CHOOSABLE_TYPES, OTHER_TYPES

        top = ttk.Frame(page)
        top.grid(row=0, column=0, sticky="ew")
        top.columnconfigure(0, weight=1)
        commit = ttk.Checkbutton(top, text="Include Databricks commitments (one-time spend)",
                                 variable=self.include_commitments)
        commit.grid(row=0, column=0, sticky="w")
        self._tip(commit, COMMITMENTS_HELP)
        rows_label = ttk.Label(top, text="Rows in top lists")
        rows_label.grid(row=0, column=1, sticky="e")
        rows = ttk.Spinbox(top, from_=5, to=50, increment=5, width=5, textvariable=self.top_n)
        rows.grid(row=0, column=2, sticky="e", padx=(6, 0))
        self._tip(rows_label, TOP_N_HELP)
        self._tip(rows, TOP_N_HELP)
        self._hint(page, "Databricks commitments are off by default; the excluded total is still "
                   "noted in the report. Top lists are the biggest movers, costliest untagged "
                   "resources and top resources on the executive summary.",
                   row=1, column=0, pady=(2, 12))

        choices = ttk.Frame(page)
        choices.grid(row=2, column=0, sticky="ew", pady=(0, 6))
        choices.columnconfigure(0, weight=1)
        tabs = ttk.LabelFrame(choices, text="Tabs to include", padding=(12, 8))
        tabs.grid(row=0, column=0, sticky="ew")
        self.azure_checks = []
        for i, (key, label, azure_only) in enumerate(REPORT_TABS):
            check = ttk.Checkbutton(tabs, text=label, variable=self.sections[key],
                                    command=self._sections_changed)
            check.grid(row=i % 5, column=i // 5, sticky="w", padx=(0, 18), pady=1)
            self._tip(check, TAB_HELP[key])
            if azure_only:
                self.azure_checks.append(check)

        types = ttk.LabelFrame(choices, text="Commitment recommendations", padding=(12, 8))
        types.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        self.type_checks = []
        names = CHOOSABLE_TYPES + [OTHER_TYPES]
        for i, name in enumerate(names):
            self.rec_types.setdefault(name, tk.BooleanVar(value=True))
            check = ttk.Checkbutton(types, text=name, variable=self.rec_types[name])
            check.grid(row=i // 4, column=i % 4, sticky="w", padx=(0, 18), pady=1)
            self._tip(check, TYPE_HELP[name])
            self.type_checks.append(check)
        self._hint(page, "The cost summary is always included, and a tab with nothing to show is "
                   "left out on its own. Savings plans, waste, Hybrid Benefit, forecast, "
                   "budgets and Advisor score need an Azure pull, so they're greyed out for "
                   "export files.",
                   row=3, column=0, pady=(0, 12))

        sp_label = ttk.Label(page, text="Savings plan file (Azure Inscape only, optional)")
        sp_label.grid(row=4, column=0, sticky="w")
        self._tip(sp_label, SAVINGS_PLAN_FILE_HELP)
        box, self.sp_browse = self._file_row(page, 5, self.sp_file, "Choose the savings plan export",
                                             [("CSV files", "*.csv"), ("All files", "*.*")])
        self.sp_entry = box.winfo_children()[0]
        self._tip(self.sp_entry, SAVINGS_PLAN_FILE_HELP)
        self._tip(self.sp_browse, SAVINGS_PLAN_FILE_HELP)

        formats = ttk.LabelFrame(page, text="Save as", padding=(12, 8))
        formats.grid(row=6, column=0, sticky="ew", pady=(14, 0))
        for i, (key, label, help_text) in enumerate(OUTPUT_FORMATS):
            check = ttk.Checkbutton(formats, text=label, variable=self.outputs[key])
            check.grid(row=0, column=i, sticky="w", padx=(0, 18))
            self._tip(check, help_text)
        save_label = ttk.Label(page, text="Save the report to", font=self.font_bold)
        save_label.grid(row=7, column=0, sticky="w", pady=(14, 0))
        self._tip(save_label, OUTPUT_DIR_HELP)
        out = ttk.Frame(page)
        out.grid(row=8, column=0, sticky="ew", pady=(4, 0))
        out.columnconfigure(0, weight=1)
        save_entry = ttk.Entry(out, textvariable=self.output_dir)
        save_entry.grid(row=0, column=0, sticky="ew")
        self._tip(save_entry, OUTPUT_DIR_HELP)

        def choose():
            path = filedialog.askdirectory(parent=self.root, initialdir=self.output_dir.get())
            if path:
                self.output_dir.set(path)
        choose_btn = ttk.Button(out, text="Choose...", command=choose)
        choose_btn.grid(row=0, column=1, padx=(8, 0))
        self._tip(choose_btn, OUTPUT_DIR_HELP)
        self._sections_changed()
        return page

    def _sections_changed(self):
        state = "normal" if self.sections["recommendations"].get() else "disabled"
        for check in self.type_checks:
            check.configure(state=state)

    def _chosen_outputs(self):
        return [key for key, _label, _help in OUTPUT_FORMATS if self.outputs[key].get()]

    def _reveal_target(self):
        for key, _label, _help in OUTPUT_FORMATS:
            path = self.last_files.get(key)
            if path:
                return path
        return self.output_dir.get()

    def _chosen_sections(self):
        azure = self.mode.get() == "azure"
        chosen = [key for key, _, azure_only in REPORT_TABS
                  if self.sections[key].get() and (azure or not azure_only)]
        if azure and self._chosen_tag():
            chosen.append("tags")
        if azure and self._chosen_required():
            chosen.append("tag_compliance")
        return chosen

    def _top_n_value(self):
        try:
            return min(max(int(self.top_n.get()), 1), 100)
        except ValueError:
            return TOP_N_DEFAULT

    def _excluded_types(self):
        return [name for name, var in self.rec_types.items() if not var.get()]

    # -- step 5 ----------------------------------------------------------

    def _page_review(self):
        page = self._page()
        self.review_page = page
        page.rowconfigure(2, weight=1)
        self.summary = ttk.Label(page, justify="left", wraplength=580)
        self.summary.grid(row=0, column=0, sticky="w")
        self.progress = ttk.Progressbar(page, mode="indeterminate")
        self.progress.grid(row=1, column=0, sticky="ew", pady=(12, 8))
        self.sub_run_frame = ttk.Frame(page)
        self.sub_run_frame.grid(row=2, column=0, sticky="nsew", pady=(0, 8))
        self.sub_run_frame.columnconfigure(0, weight=1)
        self.sub_run_frame.rowconfigure(2, weight=1)
        head = ttk.Frame(self.sub_run_frame)
        head.grid(row=0, column=0, sticky="ew")
        ttk.Label(head, text="Subscriptions", font=self.font_bold).pack(side="left")
        self.sub_run_count = ttk.Label(head, style="Hint.TLabel")
        self.sub_run_count.pack(side="left", padx=(10, 0))
        legend = "   ".join(
            f"{STATUS_ICON[state]} {word}" for state, word in (
                ("waiting", "waiting"), ("querying", "querying"), ("reading", "reading"),
                ("retry", "retry"), ("done", "done"), ("skipped", "skipped"),
                ("na", "not queried")))
        ttk.Label(self.sub_run_frame, text=legend, style="Hint.TLabel").grid(
            row=1, column=0, sticky="w", pady=(2, 0))
        run_box = ttk.Frame(self.sub_run_frame)
        run_box.grid(row=2, column=0, sticky="nsew", pady=(4, 0))
        run_box.columnconfigure(0, weight=1)
        run_box.rowconfigure(0, weight=1)
        self.font_icon = self.font_hint.copy()
        self.font_icon.configure(size=self.font_hint.cget("size") + 6)
        self.sub_canvas = tk.Canvas(run_box, height=160, background="#F7F8FA",
                                    highlightthickness=1, highlightbackground="#D5DDE3")
        self.sub_canvas.grid(row=0, column=0, sticky="nsew")
        self.status_table = tk.Frame(self.sub_canvas, background="#F7F8FA")
        self._table_window = self.sub_canvas.create_window((0, 0), window=self.status_table, anchor="nw")
        self.status_table.bind("<Configure>", lambda _e: self._fit_status_table())
        yscroll = ttk.Scrollbar(run_box, command=self.sub_canvas.yview)
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll = ttk.Scrollbar(run_box, orient="horizontal", command=self.sub_canvas.xview)
        xscroll.grid(row=1, column=0, sticky="ew")
        self.sub_canvas.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        self._run_rows = {}
        self._plan = []
        self._sub_progress = {}
        self._status_cells = {}
        self._status_headers = {}
        self.sub_run_frame.grid_remove()
        self._console_open = False
        self.console_toggle = ttk.Button(page, text="Show console", command=self._toggle_console)
        self.console_toggle.grid(row=3, column=0, sticky="w", pady=(0, 4))
        self.log_box = ttk.Frame(page)
        self.log_box.grid(row=4, column=0, sticky="nsew")
        self.log_box.columnconfigure(0, weight=1)
        self.log_box.rowconfigure(0, weight=1)
        self.log = tk.Text(self.log_box, height=6, wrap="word", state="disabled", relief="solid",
                           borderwidth=1, font=self.font_hint, background="#F7F8FA",
                           foreground="#1A2332")
        self.log.grid(row=0, column=0, sticky="nsew")
        bold = self.font_hint.copy()
        bold.configure(weight="bold")
        for name, color in console_log.WIDGET_COLORS.items():
            # Success, timeouts, and errors are bold so they stand out from
            # the quieter "still working" lines.
            self.log.tag_configure(name, foreground=color,
                                   font=bold if name in ("ok", "wait", "error") else self.font_hint)
        scroll = ttk.Scrollbar(self.log_box, command=self.log.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        self.log.configure(yscrollcommand=scroll.set)
        self.log_box.grid_remove()
        page.rowconfigure(4, weight=0)
        self.done_bar = ttk.Frame(page)
        self.done_bar.grid(row=5, column=0, sticky="w", pady=(10, 0))
        self.open_btns = {}
        open_labels = {"xlsx": "Open workbook", "web": "Open web review",
                       "pdf": "Open PDF", "pptx": "Open PowerPoint"}
        for key, _label, _help in OUTPUT_FORMATS:
            button = ttk.Button(
                self.done_bar, text=open_labels[key],
                command=lambda k=key: _open_path(self.last_files.get(k)))
            self.open_btns[key] = button
        self.folder_btn = ttk.Button(self.done_bar, text="Show in folder",
                                     command=lambda: _open_path(self._reveal_target(), reveal=True))
        self.folder_btn.pack(side="left", padx=(0, 8))
        ttk.Button(self.done_bar, text="Start another report",
                   command=self._restart).pack(side="left")
        self.done_bar.grid_remove()
        return page

    def _review_text(self):
        lines = [f"Customer:  {self.customer.get().strip()}"]
        azure = self.mode.get() == "azure"
        if azure:
            access = " through Lighthouse" if self.via_lighthouse.get() else ""
            lines.append(f"Cost data:  Azure tenant {self.tenant.get().strip()}{access}, "
                         f"{self.start_month.get()} to {self.end_month.get()} "
                         f"({len(self._selected_subs())} of {len(self.subs)} subscriptions)")
            lines.append("Cost view:  " + self.cost_view.get().split(" - ")[0])
            if self._chosen_tag():
                lines.append(f"Costs by tag:  {self._chosen_tag()}")
            if self._chosen_required():
                lines.append("Required tags:  " + ", ".join(self._chosen_required()))
        else:
            lines.append(f"Cost data:  {Path(self.cost_file.get()).name}  "
                         f"({self.detected.get().replace('Will be read as: ', '')})")
            labels = self._extras_labels()
            used = [f"{Path(p).name} - {labels[p]}" for p in self.extra_files if p in labels]
            lines.append("Extra files:  " + ("\n    " + "\n    ".join(used) if used else "none"))
        if self.include_commitments.get():
            lines.append("Databricks commitments: included")
        chosen = set(self._chosen_sections())
        left_out = [label for key, label, azure_only in REPORT_TABS
                    if key not in chosen and (azure or not azure_only)]
        if "recommendations" in chosen:
            left_out += self._excluded_types()
        if left_out:
            lines.append("Leaving out:  " + ", ".join(left_out))
        lines.append(f"Top lists:  {self._top_n_value()} rows")
        labels = [label for key, label, _help in OUTPUT_FORMATS if key in self._chosen_outputs()]
        lines.append("Save as:  " + ", ".join(labels))
        lines.append(f"Save to:  {self.output_dir.get()}")
        return "\n".join(lines)

    def _queue_sub_status(self, name, state, detail="", step=""):
        """Called from the Azure worker threads. The window updates on the UI thread."""
        self.events.put(("sub", self._run_id, name, state, detail or "", step or ""))

    def _fit_status_table(self):
        self.sub_canvas.configure(scrollregion=self.sub_canvas.bbox("all"))

    def _fill_run_subs(self):
        """List the subscriptions this run will query, each one waiting."""
        self._run_rows = {}
        self._plan = []
        self._sub_progress = {}
        self._status_names = []
        if self.mode.get() != "azure":
            self.sub_run_frame.grid_remove()
            self.sub_run_count.configure(text="")
            self._rebuild_status_table()
            return
        self.sub_run_frame.grid()
        seen = set()
        for sub in self._selected_subs():
            self._run_rows.setdefault(sub["name"], []).append(sub["id"])
            if sub["name"] not in seen:
                seen.add(sub["name"])
                self._status_names.append(sub["name"])
            self._sub_progress[sub["name"]] = {}
        self._rebuild_status_table()
        self._refresh_sub_run_count()

    def _cell_state(self, name, step):
        if step["scope"] == "run":
            return step.get("state") or "waiting", step.get("detail") or ""
        info = (self._sub_progress.get(name) or {}).get(step["label"]) or {
            "state": "waiting", "detail": ""}
        return info["state"], info["detail"]

    def _run_steps(self):
        """Every part of the pull. Per-subscription parts are rolled up across subscriptions."""
        rolled = []
        for step in self._plan:
            if step["scope"] == "run":
                rolled.append(step)
                continue
            raw = [(self._sub_progress.get(name) or {}).get(
                step["label"], {}).get("state", "waiting") for name in self._status_names]
            states = [state for state in raw if state != "na"]
            if raw and not states:
                summary = "na"
            elif not states or all(state == "waiting" for state in states):
                summary = "waiting"
            elif any(state == "retry" for state in states) and not any(
                    state in ("querying", "reading") for state in states):
                summary = "retry"
            elif any(state in ("querying", "reading", "retry") for state in states):
                summary = "querying"
            elif all(state == "skipped" for state in states):
                summary = "skipped"
            elif all(state in ("done", "skipped") for state in states):
                summary = "done"
            else:
                summary = "waiting"
            rolled.append({"label": step["label"], "scope": "sub", "state": summary, "detail": ""})
        return rolled

    def _rebuild_status_table(self):
        for child in self.status_table.winfo_children():
            child.destroy()
        self._status_cells = {}
        self._status_headers = {}
        columns = self._plan or [{"label": "Status", "scope": "sub", "state": "waiting", "detail": ""}]
        name_head = tk.Label(self.status_table, text="Subscription", anchor="w",
                             font=self.font_bold, background="#E7EEF2", foreground="#1A2332",
                             padx=10, pady=6)
        name_head.grid(row=0, column=0, sticky="nsew")
        for col, step in enumerate(columns, start=1):
            header = tk.Label(self.status_table, text=step["label"], anchor="center",
                              font=self.font_bold, background="#E7EEF2", foreground="#1A2332",
                              padx=8, pady=6)
            header.grid(row=0, column=col, sticky="nsew")
            self._status_headers[step["label"]] = header
            self.status_table.columnconfigure(col, minsize=88)
        self.status_table.columnconfigure(0, minsize=180)
        for row, name in enumerate(getattr(self, "_status_names", []), start=1):
            stripe = "#F7F8FA" if row % 2 else "#FFFFFF"
            name_cell = tk.Label(self.status_table, text=name, anchor="w", font=self.font_hint,
                                 background=stripe, foreground="#1A2332", padx=10, pady=4)
            name_cell.grid(row=row, column=0, sticky="nsew")
            for col, step in enumerate(columns, start=1):
                cell = tk.Label(self.status_table, text=STATUS_ICON["waiting"], anchor="center",
                                font=self.font_icon, background=STATUS_BG["waiting"],
                                foreground=SUB_STATUS_COLORS["waiting"], width=3, padx=6, pady=2)
                cell.grid(row=row, column=col, sticky="nsew", padx=1, pady=1)
                cell._tip = _HoverTip(cell, "Waiting", self.font_hint)
                self._status_cells[(name, step["label"])] = cell
                self._paint_cell(name, step)
        self.status_table.update_idletasks()
        self._fit_status_table()

    def _paint_cell(self, name, step):
        cell = self._status_cells.get((name, step["label"]))
        if cell is None:
            return
        state, detail = self._cell_state(name, step)
        look = state if state in STATUS_ICON else "waiting"
        cell.configure(text=STATUS_ICON[look], foreground=SUB_STATUS_COLORS.get(look, "#6B7785"),
                       background=STATUS_BG.get(look, "#F4F6F8"))
        note = step_status_note(look, "" if detail == step["label"] else detail)
        tip = getattr(cell, "_tip", None)
        if tip is not None:
            tip.text = f"{step['label']}: {note}"

    def _paint_column(self, label):
        step = next((item for item in self._plan if item["label"] == label), None)
        if step is None:
            return
        for name in self._status_names:
            self._paint_cell(name, step)
        header = self._status_headers.get(label)
        if header is None:
            return
        summary = next((item["state"] for item in self._run_steps() if item["label"] == label), "waiting")
        header.configure(foreground=SUB_STATUS_COLORS.get(summary, "#1A2332"))

    def _set_run_plan(self, encoded):
        plan = []
        for line in (encoded or "").splitlines():
            label, _, scope = line.partition("\t")
            if label and scope in ("sub", "run"):
                plan.append({"label": label, "scope": scope, "state": "waiting", "detail": ""})
        self._plan = plan
        for name in self._status_names:
            self._sub_progress[name] = {
                step["label"]: {"state": "waiting", "detail": ""}
                for step in plan if step["scope"] == "sub"}
        self._rebuild_status_table()
        self._refresh_sub_run_count()

    def _apply_sub_status(self, name, state, detail, step=""):
        if state == "plan":
            self._set_run_plan(detail)
            return
        if not name:
            for item in self._plan:
                if item["scope"] == "run" and item["label"] == step:
                    item["state"] = state if state in SUB_STATUS_COLORS else "waiting"
                    item["detail"] = detail
            self._paint_column(step)
            self._refresh_sub_run_count()
            return
        progress = self._sub_progress.get(name)
        if not progress or step not in progress:
            return
        if state != "na" and state not in SUB_STATUS_COLORS:
            return
        progress[step]["state"] = state
        progress[step]["detail"] = detail
        self._paint_column(step)
        self._refresh_sub_run_count()

    def _refresh_sub_run_count(self):
        steps = self._run_steps()
        if not steps:
            total = len(getattr(self, "_status_names", []))
            self.sub_run_count.configure(text=f"{total} selected" if total else "")
            return
        finished = sum(1 for step in steps if step["state"] in ("done", "skipped", "na"))
        self.sub_run_count.configure(text=f"{finished} of {len(steps)} parts finished")

    def _toggle_console(self):
        self._console_open = not self._console_open
        if self._console_open:
            self.log_box.grid()
            self.review_page.rowconfigure(4, weight=1)
            self.console_toggle.configure(text="Hide console")
            self.log.see("end")
        else:
            self.log_box.grid_remove()
            self.review_page.rowconfigure(4, weight=0)
            self.console_toggle.configure(text="Show console")

    def _log(self, text):
        self.log.configure(state="normal")
        category = console_log.kind(text)
        if category == "info":
            self.log.insert("end", text + "\n")
        else:
            self.log.insert("end", text + "\n", category)
        self.log.see("end")
        self.log.configure(state="disabled")

    # -- navigation ------------------------------------------------------

    def _show(self, index):
        self.step = index
        for i, page in enumerate(self.pages):
            if i == index:
                page.grid()
            else:
                page.grid_remove()
        self._paint_sidebar()
        subtitles = [
            "Who is this report for?",
            "Where should the cost data come from?",
            "Choose the subscriptions, cost view and tag breakdown."
            if self.mode.get() == "azure" else
            "Add Advisor, VM, reservation and retirement exports.",
            "Fine-tune the report and choose where to save it.",
            "Check the details, then generate the report.",
        ]
        self.title.configure(text=self._step_name(index))
        self.subtitle.configure(text=f"Step {index + 1} of {len(STEPS)}  -  {subtitles[index]}")
        self.error.configure(text="")
        self.back_btn.configure(state="normal" if index > 0 and not self.busy else "disabled")
        last = index == len(STEPS) - 1
        self.next_btn.configure(text="Generate report" if last else "Next  >",
                                state="disabled" if self.busy else "normal")
        self._show_cancel(self.busy)
        if index == 0:
            self.customer_entry.focus_set()
        if index == EXTRAS_STEP and self.mode.get() == "file":
            self._refresh_extras()
        if last:
            self.summary.configure(text=self._review_text())
            # A finished run stays on screen. The table is rebuilt when a new
            # report starts, not when this page is shown again.
            if not self.busy and not self._hold_status:
                self._fill_run_subs()

    def _validate(self, index):
        if index == 0 and not self.customer.get().strip():
            return "Enter the customer name."
        if index == 1 and self.mode.get() == "file":
            path = self.cost_file.get().strip()
            if not path:
                return "Choose the cost export file."
            if not Path(path).is_file():
                return "That cost file can't be found."
        if index == 1 and self.mode.get() == "azure":
            tenant = self.tenant.get().strip()
            try:
                self.api.normalise_tenant(tenant)
            except ValueError as exc:
                return str(exc)
            if self.connected_tenant != tenant or self.connected_lighthouse != self.via_lighthouse.get():
                return "Click Connect to sign in for this tenant and access first."
            start, end = self._month_value(self.start_month.get()), self._month_value(self.end_month.get())
            if start > end:
                return "The From month must be on or before the To month."
        if index == EXTRAS_STEP and self.mode.get() == "azure" and not self._selected_subs():
            return "Select at least one subscription."
        if index == 3:
            sp = self.sp_file.get().strip()
            if sp and self.mode.get() == "file" and not Path(sp).is_file():
                return "That savings plan file can't be found."
            if not self._chosen_outputs():
                return "Choose at least one file to save: Excel, web, PDF, or PowerPoint."
            if not Path(self.output_dir.get()).is_dir():
                return "Choose a folder that exists to save the report in."
        return None

    def _next(self):
        problem = self._validate(self.step)
        if problem:
            self.error.configure(text=problem)
            return
        if self.step == len(STEPS) - 1:
            self._generate()
            return
        self._show(self.step + 1)

    def _back(self):
        if self.step > 0 and not self.busy:
            self._show(self.step - 1)

    def _restart(self):
        self._hold_status = False
        self.customer.set("")
        self.cost_file.set("")
        self.sp_file.set("")
        self.extra_files = []
        self.last_files = {}
        for button in self.open_btns.values():
            button.pack_forget()
        self.done_bar.grid_remove()
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        self._show(0)

    def _close(self):
        if self.busy and not messagebox.askyesno(
                "Cloud TAM Cadence Report", "A report is still being generated. Quit anyway?",
                parent=self.root):
            return
        self.root.destroy()

    # -- generation ------------------------------------------------------

    def _show_cancel(self, show):
        """Cancel sits between Back and Generate, and only while a report is running."""
        if show:
            if not self.cancel_btn.winfo_ismapped():
                self.back_btn.pack_forget()
                self.cancel_btn.pack(side="right", padx=(0, 8))
                self.back_btn.pack(side="right", padx=(0, 8))
        else:
            self.cancel_btn.pack_forget()
            self.cancel_btn.configure(state="normal", text="Cancel")

    def _cancel(self):
        if not self.busy or self.cancel_event is None or self.cancel_event.is_set():
            return
        self.cancel_event.set()
        self.api.abort(self.cancel_event)
        self.cancel_btn.configure(state="disabled", text="Cancelling...")
        self._log("Cancelling. The Azure call already in progress stops as soon as it can, "
                  "and nothing is saved.")

    def _generate(self):
        self.busy = True
        self._hold_status = True
        self._run_id += 1
        self.cancel_event = threading.Event()
        self.done_bar.grid_remove()
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        self._show(self.step)
        self._fill_run_subs()
        self.progress.start(12)
        self._log("Pulling costs from Azure. Large tenants take a while; a status line "
                  "is written every 30 seconds while a step is still running."
                  if self.mode.get() == "azure" else
                  "Generating the report. A status line is written as each step starts.")
        params = {
            "mode": self.mode.get(),
            "customer": self.customer.get().strip(),
            "cost_file": self.cost_file.get().strip(),
            "cloud_source": self._source_value(),
            "tenant": self.tenant.get().strip(),
            "via_lighthouse": self.via_lighthouse.get(),
            "start": "%04d-%02d" % self._month_value(self.start_month.get()),
            "end": "%04d-%02d" % self._month_value(self.end_month.get()),
            "extras": list(self.extra_files) if self.mode.get() == "file" else [],
            "sp_file": self.sp_file.get().strip(),
            "include_commitments": self.include_commitments.get(),
            "sections": self._chosen_sections(),
            "exclude_types": self._excluded_types(),
            "output_dir": self.output_dir.get(),
            # None means every subscription, so ones added later are picked up too.
            "subscription_ids": ([sub["id"] for sub in self._selected_subs()]
                                 if self.mode.get() == "azure" and self.excluded_subs else None),
            "cost_type": self._cost_type(),
            "tag_key": self._chosen_tag(),
            "required_tags": self._chosen_required(),
            "top_n": self._top_n_value(),
            "outputs": self._chosen_outputs(),
        }
        self.saved_params = params
        threading.Thread(target=self._build, args=(params, self._run_id), daemon=True).start()

    def _build(self, p, run):
        tmp = Path(tempfile.mkdtemp(prefix="tamwizard_"))
        started = time.monotonic()
        log = logging.getLogger("dashboard")

        def took(prefix):
            log.info("  %s %s.", prefix, self.api.format_duration(time.monotonic() - started))

        try:
            files, staged = {}, 0

            def stage(field, path):
                # build_report moves the cost file, so hand it a copy.
                nonlocal staged
                folder = tmp / "in" / str(staged)
                staged += 1
                folder.mkdir(parents=True)
                dest = folder / Path(path).name
                shutil.copy2(path, dest)
                files.setdefault(field, []).append(self.server.UploadedFile(Path(path).name, str(dest)))

            form = {"customer_name": p["customer"], "top_n": str(p["top_n"]),
                    "include_commitments": "true" if p["include_commitments"] else "false",
                    "outputs": ",".join(p["outputs"])}
            form["sections"] = ",".join(p["sections"])
            if p["exclude_types"]:
                form["exclude_types"] = ",".join(p["exclude_types"])
            if p["mode"] == "azure":
                form.update(tenant_id=p["tenant"], start_month=p["start"], end_month=p["end"],
                            cost_type=p["cost_type"], tag_key=p["tag_key"],
                            required_tags=",".join(p["required_tags"]),
                            lighthouse="true" if p["via_lighthouse"] else "false")
                if p["subscription_ids"] is not None:
                    form["subscription_ids"] = ",".join(p["subscription_ids"])
                builder = self.server.build_report_from_azure
            else:
                stage("resources_file", p["cost_file"])
                form["cloud_source"] = p["cloud_source"]
                if p["sp_file"]:
                    stage("savingsplan_file", p["sp_file"])
                builder = self.server.build_report
            for path in p["extras"]:
                stage("extra_files", path)
            work = tmp / "work"
            work.mkdir()
            with redirect_stdout(_QueueWriter(self.events)):
                extra = {"on_status": self._queue_sub_status} if p["mode"] == "azure" else {}
                name, payload, notes, extras = builder(
                    form, files, work, cancel=self.cancel_event, **extra)
            if self.cancel_event.is_set():
                took("Cancelled after")
                self.events.put(("cancelled", run))
                return
            saved = {}
            if "xlsx" in p["outputs"] and payload:
                out = _unique_path(p["output_dir"], name)
                log.info("  Saving the workbook...")
                out.write_bytes(payload)
                saved["xlsx"] = out
            for kind, extra_name, extra_payload in extras or []:
                if kind not in p["outputs"] or not extra_payload:
                    continue
                target = _unique_path(p["output_dir"], extra_name)
                target.write_bytes(extra_payload)
                saved[kind] = target
            if self.cancel_event.is_set():
                for path in saved.values():
                    path.unlink(missing_ok=True)
                took("Cancelled after")
                self.events.put(("cancelled", run))
                return
            took("Finished in")
            self.events.put(("done", run, saved, notes))
        except self.api.Cancelled:
            took("Cancelled after")
            self.events.put(("cancelled", run))
        except ValueError as exc:
            if self.cancel_event.is_set():
                took("Cancelled after")
                self.events.put(("cancelled", run))
            else:
                took("Stopped after")
                self.events.put(("failed", run, str(exc)))
        except Exception as exc:
            if self.cancel_event.is_set():
                took("Cancelled after")
                self.events.put(("cancelled", run))
                return
            took("Stopped after")
            self.events.put(("log", traceback.format_exc()))
            self.events.put(("failed", run, f"The report could not be generated: {exc}"))
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def _poll(self):
        try:
            while True:
                event = self.events.get_nowait()
                kind = event[0]
                if kind == "log":
                    if hasattr(self, "log"):
                        self._log(event[1])
                elif kind == "sub" and event[1] == self._run_id:
                    self._apply_sub_status(event[2], event[3], event[4],
                                           event[5] if len(event) > 5 else "")
                elif kind == "connected":
                    self._on_connected(*event[1:])
                elif kind == "tag_keys":
                    self._on_tag_keys(*event[1:])
                elif kind == "connect_failed":
                    self.connect_btn.configure(state="normal")
                    self._set_connect_status(event[1], "error")
                elif kind == "done" and event[1] == self._run_id:
                    saved = event[2]
                    if self.cancel_event is not None and self.cancel_event.is_set():
                        for path in (saved.values() if isinstance(saved, dict) else [saved]):
                            if path:
                                Path(path).unlink(missing_ok=True)
                        self._on_cancelled()
                    else:
                        self._on_done(saved, event[3] if len(event) > 3 else None)
                elif kind == "cancelled" and event[1] == self._run_id:
                    self._on_cancelled()
                elif kind == "failed" and event[1] == self._run_id:
                    self._on_failed(event[2])
        except queue.Empty:
            pass
        self.root.after(100, self._poll)

    def _on_connected(self, tenant, subs, via_lighthouse=False):
        self.connect_btn.configure(state="normal")
        if tenant != self.tenant.get().strip() or via_lighthouse != self.via_lighthouse.get():
            return
        self.subs = subs
        self._clear_subs()
        for sub in subs:
            state = "" if sub.get("state") in ("", "Enabled") else f" ({sub['state']})"
            self.sub_list.insert("", "end", iid=sub["id"],
                                 values=(sub["name"] + state, sub["id"], sub.get("type") or ""))
        self._apply_sub_choice()
        if subs:
            self.connected_tenant = tenant
            self.connected_lighthouse = via_lighthouse
            self.tag_status.configure(text="Loading tags...")
            if via_lighthouse:
                self._set_connect_status(
                    f"Connected through Lighthouse - {len(subs)} delegated subscription"
                    f"{'' if len(subs) == 1 else 's'}. You choose which to include "
                    "on the next step.", "ok")
            else:
                self._set_connect_status(f"Connected - {len(subs)} subscription"
                                         f"{'' if len(subs) == 1 else 's'} found. You choose which "
                                         "to include on the next step.", "ok")
        elif via_lighthouse:
            self._set_connect_status("Connected, but no subscriptions are delegated through "
                                     "Lighthouse for this customer. Check the registration.",
                                     "error")
        else:
            self._set_connect_status("Connected, but no subscriptions are visible to your account "
                                     "in this tenant. Check your access.", "error")

    def _on_tag_keys(self, tenant, keys):
        if tenant != self.connected_tenant:
            return
        if keys is None:
            self.tag_status.configure(text="Couldn't list the tags (needs Reader).")
            keys = []
        else:
            self.tag_status.configure(text=f"{len(keys)} tags found." if keys else
                                      "No tags found in this tenant.")
        self.tag_keys = list(keys)
        self._fill_required()
        current = self._chosen_tag()
        if current and current not in keys:
            keys = [current] + keys
        self.tag_box.configure(values=[NO_TAG] + keys)

    def _finish(self):
        self.busy = False
        self.progress.stop()
        self._show(self.step)

    def _on_cancelled(self):
        if not self.busy:
            return
        self._finish()
        self._log("")
        self._log("Cancelled. Nothing was saved.")

    def _on_done(self, saved, notes=None):
        self._finish()
        self.last_files = saved or {}
        for button in self.open_btns.values():
            button.pack_forget()
        for key, _label, _help in OUTPUT_FORMATS:
            if self.last_files.get(key):
                self.open_btns[key].pack(side="left", padx=(0, 8), before=self.folder_btn)
        if self.saved_params:
            self._remember(self.saved_params)
        self._log("")
        names = {"xlsx": "Workbook", "web": "Web review", "pdf": "PDF", "pptx": "PowerPoint"}
        for key, _label, _help in OUTPUT_FORMATS:
            path = self.last_files.get(key)
            if path:
                self._log(f"{names[key]} saved: {path}")
        if notes:
            self._log("")
            self._log("Worth checking:")
            for note in notes:
                self._log(f"  - {note}")
        self.done_bar.grid()
        self.next_btn.configure(state="disabled")

    def _on_failed(self, message):
        self._finish()
        self._log("")
        self._log("Stopped: " + message)
        messagebox.showerror("Cloud TAM Cadence Report", message, parent=self.root)


def _set_dock_icon(path):
    """Replace the Python rocket in the macOS Dock. Needs no extra packages."""
    try:
        import ctypes
        from ctypes import c_void_p, c_char_p
        lib = ctypes.cdll.LoadLibrary("/usr/lib/libobjc.dylib")
        lib.objc_getClass.restype = c_void_p
        lib.objc_getClass.argtypes = [c_char_p]
        lib.sel_registerName.restype = c_void_p
        lib.sel_registerName.argtypes = [c_char_p]
        send = lib.objc_msgSend
        send.restype = c_void_p

        def msg(obj, sel, *args, types=()):
            send.argtypes = [c_void_p, c_void_p, *types]
            return send(obj, lib.sel_registerName(sel), *args)

        app = msg(lib.objc_getClass(b"NSApplication"), b"sharedApplication")
        text = msg(lib.objc_getClass(b"NSString"), b"stringWithUTF8String:",
                   str(path).encode(), types=(c_char_p,))
        image = msg(msg(lib.objc_getClass(b"NSImage"), b"alloc"),
                    b"initByReferencingFile:", text, types=(c_void_p,))
        msg(app, b"setApplicationIconImage:", image, types=(c_void_p,))
    except Exception:
        pass


def _set_window_icon(root):
    if not APP_ICON.is_file():
        return
    try:
        image = tk.PhotoImage(file=str(APP_ICON))
        root.iconphoto(True, image)
        root._app_icon = image  # Tk drops the icon if nothing else holds it
    except tk.TclError:
        image = None
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
                "CDW.CloudTAM.Report")
        except Exception:
            pass
    elif sys.platform == "darwin":
        _set_dock_icon(APP_ICON)


def main():
    _enable_windows_dpi()
    root = tk.Tk()
    _set_window_icon(root)
    root.withdraw()
    if not _ensure_packages(root):
        root.destroy()
        return
    try:
        import server
    except Exception as exc:
        messagebox.showerror("Cloud TAM Cadence Report",
                             f"The report files next to wizard.py couldn't be loaded:\n\n{exc}")
        root.destroy()
        return
    Wizard(root, server)
    root.deiconify()
    root.lift()
    root.mainloop()


if __name__ == "__main__":
    main()
