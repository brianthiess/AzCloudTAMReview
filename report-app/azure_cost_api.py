"""azure_cost_api.py - pull cost, Advisor, VM, reservation and retirement data
straight from a customer's Azure tenant and write the same CSV shapes the
upload flow already consumes.

Sign-in is the Azure CLI: the partner account signs in to its own tenant, then
a token is requested for the customer tenant. Logging in directly to the
customer tenant makes Windows treat the partner as a guest and drop the CSP
access. Nothing secret is stored here. Costs are read at each subscription's
Cost Management scope. In a
CSP customer tenant those are pay-as-you-go retail rates - the figures the
customer sees in their own portal, not the partner's invoiced price.

Standard library only, like the rest of the app.
"""
import csv, http.client, json, logging, re, shutil, socket, subprocess, sys, threading, time
import urllib.error, urllib.parse, urllib.request
from collections import Counter, defaultdict
from concurrent.futures import CancelledError, ThreadPoolExecutor, as_completed
from datetime import date
from pathlib import Path

ARM = "https://management.azure.com"
PARTNER_CENTER = "https://api.partnercenter.microsoft.com"
COST_API_VERSION = "2023-11-01"
ADVISOR_API_VERSION = "2023-01-01"
# Metadata retirementDate filters need this version. The recommendations list does not.
ADVISOR_METADATA_API_VERSION = "2025-01-01"
SUBSCRIPTIONS_API_VERSION = "2022-12-01"
RESOURCE_GRAPH_API_VERSION = "2022-10-01"
RESERVATIONS_API_VERSION = "2022-11-01"
BUDGETS_API_VERSION = "2023-05-01"
SAVINGS_PLANS_API_VERSION = "2022-11-01"
UNTAGGED = "(untagged)"
# Cost Management throttles per tenant; more parallelism only buys 429s.
MAX_WORKERS = 4
# How often to say a long step is still running, so a quiet pull doesn't look stuck.
PROGRESS_EVERY = 30
# Log again while a cost query is streaming, once this many rows have arrived.
COST_PROGRESS_ROWS = 50_000
MAX_RETRIES = 6
# The Query API rejects custom periods longer than a year.
MAX_MONTHS_PER_QUERY = 12
MAX_MONTHS_TOTAL = 37
ACTIVE_SUB_STATES = {"enabled", "pastdue", "warned"}

OTHER_PURCHASES = "Marketplace & Other Purchases"
RESOURCE_COLUMNS = ["Subscription name", "Resource group name", "Resource", "Service category"]
ADVISOR_COLUMNS = ["Category", "Business Impact", "Recommendation", "Subscription ID",
                   "Subscription Name", "Resource Group", "Resource Type", "Resource Name",
                   "Sku", "Region", "Recommended Quantity", "Term", "Look-back period",
                   "Potential Annual Cost Savings", "Potential Cost Savings Currency"]
VM_ADVISOR_COLUMNS = ["Recommendation", "Subscription Name", "Sku", "Region",
                      "Recommended Quantity", "Potential Annual Cost Savings",
                      "Potential Cost Savings Currency"]
VM_COLUMNS = ["NAME", "SUBSCRIPTION", "RESOURCE GROUP", "LOCATION", "STATUS",
              "OPERATING SYSTEM", "SIZE"]
EXISTING_RI_COLUMNS = ["Name", "Type", "Product name", "Region", "Quantity", "Status",
                       "Utilization % 30 Day", "Expiration date"]
RETIREMENT_COLUMNS = ["Service Name", "Retiring Feature", "Retirement Date", "# Resources",
                      "Actions"]
RETIREMENT_DETAIL_COLUMNS = ["Type", "Retiring Feature", "Retirement Date", "Subscription Name",
                             "Resource Group", "Location", "Resource Name", "Action"]
WASTE_COLUMNS = ["Category", "Resource Name", "Subscription", "Resource Group", "Location",
                 "SKU / Size", "Detail", "Last month cost", "Resource ID"]
AHB_COLUMNS = ["Resource type", "Name", "Subscription", "Resource Group", "Location",
               "Size / SKU", "License setting", "Hybrid Benefit"]
FORECAST_COLUMNS = ["Month", "Actual", "Forecast", "Projected total"]
BUDGET_COLUMNS = ["Subscription", "Budget", "Period", "Amount", "Current spend", "Used %",
                  "Forecast spend", "Forecast %", "Start", "End", "Currency"]
SAVINGS_PLAN_COLUMNS = ["Name", "Term", "Hourly commitment", "Currency", "Scope", "Status",
                        "Utilization % 7 Day", "Utilization % 30 Day", "Start date",
                        "Expiration date"]
ADVISOR_SCORE_COLUMNS = ["Subscription", "Category", "Score", "Potential increase",
                         "Impacted resources", "Consumption units", "Refreshed"]
ADVISOR_SCORE_HISTORY_COLUMNS = ["Subscription", "Category", "Date", "Score"]
TAG_COMPLIANCE_COLUMNS = ["Resource", "Subscription", "Resource Group", "Resource type",
                          "Period cost"]

log = logging.getLogger("dashboard")


def format_duration(seconds):
    """1h 2m 3s, 2m 3s, or 3s. Used for step times and the final total."""
    seconds = int(max(0, seconds))
    hours, rem = divmod(seconds, 3600)
    minutes, secs = divmod(rem, 60)
    if hours:
        return f"{hours}h {minutes}m {secs}s"
    if minutes:
        return f"{minutes}m {secs}s"
    return f"{secs}s"


class _Progress:
    """Reminds the log that a step is still running.

    phase() names the current step. begin()/end() track which subscriptions
    are in flight. Every PROGRESS_EVERY seconds, if a step is still going,
    a "Still working" line is written.
    """

    def __init__(self, interval=PROGRESS_EVERY):
        self.interval = interval
        self._lock = threading.Lock()
        self._phase = ""
        self._done = 0
        self._total = 0
        self._open = []
        self._since = time.monotonic()
        self._stop = threading.Event()
        self._thread = threading.Thread(target=self._loop, name="azure-progress", daemon=True)

    def __enter__(self):
        self._thread.start()
        return self

    def __exit__(self, *exc):
        self.close()

    def close(self):
        self._stop.set()
        if self._thread.is_alive():
            self._thread.join(timeout=1)

    def phase(self, text, total=0):
        with self._lock:
            self._phase = text
            self._done = 0
            self._total = total
            self._open = []
            self._since = time.monotonic()

    def begin(self, name):
        with self._lock:
            self._open.append(name)

    def end(self, name):
        with self._lock:
            if name in self._open:
                self._open.remove(name)
            self._done += 1

    def status(self):
        with self._lock:
            return time.monotonic() - self._since, self._describe()

    def _describe(self):
        parts = [self._phase] if self._phase else []
        if self._total:
            parts.append(f"{self._done} of {self._total} finished")
        if self._open:
            shown = ", ".join(self._open[:3])
            extra = len(self._open) - 3
            if extra > 0:
                shown += f" and {extra} more"
            parts.append("waiting on " + shown)
        return ", ".join(parts)

    def _loop(self):
        while not self._stop.wait(self.interval):
            elapsed, text = self.status()
            if text:
                log.info("  Still working (%s): %s", format_duration(elapsed), text)

_TENANT_RE = re.compile(
    r"^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$")
_RG_RE = re.compile(r"/resourcegroups/([^/]+)", re.IGNORECASE)
_ARN_RE = re.compile(r"^[A-Za-z0-9]+_(?:RI|SavingsPlan|SP|Plan)_|^[A-Za-z0-9]+_\d{2}-\d{2}-\d{4}")
_RI_TYPE_HINTS = [
    ("virtualmachine", "VirtualMachines"), ("sqlmanagedinstance", "SqlManagedInstance"),
    ("postgres", "PostgreSql"), ("mysql", "MySql"), ("cosmos", "CosmosDb"),
    ("sql", "SqlDatabase"), ("blob", "BlobStorage"), ("storage", "BlobStorage"),
    ("appservice", "AppService"), ("redis", "RedisCache"), ("synapse", "Synapse"),
    ("databricks", "Databricks"), ("fabric", "Fabric"), ("powerbi", "Fabric"),
]


class Cancelled(Exception):
    """The user stopped the pull. Deliberately not an AzureApiError or ValueError,
    so it is never reported as a failed subscription or a failed report."""


class AzureApiError(ValueError):
    """User-facing failure; the server returns the message as-is."""


class NotSignedIn(AzureApiError):
    pass


class ApiHttpError(AzureApiError):
    def __init__(self, status, message):
        super().__init__(message)
        self.status = status


# ---- Azure CLI sign-in ---------------------------------------------------

def normalise_tenant(value):
    # Subscriptions are matched on the tenant GUID, so a domain would find none.
    tenant = (value or "").strip().strip("{}").lower()
    if not _TENANT_RE.match(tenant):
        raise AzureApiError("Enter the customer's tenant ID, a GUID such as "
                            "00000000-0000-0000-0000-000000000000. It's shown on the "
                            "Overview page of Microsoft Entra ID, or in Partner Center "
                            "under the customer's account.")
    return tenant


def _run_az(args, timeout):
    az = shutil.which("az")
    if not az:
        raise AzureApiError("The Azure CLI isn't installed on this computer. Install it from "
                            "https://aka.ms/installazurecliwindows, then restart the generator.")
    try:
        proc = subprocess.run([az, *args, "--only-show-errors", "--output", "json"],
                              capture_output=True, text=True, encoding="utf-8",
                              errors="replace", timeout=timeout,
                              creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except subprocess.TimeoutExpired:
        raise AzureApiError("The Azure CLI didn't respond in time. Try signing in again.")
    return proc.returncode, proc.stdout, proc.stderr


def _last_line(text):
    lines = [l.strip() for l in (text or "").splitlines() if l.strip()]
    return lines[-1] if lines else "no details"


def _use_browser_sign_in():
    """On Windows, az login goes through the account broker by default.

    The broker signs in to the customer tenant as a guest and does not pass the
    CSP partner relationship, so the Microsoft page says the account is a guest
    with no access. The browser flow, which Mac already uses, lets the partner
    account through. The setting is remembered for later Azure CLI use.
    """
    if sys.platform != "win32":
        return
    code, out, _ = _run_az(["config", "get", "core.enable_broker_on_windows"], timeout=30)
    if code == 0 and "false" in (out or "").lower():
        return
    code, _, err = _run_az(["config", "set", "core.enable_broker_on_windows=false"], timeout=30)
    if code != 0:
        log.warning("  Couldn't switch Azure sign-in to the browser (%s).", _last_line(err))
        return
    log.info("  Windows will use the browser for Azure sign-in, so the partner "
             "account can open the customer tenant.")


def _guest_hint(err):
    text = (err or "").lower()
    if any(mark in text for mark in ("guest", "aadsts50020", "aadsts16000",
                                     "does not exist in tenant", "no tenant-identifying")):
        return (" Sign in with the partner account that has access to this customer "
                "(GDAP or Admin Agents), not as a guest inside the customer tenant.")
    return ""


def sign_in(tenant, via_lighthouse=False):
    """Browser sign-in of the partner account. The customer tenant is selected later.

    Logging in with --tenant set to the customer makes Azure treat a CSP partner
    as a guest of that tenant, and the partner access never gets passed across.
    Lighthouse keeps the sign-in in the partner tenant. The customer subscriptions
    are the ones that tenant has been delegated.
    """
    normalise_tenant(tenant)
    _use_browser_sign_in()
    if via_lighthouse:
        log.info("  Opening Azure sign-in. Choose the partner account that holds the "
                 "Lighthouse delegation for this customer.")
    else:
        log.info("  Opening Azure sign-in. Choose your partner account; the customer "
                 "tenant is opened with that account next.")
    code, _, err = _run_az(["login", "--allow-no-subscriptions"], timeout=600)
    if code != 0:
        raise AzureApiError("Azure sign-in didn't complete." + _guest_hint(err)
                            + f" {_last_line(err)}")


class Session:
    """Holds an ARM token and refreshes it through the Azure CLI.

    tenant is always the customer. via_lighthouse asks for the partner account's
    own token instead, because a Lighthouse delegation is visible there and not
    on a token taken inside the customer tenant.
    """

    def __init__(self, tenant, via_lighthouse=False):
        self.tenant = normalise_tenant(tenant)
        self.via_lighthouse = bool(via_lighthouse)
        self.managing_tenant = None
        self.tenant_id = None
        self.cost_column = "Cost"
        self.cost_type = "ActualCost"
        self._token, self._expires = None, 0.0
        self._lock = threading.Lock()

    def token(self):
        with self._lock:
            if self._token and time.time() < self._expires - 300:
                return self._token
            args = ["account", "get-access-token", "--resource", ARM + "/"]
            if self.via_lighthouse:
                if not self.managing_tenant:
                    raise NotSignedIn("No Lighthouse delegation was found for this customer. "
                                      "Click Connect again with the customer's tenant ID.")
                args.extend(["--tenant", self.managing_tenant])
            else:
                args.extend(["--tenant", self.tenant])
            code, out, err = _run_az(args, timeout=120)
            if code != 0:
                if self.via_lighthouse:
                    raise NotSignedIn("Not signed in with the partner account that holds the "
                                      f"Lighthouse delegation ({_last_line(err)}). "
                                      "Click Connect and sign in with that account.")
                raise NotSignedIn(f"Not signed in to tenant {self.tenant} ({_last_line(err)}). "
                                  "Click Connect and sign in with your partner account."
                                  + _guest_hint(err))
            data = json.loads(out)
            self._token = data["accessToken"]
            self.tenant_id = data.get("tenant") or self.tenant
            expires = data.get("expires_on")
            self._expires = float(expires) if expires else time.time() + 600
            return self._token


# ---- HTTP ----------------------------------------------------------------

# Which subscription the current worker is querying, so a 429 names it.
_QUERY = threading.local()


class _query_for:
    """Name the subscription a worker thread is querying, then clear it."""

    def __init__(self, name):
        self.name = name

    def __enter__(self):
        self.previous = getattr(_QUERY, "name", None)
        _QUERY.name = self.name
        _QUERY.retrying = False

    def __exit__(self, *_exc):
        if self.previous is None:
            if hasattr(_QUERY, "name"):
                del _QUERY.name
        else:
            _QUERY.name = self.previous


def _query_kind(url):
    """Short name for an Azure call, taken from its path."""
    path = urllib.parse.urlparse(url or "").path.lower()
    if "/microsoft.costmanagement/query" in path:
        return "cost query"
    if "/microsoft.costmanagement/forecast" in path:
        return "forecast"
    if "/microsoft.advisor/recommendations" in path:
        return "Advisor recommendations"
    if "/microsoft.advisor/advisorscore" in path:
        return "Advisor score"
    if "/microsoft.consumption/budgets" in path:
        return "budgets"
    if "/microsoft.resourcegraph/" in path:
        return "resource query"
    if "/microsoft.capacity/reservations" in path:
        return "reservations"
    if "/microsoft.billingbenefits/savingsplans" in path:
        return "savings plans"
    if path.rstrip("/").endswith("/subscriptions"):
        return "subscription list"
    return ""


def _request_target(url, what=""):
    """'Subscription (cost query)' for a retry line. Either part may be absent."""
    name = getattr(_QUERY, "name", "") or ""
    kind = what or _query_kind(url)
    if name and kind:
        return f"{name} ({kind})"
    return name or kind


def _log_retry(url, what, template, *args):
    target = _request_target(url, what)
    lead = f"{target}: " if target else ""
    log.info("  " + lead + template, *args)


def _emit_status_for(session, name, state, detail="", step=None):
    """Tell the wizard which subscription just changed state. Never fails the pull.

    step is the part of the pull (Costs, Advisor, Forecast, ...). An empty name
    with state "plan" publishes the whole list of parts. An empty name with a
    step updates a part that covers the tenant rather than one subscription.
    """
    fn = getattr(session, "on_status", None)
    if not fn:
        return
    if step is None:
        step = getattr(session, "status_label", "") or ""
    if not name and state != "plan" and not step:
        return
    try:
        fn(name or "", state, detail, step or "")
    except Exception:
        pass


def _emit_status(session, state, detail=""):
    name = getattr(_QUERY, "name", "") or ""
    if name:
        _emit_status_for(session, name, state, detail)


def _pull_steps(active, include_advisor, include_vms, include_existing, include_retirements,
                include_waste, include_hybrid_benefit, include_forecast, include_budgets,
                tag_key, include_savings_plans, include_advisor_score, required_tags):
    """Parts of this pull, in the order they run. scope is sub or run."""
    steps = [("Costs", "sub"), ("Cost file", "run")]
    if include_advisor and active:
        steps.append(("Advisor", "sub"))
    if include_vms and active:
        steps.append(("VMs", "run"))
    if include_existing:
        steps.append(("Reservations", "run"))
    if include_retirements and active:
        steps.append(("Retirements", "run"))
    if include_waste and active:
        steps.append(("Idle resources", "run"))
    if include_hybrid_benefit and active:
        steps.append(("Hybrid Benefit", "run"))
    if include_forecast and active:
        steps.append(("Forecast", "sub"))
    if include_budgets and active:
        steps.append(("Budgets", "sub"))
    if tag_key:
        steps.append(("Tag costs", "sub"))
    if include_savings_plans:
        steps.append(("Savings plans", "run"))
    if include_advisor_score and active:
        steps.append(("Advisor score", "sub"))
    if required_tags and active:
        steps.append(("Tag compliance", "run"))
    return steps


def _announce_plan(session, subs, steps):
    _emit_status_for(session, "", "plan",
                     "\n".join(f"{label}\t{scope}" for label, scope in steps), step="")
    active = {s["name"] for s in subs if (s.get("state") or "").lower() in ACTIVE_SUB_STATES}
    for sub in subs:
        if sub["name"] in active:
            continue
        for label, scope in steps:
            if scope == "sub" and label != "Costs":
                _emit_status_for(session, sub["name"], "na", "", step=label)


class _RunPhase:
    """Mark a tenant-wide part running, then finished or skipped."""

    def __init__(self, session, label):
        self.session, self.label, self.skipped = session, label, False

    def __enter__(self):
        _emit_status_for(self.session, "", "querying", "", step=self.label)
        return self

    def skip(self):
        self.skipped = True

    def __exit__(self, exc_type, *_exc):
        if exc_type is not None:
            return False
        _emit_status_for(self.session, "", "skipped" if self.skipped else "done",
                         "", step=self.label)
        return False


def _status_error(exc):
    text = " ".join(str(exc).split())
    return text if len(text) <= 90 else text[:87] + "..."


def _retry_delay(headers, attempt):
    waits = []
    for name, value in (headers or {}).items():
        lname = name.lower()
        if lname == "retry-after" or lname.endswith("retry-after"):
            try:
                waits.append(float(value))
            except (TypeError, ValueError):
                pass
    return min(max(waits) if waits else 2 ** attempt * 2, 90)


def _error_message(exc):
    try:
        body = json.loads(exc.read().decode("utf-8", "replace"))
        err = body.get("error") or {}
        return f"{err.get('code') or exc.code}: {err.get('message') or exc.reason}"
    except Exception:
        return f"HTTP {exc.code} {exc.reason}"


# Responses currently being read, so Cancel can close them. Keyed by the
# threading.Event handed to pull_tenant.
_OPEN = {}
_OPEN_LOCK = threading.Lock()


def _cancelled(session):
    flag = getattr(session, "cancel", None)
    return flag is not None and flag.is_set()


def _raise_if_cancelled(session):
    if _cancelled(session):
        raise Cancelled("Cancelled.")


def _wait(session, seconds):
    """Sleep, but wake immediately when the pull is cancelled."""
    flag = getattr(session, "cancel", None)
    if flag is not None and flag.wait(timeout=max(seconds, 0)):
        raise Cancelled("Cancelled.")
    if flag is None and seconds > 0:
        time.sleep(seconds)


def _track_sock(session, sock):
    flag = getattr(session, "cancel", None)
    if flag is None or sock is None:
        return
    with _OPEN_LOCK:
        _OPEN.setdefault(id(flag), []).append(sock)


def _opener(session):
    """urlopen, but each connection's socket is recorded so abort() can close it."""
    def factory(base):
        class Conn(base):
            def connect(self):
                super().connect()
                _track_sock(session, self.sock)
        return Conn

    class HTTP(urllib.request.HTTPHandler):
        def http_open(self, req):
            return self.do_open(factory(http.client.HTTPConnection), req)

    class HTTPS(urllib.request.HTTPSHandler):
        def https_open(self, req):
            extra = {"context": self._context}
            if hasattr(self, "_check_hostname"):  # dropped in Python 3.14
                extra["check_hostname"] = self._check_hostname
            return self.do_open(factory(http.client.HTTPSConnection), req, **extra)

    return urllib.request.build_opener(HTTP(), HTTPS())


def abort(cancel):
    """Stop a pull started with this cancel event, including the call in flight."""
    if cancel is None:
        return
    cancel.set()
    with _OPEN_LOCK:
        pending = _OPEN.pop(id(cancel), [])
    for item in pending:
        try:
            item.shutdown(socket.SHUT_RDWR)
        except Exception:
            pass
        try:
            item.close()
        except Exception:
            pass


def _usable_url(url):
    """Percent-encode spaces and other characters urllib refuses.

    Advisor's next page link leaves the filter unencoded, as in
    ``$filter=Category eq 'Cost'``. The spaces make urllib reject the URL
    and stop the report.
    """
    return "".join(urllib.parse.quote(ch) if ord(ch) <= 32 or ord(ch) == 127 else ch
                   for ch in url)


def _request(session, method, url, body=None, what=""):
    if not url.startswith("http"):
        url = ARM + url
    url = _usable_url(url)
    data = json.dumps(body).encode("utf-8") if body is not None else None
    for attempt in range(MAX_RETRIES + 1):
        _raise_if_cancelled(session)
        req = urllib.request.Request(url, data=data, method=method, headers={
            "Authorization": "Bearer " + session.token(),
            "Content-Type": "application/json"})
        resp = None
        try:
            resp = _opener(session).open(req, timeout=180)
            raw = resp.read()
            _raise_if_cancelled(session)
            if getattr(_QUERY, "retrying", False):
                _QUERY.retrying = False
                detail = what or _query_kind(url)
                if detail == "cost query":
                    detail = getattr(session, "status_label", "") or detail
                _emit_status(session, "querying", detail)
            return json.loads(raw) if raw else {}
        except Cancelled:
            raise
        except urllib.error.HTTPError as exc:
            if exc.code in (429, 500, 502, 503, 504) and attempt < MAX_RETRIES:
                delay = _retry_delay(exc.headers, attempt)
                _QUERY.retrying = True
                kind = what or _query_kind(url)
                _emit_status(session, "retry",
                             f"Azure returned {exc.code}" + (f" · {kind}" if kind else ""))
                _log_retry(url, what, "Azure returned %s. Waiting %s, then retry %d of %d.",
                           exc.code, format_duration(delay), attempt + 1, MAX_RETRIES)
                _wait(session, delay)
                continue
            raise ApiHttpError(exc.code, _error_message(exc))
        except http.client.InvalidURL as exc:
            raise AzureApiError(f"Azure returned a page link that could not be followed: {exc}")
        except (urllib.error.URLError, OSError, ValueError) as exc:
            if _cancelled(session):
                raise Cancelled("Cancelled.")
            if attempt < MAX_RETRIES and isinstance(exc, urllib.error.URLError):
                delay = _retry_delay(None, attempt)
                _QUERY.retrying = True
                kind = what or _query_kind(url)
                _emit_status(session, "retry",
                             "Azure didn't answer" + (f" · {kind}" if kind else ""))
                _log_retry(url, what,
                           "Azure didn't answer (%s). Waiting %s, then retry %d of %d.",
                           getattr(exc, "reason", exc), format_duration(delay),
                           attempt + 1, MAX_RETRIES)
                _wait(session, delay)
                continue
            reason = getattr(exc, "reason", exc)
            raise AzureApiError(f"Couldn't reach Azure: {reason}")
        finally:
            if resp is not None:
                try:
                    resp.close()
                except Exception:
                    pass
    target = _request_target(url, what)
    if target:
        raise AzureApiError(f"Azure kept throttling {target}. Wait a few minutes and try again.")
    raise AzureApiError("Azure kept throttling the request. Wait a few minutes and try again.")


def _paged(session, url, what=""):
    items = []
    while url:
        page = _request(session, "GET", url, what=what)
        items.extend(page.get("value") or [])
        url = page.get("nextLink")
    return items


# ---- months --------------------------------------------------------------

def parse_month(value, field="month"):
    m = re.fullmatch(r"\s*(\d{4})-(\d{1,2})\s*", value or "")
    if not m or not 1 <= int(m.group(2)) <= 12:
        raise AzureApiError(f"Choose a {field} (YYYY-MM).")
    return int(m.group(1)), int(m.group(2))


def _shift(ym, months):
    idx = ym[0] * 12 + ym[1] - 1 + months
    return idx // 12, idx % 12 + 1


def default_period(today=None):
    """The last 12 complete calendar months."""
    today = today or date.today()
    end = _shift((today.year, today.month), -1)
    return _shift(end, -(MAX_MONTHS_PER_QUERY - 1)), end


def _month_count(start, end):
    return (end[0] * 12 + end[1]) - (start[0] * 12 + start[1]) + 1


def _chunks(start, end):
    while _month_count(start, end) > 0:
        chunk_end = min(_shift(start, MAX_MONTHS_PER_QUERY - 1), end)
        last_day = date(*_shift(chunk_end, 1), 1).toordinal() - 1
        yield (f"{start[0]:04d}-{start[1]:02d}-01T00:00:00Z",
               date.fromordinal(last_day).isoformat() + "T23:59:59Z")
        start = _shift(chunk_end, 1)


def _row_month(value):
    text = str(value or "")
    if re.fullmatch(r"\d{8}", text):
        return f"{text[:4]}-{text[4:6]}"
    m = re.match(r"(\d{4})-(\d{2})", text)
    return f"{m.group(1)}-{m.group(2)}" if m else None


# ---- subscriptions -------------------------------------------------------

# quotaId prefixes, longest first, turned into the offer name the portal shows.
_OFFER_PREFIXES = (
    ("MSDNDevTest", "Visual Studio Professional"),
    ("MSDNPlatforms", "Visual Studio Test Professional"),
    ("MSDN", "Visual Studio Enterprise"),
    ("CSPDEVTEST", "CSP Dev/Test"),
    ("CSP_MG", "Cloud Solution Provider"),
    ("CSP", "Cloud Solution Provider"),
    ("PayAsYouGo", "Pay-As-You-Go"),
    ("EnterpriseAgreement", "Enterprise Agreement"),
    ("AzureForStudents", "Azure for Students"),
    ("AzureInOpen", "Azure in Open"),
    ("AzurePass", "Azure Pass"),
    ("MonetaryCommitment", "Monetary Commitment"),
    ("DevEssentials", "Visual Studio Dev Essentials"),
    ("LightweightTrial", "Free Trial"),
    ("FreeTrial", "Free Trial"),
    ("BizSparkPlus", "BizSpark Plus"),
    ("BizSpark", "BizSpark"),
    ("Sponsored", "Sponsored"),
    ("DreamSpark", "Azure for Students"),
    ("Internal", "Internal"),
    ("AAD", "Azure Active Directory"),
    ("MPN", "Microsoft Partner Network"),
)


def offer_name(quota_id):
    """Friendly subscription type from the quota id Azure returns."""
    quota = (quota_id or "").strip()
    if not quota:
        return ""
    folded = quota.lower()
    for prefix, label in _OFFER_PREFIXES:
        if folded.startswith(prefix.lower()):
            return label
    stem = re.sub(r"_\d{4}-\d{2}-\d{2}$", "", quota).replace("_", " ")
    return re.sub(r"(?<=[a-z])(?=[A-Z])", " ", stem).strip()


def _cli_accounts():
    """Every subscription the signed-in account can see, including Lighthouse.

    A token for the CLI's current tenant does not include them. Delegations are
    held in the partner tenant, and the Azure CLI records the customer on
    homeTenantId.
    """
    code, out, err = _run_az(["account", "list", "--all"], timeout=180)
    if code != 0:
        text = (err or "").lower()
        if any(mark in text for mark in ("az login", "not logged", "please run", "no subscription")):
            raise NotSignedIn("Not signed in. Click Connect and sign in with the partner "
                              "account that holds the Lighthouse delegation.")
        raise AzureApiError("Couldn't list delegated subscriptions (" + _last_line(err) + ").")
    try:
        return json.loads(out) or []
    except ValueError:
        raise AzureApiError("Azure CLI didn't return a subscription list.")


def _lighthouse_subscriptions(customer):
    """(subscription rows, managing tenant) delegated for this customer.

    The managing tenant is where the delegation is held. Later ARM calls need a
    token for that tenant, not for the customer and not for whichever tenant
    the CLI last had selected.
    """
    customer = customer.lower()
    accounts = _cli_accounts()
    matched, seen = [], set()
    for account in accounts:
        if (account.get("homeTenantId") or "").lower() != customer:
            continue
        sub_id = (account.get("id") or "").strip()
        if not sub_id or sub_id.lower() in seen:
            continue
        seen.add(sub_id.lower())
        matched.append(account)
    if not matched:
        managers = {(account.get("tenantId") or "").lower() for account in accounts}
        if customer in managers:
            raise AzureApiError("That ID is the tenant that holds the Lighthouse delegation. "
                                "Enter the customer's tenant ID.")
        return [], None
    counts = Counter((account.get("tenantId") or "").lower() for account in matched)
    counts.pop("", None)
    if not counts:
        return [], None
    managing, covered = counts.most_common(1)[0]
    if len(counts) > 1:
        log.info("  Lighthouse delegations for this customer come from more than one tenant. "
                 "Using %s, which covers %d subscription(s).", managing, covered)
        matched = [account for account in matched
                   if (account.get("tenantId") or "").lower() == managing]
    rows = [{"id": account.get("id"),
             "name": account.get("name") or account.get("id"),
             "state": account.get("state") or "",
             "type": ""}
            for account in matched]
    return sorted(rows, key=lambda sub: (sub["name"] or "").lower()), managing


def list_subscriptions(session):
    """Subscriptions this token can see for the customer.

    A direct token already belongs to the customer, so keep subscriptions in
    that same tenant. A Lighthouse token belongs to the partner: the delegated
    subscriptions still carry the customer's tenant id, and the partner's own
    subscriptions must be left out.
    """
    subs = _paged(session, f"/subscriptions?api-version={SUBSCRIPTIONS_API_VERSION}")
    wanted = session.tenant if session.via_lighthouse else (session.tenant_id or "").lower()
    out = []
    for sub in subs:
        if wanted and (sub.get("tenantId") or "").lower() != wanted:
            continue
        policies = sub.get("subscriptionPolicies") or {}
        out.append({"id": sub["subscriptionId"],
                     "name": sub.get("displayName") or sub["subscriptionId"],
                     "state": sub.get("state") or "",
                     "type": offer_name(policies.get("quotaId"))})
    return sorted(out, key=lambda s: s["name"].lower())


def connect(tenant, allow_sign_in=True, via_lighthouse=False):
    """Make sure we hold a token, signing in if needed.

    via_lighthouse reads the customer through a delegation on the partner
    account. The token stays in the partner tenant.
    """
    _use_browser_sign_in()
    session = Session(tenant, via_lighthouse=via_lighthouse)
    if via_lighthouse:
        try:
            subs, managing = _lighthouse_subscriptions(session.tenant)
        except NotSignedIn:
            if not allow_sign_in:
                raise
            sign_in(tenant, via_lighthouse=True)
            subs, managing = _lighthouse_subscriptions(session.tenant)
        session.managing_tenant = managing
        if managing:
            try:
                session.token()
            except NotSignedIn:
                if not allow_sign_in:
                    raise
                sign_in(tenant, via_lighthouse=True)
                session.token()
            log.info("  Lighthouse: %d subscription(s) for customer %s through tenant %s",
                     len(subs), session.tenant, managing)
        return session, subs
    try:
        session.token()
    except NotSignedIn:
        if not allow_sign_in:
            raise
        sign_in(tenant, via_lighthouse=via_lighthouse)
        session.token()
    return session, list_subscriptions(session)


# ---- cost ----------------------------------------------------------------

def _usage_charge_types(session):
    # Amortized views report the unused part of a commitment as its own charge.
    if session.cost_type == "AmortizedCost":
        return ["Usage", "UnusedReservation", "UnusedSavingsPlan"]
    return ["Usage"]


def _cost_query(session, sub_id, period, grouping, charge_types, progress_name="",
                what="cost query"):
    """grouping: dimension names, or ("TagKey", key) pairs."""
    def body(cost_column):
        return {"type": session.cost_type, "timeframe": "Custom",
                "timePeriod": {"from": period[0], "to": period[1]},
                "dataset": {
                    "granularity": "Monthly",
                    "aggregation": {"totalCost": {"name": cost_column, "function": "Sum"}},
                    "grouping": [{"type": g[0], "name": g[1]} if isinstance(g, tuple)
                                 else {"type": "Dimension", "name": g} for g in grouping],
                    "filter": {"dimensions": {"name": "ChargeType", "operator": "In",
                                              "values": charge_types}}}}

    def run(cost_column):
        url = (f"/subscriptions/{sub_id}/providers/Microsoft.CostManagement/query"
               f"?api-version={COST_API_VERSION}")
        payload, columns, rows, announced = body(cost_column), None, [], 0
        while url:
            props = _request(session, "POST", url, payload, what=what).get("properties") or {}
            columns = columns or [c.get("name") for c in props.get("columns") or []]
            rows.extend(props.get("rows") or [])
            url = props.get("nextLink")
            mark = len(rows) // COST_PROGRESS_ROWS
            if progress_name and mark > announced:
                announced = mark
                log.info("    %s: %s cost rows received, still reading",
                         progress_name, f"{len(rows):,}")
                _emit_status_for(session, progress_name, "reading", f"{len(rows):,} rows")
        return columns or [], rows

    try:
        columns, rows = run(session.cost_column)
    except ApiHttpError as exc:
        # Microsoft Customer Agreement scopes call the measure "Cost"; older
        # agreement types only accept "PreTaxCost".
        if exc.status != 400 or session.cost_column != "Cost":
            raise
        columns, rows = run("PreTaxCost")
        session.cost_column = "PreTaxCost"
    names = {n.lower(): i for i, n in enumerate(columns)}
    cost_i = next((names[n] for n in (session.cost_column.lower(), "totalcost", "cost", "pretaxcost")
                   if n in names), None)
    month_i = next((names[n] for n in ("billingmonth", "usagedate") if n in names), None)
    if cost_i is None or month_i is None:
        raise AzureApiError(f"Unexpected Cost Management response columns: {columns}")
    for row in rows:
        month = _row_month(row[month_i])
        try:
            cost = float(row[cost_i] or 0)
        except (TypeError, ValueError):
            continue
        if month and cost:
            yield month, cost, {c: row[i] for c, i in names.items()}


def _reservation_arn(name, pricing_model):
    """Name a commitment so inscape_to_pivot's ARN routing files it correctly."""
    name = (name or "").strip()
    if _ARN_RE.match(name):
        return name
    label = name or "Unnamed"
    if pricing_model == "savingsplan":
        return f"Compute_SavingsPlan_{label}"
    squashed = re.sub(r"[^a-z0-9]", "", name.lower())
    for hint, rtype in _RI_TYPE_HINTS:
        if hint in squashed:
            return f"{rtype}_RI_{label}"
    if re.search(r"(?:^|[^a-z])vms?(?:[^a-z]|$)", name.lower()):
        return f"VirtualMachines_RI_{label}"
    # Unrecognised names fall through to the generic "Reserved Instances" line.
    return label


def _pull_purchases(session, sub_id, period):
    _emit_status(session, "querying", "purchase charges")
    last = None
    for second in ("BenefitName", "ReservationName", "MeterCategory"):
        try:
            return list(_cost_query(session, sub_id, period, ["PricingModel", second],
                                    ["Purchase", "Refund"], what="purchase charges")), second
        except ApiHttpError as exc:
            if exc.status != 400:
                raise
            last = exc
    raise last


def _pull_subscription_costs(session, sub, chunks):
    usage = {}
    commitments = defaultdict(lambda: defaultdict(float))
    currencies, notes = set(), []
    for period in chunks:
        try:
            for month, cost, rec in _cost_query(session, sub["id"], period,
                                                ["ResourceId", "MeterCategory"],
                                                _usage_charge_types(session),
                                                progress_name=sub["name"]):
                rid = (rec.get("resourceid") or "").strip()
                meter = (rec.get("metercategory") or "").strip()
                key = rid.lower() or "meter:" + meter.lower()
                entry = usage.setdefault(key, {"resource": rid or meter or "(no resource)",
                                               "service": meter, "months": defaultdict(float)})
                entry["months"][month] += cost
                if rec.get("currency"):
                    currencies.add(rec["currency"])
        except ApiHttpError as exc:
            if exc.status in (401, 403):
                raise
            notes.append(f"{sub['name']}: usage for {period[0][:7]} onward skipped ({exc})")
            continue
        try:
            rows, name_field = _pull_purchases(session, sub["id"], period)
        except ApiHttpError as exc:
            notes.append(f"{sub['name']}: reservation / purchase charges skipped ({exc})")
            continue
        for month, cost, rec in rows:
            pricing = (rec.get("pricingmodel") or "").strip().lower()
            name = (rec.get(name_field.lower()) or "").strip()
            if pricing in ("reservation", "savingsplan") and session.cost_type == "AmortizedCost":
                continue  # already spread across the usage it covered
            if pricing in ("reservation", "savingsplan"):
                commitments[_reservation_arn(name, pricing)][month] += cost
            else:
                key = "purchase:" + name.lower()
                entry = usage.setdefault(key, {"resource": name or "Purchase",
                                               "service": OTHER_PURCHASES,
                                               "months": defaultdict(float)})
                entry["months"][month] += cost
    return usage, commitments, currencies, notes


# ---- Advisor -------------------------------------------------------------

def _first(mapping, *keys):
    for key in keys:
        value = mapping.get(key)
        if value not in (None, ""):
            return str(value).strip()
    return ""


def _money(value):
    try:
        return float(str(value).replace(",", ""))
    except (TypeError, ValueError):
        return 0.0


def _term_label(term):
    return {"P1Y": "1 Year", "P3Y": "3 Years", "P5Y": "5 Years"}.get(term.upper(), term) if term else ""


def _pull_advisor(session, sub):
    query = urllib.parse.quote("Category eq 'Cost'")
    recs = _paged(session, f"/subscriptions/{sub['id']}/providers/Microsoft.Advisor/"
                           f"recommendations?api-version={ADVISOR_API_VERSION}&$filter={query}")
    best = {}
    for rec in recs:
        props = rec.get("properties") or {}
        ext = props.get("extendedProperties") or {}
        short = props.get("shortDescription") or {}
        text = (short.get("solution") or short.get("problem") or "").strip()
        if not text:
            continue
        reserved_type = _first(ext, "reservedResourceType").lower()
        lowered = text.lower()
        is_commitment = bool(reserved_type) or "reserv" in lowered or "savings plan" in lowered
        annual = _money(ext.get("annualSavingsAmount"))
        if not annual and ext.get("savingsAmount"):
            # Advisor's savingsAmount is monthly.
            annual = _money(ext.get("savingsAmount")) * 12
        resource_id = ((props.get("resourceMetadata") or {}).get("resourceId")
                       or (rec.get("id") or "").split("/providers/Microsoft.Advisor")[0])
        rg = _RG_RE.search(resource_id or "")
        # Right-sizing rows name a target VM size; filling Sku for them would
        # make the SKU classifier file them as VM Reservations.
        sku = _first(ext, "displaySKU", "sku", "vmSize") if is_commitment else ""
        region = _first(ext, "region", "location") if is_commitment else ""
        row = {
            "Category": props.get("category") or "Cost",
            "Business Impact": props.get("impact") or "",
            "Recommendation": text,
            "Subscription ID": sub["id"],
            "Subscription Name": sub["name"],
            "Resource Group": rg.group(1) if rg else "",
            "Resource Type": props.get("impactedField") or "",
            "Resource Name": props.get("impactedValue") or "",
            "Sku": sku,
            "Region": region,
            "Recommended Quantity": _first(ext, "displayQty", "qty") if is_commitment else "",
            "Term": _term_label(_first(ext, "term")),
            "Look-back period": _first(ext, "lookbackPeriod"),
            "Potential Annual Cost Savings": round(annual, 2),
            "Potential Cost Savings Currency": _first(ext, "savingsCurrency") or "USD",
            "_vm": reserved_type == "virtualmachines" or "virtual machine reserved" in lowered,
        }
        # Advisor can offer the same purchase at several terms or scopes; they
        # are alternatives, so keep only the best one rather than summing them.
        key = ((props.get("recommendationTypeId") or text).lower(), sku.lower(), region.lower(),
               "" if is_commitment else (resource_id or "").lower())
        if key not in best or annual > best[key]["Potential Annual Cost Savings"]:
            best[key] = row
    return list(best.values())


# ---- VM inventory --------------------------------------------------------

_VM_QUERY = (
    "Resources | where type =~ 'microsoft.compute/virtualmachines' "
    "| project name, resourceGroup, subscriptionId, location, "
    "size = tostring(properties.hardwareProfile.vmSize), "
    "os = tostring(properties.storageProfile.osDisk.osType), "
    "power = tostring(properties.extended.instanceView.powerState.displayStatus)")


def _power_label(value):
    text = (value or "").strip()
    if text.lower().startswith("vm "):
        text = text[3:]
    if text.lower() == "deallocated":
        return "Stopped (deallocated)"
    return text[:1].upper() + text[1:]


def _graph(session, subs, query, what="resource query"):
    """Run a Resource Graph query across the subscriptions, following every page."""
    ids = [s["id"] for s in subs]
    rows = []
    for i in range(0, len(ids), 1000):
        options = {"resultFormat": "objectArray", "$top": 1000}
        while True:
            page = _request(session, "POST",
                            f"/providers/Microsoft.ResourceGraph/resources"
                            f"?api-version={RESOURCE_GRAPH_API_VERSION}",
                            {"subscriptions": ids[i:i + 1000], "query": query,
                             "options": options}, what=what)
            rows.extend(page.get("data") or [])
            token = page.get("$skipToken")
            if not token:
                break
            options = {**options, "$skipToken": token}
    return rows


def _pull_vms(session, subs):
    names = {s["id"].lower(): s["name"] for s in subs}
    return [{"NAME": vm.get("name") or "",
             "SUBSCRIPTION": names.get((vm.get("subscriptionId") or "").lower(),
                                       vm.get("subscriptionId") or ""),
             "RESOURCE GROUP": vm.get("resourceGroup") or "",
             "LOCATION": vm.get("location") or "",
             "STATUS": _power_label(vm.get("power")),
             "OPERATING SYSTEM": vm.get("os") or "",
             "SIZE": vm.get("size") or ""}
            for vm in _graph(session, subs, _VM_QUERY, what="VM inventory")]


# ---- existing reservations -----------------------------------------------

def _pull_existing_reservations(session):
    """Every reservation the signed-in account can see in the tenant."""
    out = []
    for item in _paged(session, "/providers/Microsoft.Capacity/reservations"
                                f"?api-version={RESERVATIONS_API_VERSION}"):
        props = item.get("properties") or {}
        aggregates = (props.get("utilization") or {}).get("aggregates") or []
        util = next((a.get("value") for a in aggregates
                     if str(a.get("grain")).split(".")[0] == "30"), "")
        out.append({"Name": props.get("displayName") or item.get("name") or "",
                    "Type": props.get("reservedResourceType") or "",
                    "Product name": (item.get("sku") or {}).get("name") or "",
                    "Region": item.get("location") or "",
                    "Quantity": props.get("quantity") or 1,
                    "Status": (props.get("displayProvisioningState")
                               or props.get("provisioningState") or ""),
                    "Utilization % 30 Day": "" if util in ("", None) else round(float(util), 1),
                    "Expiration date": (props.get("expiryDate") or "")[:10]})
    return out


# ---- service retirements -------------------------------------------------

# A recommendation Advisor has stopped refreshing is left out, unless its
# retirement date has already passed. Those stay on the report and are marked
# date passed. Older recommendations carry the subcategory as recommendationControl.
_RETIREMENT_QUERY = (
    "advisorresources | where type =~ 'microsoft.advisor/recommendations' "
    "| where isempty(properties.serviceGroupId) "
    "| extend ext = properties.extendedProperties "
    "| where tostring(ext.recommendationSubCategory) =~ 'ServiceUpgradeAndRetirement' "
    "or tostring(ext.recommendationControl) =~ 'ServiceUpgradeAndRetirement' "
    "| where isempty(properties.tracked) "
    "| extend feature = tostring(ext.retirementFeatureName), "
    "retireDate = tostring(ext.retirementDate), "
    "typeId = tostring(properties.recommendationTypeId) "
    "| where isnotempty(feature) and feature !~ 'N/A' "
    "| where (isnotempty(retireDate) and todatetime(retireDate) < startofday(now())) "
    "or iff(strlen(name) == 36, properties.lastUpdated > ago(1d), "
    "tostring(properties.platformState) =~ 'New') "
    "| extend rid = tolower(coalesce(tostring(properties.resourceMetadata.resourceId), "
    "tostring(properties.resourceMetadata.ResourceId))) "
    "| where isnotempty(rid) "
    "| project subscriptionId, rid, feature, retireDate, typeId, "
    "impactedField = tostring(properties.impactedField), "
    "impactedValue = tostring(properties.impactedValue), "
    "solution = tostring(properties.shortDescription.solution), "
    "link = tostring(properties.learnMoreLink)")
# Inner join drops a recommendation whose resource no longer exists.
_RETIREMENT_RESOURCE_JOIN = (
    " | join kind=inner (resources | project rid = tolower(id), location) on rid"
    " | project-away rid1")
_SERVICE_NAMES = {
    "microsoft.compute/virtualmachines": "Virtual Machines",
    "microsoft.compute/virtualmachinescalesets": "Virtual Machine Scale Sets",
    "microsoft.compute/disks": "Managed Disks",
    "microsoft.network/publicipaddresses": "Public IP",
    "microsoft.network/loadbalancers": "Load Balancer",
    "microsoft.network/applicationgateways": "Application Gateway",
    "microsoft.network/networkwatchers": "Network Watcher",
    "microsoft.network/virtualnetworkgateways": "VPN Gateway",
    "microsoft.storage/storageaccounts": "Storage",
    "microsoft.sql/servers": "SQL Database",
    "microsoft.sql/servers/databases": "SQL Database",
    "microsoft.web/sites": "App Service",
    "microsoft.web/serverfarms": "App Service",
    "microsoft.insights/webtests": "Application Insights",
    "microsoft.insights/components": "Application Insights",
    "microsoft.operationalinsights/workspaces": "Log Analytics",
    "microsoft.containerservice/managedclusters": "Kubernetes Service",
    "microsoft.cache/redis": "Azure Cache for Redis",
    "microsoft.dbformysql/servers": "Database for MySQL",
    "microsoft.dbforpostgresql/servers": "Database for PostgreSQL",
    "microsoft.cdn/profiles": "CDN",
    "microsoft.automation/automationaccounts": "Automation",
}


def _service_name(resource_type):
    key = (resource_type or "").strip().lower()
    if key in _SERVICE_NAMES:
        return _SERVICE_NAMES[key]
    provider = key.split("/")[0].replace("microsoft.", "")
    return provider.capitalize() if provider else "Other"


def _retirement_date(value):
    text = (value or "").strip()
    return text[:10] if re.match(r"\d{4}-\d{2}-\d{2}", text) else ""


def _retirement_date_passed(value, today):
    when = _retirement_date(value)
    return bool(when) and when < today


def _published_retirement_types(session):
    """Recommendation type ids Advisor's retirement catalog still publishes.

    Used to drop a stale recommendation whose date has not passed. A passed
    date is kept either way. Returns an empty set when the catalog cannot be
    read, so the caller keeps the rows the query already returned.
    """
    filt = urllib.parse.quote(
        "recommendationSubCategory eq 'ServiceUpgradeAndRetirement' "
        "and retirementDate ge '2024-01-01'")
    url = (f"/providers/Microsoft.Advisor/metadata?api-version={ADVISOR_METADATA_API_VERSION}"
           f"&$expand=ibiza&$filter={filt}")
    try:
        page = _request(session, "GET", url, what="retirement catalog")
    except AzureApiError as exc:
        log.info("  Advisor retirement catalog unavailable (%s). "
                 "Keeping the recommendations the query returned.", exc)
        return set()
    ids = set()
    for entry in page.get("value") or []:
        values = (entry.get("properties") or {}).get("supportedValues") or []
        for item in values:
            rec_id = (item.get("id") or "").strip().lower()
            if rec_id:
                ids.add(rec_id)
    return ids


def _pull_retirements(session, subs):
    """(summary rows, detail rows) for retirements Advisor is still publishing."""
    try:
        records = _graph(session, subs, _RETIREMENT_QUERY + _RETIREMENT_RESOURCE_JOIN,
                         what="service retirements")
    except ApiHttpError as exc:
        if exc.status != 400:
            raise
        records = _graph(session, subs, _RETIREMENT_QUERY, what="service retirements")
    published = _published_retirement_types(session)
    if published:
        today = date.today().isoformat()
        records = [rec for rec in records
                   if _retirement_date_passed(rec.get("retireDate"), today)
                   or (rec.get("typeId") or "").strip().lower() in published]
    names = {s["id"].lower(): s["name"] for s in subs}
    detail, groups = [], {}
    for rec in records:
        rid = rec.get("rid") or ""
        rtype = rec.get("impactedField") or ""
        feature, when = rec.get("feature") or "", _retirement_date(rec.get("retireDate"))
        action = rec.get("link") or rec.get("solution") or ""
        rg = _RG_RE.search(rid)
        detail.append({"Type": rtype,
                       "Retiring Feature": feature,
                       "Retirement Date": when,
                       "Subscription Name": names.get((rec.get("subscriptionId") or "").lower(),
                                                      rec.get("subscriptionId") or ""),
                       "Resource Group": rg.group(1) if rg else "",
                       "Location": rec.get("location") or "",
                       "Resource Name": rid or rec.get("impactedValue") or "",
                       "Action": action})
        group = groups.setdefault((_service_name(rtype), feature, when),
                                  {"resources": set(), "action": action})
        group["resources"].add(rid or rec.get("impactedValue") or "")
        group["action"] = group["action"] or action
    summary = [{"Service Name": service, "Retiring Feature": feature, "Retirement Date": when,
                "# Resources": len(g["resources"]), "Actions": g["action"]}
               for (service, feature, when), g in sorted(groups.items(),
                                                         key=lambda kv: (kv[0][2] or "9999", kv[0][1]))]
    return summary, detail


# ---- tags ----------------------------------------------------------------

_TAG_KEYS_QUERY = (
    "resources | where isnotempty(tags) | mv-expand bagexpansion=array tags "
    "| extend key = tostring(tags[0]) | where isnotempty(key) "
    "| summarize resources = count() by key | order by resources desc | take 100")


def list_tag_keys(session, subs):
    """The most-used resource tag names across the subscriptions."""
    return [r["key"] for r in _graph(session, subs, _TAG_KEYS_QUERY, what="tag names")
            if r.get("key")]


def _pull_tag_costs(session, sub, chunks, tag_key):
    """{tag value: {month: cost}} for one subscription."""
    out = defaultdict(lambda: defaultdict(float))
    for period in chunks:
        for month, cost, rec in _cost_query(session, sub["id"], period, [("TagKey", tag_key)],
                                            _usage_charge_types(session), what="tag costs"):
            value = (rec.get("tagvalue") or "").strip()
            key = (rec.get("tagkey") or "").strip()
            out[value if value and key else UNTAGGED][month] += cost
    return out


# ---- waste ---------------------------------------------------------------

_WASTE_QUERIES = [
    ("Unattached disk",
     "resources | where type =~ 'microsoft.compute/disks' "
     "| where tostring(properties.diskState) =~ 'Unattached' "
     "| project id, name, resourceGroup, subscriptionId, location, sku = tostring(sku.name), "
     "detail = strcat(tostring(properties.diskSizeGB), ' GB')"),
    ("Unused public IP",
     "resources | where type =~ 'microsoft.network/publicipaddresses' "
     "| where isnull(properties.ipConfiguration) and isnull(properties.natGateway) "
     "| project id, name, resourceGroup, subscriptionId, location, sku = tostring(sku.name), "
     "detail = tostring(properties.publicIPAllocationMethod)"),
    ("Empty App Service plan",
     "resources | where type =~ 'microsoft.web/serverfarms' "
     "| where toint(properties.numberOfSites) == 0 "
     "| project id, name, resourceGroup, subscriptionId, location, sku = tostring(sku.name), "
     "detail = strcat(tostring(sku.capacity), ' instance(s)')"),
    ("Snapshot older than 90 days",
     "resources | where type =~ 'microsoft.compute/snapshots' "
     "| where todatetime(properties.timeCreated) < ago(90d) "
     "| project id, name, resourceGroup, subscriptionId, location, sku = tostring(sku.name), "
     "detail = strcat(tostring(properties.diskSizeGB), ' GB, created ', "
     "format_datetime(todatetime(properties.timeCreated), 'yyyy-MM-dd'))"),
    ("VM stopped but not deallocated",
     "resources | where type =~ 'microsoft.compute/virtualmachines' "
     "| where tostring(properties.extended.instanceView.powerState.code) =~ 'PowerState/stopped' "
     "| project id, name, resourceGroup, subscriptionId, location, "
     "sku = tostring(properties.hardwareProfile.vmSize), "
     "detail = 'Still billed for compute - deallocate it'"),
    ("Unattached network interface",
     "resources | where type =~ 'microsoft.network/networkinterfaces' "
     "| where isnull(properties.virtualMachine) and isnull(properties.privateEndpoint) "
     "| project id, name, resourceGroup, subscriptionId, location, sku = '', detail = ''"),
]


def _pull_waste(session, subs, last_month_cost):
    names = {s["id"].lower(): s["name"] for s in subs}
    rows, notes = [], []
    for category, query in _WASTE_QUERIES:
        try:
            found = _graph(session, subs, query, what=category)
        except NotSignedIn:
            raise
        except AzureApiError as exc:
            notes.append(f"Waste check '{category}' skipped ({exc})")
            continue
        for r in found:
            rid = (r.get("id") or "").lower()
            cost = last_month_cost.get(rid)
            rows.append({"Category": category, "Resource Name": r.get("name") or "",
                         "Subscription": names.get((r.get("subscriptionId") or "").lower(), ""),
                         "Resource Group": r.get("resourceGroup") or "",
                         "Location": r.get("location") or "", "SKU / Size": r.get("sku") or "",
                         "Detail": r.get("detail") or "",
                         "Last month cost": round(cost, 2) if cost else "",
                         "Resource ID": r.get("id") or ""})
    return rows, notes


# ---- Azure Hybrid Benefit ------------------------------------------------

_AHB_QUERIES = [
    ("Windows VM", {"windows_server", "windows_client"},
     "resources | where type =~ 'microsoft.compute/virtualmachines' "
     "| where tostring(properties.storageProfile.osDisk.osType) =~ 'Windows' "
     "| project name, resourceGroup, subscriptionId, location, "
     "sku = tostring(properties.hardwareProfile.vmSize), lic = tostring(properties.licenseType)"),
    ("SQL Server on VM", {"ahub", "dr"},
     "resources | where type =~ 'microsoft.sqlvirtualmachine/sqlvirtualmachines' "
     "| project name, resourceGroup, subscriptionId, location, "
     "sku = tostring(properties.sqlImageSku), lic = tostring(properties.sqlServerLicenseType)"),
    ("SQL Database (vCore)", {"baseprice"},
     "resources | where type =~ 'microsoft.sql/servers/databases' "
     "| where isnotempty(tostring(properties.licenseType)) "
     "| project name, resourceGroup, subscriptionId, location, "
     "sku = strcat(tostring(sku.name), ' ', tostring(sku.capacity), ' vCore'), "
     "lic = tostring(properties.licenseType)"),
    ("SQL elastic pool (vCore)", {"baseprice"},
     "resources | where type =~ 'microsoft.sql/servers/elasticpools' "
     "| where isnotempty(tostring(properties.licenseType)) "
     "| project name, resourceGroup, subscriptionId, location, "
     "sku = strcat(tostring(sku.name), ' ', tostring(sku.capacity), ' vCore'), "
     "lic = tostring(properties.licenseType)"),
    ("SQL Managed Instance", {"baseprice"},
     "resources | where type =~ 'microsoft.sql/managedinstances' "
     "| project name, resourceGroup, subscriptionId, location, "
     "sku = strcat(tostring(sku.name), ' ', tostring(properties.vCores), ' vCore'), "
     "lic = tostring(properties.licenseType)"),
]


def _pull_hybrid_benefit(session, subs):
    names = {s["id"].lower(): s["name"] for s in subs}
    rows, notes = [], []
    for label, on_values, query in _AHB_QUERIES:
        try:
            found = _graph(session, subs, query, what=f"Hybrid Benefit ({label})")
        except NotSignedIn:
            raise
        except AzureApiError as exc:
            notes.append(f"Hybrid Benefit check for {label} skipped ({exc})")
            continue
        for r in found:
            lic = r.get("lic") or ""
            rows.append({"Resource type": label, "Name": r.get("name") or "",
                         "Subscription": names.get((r.get("subscriptionId") or "").lower(), ""),
                         "Resource Group": r.get("resourceGroup") or "",
                         "Location": r.get("location") or "", "Size / SKU": r.get("sku") or "",
                         "License setting": lic or "(none)",
                         "Hybrid Benefit": "Yes" if lic.lower() in on_values else "No"})
    return rows, notes


# ---- forecast ------------------------------------------------------------

FORECAST_MONTHS = 3


def _pull_forecast(session, sub, today=None):
    """{month: [actual, forecast]} for the current month and FORECAST_MONTHS after it."""
    today = today or date.today()
    end_ym = _shift((today.year, today.month), FORECAST_MONTHS)
    last_day = date(*_shift(end_ym, 1), 1).toordinal() - 1
    body = {"type": session.cost_type, "timeframe": "Custom",
            "timePeriod": {"from": f"{today.year:04d}-{today.month:02d}-01T00:00:00Z",
                           "to": date.fromordinal(last_day).isoformat() + "T23:59:59Z"},
            "dataset": {"granularity": "Daily",
                        "aggregation": {"totalCost": {"name": session.cost_column,
                                                      "function": "Sum"}}},
            "includeActualCost": True, "includeFreshPartialCost": False}
    try:
        props = _request(session, "POST", f"/subscriptions/{sub['id']}/providers/"
                         f"Microsoft.CostManagement/forecast?api-version={COST_API_VERSION}",
                         body).get("properties") or {}
    except ApiHttpError as exc:
        if exc.status in (400, 422):  # too little history to forecast
            return {}
        raise
    names = {(c.get("name") or "").lower(): i for i, c in enumerate(props.get("columns") or [])}
    cost_i = next((names[n] for n in (session.cost_column.lower(), "cost", "pretaxcost",
                                      "totalcost") if n in names), None)
    date_i, status_i = names.get("usagedate"), names.get("coststatus")
    out = defaultdict(lambda: [0.0, 0.0])
    if cost_i is None or date_i is None:
        return out
    for row in props.get("rows") or []:
        month = _row_month(row[date_i])
        if not month:
            continue
        actual = status_i is not None and str(row[status_i]).lower() == "actual"
        out[month][0 if actual else 1] += _money(row[cost_i])
    return out


# ---- budgets -------------------------------------------------------------

def _pull_budgets(session, sub):
    rows = []
    for b in _paged(session, f"/subscriptions/{sub['id']}/providers/Microsoft.Consumption/"
                             f"budgets?api-version={BUDGETS_API_VERSION}"):
        props = b.get("properties") or {}
        if (props.get("category") or "Cost").lower() != "cost":
            continue
        amount = _money(props.get("amount"))
        spent = _money((props.get("currentSpend") or {}).get("amount"))
        forecast = (props.get("forecastSpend") or {}).get("amount")
        period = props.get("timePeriod") or {}
        rows.append({"Subscription": sub["name"], "Budget": b.get("name") or "",
                     "Period": props.get("timeGrain") or "", "Amount": round(amount, 2),
                     "Current spend": round(spent, 2),
                     "Used %": round(spent / amount * 100, 1) if amount else "",
                     "Forecast spend": round(_money(forecast), 2) if forecast is not None else "",
                     "Forecast %": (round(_money(forecast) / amount * 100, 1)
                                    if amount and forecast is not None else ""),
                     "Start": (period.get("startDate") or "")[:10],
                     "End": (period.get("endDate") or "")[:10],
                     "Currency": (props.get("currentSpend") or {}).get("unit") or ""})
    return rows


# ---- savings plans -------------------------------------------------------

def _grain_value(aggregates, days):
    value = next((a.get("value") for a in aggregates or []
                  if str(a.get("grain")).split(".")[0] == str(days)), None)
    return "" if value in ("", None) else round(float(value), 1)


def _pull_savings_plans(session):
    """Every savings plan the signed-in account can see, with 7- and 30-day utilization."""
    out = []
    for item in _paged(session, "/providers/Microsoft.BillingBenefits/savingsPlans"
                                f"?api-version={SAVINGS_PLANS_API_VERSION}"):
        props = item.get("properties") or {}
        aggregates = (props.get("utilization") or {}).get("aggregates")
        commitment = props.get("commitment") or {}
        out.append({"Name": props.get("displayName") or item.get("name") or "",
                    "Term": _term_label(props.get("term") or ""),
                    "Hourly commitment": round(_money(commitment.get("amount")), 2),
                    "Currency": commitment.get("currencyCode") or "",
                    "Scope": props.get("userFriendlyAppliedScopeType")
                             or props.get("appliedScopeType") or "",
                    "Status": (props.get("displayProvisioningState")
                               or props.get("provisioningState") or ""),
                    "Utilization % 7 Day": _grain_value(aggregates, 7),
                    "Utilization % 30 Day": _grain_value(aggregates, 30),
                    "Start date": (props.get("effectiveDateTime")
                                   or props.get("benefitStartTime") or "")[:10],
                    "Expiration date": (props.get("expiryDateTime") or "")[:10]})
    return out


def _is_partner_savings_plan(item):
    """A Partner Center subscription that is a savings plan, not a reservation."""
    subtype = ((item.get("productType") or {}).get("subType") or {}).get("id") or ""
    return subtype.lower() == "savingsplan"


def _partner_plan_label(item):
    name = item.get("friendlyName") or item.get("offerName") or "savings plan"
    status = (item.get("status") or "").strip()
    if status and status.lower() != "active":
        return f"{name} ({status})"
    return name


def _partner_plan_phrase(labels):
    n = len(labels)
    noun = "savings plan" if n == 1 else "savings plans"
    shown = ", ".join(labels[:3])
    if n > 3:
        shown += f", and {n - 3} more"
    return f"{n} {noun} ({shown})" if shown else f"{n} {noun}"


def _partner_next(page):
    link = (page.get("links") or {}).get("next") or {}
    return (link.get("uri") or link.get("href") or "").strip()


def _partner_error_message(exc):
    try:
        body = json.loads(exc.read().decode("utf-8", "replace"))
    except Exception:
        return f"HTTP {exc.code}"
    if isinstance(body, dict):
        if body.get("description"):
            return f"{body.get('code') or exc.code}: {body['description']}"
        err = body.get("error") or {}
        if isinstance(err, dict) and (err.get("message") or err.get("code")):
            return f"{err.get('code') or exc.code}: {err.get('message') or exc.reason}"
    return f"HTTP {exc.code}"


def _partner_token(session=None):
    """Partner Center token for the signed-in partner account.

    The customer tenant is not passed. A token requested inside the customer
    tenant is not a partner token, and Partner Center would reject it.
    """
    cached = getattr(session, "_partner_token_value", None) if session is not None else None
    if cached:
        return cached
    code, out, err = _run_az(["account", "get-access-token", "--resource", PARTNER_CENTER],
                             timeout=120)
    if code != 0:
        raise AzureApiError("Couldn't reach Partner Center (" + _last_line(err) + ").")
    try:
        token = json.loads(out)["accessToken"]
    except (ValueError, KeyError, TypeError):
        raise AzureApiError("Partner Center didn't return a token.")
    if session is not None:
        session._partner_token_value = token
    return token


def _partner_get(session, token, url):
    if not url.startswith("http"):
        url = PARTNER_CENTER + (url if url.startswith("/") else "/" + url)
    _raise_if_cancelled(session)
    req = urllib.request.Request(url, method="GET", headers={
        "Authorization": "Bearer " + token,
        "Accept": "application/json"})
    resp = None
    try:
        resp = _opener(session).open(req, timeout=120)
        raw = resp.read()
        _raise_if_cancelled(session)
        return json.loads(raw) if raw else {}
    except Cancelled:
        raise
    except urllib.error.HTTPError as exc:
        raise ApiHttpError(exc.code, _partner_error_message(exc))
    except (urllib.error.URLError, OSError, ValueError) as exc:
        if _cancelled(session):
            raise Cancelled("Cancelled.")
        reason = getattr(exc, "reason", exc)
        raise AzureApiError(f"Couldn't reach Partner Center: {reason}")
    finally:
        if resp is not None:
            try:
                resp.close()
            except Exception:
                pass


def _partner_pages(session, token, url):
    found, seen = [], set()
    for _page in range(50):
        if not url or url in seen:
            break
        seen.add(url)
        page = _partner_get(session, token, url)
        found.extend(page.get("items") or [])
        url = _partner_next(page)
    return found


def list_partner_savings_plans(session, customer_id):
    """Savings plans Partner Center has for this customer."""
    token = _partner_token(session)
    url = f"/v1/customers/{customer_id}/subscriptions"
    return [item for item in _partner_pages(session, token, url) if _is_partner_savings_plan(item)]


def _entitlement_key(item):
    arts = item.get("entitledArtifacts") or []
    resource = ""
    if arts:
        resource = arts[0].get("resourceId") or arts[0].get("resourceID") or ""
    ref = item.get("referenceOrder") or {}
    return resource or "|".join([
        str(ref.get("id") or ref.get("orderId") or ""),
        str(item.get("productId") or ""),
        str(item.get("skuId") or ""),
        str(item.get("quantity") or "")])


def list_partner_reservations(session, customer_id):
    """Reservations Partner Center has for this customer.

    reservedinstance is the current entitlement. virtualmachinereservedinstance
    is the older virtual-machine contract, still returned for some purchases.
    """
    token = _partner_token(session)
    found, seen = [], set()
    for kind in ("reservedinstance", "virtualmachinereservedinstance"):
        url = f"/v1/customers/{customer_id}/entitlements?entitlementtype={kind}"
        for item in _partner_pages(session, token, url):
            key = _entitlement_key(item)
            if key in seen:
                continue
            seen.add(key)
            found.append(item)
    return found


_RESERVATION_KIND_NAMES = {
    "virtualmachines": "virtual machines",
    "sqldatabases": "SQL databases",
    "sql": "SQL",
    "cosmosdb": "Cosmos DB",
    "appservice": "App Service",
    "redis": "Redis",
    "postgresql": "PostgreSQL",
    "mysql": "MySQL",
    "manageddisks": "managed disks",
    "blob": "Blob storage",
    "files": "Files",
    "dataexplorer": "Data Explorer",
    "redhat": "Red Hat",
    "suse": "SUSE",
    "virtualmachinereservedinstance": "virtual machines",
}


def _partner_reservation_kinds(items):
    kinds = []
    seen = set()
    for item in items:
        raw = ""
        for art in item.get("entitledArtifacts") or []:
            attrs = art.get("dynamicAttributes") or {}
            raw = attrs.get("reservationType") or art.get("artifactType") or ""
            if raw:
                break
        if not raw:
            raw = item.get("entitlementType") or ""
        label = _RESERVATION_KIND_NAMES.get(str(raw).lower().replace("_", "").replace(" ", ""), raw)
        key = str(label).lower()
        if label and key not in seen:
            seen.add(key)
            kinds.append(str(label))
    return kinds


def _partner_reservation_phrase(items):
    n = len(items)
    noun = "reservation" if n == 1 else "reservations"
    kinds = _partner_reservation_kinds(items)
    if not kinds:
        return f"{n} {noun}"
    shown = ", ".join(kinds[:3])
    if len(kinds) > 3:
        shown += f", and {len(kinds) - 3} more"
    return f"{n} {noun} ({shown})"


def _confirm_partner_savings(session, notes, via_lighthouse=False):
    """When Azure listed no savings plans, ask Partner Center if any were purchased.

    Returns the plans found, or None when Partner Center itself could not be asked.
    None found is a finished check: the caller leaves the step done. Plans found,
    or a check that could not run, are written into the report notes.
    via_lighthouse means the Azure list was not called. A partner-tenant token
    would return the partner's own plans, and Lighthouse does not delegate them.
    """
    customer = session.tenant
    log.info("  Checking Partner Center for savings plans on this customer...")
    try:
        bought = list_partner_savings_plans(session, customer)
    except Cancelled:
        raise
    except NotSignedIn:
        raise
    except AzureApiError as exc:
        log.info("  Partner Center check couldn't run (%s).", _status_error(exc))
        if via_lighthouse:
            notes.append("Savings plans: Lighthouse cannot read them, and Partner Center could "
                         "not confirm whether this customer has any "
                         f"({_status_error(exc)}).")
        else:
            notes.append("Savings plans: Azure listed none, and Partner Center could not confirm "
                         f"whether this customer has any ({_status_error(exc)}).")
        return None
    labels = [_partner_plan_label(item) for item in bought]
    log.info("  Partner Center savings plans: %d", len(bought))
    if bought and via_lighthouse:
        notes.append("Savings plans: Partner Center shows "
                     f"{_partner_plan_phrase(labels)} for this customer. Lighthouse does not "
                     "delegate savings plans, so utilization was not read and the health tab "
                     "was left out.")
    elif bought:
        pronoun = "it" if len(bought) == 1 else "them"
        notes.append("Savings plans: Partner Center shows "
                     f"{_partner_plan_phrase(labels)} for this customer, but Azure did not "
                     f"return {pronoun}, so the health tab was left out. Owner or Reader on "
                     "each savings plan lets this account read utilization.")
    else:
        log.info("  Partner Center confirms this customer has no savings plans.")
    return bought


def _confirm_partner_reservations(session, notes, via_lighthouse=False):
    """When Azure listed no reservations, ask Partner Center if any were purchased.

    Returns the reservations found, or None when Partner Center could not be asked.
    None found is a finished check: the caller leaves the step done.
    via_lighthouse means the Azure list was not called. A partner-tenant token
    would return the partner's own reservations.
    """
    customer = session.tenant
    log.info("  Checking Partner Center for reservations on this customer...")
    try:
        bought = list_partner_reservations(session, customer)
    except Cancelled:
        raise
    except NotSignedIn:
        raise
    except AzureApiError as exc:
        log.info("  Partner Center check couldn't run (%s).", _status_error(exc))
        if via_lighthouse:
            notes.append("Reservations: Lighthouse cannot read them, and Partner Center could "
                         "not confirm whether this customer has any "
                         f"({_status_error(exc)}).")
        else:
            notes.append("Reservations: Azure listed none, and Partner Center could not confirm "
                         f"whether this customer has any ({_status_error(exc)}).")
        return None
    log.info("  Partner Center reservations: %d", len(bought))
    if bought and via_lighthouse:
        notes.append("Reservations: Partner Center shows "
                     f"{_partner_reservation_phrase(bought)} for this customer. Lighthouse does "
                     "not delegate reservations, so utilization was not read and current "
                     "coverage is left off the VM Reservations tab.")
    elif bought:
        pronoun = "it" if len(bought) == 1 else "them"
        notes.append("Reservations: Partner Center shows "
                     f"{_partner_reservation_phrase(bought)} for this customer, but Azure did not "
                     f"return {pronoun}, so current coverage is left off the VM Reservations tab. "
                     "Reservations Reader, or Owner on each reservation, lets this account read them.")
    else:
        log.info("  Partner Center confirms this customer has no reservations.")
    return bought


# ---- Advisor score -------------------------------------------------------

_SCORE_CATEGORIES = {"advisor": "Overall", "cost": "Cost", "highavailability": "Reliability",
                     "security": "Security", "operationalexcellence": "Operational excellence",
                     "performance": "Performance"}


def _score_pct(value):
    score = _money(value)
    return round(score * 100 if 0 < score <= 1 else score, 1)


def _pull_advisor_score(session, sub):
    """(latest score rows, monthly history rows) for one subscription."""
    latest, history = [], []
    for item in _paged(session, f"/subscriptions/{sub['id']}/providers/Microsoft.Advisor/"
                                f"advisorScore?api-version={ADVISOR_API_VERSION}"):
        category = _SCORE_CATEGORIES.get((item.get("name") or "").lower())
        if not category:
            continue
        props = item.get("properties") or {}
        last = props.get("lastRefreshedScore") or {}
        latest.append({"Subscription": sub["name"], "Category": category,
                       "Score": _score_pct(last.get("score")),
                       "Potential increase": _score_pct(last.get("potentialScoreIncrease")),
                       "Impacted resources": last.get("impactedResourceCount") or 0,
                       "Consumption units": round(_money(last.get("consumptionUnits")), 2),
                       "Refreshed": (last.get("date") or "")[:10]})
        series = {(s.get("aggregationLevel") or "").lower(): s.get("scoreHistory") or []
                  for s in props.get("timeSeries") or []}
        for point in series.get("month") or series.get("week") or []:
            history.append({"Subscription": sub["name"], "Category": category,
                            "Date": (point.get("date") or "")[:10],
                            "Score": _score_pct(point.get("score"))})
    return latest, history


# ---- tag compliance ------------------------------------------------------

_TAGGED_RESOURCES_QUERY = "resources | project id = tolower(id), type, tags"


def _pull_tag_compliance(session, subs, resource_rows, month_cols, required_tags):
    """One row per costed resource that still exists, with its value for each required tag."""
    found = {r["id"]: r for r in _graph(session, subs, _TAGGED_RESOURCES_QUERY,
                                        what="tag compliance") if r.get("id")}
    rows = []
    for entry in resource_rows:
        info = found.get((entry["Resource"] or "").lower())
        if not info:
            continue
        cost = sum(entry.get(m) or 0.0 for m in month_cols)
        if cost <= 0:
            continue
        tags = {str(k).lower(): str(v or "").strip() for k, v in (info.get("tags") or {}).items()}
        rows.append({"Resource": entry["Resource"], "Subscription": entry["Subscription name"],
                     "Resource Group": entry["Resource group name"],
                     "Resource type": info.get("type") or "", "Period cost": round(cost, 2),
                     **{tag: tags.get(tag.lower(), "") for tag in required_tags}})
    return rows


# ---- orchestration -------------------------------------------------------

def _write_csv(path, columns, rows):
    with open(path, "w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)
    return path


PATH_KEYS = ("resources_csv", "reservations_csv", "advisor_csv", "vmadvisor_csv", "vms_csv",
             "existing_csv", "retirements_csv", "retirementsdetail_csv", "waste_csv",
             "hybrid_benefit_csv", "forecast_csv", "budgets_csv", "tags_csv",
             "savings_plans_csv", "advisor_score_csv", "advisor_score_history_csv",
             "tag_compliance_csv")
COST_TYPES = ("ActualCost", "AmortizedCost")


def _call_tracked(session, sub, fn):
    """Run fn while the progress line names this subscription as in flight."""
    progress = getattr(session, "progress", None)
    if progress is not None:
        progress.begin(sub["name"])
    label = getattr(session, "status_label", "") or ""
    try:
        with _query_for(sub["name"]):
            _emit_status(session, "querying", label)
            try:
                result = fn()
            except Exception:
                raise
            else:
                _emit_status(session, "done", label)
                return result
    finally:
        if progress is not None:
            progress.end(sub["name"])


def _each_sub(subs, job, label, notes, session):
    """Run job(sub) for every subscription in parallel; failures become notes."""
    out = []
    session.status_label = label
    progress = getattr(session, "progress", None)
    if progress is not None:
        progress.phase(label, len(subs))
    pool = ThreadPoolExecutor(max_workers=MAX_WORKERS)
    try:
        futures = {pool.submit(_call_tracked, session, sub, lambda sub=sub: job(sub)): sub
                   for sub in subs}
        for future in as_completed(futures):
            sub = futures[future]
            _raise_if_cancelled(session)
            try:
                out.append((sub, future.result()))
            except Cancelled:
                raise
            except CancelledError:
                raise Cancelled("Cancelled.")
            except NotSignedIn:
                raise
            except AzureApiError as exc:
                notes.append(f"{sub['name']}: {label} skipped ({exc})")
                log.info("    %s: %s skipped (%s)", sub["name"], label, exc)
                _emit_status_for(session, sub["name"], "skipped", _status_error(exc))
    finally:
        # wait=False so a cancel doesn't sit behind calls that are still running.
        pool.shutdown(wait=False, cancel_futures=True)
    return out


def pull_tenant(tenant, start, end, out_dir, include_advisor=True, include_vms=True,
                include_existing=True, include_retirements=True, subscription_ids=None,
                cost_type="ActualCost", tag_key=None, include_waste=True,
                include_hybrid_benefit=True, include_forecast=True, include_budgets=True,
                include_savings_plans=True, include_advisor_score=True, required_tags=None,
                via_lighthouse=False, cancel=None, on_status=None):
    """Pull every subscription in a tenant and write upload-compatible CSVs.

    subscription_ids limits the pull to those subscriptions (None = all).
    required_tags, when given, adds a tag compliance check for those tag names.
    cancel is a threading.Event; setting it (or calling abort) stops the pull
    and raises Cancelled.
    Returns a dict of paths (PATH_KEYS; None where there was nothing to write)
    plus subscription_count, currencies and notes (non-fatal problems to show).
    """
    months = _month_count(start, end)
    if months < 1:
        raise AzureApiError("The start month must be on or before the end month.")
    if months > MAX_MONTHS_TOTAL:
        raise AzureApiError(f"Choose at most {MAX_MONTHS_TOTAL} months.")
    if cost_type not in COST_TYPES:
        raise AzureApiError(f"Unknown cost view: {cost_type}")
    session, subs = connect(tenant, allow_sign_in=False, via_lighthouse=via_lighthouse)
    session.cancel = cancel
    session.on_status = on_status
    session.status_label = ""
    session.cost_type = cost_type
    _raise_if_cancelled(session)
    if subscription_ids is not None:
        wanted = {s.lower() for s in subscription_ids}
        subs = [s for s in subs if s["id"].lower() in wanted]
    if not subs:
        if session.via_lighthouse:
            raise AzureApiError("No subscriptions are delegated through Lighthouse for customer "
                                f"tenant {tenant}. Confirm the registration includes them and "
                                "that this account can see them.")
        raise AzureApiError(f"No subscriptions are selected or visible in tenant {tenant} for "
                            "the signed-in account.")
    chunks = list(_chunks(start, end))
    access = " through Lighthouse" if session.via_lighthouse else ""
    log.info("  Azure tenant %s%s: %d subscription(s), %d month(s), %s", session.tenant, access,
             len(subs), months, "amortized" if cost_type == "AmortizedCost" else "actual cost")
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    notes, currencies, resource_rows, commitment_rows = [], set(), [], []
    all_months, succeeded = set(), 0
    active = [s for s in subs if s["state"].lower() in ACTIVE_SUB_STATES]
    tags = list(dict.fromkeys(t.strip() for t in required_tags or [] if t and str(t).strip()))

    progress = _Progress()
    session.progress = progress
    progress.__enter__()
    try:
        session.status_label = "Costs"
        _announce_plan(session, subs, _pull_steps(
            active, include_advisor, include_vms, include_existing, include_retirements,
            include_waste, include_hybrid_benefit, include_forecast, include_budgets,
            tag_key, include_savings_plans, include_advisor_score, tags))
        progress.phase(f"pulling costs for {len(subs)} subscription(s)", len(subs))
        log.info("  Pulling costs for %d subscription(s). A status line is written every "
                 "%d seconds while Azure is still working.", len(subs), PROGRESS_EVERY)

        def cost_job(sub):
            log.info("    Querying %s...", sub["name"])
            started = time.monotonic()
            result = _call_tracked(session, sub,
                                   lambda: _pull_subscription_costs(session, sub, chunks))
            return result, time.monotonic() - started

        pool = ThreadPoolExecutor(max_workers=MAX_WORKERS)
        try:
            futures = {pool.submit(cost_job, sub): sub for sub in subs}
            for future in as_completed(futures):
                sub = futures[future]
                _raise_if_cancelled(session)
                try:
                    (usage, commitments, sub_currencies, sub_notes), elapsed = future.result()
                except Cancelled:
                    raise
                except CancelledError:
                    raise Cancelled("Cancelled.")
                except NotSignedIn:
                    raise
                except AzureApiError as exc:
                    if getattr(exc, "status", None) in (401, 403):
                        notes.append(f"{sub['name']}: no access to cost data ({exc}). Check the "
                                     "cost visibility policy in Partner Center and that you have "
                                     "Cost Management Reader on this subscription.")
                    else:
                        notes.append(f"{sub['name']}: cost data skipped ({exc})")
                    log.info("    %s: cost data skipped (%s)", sub["name"], exc)
                    _emit_status_for(session, sub["name"], "skipped", _status_error(exc))
                    continue
                succeeded += 1
                notes.extend(sub_notes)
                currencies |= sub_currencies
                for entry in usage.values():
                    rg = _RG_RE.search(entry["resource"])
                    resource_rows.append({"Subscription name": sub["name"],
                                          "Resource group name": rg.group(1) if rg else "",
                                          "Resource": entry["resource"],
                                          "Service category": entry["service"],
                                          **entry["months"]})
                    all_months.update(entry["months"])
                for arn, by_month in commitments.items():
                    commitment_rows.append({"Subscription name": sub["name"], "ARN": arn, **by_month})
                    all_months.update(by_month)
                log.info("    %s: %s cost rows, %d commitment(s) in %s", sub["name"],
                         f"{len(usage):,}", len(commitments), format_duration(elapsed))
                _emit_status_for(session, sub["name"], "done", f"{len(usage):,} cost rows")
        finally:
            pool.shutdown(wait=False, cancel_futures=True)

        if not succeeded:
            raise AzureApiError("No cost data could be read from any subscription. "
                                + (notes[0] if notes else ""))
        if not all_months:
            raise AzureApiError("Azure returned no costs for the chosen months.")
        month_cols = sorted(all_months)
        result = {"subscription_count": len(subs), "currencies": sorted(currencies), "notes": notes,
                  "cost_type": cost_type, "tag_key": None, **{key: None for key in PATH_KEYS}}
        progress.phase("writing the cost file")
        log.info("  Writing the cost file (%s resource rows)...", f"{len(resource_rows):,}")
        with _RunPhase(session, "Cost file"):
            result["resources_csv"] = _write_csv(out_dir / "azure_resources.csv",
                                                 RESOURCE_COLUMNS + month_cols, resource_rows)
            log.info("  Cost file written.")
        if commitment_rows:
            result["reservations_csv"] = _write_csv(out_dir / "azure_reservations.csv",
                                                    ["Subscription name", "ARN"] + month_cols,
                                                    commitment_rows)
        if currencies - {"USD"}:
            notes.append("Costs are in " + ", ".join(sorted(currencies)) + "; the report labels "
                         "amounts with $.")

        if include_advisor and active:
            log.info("  Checking Advisor recommendations...")
            session.status_label = "Advisor"
            progress.phase("Advisor recommendations", len(active))
            advisor_rows = []
            pool = ThreadPoolExecutor(max_workers=MAX_WORKERS)
            try:
                futures = {pool.submit(_call_tracked, session, s, lambda s=s: _pull_advisor(session, s)): s
                           for s in active}
                for future in as_completed(futures):
                    sub = futures[future]
                    _raise_if_cancelled(session)
                    try:
                        advisor_rows.extend(future.result())
                    except Cancelled:
                        raise
                    except CancelledError:
                        raise Cancelled("Cancelled.")
                    except AzureApiError as exc:
                        notes.append(f"{sub['name']}: Advisor recommendations skipped ({exc})")
                        log.info("    %s: Advisor recommendations skipped (%s)", sub["name"], exc)
                        _emit_status_for(session, sub["name"], "skipped", _status_error(exc))
            finally:
                pool.shutdown(wait=False, cancel_futures=True)
            log.info("  Advisor: %d cost recommendation(s)", len(advisor_rows))
            if advisor_rows:
                result["advisor_csv"] = _write_csv(out_dir / "azure_advisor.csv", ADVISOR_COLUMNS,
                                                   advisor_rows)
                vm_rows = [r for r in advisor_rows if r["_vm"] and r["Sku"] and r["Region"]]
                if vm_rows:
                    result["vmadvisor_csv"] = _write_csv(out_dir / "azure_advisor_vm.csv",
                                                         VM_ADVISOR_COLUMNS, vm_rows)
        if include_vms and active:
            log.info("  Reading the VM inventory...")
            progress.phase("VM inventory")
            with _RunPhase(session, "VMs") as phase:
                try:
                    vms = _pull_vms(session, active)
                    log.info("  VM inventory: %d virtual machine(s)", len(vms))
                    if vms:
                        result["vms_csv"] = _write_csv(out_dir / "azure_vms.csv", VM_COLUMNS, vms)
                except AzureApiError as exc:
                    phase.skip()
                    notes.append(f"VM inventory skipped ({exc})")
        if include_existing:
            log.info("  Reading reservations...")
            progress.phase("reservations")
            with _RunPhase(session, "Reservations") as phase:
                try:
                    if session.via_lighthouse:
                        log.info("  Reservations are not delegated through Lighthouse. "
                                 "Asking Partner Center...")
                        bought = _confirm_partner_reservations(session, notes, via_lighthouse=True)
                        if bought is None or bought:
                            phase.skip()
                    else:
                        existing = _pull_existing_reservations(session)
                        log.info("  Existing reservations: %d", len(existing))
                        if existing:
                            result["existing_csv"] = _write_csv(
                                out_dir / "azure_existing_reservations.csv",
                                EXISTING_RI_COLUMNS, existing)
                        elif _confirm_partner_reservations(session, notes):
                            phase.skip()
                except NotSignedIn:
                    raise
                except AzureApiError as exc:
                    if session.via_lighthouse or getattr(exc, "status", None) in (401, 403):
                        # Partner Center confirming none is a finished check, not a missing role.
                        bought = _confirm_partner_reservations(
                            session, notes, via_lighthouse=session.via_lighthouse)
                        if bought is None or bought:
                            phase.skip()
                    else:
                        phase.skip()
                        notes.append(f"Existing reservations skipped ({exc})")
        if include_retirements and active:
            log.info("  Checking service retirements...")
            progress.phase("service retirements")
            with _RunPhase(session, "Retirements") as phase:
                try:
                    summary, detail = _pull_retirements(session, active)
                    log.info("  Service retirements: %d feature(s), %d resource(s)", len(summary),
                             len(detail))
                    if summary:
                        result["retirements_csv"] = _write_csv(out_dir / "azure_retirements.csv",
                                                               RETIREMENT_COLUMNS, summary)
                        result["retirementsdetail_csv"] = _write_csv(
                            out_dir / "azure_retirements_detail.csv", RETIREMENT_DETAIL_COLUMNS,
                            detail)
                except NotSignedIn:
                    raise
                except AzureApiError as exc:
                    phase.skip()
                    notes.append(f"Service retirements skipped ({exc})")

        if include_waste and active:
            log.info("  Checking for idle resources...")
            progress.phase("idle resources")
            with _RunPhase(session, "Idle resources") as phase:
                try:
                    last = month_cols[-1]
                    last_cost = {(r["Resource"] or "").lower(): r.get(last, 0) for r in resource_rows}
                    waste, waste_notes = _pull_waste(session, active, last_cost)
                    notes.extend(waste_notes)
                    log.info("  Waste checks: %d item(s)", len(waste))
                    if waste:
                        result["waste_csv"] = _write_csv(out_dir / "azure_waste.csv", WASTE_COLUMNS,
                                                         waste)
                except AzureApiError as exc:
                    phase.skip()
                    notes.append(f"Idle resources skipped ({exc})")
        if include_hybrid_benefit and active:
            log.info("  Checking Hybrid Benefit...")
            progress.phase("Hybrid Benefit")
            with _RunPhase(session, "Hybrid Benefit") as phase:
                try:
                    ahb, ahb_notes = _pull_hybrid_benefit(session, active)
                    notes.extend(ahb_notes)
                    log.info("  Hybrid Benefit: %d eligible resource(s)", len(ahb))
                    if ahb:
                        result["hybrid_benefit_csv"] = _write_csv(
                            out_dir / "azure_hybrid_benefit.csv", AHB_COLUMNS, ahb)
                except AzureApiError as exc:
                    phase.skip()
                    notes.append(f"Hybrid Benefit skipped ({exc})")
        if include_forecast and active:
            log.info("  Reading the forecast...")
            totals = defaultdict(lambda: [0.0, 0.0])
            for _, by_month in _each_sub(active, lambda s: _pull_forecast(session, s),
                                         "Forecast", notes, session):
                for month, (actual, forecast) in by_month.items():
                    totals[month][0] += actual
                    totals[month][1] += forecast
            rows = [{"Month": m, "Actual": round(a, 2), "Forecast": round(f, 2),
                     "Projected total": round(a + f, 2)} for m, (a, f) in sorted(totals.items())]
            log.info("  Forecast: %d month(s)", len(rows))
            if any(r["Projected total"] for r in rows):
                result["forecast_csv"] = _write_csv(out_dir / "azure_forecast.csv",
                                                    FORECAST_COLUMNS, rows)
        if include_budgets and active:
            log.info("  Reading budgets...")
            budgets = [row for _, rows in _each_sub(active, lambda s: _pull_budgets(session, s),
                                                    "Budgets", notes, session) for row in rows]
            log.info("  Budgets: %d", len(budgets))
            if budgets:
                result["budgets_csv"] = _write_csv(out_dir / "azure_budgets.csv", BUDGET_COLUMNS,
                                                   budgets)
        if tag_key:
            log.info("  Reading costs by tag '%s'...", tag_key)
            by_value = defaultdict(lambda: defaultdict(float))
            for _, per_sub in _each_sub(subs, lambda s: _pull_tag_costs(session, s, chunks, tag_key),
                                        "Tag costs", notes, session):
                for value, by_month in per_sub.items():
                    for month, cost in by_month.items():
                        by_value[value][month] += cost
            rows = [{"Tag value": value, **{m: round(c, 2) for m, c in by_month.items()}}
                    for value, by_month in by_value.items()]
            log.info("  Costs by tag '%s': %d value(s)", tag_key, len(rows))
            if rows:
                result["tags_csv"] = _write_csv(out_dir / "azure_tag_costs.csv",
                                                ["Tag value"] + month_cols, rows)
                result["tag_key"] = tag_key
        if include_savings_plans:
            log.info("  Reading savings plans...")
            progress.phase("savings plans")
            with _RunPhase(session, "Savings plans") as phase:
                try:
                    if session.via_lighthouse:
                        log.info("  Savings plans are not delegated through Lighthouse. "
                                 "Asking Partner Center...")
                        bought = _confirm_partner_savings(session, notes, via_lighthouse=True)
                        if bought is None or bought:
                            phase.skip()
                    else:
                        plans = _pull_savings_plans(session)
                        log.info("  Savings plans: %d", len(plans))
                        if plans:
                            result["savings_plans_csv"] = _write_csv(
                                out_dir / "azure_savings_plans.csv", SAVINGS_PLAN_COLUMNS, plans)
                        elif _confirm_partner_savings(session, notes):
                            phase.skip()
                except NotSignedIn:
                    raise
                except AzureApiError as exc:
                    if getattr(exc, "status", None) in (401, 403):
                        # Partner Center confirming none is a finished check, not a skip.
                        bought = _confirm_partner_savings(session, notes)
                        if bought is None or bought:
                            phase.skip()
                    else:
                        phase.skip()
                        notes.append(f"Savings plans skipped ({exc})")
        if include_advisor_score and active:
            log.info("  Reading Advisor scores...")
            latest, history = [], []
            for _, (sub_latest, sub_history) in _each_sub(
                    active, lambda s: _pull_advisor_score(session, s), "Advisor score", notes,
                    session):
                latest.extend(sub_latest)
                history.extend(sub_history)
            log.info("  Advisor score: %d score(s)", len(latest))
            if latest:
                result["advisor_score_csv"] = _write_csv(out_dir / "azure_advisor_score.csv",
                                                         ADVISOR_SCORE_COLUMNS, latest)
            if history:
                result["advisor_score_history_csv"] = _write_csv(
                    out_dir / "azure_advisor_score_history.csv", ADVISOR_SCORE_HISTORY_COLUMNS,
                    history)
        if tags and active:
            log.info("  Checking tag compliance...")
            progress.phase("tag compliance")
            with _RunPhase(session, "Tag compliance") as phase:
                try:
                    compliance = _pull_tag_compliance(session, active, resource_rows, month_cols, tags)
                    log.info("  Tag compliance: %d costed resource(s), %d required tag(s)",
                             len(compliance), len(tags))
                    if compliance:
                        result["tag_compliance_csv"] = _write_csv(
                            out_dir / "azure_tag_compliance.csv", TAG_COMPLIANCE_COLUMNS + tags,
                            compliance)
                except NotSignedIn:
                    raise
                except AzureApiError as exc:
                    phase.skip()
                    notes.append(f"Tag compliance skipped ({exc})")
        for path_key in PATH_KEYS:
            if result[path_key]:
                result[path_key] = str(result[path_key])
        return result
    finally:
        progress.close()
