"""Cloud TAM Cadence Report local web server.
Runs only on localhost. Uploaded files are staged in a temporary folder and
removed after each request. Start with: python server.py
"""
import io, json, logging, re, shutil, socket, tempfile, threading, traceback, webbrowser
import console_log
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from inscape_to_pivot import convert_inscape_to_pivot
from vantage_to_pivot import convert_vantage_to_pivot
from gcp_to_pivot import convert_gcp_to_pivot
from aws_to_pivot import convert_aws_to_pivot
from build_tam_dashboard_engine import generate_dashboard
import azure_cost_api as azure_api

HOST, PORT = "127.0.0.1", 8000
THIS_DIR = Path(__file__).resolve().parent
console_log.install()
log = logging.getLogger("dashboard")

class UploadedFile:
    def __init__(self, filename, path):
        self.filename, self.path = filename, path

def _parse_part_headers(raw):
    out = {}
    for line in raw.split(b"\r\n"):
        try: text = line.decode("utf-8", "replace")
        except Exception: continue
        if ":" in text:
            k, _, v = text.partition(":")
            out[k.strip().lower()] = v.strip()
    return out

def _disposition_params(value):
    return {m.group(1).lower(): m.group(2)
            for m in re.finditer(r'(\w+)="([^"]*)"', value or "")}

def parse_multipart(rfile, content_type, content_length, tmp_dir):
    match = re.search(r'boundary="?([^";]+)"?', content_type or "")
    if not match:
        raise ValueError("Malformed upload: no multipart boundary.")
    boundary = match.group(1).encode("utf-8")
    delimiter = b"\r\n--" + boundary
    form, files, seq = {}, {}, 0
    remaining, chunk_size, buffer = content_length, 256 * 1024, b"\r\n"
    def read_more():
        nonlocal remaining
        if remaining <= 0: return b""
        block = rfile.read(min(chunk_size, remaining))
        remaining -= len(block)
        return block
    while True:
        while delimiter not in buffer:
            block = read_more()
            if not block: return form, files
            buffer += block
        _, _, buffer = buffer.partition(delimiter)
        while len(buffer) < 2:
            block = read_more()
            if not block: return form, files
            buffer += block
        if buffer[:2] == b"--": break
        buffer = buffer.lstrip(b"\r\n")
        while b"\r\n\r\n" not in buffer:
            block = read_more()
            if not block: return form, files
            buffer += block
        raw_headers, _, buffer = buffer.partition(b"\r\n\r\n")
        params = _disposition_params(_parse_part_headers(raw_headers).get("content-disposition", ""))
        field, filename = params.get("name"), params.get("filename")
        if not field: continue
        if filename:
            safe = re.sub(r"[^A-Za-z0-9._-]+", "_", filename) or "upload"
            part_dir = Path(tmp_dir) / "parts" / str(seq); seq += 1
            part_dir.mkdir(parents=True, exist_ok=True)
            target = part_dir / safe
            sink = open(target, "wb")
        else:
            sink = io.BytesIO()
        keep = len(delimiter)
        while True:
            index = buffer.find(delimiter)
            if index != -1:
                sink.write(buffer[:index]); buffer = buffer[index:]; break
            if len(buffer) > keep:
                sink.write(buffer[:-keep]); buffer = buffer[-keep:]
            block = read_more()
            if not block:
                sink.write(buffer); buffer = b""; break
            buffer += block
        if filename:
            sink.close()
            files.setdefault(field, []).append(UploadedFile(filename, str(target)))
        else:
            form[field] = sink.getvalue().decode("utf-8", "replace")
            sink.close()
    return form, files

def _safe_customer_filename(customer):
    return re.sub(r'[\\/:*?"<>|]+', "", customer).strip() or "Customer"

def _is_excel(filename):
    return (filename or "").lower().endswith((".xlsx", ".xls"))

def _header_of(path, max_bytes=65536):
    try:
        with open(path, "r", encoding="utf-8-sig", errors="replace") as fh:
            line = fh.readline(max_bytes)
            while line and not line.strip(): line = fh.readline(max_bytes)
            if line.lower().strip().strip('"').startswith("sep="):
                line = fh.readline(max_bytes)
                while line and not line.strip(): line = fh.readline(max_bytes)
            return line
    except Exception:
        return ""

def _columns_of(header):
    return {p.strip().strip('"').lower() for p in re.split(r"[,;\t]", header or "") if p.strip()}

def _detect_source_type(cloud_source, filename, header):
    if _is_excel(filename): return "xlsx"
    choice = (cloud_source or "auto").strip().lower()
    if choice in ("inscape", "vantage", "gcp", "aws", "xlsx"): return choice
    cols = [c.strip().strip('"').lower() for c in (header or "").split(",")]
    colset = set(cols)
    if {"provider", "service", "account name"} <= colset: return "vantage"
    if {"service description", "project name"} <= colset: return "gcp"
    if cols and cols[0] == "service" and any(c.startswith("total costs") for c in cols): return "aws"
    if any(re.fullmatch(r"\d{4}-\d{2}", c) for c in cols): return "inscape"
    name = (filename or "").lower()
    for token, role in (("_vantage", "vantage"), ("_gcp", "gcp"), ("_aws", "aws")):
        if token in name: return role
    return "inscape"

_FILE_RULES = [
    ("advisor", {"recommendation", "recommended action 1"}, set()),
    ("advisor", {"recommendation", "sku", "region"}, set()),
    ("advisor", {"recommendation", "business impact"}, set()),
    ("advisor", {"recommendation", "potential annual cost savings"}, set()),
    ("vms", {"name", "operating system", "size"}, set()),
    ("vms", {"name", "subscription", "resource group", "size"}, {"reservation id"}),
    ("existing_ri", {"reservation id", "product name"}, set()),
    ("existing_ri", {"reservation order id"}, set()),
    ("retirementsdetail", {"retiring feature", "resource name"}, set()),
    ("retirementsdetail", {"retiring feature", "resource group"}, set()),
    ("retirements", {"retiring feature"}, set()),
    ("retirements", {"service name", "retirement date"}, set()),
    ("reservations", {"arn", "subscription name"}, set()),
    ("reservations", {"arn", "subscription id"}, set()),
]
ROLE_LABELS = {"advisor":"Azure Advisor", "vms":"Virtual machine inventory",
 "existing_ri":"Existing reservations", "retirements":"Service retirements",
 "retirementsdetail":"Retirement details", "reservations":"Reservations / ARN",
 "savingsplan":"Savings plan"}
_MULTI_ROLES = {"advisor"}

def classify_upload(filename, header_line, sample_text=""):
    cols = _columns_of(header_line)
    if not cols: return None
    if "arn" in cols and ({"subscription name", "subscription id"} & cols):
        body = (sample_text or "").lower()
        return "savingsplan" if ("savingsplan" in body or "_sp_" in body) else "reservations"
    for role, required, disqualify in _FILE_RULES:
        if required <= cols and not (disqualify & cols): return role
    return None

def route_uploads(uploads):
    routed, unknown = {}, []
    for upload in uploads:
        sample = Path(upload.path).read_text(encoding="utf-8-sig", errors="replace")[:131072]
        role = classify_upload(upload.filename, _header_of(upload.path), sample)
        if role is None: unknown.append(upload)
        elif role in _MULTI_ROLES: routed.setdefault(role, []).append(upload)
        elif role not in routed: routed[role] = [upload]
        else: unknown.append(upload)
    return routed, unknown

def _pick_vm_advisor(paths):
    best = None
    for path in paths or []:
        cols = _columns_of(_header_of(path))
        if not (cols & {"sku", "recommended sku"}) or not (cols & {"region", "location"}): continue
        score = 2 if cols & {"recommended quantity", "quantity"} else 1
        if best is None or score > best[0]: best = (score, path)
    return best[1] if best else None

def _first_file(files, field):
    got = files.get(field) or []
    return got[0] if got else None

def _route_extras(files):
    routed, unrecognised = route_uploads(list(files.get("extra_files") or []))
    for upload in unrecognised: log.warning("  Not recognised, ignored: %s", upload.filename)
    return routed

def _routed_one(routed, role):
    got = routed.get(role, [])
    return got[0].path if got else None

def build_report(form, files, tmp_path, cancel=None):
    def first(field): return _first_file(files, field)
    customer, resources_file = form.get("customer_name"), first("resources_file")
    reservations_file, savingsplan_file = first("reservations_file"), first("savingsplan_file")
    routed = _route_extras(files)
    def routed_paths(role): return [u.path for u in routed.get(role, [])]
    advisor_paths = routed_paths("advisor") or [u.path for u in files.get("advisor_file", [])]
    for u in files.get("vmadvisor_file", []):
        if u.path not in advisor_paths: advisor_paths.append(u.path)
    if reservations_file is None and routed.get("reservations"):
        reservations_file = routed["reservations"][0]
    if savingsplan_file is None and routed.get("savingsplan"):
        savingsplan_file = routed["savingsplan"][0]
    if not customer: raise ValueError("Please enter a customer name.")
    if not resources_file: raise ValueError("Please choose a cost / resources file.")
    is_excel = _is_excel(resources_file.filename)
    resources_path = tmp_path / ("resources.xlsx" if is_excel else "resources.csv")
    shutil.move(resources_file.path, resources_path)
    source_type = _detect_source_type(form.get("cloud_source"), resources_file.filename,
                                      "" if is_excel else _header_of(resources_path))
    log.info("  Cost file: %s (%.1f MB)", resources_file.filename, resources_path.stat().st_size/1048576)
    log.info("  Detected source: %s", source_type)
    reservations_path = reservations_file.path if reservations_file else None
    savingsplan_path = savingsplan_file.path if savingsplan_file else None
    for role in ("vms","existing_ri","retirements","retirementsdetail","reservations","savingsplan"):
        if routed.get(role): log.info("  %s: %s", ROLE_LABELS[role], routed[role][0].filename)
    if source_type == "xlsx": source = resources_path
    else:
        source = tmp_path / f"{_safe_customer_filename(customer)} Pivot.xlsx"
        if source_type == "inscape":
            convert_inscape_to_pivot(resources_path, source, reservations_path, savingsplan_path,
                                     str(form.get("include_commitments", "")).lower()=="true")
        elif source_type == "vantage": convert_vantage_to_pivot(resources_path, source)
        elif source_type == "gcp": convert_gcp_to_pivot(resources_path, source)
        elif source_type == "aws": convert_aws_to_pivot(resources_path, source)
        else: raise ValueError(f"Unsupported cost source type: {source_type}")
    if cancel is not None and cancel.is_set():
        raise azure_api.Cancelled("Cancelled.")
    name, payload, extras = _render_report(
        customer, source, form, files, routed, advisor_paths,
        _pick_vm_advisor(advisor_paths), {}, tmp_path)
    return name, payload, [], extras

def _form_list(form, field):
    return [v.strip() for v in (form.get(field) or "").split(",") if v.strip()]

def _sections(form):
    """Report sections to build; None (all) when the form doesn't say."""
    return _form_list(form, "sections") if "sections" in form else None

def _outputs(form):
    """Files to save. A request that doesn't say keeps every format."""
    if "outputs" not in form:
        return ["xlsx", "web", "pdf", "pptx"]
    return _form_list(form, "outputs") or ["xlsx"]

def _top_n(form):
    try:
        return min(max(int(form.get("top_n") or 0), 1), 100) if form.get("top_n") else None
    except ValueError:
        return None

def _render_report(customer, source, form, files, routed, advisor_paths, vmadvisor_path,
                   pulled, tmp_path):
    """pulled: CSV paths from the Azure pull, used where nothing was uploaded."""
    def pick(role, field, pulled_key):
        upload = _first_file(files, field)
        return (_routed_one(routed, role) or (upload.path if upload else None)
                or pulled.get(pulled_key))
    out_name = f"{_safe_customer_filename(customer)} Azure Cost Executive Dashboard.xlsx"
    out_path = tmp_path / out_name
    result = generate_dashboard(customer=customer, source_paths=[source], output_path=out_path,
        avs_handling="separate", advisor_csv=advisor_paths or None,
        vms_csv=pick("vms", "vms_file", "vms_csv"),
        vmadvisor_csv=vmadvisor_path,
        existing_csv=pick("existing_ri", "existing_ri_file", "existing_csv"),
        retirements_csv=pick("retirements", "retirements_file", "retirements_csv"),
        retirementsdetail_csv=pick("retirementsdetail", "retirementsdetail_file",
                                   "retirementsdetail_csv"),
        types=form.get("rec_types") or None,
        exclude_types=_form_list(form, "exclude_types"), sections=_sections(form),
        waste_csv=pulled.get("waste_csv"), hybrid_benefit_csv=pulled.get("hybrid_benefit_csv"),
        forecast_csv=pulled.get("forecast_csv"), budgets_csv=pulled.get("budgets_csv"),
        tags_csv=pulled.get("tags_csv"), tag_key=pulled.get("tag_key"),
        savings_plans_csv=pulled.get("savings_plans_csv"),
        advisor_score_csv=pulled.get("advisor_score_csv"),
        advisor_score_history_csv=pulled.get("advisor_score_history_csv"),
        tag_compliance_csv=pulled.get("tag_compliance_csv"), top_n=_top_n(form),
        outputs=_outputs(form))
    log.info("  Built %d months, total spend $%.2f", result["month_count"], result["total_spend"])
    extras = []
    for key, field in (("web", "html_path"), ("pdf", "pdf_path"), ("pptx", "pptx_path")):
        made = result.get(field)
        if made and Path(made).is_file():
            extras.append((key, Path(made).name, Path(made).read_bytes()))
    payload = out_path.read_bytes() if "xlsx" in _outputs(form) else b""
    return out_name, payload, extras

def build_report_from_azure(form, files, tmp_path, cancel=None, on_status=None):
    customer = (form.get("customer_name") or "").strip()
    if not customer: raise ValueError("Please enter a customer name.")
    start = azure_api.parse_month(form.get("start_month"), "start month")
    end = azure_api.parse_month(form.get("end_month"), "end month")
    routed = _route_extras(files)
    # Uploaded exports win over the API pull; using both would double count.
    uploaded_advisor = [u.path for u in routed.get("advisor", [])]
    for role in ("reservations", "savingsplan"):
        for upload in routed.pop(role, []):
            log.warning("  Ignored %s: reservation costs come from the Azure pull", upload.filename)
    sections = _sections(form)
    def wants(*names): return sections is None or any(n in sections for n in names)
    sub_ids = _form_list(form, "subscription_ids") if "subscription_ids" in form else None
    tag_key = (form.get("tag_key") or "").strip()
    pulled = azure_api.pull_tenant(
        form.get("tenant_id"), start, end, tmp_path / "azure",
        include_advisor=not uploaded_advisor and wants("optimization", "vm_reservations",
                                                       "recommendations"),
        include_vms="vms" not in routed and wants("vm_reservations"),
        include_existing="existing_ri" not in routed and wants("vm_reservations",
                                                               "reservation_health"),
        include_retirements=(not ({"retirements", "retirementsdetail"} & routed.keys())
                             and wants("retirements")),
        subscription_ids=sub_ids,
        cost_type=form.get("cost_type") or "ActualCost",
        tag_key=tag_key if tag_key and wants("tags") else None,
        include_waste=wants("waste"), include_hybrid_benefit=wants("hybrid_benefit"),
        include_forecast=wants("forecast"), include_budgets=wants("budgets"),
        include_savings_plans=wants("savings_plans"),
        include_advisor_score=wants("advisor_score"),
        required_tags=_form_list(form, "required_tags") if wants("tag_compliance") else None,
        via_lighthouse=str(form.get("lighthouse", "")).lower() in ("true", "1", "yes", "on"),
        cancel=cancel, on_status=on_status)
    source = tmp_path / f"{_safe_customer_filename(customer)} Pivot.xlsx"
    log.info("  Preparing the cost workbook...")
    convert_inscape_to_pivot(pulled["resources_csv"], source, pulled["reservations_csv"], None,
                             str(form.get("include_commitments", "")).lower() == "true")
    if uploaded_advisor:
        advisor_paths, vmadvisor = uploaded_advisor, _pick_vm_advisor(uploaded_advisor)
    else:
        advisor_paths = [pulled["advisor_csv"]] if pulled["advisor_csv"] else []
        vmadvisor = pulled["vmadvisor_csv"]
    for note in pulled["notes"]: log.warning("  %s", note)
    if cancel is not None and cancel.is_set():
        raise azure_api.Cancelled("Cancelled.")
    name, payload, extras = _render_report(
        customer, source, form, files, routed, advisor_paths, vmadvisor, pulled, tmp_path)
    return name, payload, pulled["notes"], extras

class Handler(BaseHTTPRequestHandler):
    server_version = "CloudTAMReport/1.1"
    def log_message(self, fmt, *args): pass
    def _send_text(self, status, message):
        body = message.encode("utf-8"); self.send_response(status)
        self.send_header("Content-Type","text/plain; charset=utf-8"); self.send_header("Content-Length",str(len(body)))
        self.end_headers(); self.wfile.write(body)
    def _send_json(self, status, obj):
        body = json.dumps(obj).encode(); self.send_response(status)
        self.send_header("Content-Type","application/json; charset=utf-8"); self.send_header("Content-Length",str(len(body)))
        self.end_headers(); self.wfile.write(body)
    def do_GET(self):
        route = self.path.split("?",1)[0]
        if route in ("/","/index.html"):
            page = THIS_DIR / "index.html"
            if not page.exists(): return self._send_text(500,"index.html was not found next to server.py.")
            body = page.read_bytes(); self.send_response(200)
            self.send_header("Content-Type","text/html; charset=utf-8"); self.send_header("Content-Length",str(len(body)))
            self.end_headers(); self.wfile.write(body)
        elif route == "/health": self._send_text(200,"Report generator is running.")
        else: self._send_text(404,"Not found.")
    def _from_this_page(self):
        # The Azure routes act with the signed-in CLI identity, so refuse
        # requests another site in the browser (or a rebound DNS name) sends.
        port = self.server.server_address[1]
        allowed = {f"localhost:{port}", f"127.0.0.1:{port}"}
        origin = self.headers.get("Origin")
        if origin and origin.split("://",1)[-1] not in allowed: return False
        return (self.headers.get("Host") or "") in allowed
    def do_POST(self):
        route = self.path.split("?",1)[0]
        if route == "/identify": return self._identify()
        builders = {"/generate": build_report, "/api/generate": build_report,
                    "/generate-from-azure": build_report_from_azure}
        if route in ("/azure/connect","/generate-from-azure") and not self._from_this_page():
            return self._send_text(403,"Forbidden.")
        if route == "/azure/connect": return self._azure_connect()
        if route not in builders: return self._send_text(404,"Not found.")
        tmp = tempfile.mkdtemp(prefix="tamreport_")
        try:
            length = int(self.headers.get("Content-Length") or 0)
            log.info("Report requested (%.1f MB uploaded)", length/1048576)
            form, files = parse_multipart(self.rfile, self.headers.get("Content-Type"), length, tmp)
            filename, payload, notes = builders[route](form, files, Path(tmp))[:3]
            self.send_response(200); self.send_header("Content-Type","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition",f'attachment; filename="{filename}"'); self.send_header("Content-Length",str(len(payload)))
            if notes: self.send_header("X-Report-Notes", json.dumps(notes[:25])[:6000])
            self.end_headers(); self.wfile.write(payload)
            log.info("  Delivered %s (%.1f MB)\n", filename, len(payload)/1048576)
        except ValueError as exc: log.warning("  %s\n",exc); self._send_text(400,str(exc))
        except Exception as exc: log.error("  Report failed: %s\n%s",exc,traceback.format_exc()); self._send_text(500,f"The report could not be generated: {exc}")
        finally: shutil.rmtree(tmp, ignore_errors=True)
    def _identify(self):
        tmp = tempfile.mkdtemp(prefix="tamident_")
        try:
            length = int(self.headers.get("Content-Length") or 0)
            _, files = parse_multipart(self.rfile,self.headers.get("Content-Type"),length,tmp)
            routed, unknown = route_uploads(list(files.get("extra_files") or []))
            self._send_json(200,{"recognised":[{"role":r,"label":ROLE_LABELS.get(r,r),"files":[u.filename for u in v]} for r,v in routed.items()],"unknown":[u.filename for u in unknown]})
        except Exception as exc: log.warning("  Could not identify uploads: %s",exc); self._send_json(200,{"recognised":[],"unknown":[]})
        finally: shutil.rmtree(tmp, ignore_errors=True)
    def _azure_connect(self):
        if not (self.headers.get("Content-Type") or "").startswith("application/json"):
            return self._send_text(415,"Expected JSON.")
        try:
            length = int(self.headers.get("Content-Length") or 0)
            body = json.loads(self.rfile.read(length) or b"{}")
            raw = body.get("lighthouse")
            via = raw is True or str(raw or "").lower() in ("true", "1", "yes", "on")
            session, subs = azure_api.connect(body.get("tenant_id"), via_lighthouse=via)
            log.info("  Connected to tenant %s: %d subscription(s)%s", session.tenant, len(subs),
                     " through Lighthouse" if session.via_lighthouse else "")
            start, end = azure_api.default_period()
            self._send_json(200, {"ok": True, "tenant_id": session.tenant, "subscriptions": subs,
                                 "lighthouse": session.via_lighthouse,
                                 "default_start": "%04d-%02d" % start,
                                 "default_end": "%04d-%02d" % end})
        except ValueError as exc: log.warning("  %s",exc); self._send_json(200,{"ok":False,"message":str(exc)})
        except Exception as exc:
            log.error("  Azure connect failed: %s\n%s",exc,traceback.format_exc())
            self._send_json(200,{"ok":False,"message":f"Couldn't connect to Azure: {exc}"})

def _free_port(preferred):
    for candidate in range(preferred, preferred+20):
        with socket.socket(socket.AF_INET,socket.SOCK_STREAM) as probe:
            if probe.connect_ex((HOST,candidate)) != 0: return candidate
    return preferred

def main():
    port = _free_port(PORT); url = f"http://localhost:{port}"
    server = ThreadingHTTPServer((HOST,port),Handler)
    print("="*62,"\n  Cloud TAM Cadence Report Generator\n","="*62,sep="")
    print(f"  Ready at:  {url}\n  Files stay on this computer. Nothing is uploaded to the cloud.\n  Leave this window open while you work. Press Ctrl+C to stop.\n"+"="*62)
    threading.Timer(1.0,lambda:webbrowser.open(url)).start()
    try: server.serve_forever()
    except KeyboardInterrupt: print("\n  Stopped. You can close this window."); server.server_close()
if __name__ == "__main__": main()
