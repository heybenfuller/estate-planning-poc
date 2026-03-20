"""
Estate Planning Intake — Pure stdlib web server
Features: login, pricing screen, document generation, auto-email
Run with: python3 app.py
"""

import os, json, subprocess, uuid, cgi, sys, hashlib, time, smtplib, email as emaillib
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

BASE_DIR   = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(BASE_DIR, "generated")
TMPL_DIR   = os.path.join(BASE_DIR, "templates")
JS_SCRIPT  = os.path.join(BASE_DIR, "generate_docs.js")
CONFIG_FILE = os.path.join(BASE_DIR, "config.json")

SOFFICE = os.path.normpath(os.path.join(
    BASE_DIR, "..", "..", ".skills", "skills",
    "docx", "scripts", "office", "soffice.py"
))

_NODE_PATHS = [
    os.path.join(BASE_DIR, "node_modules"),
    "/usr/local/lib/node_modules",
    "/usr/local/lib/node_modules_global/lib/node_modules",
]
NODE_PATH = os.pathsep.join(p for p in _NODE_PATHS if os.path.isdir(p))
NODE_ENV  = {**os.environ, "NODE_PATH": NODE_PATH}

os.makedirs(OUTPUT_DIR, exist_ok=True)

# ── Config ─────────────────────────────────────────────────────────────────────
def load_config():
    try:
        with open(CONFIG_FILE) as f:
            return json.load(f)
    except Exception:
        return {"password": "lawfirm2024", "email": {"enabled": False}}

# Simple in-memory session store: token → expiry timestamp
SESSIONS = {}
SESSION_TTL = 8 * 3600  # 8 hours


def new_session():
    token = uuid.uuid4().hex
    SESSIONS[token] = time.time() + SESSION_TTL
    return token


def valid_session(token):
    if not token:
        return False
    exp = SESSIONS.get(token)
    return exp and time.time() < exp


def get_cookie(headers, name):
    raw = headers.get("Cookie", "")
    for part in raw.split(";"):
        k, _, v = part.strip().partition("=")
        if k.strip() == name:
            return v.strip()
    return None


# ── Email ──────────────────────────────────────────────────────────────────────
def send_email(config, client_name, docx_path, pdf_path=None):
    ec = config.get("email", {})
    if not ec.get("enabled"):
        return False, "Email disabled in config.json"

    try:
        msg = MIMEMultipart()
        msg["From"] = f"{ec.get('from_name', 'Estate Planning Intake')} <{ec['smtp_user']}>"
        msg["To"]   = ec["to"]
        msg["Subject"] = f"Estate Planning Intake — {client_name} — DRAFT"

        body = (
            f"Please find attached the draft estate planning documents for {client_name}.\n\n"
            "These documents are DRAFT templates for attorney review only. "
            "Do not present to the client for signature without attorney review and approval.\n\n"
            f"Generated: {time.strftime('%B %d, %Y at %I:%M %p')}\n"
        )
        msg.attach(MIMEText(body, "plain"))

        for path in [docx_path, pdf_path]:
            if path and os.path.exists(path):
                with open(path, "rb") as f:
                    part = MIMEBase("application", "octet-stream")
                    part.set_payload(f.read())
                encoders.encode_base64(part)
                part.add_header("Content-Disposition", f'attachment; filename="{os.path.basename(path)}"')
                msg.attach(part)

        with smtplib.SMTP(ec["smtp_host"], ec["smtp_port"]) as server:
            server.starttls()
            server.login(ec["smtp_user"], ec["smtp_pass"])
            server.sendmail(ec["smtp_user"], ec["to"], msg.as_string())

        return True, f"Sent to {ec['to']}"
    except Exception as e:
        return False, str(e)


# ── Form data helpers ──────────────────────────────────────────────────────────
def multilist(fields, prefix, field_names, max_items=20):
    items = []
    for i in range(max_items):
        row = {f: (fields.get(f"{prefix}[{i}][{f}]") or [""])[0].strip() for f in field_names}
        if any(row.values()):
            items.append(row)
    return items


def first(d, key, default=""):
    v = d.get(key)
    return v[0].strip() if v else default


def build_data(fields):
    from datetime import date
    today = date.today()

    children_raw = multilist(fields, "children", ["name", "dob"])
    children = []
    for c in children_raw:
        if not c["name"]:
            continue
        minor = False
        if c["dob"]:
            try:
                y, m, dy = map(int, c["dob"].split("-"))
                age = today.year - y - ((today.month, today.day) < (m, dy))
                minor = age < 18
            except Exception:
                pass
        children.append({"name": c["name"], "dob": c["dob"], "minor": minor})

    return {
        "documents": {
            "will":       "doc_will"       in fields,
            "trust":      "doc_trust"      in fields,
            "poa":        "doc_poa"        in fields,
            "healthcare": "doc_healthcare" in fields,
        },
        "personal": {
            "first_name":  first(fields, "first_name"),
            "middle_name": first(fields, "middle_name"),
            "last_name":   first(fields, "last_name"),
            "dob":         first(fields, "dob"),
            "address":     first(fields, "address"),
            "city":        first(fields, "city"),
            "county":      first(fields, "county"),
            "state":       "Nevada",
            "zip":         first(fields, "zip"),
            "phone":       first(fields, "phone"),
            "email":       first(fields, "email"),
        },
        "marital_status": first(fields, "marital_status", "single"),
        "spouse": {
            "first_name":  first(fields, "spouse_first"),
            "middle_name": first(fields, "spouse_middle"),
            "last_name":   first(fields, "spouse_last"),
            "dob":         first(fields, "spouse_dob"),
        },
        "children": children,
        "assets": {
            "real_property": multilist(fields, "real_property", ["address", "ownership"]),
            "financial":     first(fields, "financial_accounts"),
            "other":         first(fields, "other_assets"),
        },
        "will": {
            "personal_representative": {
                "name":    first(fields, "pr_name"),
                "address": first(fields, "pr_address"),
                "phone":   first(fields, "pr_phone"),
            },
            "alternate_pr":       {"name": first(fields, "alt_pr_name"), "address": first(fields, "alt_pr_address")},
            "guardian":           {"name": first(fields, "guardian_name"), "address": first(fields, "guardian_address")},
            "alternate_guardian": {"name": first(fields, "alt_guardian_name"), "address": first(fields, "alt_guardian_address")},
            "residuary_beneficiaries": multilist(fields, "residuary",  ["name", "relationship", "percentage"]),
            "specific_bequests":       multilist(fields, "bequests",   ["item", "recipient", "relationship"]),
            "special_instructions":    first(fields, "will_special"),
        },
        "trust": {
            "trust_name": first(fields, "trust_name"),
            "successor_trustee":     {"name": first(fields, "succ_trustee_name"), "address": first(fields, "succ_trustee_address"), "phone": first(fields, "succ_trustee_phone")},
            "alt_successor_trustee": {"name": first(fields, "alt_succ_trustee_name"), "address": first(fields, "alt_succ_trustee_address")},
            "distribution_age":   first(fields, "distribution_age", "25"),
            "special_provisions": first(fields, "trust_special"),
        },
        "poa": {
            "agent":     {"name": first(fields, "agent_name"), "address": first(fields, "agent_address"), "phone": first(fields, "agent_phone")},
            "alt_agent": {"name": first(fields, "alt_agent_name"), "address": first(fields, "alt_agent_address")},
            "effective": first(fields, "poa_effective", "immediately"),
            "powers":    fields.get("poa_powers") or [],
            "special_instructions": first(fields, "poa_special"),
        },
        "healthcare": {
            "representative":     {"name": first(fields, "hc_rep_name"), "address": first(fields, "hc_rep_address"), "phone": first(fields, "hc_rep_phone")},
            "alt_representative": {"name": first(fields, "alt_hc_rep_name"), "address": first(fields, "alt_hc_rep_address")},
            "life_sustaining":      first(fields, "life_sustaining", "representative"),
            "artificial_nutrition": first(fields, "artificial_nutrition", "representative"),
            "pain_management":      first(fields, "pain_management", "comfort_care"),
            "organ_donation":       first(fields, "organ_donation", "no"),
            "organ_specifics":      first(fields, "organ_specifics"),
            "special_instructions": first(fields, "hc_special"),
        },
    }


# ── Template rendering (simple {{var}} substitution) ─────────────────────────
def render(tmpl_name, **ctx):
    path = os.path.join(TMPL_DIR, tmpl_name)
    with open(path) as f:
        html = f.read()
    for k, v in ctx.items():
        html = html.replace("{% if " + k + " %}" + "{{ " + k + " }}" + "{% endif %}", str(v) if v else "")
        html = html.replace("{{ " + k + " }}", str(v) if v else "")
        html = html.replace("{% if " + k + " %}", "" if v else "<!--")
        html = html.replace("{% endif %}", "" if v else "-->")
    return html.encode()


# ── HTTP Handler ───────────────────────────────────────────────────────────────
class Handler(BaseHTTPRequestHandler):

    def log_message(self, fmt, *args):
        pass

    def session_token(self):
        return get_cookie(self.headers, "ep_session")

    def is_authenticated(self):
        return valid_session(self.session_token())

    def send_html(self, body_bytes, code=200, extra_headers=None):
        self.send_response(code)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body_bytes)))
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body_bytes)

    def send_json(self, code, obj):
        body = json.dumps(obj).encode()
        self.send_response(code)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def redirect(self, location):
        self.send_response(302)
        self.send_header("Location", location)
        self.end_headers()

    def parse_body(self):
        content_type = self.headers.get("Content-Type", "")
        length = int(self.headers.get("Content-Length", 0))
        body = self.rfile.read(length)
        if "multipart/form-data" in content_type:
            import io
            fs = cgi.FieldStorage(
                fp=io.BytesIO(body), headers=self.headers,
                environ={"REQUEST_METHOD": "POST", "CONTENT_TYPE": content_type, "CONTENT_LENGTH": str(length)}
            )
            fields = {}
            for key in fs.keys():
                vals = fs.getlist(key)
                fields[key] = [v.value if hasattr(v, "value") else v for v in vals]
            return fields
        else:
            return parse_qs(body.decode("utf-8", errors="replace"))

    def do_GET(self):
        path = urlparse(self.path).path

        # Login page
        if path == "/login":
            self.send_html(render("login.html", error=""))
            return

        # All other routes require auth
        if not self.is_authenticated():
            self.redirect("/login")
            return

        if path in ("/", "/index.html"):
            with open(os.path.join(TMPL_DIR, "form.html"), "rb") as f:
                self.send_html(f.read())
            return

        if path.startswith("/download/"):
            parts = path.strip("/").split("/")
            if len(parts) == 3:
                _, sid, fmt = parts
                if sid.isalnum() and fmt in ("docx", "pdf"):
                    fpath = os.path.join(OUTPUT_DIR, f"EstatePlan_{sid}.{fmt}")
                    if os.path.exists(fpath):
                        with open(fpath, "rb") as f:
                            data = f.read()
                        ct = ("application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                              if fmt == "docx" else "application/pdf")
                        self.send_response(200)
                        self.send_header("Content-Type", ct)
                        self.send_header("Content-Disposition", f'attachment; filename="EstatePlan_{sid}.{fmt}"')
                        self.send_header("Content-Length", str(len(data)))
                        self.end_headers()
                        self.wfile.write(data)
                        return

        self.send_response(404)
        self.end_headers()
        self.wfile.write(b"Not found")

    def do_POST(self):
        path = urlparse(self.path).path
        fields = self.parse_body()

        # ── Login ──
        if path == "/login":
            config = load_config()
            pw = (fields.get("password") or [""])[0]
            if pw == config.get("password", ""):
                token = new_session()
                self.send_response(302)
                self.send_header("Location", "/")
                self.send_header("Set-Cookie", f"ep_session={token}; HttpOnly; Path=/; Max-Age={SESSION_TTL}")
                self.end_headers()
            else:
                self.send_html(render("login.html", error="Incorrect access code. Please try again."))
            return

        if not self.is_authenticated():
            self.send_json(401, {"error": "Not authenticated"})
            return

        # ── Generate documents ──
        if path == "/generate":
            config = load_config()
            session_id = uuid.uuid4().hex[:8]
            data = build_data(fields)

            fn   = data["personal"]["first_name"]
            ln   = data["personal"]["last_name"]
            name = f"{fn} {ln}".strip() or "Client"
            safe = "".join(c for c in name if c.isalnum() or c in " _-").replace(" ", "_")

            json_path = os.path.join(OUTPUT_DIR, f"intake_{session_id}.json")
            docx_path = os.path.join(OUTPUT_DIR, f"EstatePlan_{safe}_{session_id}.docx")
            pdf_path  = os.path.join(OUTPUT_DIR, f"EstatePlan_{safe}_{session_id}.pdf")

            # Symlinks so /download/<id>/docx still works
            docx_link = os.path.join(OUTPUT_DIR, f"EstatePlan_{session_id}.docx")
            pdf_link  = os.path.join(OUTPUT_DIR, f"EstatePlan_{session_id}.pdf")

            with open(json_path, "w") as f:
                json.dump(data, f, indent=2)

            # Generate DOCX
            result = subprocess.run(
                ["node", JS_SCRIPT, json_path, docx_path],
                capture_output=True, text=True, env=NODE_ENV
            )
            if result.returncode != 0:
                self.send_json(500, {"error": "Document generation failed", "detail": result.stderr})
                return

            # Symlink for download route
            if os.path.exists(docx_path):
                try: os.symlink(docx_path, docx_link)
                except Exception: pass

            # Convert to PDF
            if os.path.exists(SOFFICE):
                subprocess.run(["python3", SOFFICE, "--headless",
                    "--convert-to", "pdf:writer_pdf_Export",
                    "--outdir", OUTPUT_DIR, docx_path], capture_output=True)
            else:
                import shutil
                lo = shutil.which("soffice") or shutil.which("libreoffice")
                if lo:
                    subprocess.run([lo, "--headless", "--convert-to",
                        "pdf:writer_pdf_Export", "--outdir", OUTPUT_DIR, docx_path],
                        capture_output=True)

            # Rename PDF to expected name and symlink
            generated_pdf = os.path.join(OUTPUT_DIR, f"EstatePlan_{safe}_{session_id}.pdf")
            if not os.path.exists(generated_pdf):
                # LibreOffice names output after input docx stem
                stem = os.path.splitext(os.path.basename(docx_path))[0]
                maybe = os.path.join(OUTPUT_DIR, stem + ".pdf")
                if os.path.exists(maybe):
                    os.rename(maybe, generated_pdf)

            if os.path.exists(generated_pdf):
                try: os.symlink(generated_pdf, pdf_link)
                except Exception: pass

            # Send email
            email_ok, email_msg = send_email(config, name, docx_path,
                                              generated_pdf if os.path.exists(generated_pdf) else None)
            print(f"  ✓ Generated: {os.path.basename(docx_path)}")
            if email_ok:
                print(f"  ✉  Email: {email_msg}")
            else:
                print(f"  ✉  Email skipped: {email_msg}")

            resp = {"session_id": session_id, "email_sent": email_ok}
            if os.path.exists(docx_path):
                resp["docx"] = f"/download/{session_id}/docx"
            if os.path.exists(generated_pdf):
                resp["pdf"] = f"/download/{session_id}/pdf"

            self.send_json(200, resp)
            return

        self.send_response(404)
        self.end_headers()


# ── Entry point ────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    config = load_config()
    port = int(os.environ.get("PORT", 5001))
    server = HTTPServer(("0.0.0.0", port), Handler)
    print(f"\n  ⚖  Estate Planning Intake System — Nevada")
    print(f"  http://localhost:{port}")
    email_cfg = config.get("email", {})
    if email_cfg.get("enabled"):
        print(f"  ✉  Emails → {email_cfg.get('to')}")
    else:
        print(f"  ✉  Email disabled (configure in config.json)")
    print(f"  🔑  Password: {config.get('password', '(not set)')}")
    print(f"\n  Press Ctrl+C to stop\n")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n  Stopped.")
