"""One-box, local Outlook sender. On Windows double-click Start Email Agent.cmd."""

import json
import re
import secrets
import threading
import webbrowser
from collections import Counter
from contextlib import contextmanager
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import recruit as r
import email_layout

# Unseparated handles like "jsmith" are ambiguous. Accept recognisable standalone
# names; separated names (e.g. siobhan.kelly) need no dictionary match.
SINGLE_NAMES = set("""
aaron abby adam adrian aisha alex alexander alexis ali alice alison amanda amber amy
ana anita anna anne anthony ashley ayesha barbara ben benjamin beth bethany brian carlos
catherine charles charlie chloe chris christine christopher claire dan dana daniel
danielle danny david deepa diana edward elena elizabeth emily emma eric fatima gabriel
grace hannah hassan heather holly ian jack jacob james jamie jane jasmine jason jay
jean jeff jen jennifer jess jessica jo joel john jon jonathan jordan jose joseph josh
julia julie karen kate katie kelli kelly kevin kiran laura leah lee liam linda
lisa lucas lucy luke maria marie mark mary matt matthew mausam maya megan michael
michelle mike mohamed muhammad nancy natalie nisha olivia palwasha pat patrick paul
pavani peter prakriti prabhu priya pushpa rachel raj rebecca richard robert ryan
sam samantha samir samuel sandra sara sarah sean simardeep sophia stephanie stephen
steve susan thomas tim tom uzma victoria william zoe
""".split())
SHARED = set("""
accounts admin administration admissions alerts billing bookings business careers clinic
contact customerservice department desk doctor email employment enquiries events finance
front frontdesk general hello help helpdesk hiring hr human humanresources info inquiries
jobs mail mailbox marketing medical no noreply notification notifications nurse nursing
office operations outreach pharmacy postmaster privacy reception recruiting recruitment
recruiter referrals reply resumes sales scheduling security service services staffing
support talent team webmaster payroll donotreply donotreplyto staff shared sharedmailbox
""".split())


def first_name(address):
    """The greeting is a best-effort guess. Never invent a name from a single initial."""
    local = address.split("@", 1)[0].split("+", 1)[0]
    parts = re.split(r"[._-]+", local)
    if re.sub(r"[^a-z]", "", local.lower()) in SHARED:
        return ""
    token = re.sub(r"\d+$", "", parts[0])
    if len(parts) == 1:
        camel = re.fullmatch(r"([A-Z][a-z]+)[A-Z][a-z]+", token)
        if camel:
            token = camel[1]
        elif token.lower() not in SINGLE_NAMES:
            return ""
    if not re.fullmatch(r"[A-Za-z]{2,24}", token) or token.lower() in SHARED:
        return ""
    return token.capitalize()


def pasted_rows(text):
    # Handle the common Outlook form "Display Name <email>" without using that name.
    pieces = re.split(r"[,;\r\n]+", text)
    for piece in pieces:
        if "<" in piece and ">" in piece:
            piece = re.sub(r'(?:^|(?<=>))\s*[^<>@]*<([^<>\s]+@[^<>\s]+)>', r' \1 ', piece)
        for token in piece.split():
            token = token.strip('<>"')
            yield {"Email": token, "Name": first_name(token)}


def campaign_copy(db, cfg, jd, fingerprint):
    """All we know about these recipients is the inferred greeting; reuse the JD copy."""
    db.execute("CREATE TABLE IF NOT EXISTS paste_templates (id TEXT PRIMARY KEY, value TEXT NOT NULL)")
    row = db.execute("SELECT value FROM paste_templates WHERE id=?", (fingerprint,)).fetchone()
    if row:
        return json.loads(row[0])
    with r.ai_client(cfg) as client:
        job = r.extract_job(client, cfg, jd)
        subject, body = r.draft(client, cfg, job, {key: "" for key in r.PROFILE_FIELDS})
    greeting, sep, rest = body.partition("\n\n")
    if greeting != "Hi there," or not sep:
        raise ValueError("Could not separate the greeting from the generated email. Preview again.")
    copy = {"job": job.model_dump(), "subject": subject, "body": rest}
    with db:
        db.execute("INSERT OR REPLACE INTO paste_templates VALUES(?,?)", (fingerprint, json.dumps(copy)))
    return copy


@contextmanager
def session():
    cfg = r.settings()
    with r.history() as db:
        try:
            r.recover_interrupted(db)
            r.export_log(db)
            yield cfg, db
        except Exception as exc:
            with db:
                r.event(db, cfg["ROLE_ID"], "", "run_error", str(exc))
            raise
        finally:
            r.recover_interrupted(db)
            r.export_log(db)


class PasteAgent:
    def __init__(self):
        self.review = None
        self.status = ""
        self.lock = threading.Lock()

    def preview(self, raw):
        self.review = None
        if not isinstance(raw, str) or not raw.strip():
            raise ValueError("Paste at least one email address.")
        with session() as (cfg, db):
            role = cfg["ROLE_ID"]
            jd, _, fingerprint = r.inputs(cfg)
            start = db.execute("SELECT COALESCE(MAX(id),0) FROM events").fetchone()[0]
            people = r.eligible_rows(db, role, pasted_rows(raw), "Pasted entry")
            skipped = dict(Counter(result[0].removeprefix("skipped_") for result in
                           db.execute("SELECT status FROM events WHERE id>? ORDER BY id", (start,))))
            msgs = []
            if people:
                self.status = "Preparing the email from your saved job description…"
                copy = campaign_copy(db, cfg, jd, fingerprint)
                for address, person in people.items():
                    greeting = "Hi " + (person["Name"] or "there") + ","
                    body = greeting + "\n\n" + copy["body"]
                    msgs.append({"email": address, "subject": copy["subject"], "greeting": greeting,
                                 "body": body, "words": r.reviewed_word_count(body, cfg)})
                pack = {"role": role, "name": cfg["RECRUITER_NAME"], "company": cfg["COMPANY"],
                        "sender": cfg["OUTLOOK_ADDRESS"], "reply": cfg["REPLY_TO"],
                        "attachment": r.PDF.name if cfg["pdf"] else "None", "job": copy["job"], "drafts": msgs}
                with r.atomic_text(r.OUT / f"paste_review_{role}.txt") as f:
                    f.write(r.review_text(pack))
                with db:
                    for item in msgs:
                        r.event(db, role, item["email"], "drafted")
            quota = r.remaining_today(db, cfg["DAILY_CAP"])
            size = min(len(msgs), cfg["BATCH_SIZE"], quota)
            # The browser loads the two small local images once across the whole batch.
            preview_messages = [dict(item, html=r.email_html(item["body"], cfg, preview=True))
                                for item in msgs[:size]] + msgs[size:]
            key = secrets.token_urlsafe(24)
            self.review = (key, fingerprint, msgs[:size])
            self.status = ""
            return {"id": key, "messages": preview_messages, "count": size, "dry": cfg["dry"], "quota": quota,
                    "skipped": skipped, "sender": cfg["OUTLOOK_ADDRESS"], "reply": cfg["REPLY_TO"],
                    "attachment": r.PDF.name if cfg["pdf"] else "", "role": role}

    def send(self, key):
        if not self.review or self.review[0] != key:
            raise ValueError("Preview the list again before sending.")
        _, reviewed, batch = self.review
        self.review = None  # A second click cannot repeat the approved request.
        if not batch:
            raise ValueError("There are no recipients in this batch.")
        with session() as (cfg, db):
            if cfg["dry"]:
                raise ValueError("Preview only. Set DRY_RUN=false once in .env to enable live sending.")
            _, pdf, fingerprint = r.inputs(cfg)
            if fingerprint != reviewed:
                raise ValueError("The saved role, sender, JD or attachment changed. Preview again.")
            if min(cfg["BATCH_SIZE"], r.remaining_today(db, cfg["DAILY_CAP"])) < len(batch):
                raise ValueError("The available batch size changed. Preview again to see the new count.")
            people = r.eligible_rows(db, cfg["ROLE_ID"], ({"Email": x["email"]} for x in batch), "Approved entry")
            batch = [x for x in batch if x["email"] in people]
            if not batch:
                return {"accepted": 0, "status": "All approved addresses were already contacted or opted out."}
            self.status = "Connecting to your Outlook mailbox…"
            start = db.execute("SELECT COALESCE(MAX(id),0) FROM events").fetchone()[0]
            try:
                with r.open_mailbox(cfg, pdf) as mailbox:
                    sent = r.send_approved(db, cfg, batch, pdf, mailbox, self.progress)
            except r.MailboxSetupError as exc:
                with db:
                    for item in batch:
                        r.event(db, cfg["ROLE_ID"], item["email"], "connection_failed", str(exc))
                raise
            problem = db.execute("SELECT email,status,error FROM events WHERE id>? AND status IN ('failed','uncertain') "
                                 "ORDER BY id DESC LIMIT 1", (start,)).fetchone()
            note = f"Outlook accepted {sent} email{'s' if sent != 1 else ''}."
            if problem:
                note += f" Batch stopped at {problem[0]} ({problem[1]}). {problem[2]}"
            self.status = note
            return {"accepted": sent, "status": note}

    def progress(self, message):
        self.status = message


def serve(launch=True):
    """The browser talks only to this process on the user's PC."""
    agent = PasteAgent()
    path = "/" + secrets.token_urlsafe(32) + "/"
    html = Path(__file__).with_name("paste_window.html").read_bytes()

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, *args):
            pass  # The access path is private to this session.

        def output(self, status, data, kind="application/json"):
            data = data if isinstance(data, bytes) else json.dumps(data).encode()
            self.send_response(status)
            self.send_header("Content-Type", kind if kind == "image/png" else kind + "; charset=utf-8")
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "no-store")
            self.send_header("Referrer-Policy", "no-referrer")
            self.send_header("X-Frame-Options", "DENY")
            self.send_header("X-Content-Type-Options", "nosniff")
            self.end_headers()
            try:
                self.wfile.write(data)
            except (BrokenPipeError, ConnectionResetError):
                pass

        def do_GET(self):
            if self.headers.get("Host") != host:
                return self.output(403, {})
            if self.path == path:
                return self.output(200, html, "text/html")
            if self.path == path + "status":
                return self.output(200, {"status": agent.status})
            for name in email_layout.IMAGES:
                if self.path == path + "signature/" + name:
                    return self.output(200, (email_layout.ROOT / name).read_bytes(), "image/png")
            self.output(404, {})

        def do_POST(self):
            if self.headers.get("Host") != host or self.headers.get("Origin") != origin:
                return self.output(403, {})
            if self.path not in {path + "preview", path + "send"}:
                return self.output(404, {})
            if not agent.lock.acquire(blocking=False):
                return self.output(409, {"error": "An operation is in progress."})
            try:
                size = int(self.headers.get("Content-Length", "0"))
                if not 0 < size <= 2_000_000:
                    raise ValueError("Paste a smaller list and try again.")
                data = json.loads(self.rfile.read(size))
                if self.path == path + "preview":
                    result = agent.preview(data.get("addresses"))
                else:
                    result = agent.send(data.get("id"))
                self.output(200, result)
            except Exception as exc:
                agent.status = ""
                self.output(400, {"error": str(exc)})
            finally:
                agent.lock.release()

    server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    host = f"127.0.0.1:{server.server_port}"
    origin = "http://" + host
    url = origin + path
    if not launch:  # Allows local end-to-end tests with a disposable mailbox.
        return server, url
    print("Keep this window open while using the email agent.\n" + url, flush=True)
    try:
        webbrowser.open(url)
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    serve()
