import os, re, json, time, sqlite3, smtplib, threading, html
from datetime import date, datetime
from email.message import EmailMessage
from email.utils import make_msgid, formataddr
import pandas as pd
from flask import Flask, request, jsonify, render_template
from dotenv import load_dotenv

load_dotenv()
DB = os.getenv("DB_PATH", "followup.db")
app = Flask(__name__)
run_lock = threading.Lock()
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
OK_STATES = ("sent", "delivered", "opened")
BAD_STATES = ("error", "bounced", "spam")

def db():
    c = sqlite3.connect(DB)
    c.row_factory = sqlite3.Row
    return c

def init():
    with db() as c:
        c.executescript("""
        CREATE TABLE IF NOT EXISTS applicants(id INTEGER PRIMARY KEY, name TEXT, email TEXT UNIQUE, phone TEXT,
            paid INTEGER DEFAULT 0, training_date TEXT);
        CREATE TABLE IF NOT EXISTS templates(id INTEGER PRIMARY KEY, name TEXT, when_text TEXT,
            min_days INTEGER, max_days INTEGER, subject TEXT, body TEXT);
        CREATE TABLE IF NOT EXISTS emails(id INTEGER PRIMARY KEY, applicant_id INTEGER, template_id INTEGER,
            to_email TEXT, subject TEXT, sent_at TEXT, status TEXT, detail TEXT, picked_by TEXT);
        CREATE TABLE IF NOT EXISTS settings(k TEXT PRIMARY KEY, v TEXT);
        """)
        if not c.execute("SELECT 1 FROM templates").fetchone():
            seed = [
                ("Welcome & preparation", "Training is more than two weeks away: confirm the booking and explain how to prepare", 15, 3650,
                 "You're confirmed for your training on {{training_date}}",
                 "Dear {{first_name}},\n\nThank you for your payment. Your place is confirmed for {{training_date}} ({{days_left}} days from now).\n\nPlease reply to this email if you have any questions before the training.\n\nKind regards,\n{{company}}"),
                ("One week to go", "Training is within one to two weeks: practical details and what to bring", 4, 14,
                 "Your training starts in {{days_left}} days",
                 "Dear {{first_name}},\n\nYour training begins on {{training_date}}, just {{days_left}} days away. Please arrive 15 minutes early and bring a valid ID.\n\nKind regards,\n{{company}}"),
                ("Final reminder", "Training is in the next three days or today: short final reminder", 0, 3,
                 "Reminder: your training is on {{training_date}}",
                 "Dear {{first_name}},\n\nThis is a friendly reminder that your training takes place on {{training_date}}. We look forward to seeing you.\n\nKind regards,\n{{company}}"),
                ("Thank you", "Training already took place (up to 30 days ago): thank the customer and ask for feedback", -30, -1,
                 "Thank you for attending, {{first_name}}",
                 "Dear {{first_name}},\n\nThank you for attending our training. We would love to hear your feedback: simply reply to this email.\n\nKind regards,\n{{company}}"),
            ]
            c.executemany("INSERT INTO templates(name,when_text,min_days,max_days,subject,body) VALUES(?,?,?,?,?,?)", seed)

def setting(k, d=None):
    r = db().execute("SELECT v FROM settings WHERE k=?", (k,)).fetchone()
    return r["v"] if r else d

def set_setting(k, v):
    with db() as c:
        c.execute("INSERT INTO settings(k,v) VALUES(?,?) ON CONFLICT(k) DO UPDATE SET v=excluded.v", (k, v))

def smtp_ready():
    return all(os.getenv(k) for k in ("SMTP_HOST", "SMTP_USER", "SMTP_PASS", "FROM_EMAIL"))

# ---------- Excel / CSV import ----------
PAID_WORDS = {"yes", "paid", "complete", "completed", "success", "successful", "true", "confirmed", "done", "received", "y"}

def find_col(cols, keys, exclude=()):
    for c in cols:
        l = str(c).lower()
        if any(k in l for k in keys) and not any(x in l for x in exclude):
            return c

def is_paid(v):
    s = str(v).strip().lower()
    if s in PAID_WORDS:
        return True
    try:
        return float(s.replace(",", "")) > 0
    except ValueError:
        return False

@app.post("/api/upload")
def upload():
    f = request.files.get("file")
    if not f:
        return jsonify(error="No file received"), 400
    try:
        if f.filename.lower().endswith(".csv"):
            df = pd.read_csv(f)
        else:
            df = pd.concat(pd.read_excel(f, sheet_name=None).values(), ignore_index=True)
    except Exception as e:
        return jsonify(error=f"Could not read file: {e}"), 400
    cols = list(df.columns)
    m = {
        "email": find_col(cols, ["email", "e-mail"]),
        "name": find_col(cols, ["name"], ["user"]),
        "phone": find_col(cols, ["phone", "mobile", "tel"]),
        "paid": find_col(cols, ["pay", "mpesa", "m-pesa"], ["date", "time"]),
        "date": find_col(cols, ["training date", "session date", "selected date", "chosen date"])
                or find_col(cols, ["date", "session", "intake"], ["birth", "apply", "applic", "submit", "stamp", "payment"]),
    }
    if not m["email"]:
        return jsonify(error="No email column found. Add a column whose header contains 'email'."), 400
    added = skipped = 0
    with db() as c:
        for _, r in df.iterrows():
            email = str(r[m["email"]]).strip().lower()
            if not EMAIL_RE.match(email):
                skipped += 1
                continue
            d = None
            if m["date"] and pd.notna(r[m["date"]]):
                t = pd.to_datetime(r[m["date"]], dayfirst=True, errors="coerce")
                d = None if pd.isna(t) else t.date().isoformat()
            name = str(r[m["name"]]).strip() if m["name"] and pd.notna(r[m["name"]]) else ""
            phone = str(r[m["phone"]]).strip() if m["phone"] and pd.notna(r[m["phone"]]) else ""
            paid = 1 if (m["paid"] and is_paid(r[m["paid"]])) else 0
            c.execute("""INSERT INTO applicants(name,email,phone,paid,training_date) VALUES(?,?,?,?,?)
                ON CONFLICT(email) DO UPDATE SET name=excluded.name, phone=excluded.phone,
                paid=excluded.paid, training_date=excluded.training_date""", (name, email, phone, paid, d))
            added += 1
    return jsonify(imported=added, skipped=skipped, columns={k: (str(v) if v is not None else None) for k, v in m.items()})

# ---------- Template choice (AI first, rules as fallback) ----------
def rule_pick(days, tpls):
    ok = [t for t in tpls if (t["min_days"] is None or days >= t["min_days"]) and (t["max_days"] is None or days <= t["max_days"])]
    if not ok:
        return None
    width = lambda t: (t["max_days"] if t["max_days"] is not None else 9999) - (t["min_days"] if t["min_days"] is not None else -9999)
    return min(ok, key=width)

def ai_pick(days, tpls):
    """Returns (template or None, used_ai). used_ai False means AI unavailable -> use rules."""
    key = os.getenv("ANTHROPIC_API_KEY")
    if not key:
        return None, False
    try:
        import anthropic
        opts = [{"id": t["id"], "name": t["name"], "use_when": t["when_text"], "min_days": t["min_days"], "max_days": t["max_days"]} for t in tpls]
        prompt = ("You choose which follow-up email template to send to a customer of a training program.\n"
                  f"The customer's training starts in {days} days (negative = already happened).\n"
                  f"Templates: {json.dumps(opts)}\n"
                  "Pick the single most appropriate template, respecting each template's day range and 'use_when'. "
                  'If none fits, answer null. Reply with JSON only: {"template_id": <id or null>}')
        r = anthropic.Anthropic(api_key=key).messages.create(
            model=os.getenv("ANTHROPIC_MODEL", "claude-sonnet-5-5"), max_tokens=60,
            messages=[{"role": "user", "content": prompt}])
        tid = json.loads(re.search(r"\{.*\}", r.content[0].text, re.S).group())["template_id"]
        if tid is None:
            return None, True
        for t in tpls:
            if t["id"] == tid:
                return t, True
    except Exception:
        pass
    return None, False

def render(text, a, td, days):
    first = (a["name"] or "").split(" ")[0] or "there"
    vals = {"name": a["name"] or "there", "first_name": first, "training_date": td.strftime("%A, %d %B %Y"),
            "days_left": str(abs(days)), "company": os.getenv("COMPANY_NAME", "")}
    return re.sub(r"\{\{\s*(\w+)\s*\}\}", lambda m: vals.get(m.group(1), m.group(0)), text)

# ---------- Sending ----------
def send_mail(to, subject, body):
    frm = os.environ["FROM_EMAIL"]
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = formataddr((os.getenv("FROM_NAME", ""), frm))
    msg["To"] = to
    msg["Reply-To"] = os.getenv("REPLY_TO", frm)
    msg["Message-ID"] = make_msgid(domain=frm.split("@")[-1])
    msg["List-Unsubscribe"] = f"<mailto:{frm}?subject=unsubscribe>"
    msg.set_content(body)
    paras = "".join(f"<p style='margin:0 0 14px'>{html.escape(p).replace(chr(10), '<br>')}</p>" for p in body.split("\n\n"))
    msg.add_alternative(f"<div style='font-family:Arial,sans-serif;font-size:15px;line-height:1.6;color:#222'>{paras}</div>", subtype="html")
    host, port = os.environ["SMTP_HOST"], int(os.getenv("SMTP_PORT", "587"))
    if port == 465:
        s = smtplib.SMTP_SSL(host, port, timeout=30)
    else:
        s = smtplib.SMTP(host, port, timeout=30)
        s.starttls()
    with s:
        s.login(os.environ["SMTP_USER"], os.environ["SMTP_PASS"])
        s.send_message(msg)

def log(c, aid, tid, to, subj, status, detail="", by=""):
    c.execute("INSERT INTO emails(applicant_id,template_id,to_email,subject,sent_at,status,detail,picked_by) VALUES(?,?,?,?,?,?,?,?)",
              (aid, tid, to, subj, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), status, detail, by))

def run_cycle(limit=300):
    if not smtp_ready():
        return {"error": "Email sending is not configured. Fill in the SMTP settings in .env and restart."}
    if not run_lock.acquire(blocking=False):
        return {"error": "A run is already in progress."}
    try:
        today = date.today()
        c = db()
        tpls = [dict(r) for r in c.execute("SELECT * FROM templates")]
        if not tpls:
            return {"error": "Add at least one email template first."}
        rows = c.execute("SELECT * FROM applicants WHERE paid=1 AND training_date IS NOT NULL").fetchall()
        iso = today.isoformat()
        rows = sorted(rows, key=lambda r: (r["training_date"] < iso, r["training_date"]))  # upcoming first, soonest first
        sent = errors = skipped = 0
        cache = {}
        for a in rows:
            if sent + errors >= limit:
                break
            td = date.fromisoformat(a["training_date"])
            days = (td - today).days
            if days not in cache:
                t, used = ai_pick(days, tpls)
                cache[days] = (t, "ai") if used else (rule_pick(days, tpls), "rules")
            t, by = cache[days]
            if not t:
                skipped += 1
                continue
            done = c.execute("SELECT status FROM emails WHERE applicant_id=? AND template_id=?", (a["id"], t["id"])).fetchall()
            if any(d["status"] in OK_STATES for d in done) or sum(d["status"] == "error" for d in done) >= 3:
                skipped += 1
                continue
            subj, body = render(t["subject"], a, td, days), render(t["body"], a, td, days)
            try:
                send_mail(a["email"], subj, body)
                log(c, a["id"], t["id"], a["email"], subj, "sent", "", by)
                sent += 1
            except Exception as e:
                log(c, a["id"], t["id"], a["email"], subj, "error", str(e)[:300], by)
                errors += 1
            c.commit()
            time.sleep(1.5)  # gentle pacing helps deliverability
        c.commit()
        return {"sent": sent, "errors": errors, "skipped": skipped}
    finally:
        run_lock.release()

def scheduler():
    last = 0
    while True:
        time.sleep(30)
        interval = float(os.getenv("AUTO_INTERVAL_MIN", "60")) * 60
        if setting("auto", "0") == "1" and time.time() - last >= interval:
            last = time.time()
            try:
                run_cycle()
            except Exception as e:
                print("Auto run failed:", e)

# ---------- API ----------
@app.get("/")
def index():
    return render_template("index.html")

@app.get("/api/stats")
def stats():
    c = db()
    q = lambda s, p=(): c.execute(s, p).fetchone()[0]
    ph = ",".join("?" * len(OK_STATES))
    bh = ",".join("?" * len(BAD_STATES))
    return jsonify(
        total=q("SELECT COUNT(*) FROM applicants"),
        qualified=q("SELECT COUNT(*) FROM applicants WHERE paid=1 AND training_date IS NOT NULL"),
        sent=q(f"SELECT COUNT(*) FROM emails WHERE status IN ({ph})", OK_STATES),
        delivered=q("SELECT COUNT(*) FROM emails WHERE status IN ('delivered','opened')"),
        errors=q(f"SELECT COUNT(*) FROM emails WHERE status IN ({bh})", BAD_STATES),
        waiting=q(f"""SELECT COUNT(*) FROM applicants a WHERE paid=1 AND training_date IS NOT NULL
                      AND NOT EXISTS(SELECT 1 FROM emails e WHERE e.applicant_id=a.id AND e.status IN ({ph}))""", OK_STATES),
        auto=setting("auto", "0") == "1", smtp=smtp_ready(), ai=bool(os.getenv("ANTHROPIC_API_KEY")),
        interval=os.getenv("AUTO_INTERVAL_MIN", "60"))

@app.get("/api/applicants")
def applicants():
    rows = db().execute("""SELECT a.*, (SELECT COUNT(*) FROM emails e WHERE e.applicant_id=a.id AND e.status IN ('sent','delivered','opened')) AS emails_sent
                           FROM applicants a ORDER BY a.training_date IS NULL, a.training_date""").fetchall()
    out = []
    for r in rows:
        d = dict(r)
        d["days_left"] = (date.fromisoformat(r["training_date"]) - date.today()).days if r["training_date"] else None
        out.append(d)
    return jsonify(out)

@app.delete("/api/applicants")
def clear_applicants():
    with db() as c:
        c.execute("DELETE FROM applicants")
    return jsonify(ok=True)

@app.get("/api/templates")
def tpl_list():
    return jsonify([dict(r) for r in db().execute("SELECT * FROM templates ORDER BY min_days DESC")])

@app.post("/api/templates")
def tpl_save():
    d = request.get_json()
    num = lambda v: int(v) if str(v).strip().lstrip("-").isdigit() else None
    vals = (d["name"], d.get("when_text", ""), num(d.get("min_days", "")), num(d.get("max_days", "")), d["subject"], d["body"])
    with db() as c:
        if d.get("id"):
            c.execute("UPDATE templates SET name=?,when_text=?,min_days=?,max_days=?,subject=?,body=? WHERE id=?", vals + (d["id"],))
        else:
            c.execute("INSERT INTO templates(name,when_text,min_days,max_days,subject,body) VALUES(?,?,?,?,?,?)", vals)
    return jsonify(ok=True)

@app.delete("/api/templates/<int:i>")
def tpl_del(i):
    with db() as c:
        c.execute("DELETE FROM templates WHERE id=?", (i,))
    return jsonify(ok=True)

@app.post("/api/run")
def run_now():
    return jsonify(run_cycle())

@app.post("/api/auto")
def auto():
    set_setting("auto", "1" if request.get_json().get("on") else "0")
    return jsonify(ok=True)

@app.post("/api/test")
def test_mail():
    to = (request.get_json() or {}).get("to", "").strip()
    if not EMAIL_RE.match(to):
        return jsonify(error="Enter a valid email address"), 400
    if not smtp_ready():
        return jsonify(error="SMTP is not configured in .env"), 400
    try:
        send_mail(to, "Test email from your follow-up system", "This is a test message. If you can read it in your inbox, sending works.")
        return jsonify(ok=True)
    except Exception as e:
        return jsonify(error=str(e)), 400

@app.get("/api/log")
def get_log():
    return jsonify([dict(r) for r in db().execute("SELECT * FROM emails ORDER BY id DESC LIMIT 300")])

# Delivery events from Brevo / SendGrid style webhooks
EVENT_MAP = {"delivered": "delivered", "opened": "opened", "unique_opened": "opened", "open": "opened", "click": "opened",
             "hard_bounce": "bounced", "soft_bounce": "bounced", "bounce": "bounced", "blocked": "bounced", "dropped": "bounced",
             "invalid_email": "bounced", "error": "bounced", "spam": "spam", "complaint": "spam"}
RANK = {"sent": 0, "delivered": 1, "opened": 2, "bounced": 3, "spam": 3}

@app.post("/webhook/events")
def webhook():
    tok = os.getenv("WEBHOOK_TOKEN")
    if tok and request.args.get("token") != tok:
        return "", 403
    data = request.get_json(silent=True) or []
    with db() as c:
        for ev in (data if isinstance(data, list) else [data]):
            st = EVENT_MAP.get(str(ev.get("event", "")).lower())
            email = str(ev.get("email", "")).lower()
            if not st or not email:
                continue
            row = c.execute("SELECT id,status FROM emails WHERE to_email=? AND status IN ('sent','delivered','opened') ORDER BY id DESC LIMIT 1", (email,)).fetchone()
            if row and RANK[st] > RANK.get(row["status"], 0):
                c.execute("UPDATE emails SET status=?, detail=? WHERE id=?", (st, str(ev.get("reason", ""))[:300], row["id"]))
    return jsonify(ok=True)

init()
threading.Thread(target=scheduler, daemon=True).start()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.getenv("PORT", "5000")), debug=False)
