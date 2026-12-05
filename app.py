import os, re, json, time, smtplib, threading, html
from datetime import date, datetime
from email.message import EmailMessage
from email.utils import make_msgid, formataddr
import pandas as pd
from flask import Flask, request, jsonify, render_template
from dotenv import load_dotenv

import customer_store as store

load_dotenv()
app = Flask(__name__)
run_lock = threading.Lock()
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
OK_STATES = ("sent", "delivered", "opened")
BAD_STATES = ("error", "bounced", "spam")

PAID_WORDS = {"yes", "paid", "complete", "completed", "success", "successful", "true", "confirmed", "done", "received", "y"}
NOT_PROCEEDING_WORDS = {"no", "not proceeding", "not proceed", "withdraw", "withdrawn", "declined", "cancelled", "canceled", "opt out", "opt-out", "stop"}
PASSED_WORDS = {"pass", "passed", "successful", "approved", "qualify", "qualified", "accepted"}
COMPLETED_WORDS = {"complete", "completed", "attended", "finished", "done", "trained", "yes"}


def setting(key, default=None):
    return store.get_settings().get(key, default)


def set_setting(key, value):
    store.set_setting(key, value)


def smtp_ready():
    return all(os.getenv(k) for k in ("SMTP_HOST", "SMTP_USER", "SMTP_PASS", "FROM_EMAIL"))


def find_col(cols, keys, exclude=()):
    for column in cols:
        label = str(column).lower()
        if any(key in label for key in keys) and not any(item in label for item in exclude):
            return column
    return None


def is_paid(value):
    text = str(value).strip().lower()
    if text in PAID_WORDS:
        return True
    try:
        return float(text.replace(",", "")) > 0
    except ValueError:
        return False


def is_completed(value):
    return str(value).strip().lower() in COMPLETED_WORDS


def is_passed(value):
    return str(value).strip().lower() in PASSED_WORDS


def is_not_proceeding(value):
    return str(value).strip().lower() in NOT_PROCEEDING_WORDS


def training_countdown(training_date):
    if not training_date:
        return "Date Not Available", None
    try:
        training = date.fromisoformat(str(training_date))
    except (TypeError, ValueError):
        return "Date Not Available", None
    remaining = (training - date.today()).days
    if remaining > 0:
        return f"{remaining} days remaining", remaining
    if remaining == 0:
        return "Starts Today", 0
    return "Training Started", remaining


def init():
    seed_templates = [
        {"id": 1, "name": "Welcome & preparation", "when_text": "Training is more than two weeks away: confirm the booking and explain how to prepare", "min_days": 15, "max_days": 3650, "subject": "You're confirmed for your training on {{training_date}}", "body": "Dear {{first_name}},\n\nThank you for your payment. Your place is confirmed for {{training_date}} ({{days_left}} days from now).\n\nPlease reply to this email if you have any questions before the training.\n\nKind regards,\n{{company}}"},
        {"id": 2, "name": "One week to go", "when_text": "Training is within one to two weeks: practical details and what to bring", "min_days": 4, "max_days": 14, "subject": "Your training starts in {{days_left}} days", "body": "Dear {{first_name}},\n\nYour training begins on {{training_date}}, just {{days_left}} days away. Please arrive 15 minutes early and bring a valid ID.\n\nKind regards,\n{{company}}"},
        {"id": 3, "name": "Final reminder", "when_text": "Training is in the next three days or today: short final reminder", "min_days": 0, "max_days": 3, "subject": "Reminder: your training is on {{training_date}}", "body": "Dear {{first_name}},\n\nThis is a friendly reminder that your training takes place on {{training_date}}. We look forward to seeing you.\n\nKind regards,\n{{company}}"},
        {"id": 4, "name": "Thank you", "when_text": "Training already took place (up to 30 days ago): thank the customer and ask for feedback", "min_days": -30, "max_days": -1, "subject": "Thank you for attending, {{first_name}}", "body": "Dear {{first_name}},\n\nThank you for attending our training. We would love to hear your feedback: simply reply to this email.\n\nKind regards,\n{{company}}"},
    ]
    store.get_templates(seed_templates)


# ---------- Excel / CSV import ----------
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
        "paid": find_col(cols, ["pay", "payment", "mpesa", "m-pesa"], ["date", "time"]),
        "date": find_col(cols, ["training date", "session date", "selected date", "chosen date"])
                or find_col(cols, ["date", "session", "intake"], ["birth", "apply", "applic", "submit", "stamp", "payment"]),
        "application": find_col(cols, ["application status", "application result", "app result", "result", "outcome"]),
        "proceed": find_col(cols, ["proceed", "decision", "withdraw", "withdrawal", "continue", "not proceeding"]),
        "completed": find_col(cols, ["training status", "training completed", "course status", "completion status", "completed"]),
    }
    if not m["email"]:
        return jsonify(error="No email column found. Add a column whose header contains 'email'."), 400

    added = skipped = 0
    for _, r in df.iterrows():
        email = str(r[m["email"]]).strip().lower()
        if not EMAIL_RE.match(email):
            skipped += 1
            continue

        training_date = None
        if m["date"] and pd.notna(r[m["date"]]):
            parsed = pd.to_datetime(r[m["date"]], dayfirst=True, errors="coerce")
            if not pd.isna(parsed):
                training_date = parsed.date().isoformat()

        name = str(r[m["name"]]).strip() if m["name"] and pd.notna(r[m["name"]]) else ""
        phone = str(r[m["phone"]]).strip() if m["phone"] and pd.notna(r[m["phone"]]) else ""
        paid = bool(m["paid"] and is_paid(r[m["paid"]]))
        application_status = str(r[m["application"]]).strip() if m["application"] and pd.notna(r[m["application"]]) else "Unknown"
        proceed_value = str(r[m["proceed"]]).strip() if m["proceed"] and pd.notna(r[m["proceed"]]) else ""
        completed_value = str(r[m["completed"]]).strip() if m["completed"] and pd.notna(r[m["completed"]]) else ""

        customer_status = "Unpaid"
        if paid:
            customer_status = "Paid"
        elif is_passed(application_status) and proceed_value and is_not_proceeding(proceed_value):
            customer_status = "Not Proceeding - Unpaid"

        store.merge_customer({
            "name": name,
            "email": email,
            "phone": phone,
            "paid": paid,
            "application_status": application_status,
            "proceed_decision": proceed_value or "Unknown",
            "training_completed": is_completed(completed_value),
            "training_date": training_date,
            "customer_status": customer_status,
        })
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
        tpls = store.get_templates()
        if not tpls:
            return {"error": "Add at least one email template first."}

        rows = [customer for customer in store.get_customers()
                if customer.get("paid") and customer.get("training_date")
                and not customer.get("training_completed")]
        rows.sort(key=lambda customer: customer["training_date"])
        sent = errors = skipped = 0
        cache = {}

        for customer in rows:
            if sent + errors >= limit:
                break
            try:
                training_date = date.fromisoformat(customer["training_date"])
            except (TypeError, ValueError):
                skipped += 1
                continue

            days = (training_date - today).days
            if days not in cache:
                template, used_ai = ai_pick(days, tpls)
                cache[days] = (template, "ai" if used_ai else "rules")
            template, chosen_by = cache[days]
            if not template:
                skipped += 1
                continue

            email_history = store.get_emails()
            prior_success = any(
                str(item.get("to_email", "")).lower() == str(customer["email"]).lower()
                and item.get("template_id") == template["id"]
                and item.get("status") in OK_STATES
                for item in email_history
            )
            prior_errors = sum(
                1 for item in email_history
                if str(item.get("to_email", "")).lower() == str(customer["email"]).lower()
                and item.get("template_id") == template["id"]
                and item.get("status") == "error"
            )
            if prior_success or prior_errors >= 3:
                skipped += 1
                continue

            subject = render(template["subject"], customer, training_date, days)
            body = render(template["body"], customer, training_date, days)
            try:
                send_mail(customer["email"], subject, body)
                store.log_email(customer["id"], template["id"], customer["email"], subject,
                                "sent", "", chosen_by)
                sent += 1
            except Exception as e:
                store.log_email(customer["id"], template["id"], customer["email"], subject,
                                "error", str(e)[:300], chosen_by)
                errors += 1
            time.sleep(1.5)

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
    customers = store.get_customers()
    emails = store.get_emails()
    sent = sum(1 for item in emails if item.get("status") in OK_STATES)
    delivered = sum(1 for item in emails if item.get("status") in ("delivered", "opened"))
    errors = sum(1 for item in emails if item.get("status") in BAD_STATES)
    waiting = sum(
        1 for customer in customers
        if customer.get("paid") and customer.get("training_date")
        and not any(
            str(item.get("to_email", "")).lower() == str(customer.get("email", "")).lower()
            and item.get("status") in OK_STATES
            for item in emails
        )
    )
    return jsonify(
        total=len(customers),
        qualified=sum(1 for customer in customers if customer.get("paid") and customer.get("training_date")),
        sent=sent,
        delivered=delivered,
        errors=errors,
        waiting=waiting,
        auto=setting("auto", "0") == "1",
        smtp=smtp_ready(),
        ai=bool(os.getenv("ANTHROPIC_API_KEY")),
        interval=os.getenv("AUTO_INTERVAL_MIN", "60"))


@app.get("/api/applicants")
def applicants():
    output = []
    for customer in sorted(store.get_customers(), key=lambda item: (not item.get("training_date"), item.get("training_date") or "")):
        countdown, days_left = training_countdown(customer.get("training_date"))
        output.append({
            **customer,
            "days_left": days_left,
            "countdown": countdown,
            "emails_sent": store.customer_sent_count(customer.get("email")),
        })
    return jsonify(output)


@app.delete("/api/applicants/<int:customer_id>")
def delete_applicant(customer_id):
    customers = store.get_customers()
    selected = next((customer for customer in customers if int(customer.get("id", 0)) == customer_id), None)
    if not selected:
        return jsonify(error="Customer record not found"), 404
    if not store.delete_customer(selected["email"]):
        return jsonify(error="Customer could not be deleted"), 400
    return jsonify(ok=True, name=selected.get("name", ""), email=selected["email"])


@app.get("/api/templates")
def tpl_list():
    return jsonify(sorted(store.get_templates(), key=lambda item: item.get("min_days") or 0, reverse=True))


@app.post("/api/templates")
def tpl_save():
    data = request.get_json()
    num = lambda value: int(value) if str(value).strip().lstrip("-").isdigit() else None
    templates = store.get_templates()
    template_id = int(data.get("id")) if str(data.get("id", "")).isdigit() else None
    if template_id:
        updated = False
        for template in templates:
            if int(template.get("id", 0)) == template_id:
                template.update({
                    "name": data["name"], "when_text": data.get("when_text", ""),
                    "min_days": num(data.get("min_days", "")), "max_days": num(data.get("max_days", "")),
                    "subject": data["subject"], "body": data["body"]})
                updated = True
                break
        if not updated:
            return jsonify(error="Template not found"), 404
    else:
        new_id = max([int(item.get("id", 0)) for item in templates] or [0]) + 1
        templates.append({"id": new_id, "name": data["name"], "when_text": data.get("when_text", ""),
                         "min_days": num(data.get("min_days", "")), "max_days": num(data.get("max_days", "")),
                         "subject": data["subject"], "body": data["body"]})
    store.save_templates(templates)
    return jsonify(ok=True)


@app.delete("/api/templates/<int:template_id>")
def tpl_del(template_id):
    templates = [item for item in store.get_templates() if int(item.get("id", 0)) != template_id]
    store.save_templates(templates)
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
    return jsonify(store.get_emails()[:300])


# Delivery events from Brevo / SendGrid style webhooks
EVENT_MAP = {"delivered": "delivered", "opened": "opened", "unique_opened": "opened", "open": "opened", "click": "opened",
             "hard_bounce": "bounced", "soft_bounce": "bounced", "bounce": "bounced", "blocked": "bounced", "dropped": "bounced",
             "invalid_email": "bounced", "error": "bounced", "spam": "spam", "complaint": "spam"}
RANK = {"sent": 0, "delivered": 1, "opened": 2, "bounced": 3, "spam": 3}


@app.post("/webhook/events")
def webhook():
    token = os.getenv("WEBHOOK_TOKEN")
    if token and request.args.get("token") != token:
        return "", 403
    data = request.get_json(silent=True) or []
    emails = store.get_emails()
    changed = False
    for event in (data if isinstance(data, list) else [data]):
        status = EVENT_MAP.get(str(event.get("event", "")).lower())
        email = str(event.get("email", "")).lower()
        if not status or not email:
            continue
        matching = [item for item in emails
                    if str(item.get("to_email", "")).lower() == email
                    and item.get("status") in ("sent", "delivered", "opened")]
        if matching:
            latest = matching[0]
            if RANK[status] > RANK.get(latest.get("status"), 0):
                latest["status"] = status
                latest["detail"] = str(event.get("reason", ""))[:300]
                changed = True
    if changed:
        store.save_emails(emails)
    return jsonify(ok=True)

init()
store.migrate_from_legacy_sqlite()
threading.Thread(target=scheduler, daemon=True).start()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.getenv("PORT", "5000")), debug=False)
