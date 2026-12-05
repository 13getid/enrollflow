import json
import os
import sqlite3
import threading
from datetime import datetime

_store_lock = threading.RLock()
_DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
CUSTOMERS_FILE = os.environ.get("CUSTOMERS_FILE", os.path.join(_DATA_DIR, "customers.json"))
EMAILS_FILE = os.environ.get("EMAILS_FILE", os.path.join(_DATA_DIR, "email_history.json"))
TEMPLATES_FILE = os.environ.get("TEMPLATES_FILE", os.path.join(_DATA_DIR, "templates.json"))
SETTINGS_FILE = os.environ.get("SETTINGS_FILE", os.path.join(_DATA_DIR, "settings.json"))

for path in (CUSTOMERS_FILE, EMAILS_FILE, TEMPLATES_FILE, SETTINGS_FILE):
    parent = os.path.dirname(path)
    if parent:
        os.makedirs(parent, exist_ok=True)


def _read(path, default):
    try:
        with open(path, "r", encoding="utf-8") as handle:
            return json.load(handle)
    except (FileNotFoundError, json.JSONDecodeError):
        return default


def _write(path, value):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    temp = path + ".tmp"
    with open(temp, "w", encoding="utf-8") as handle:
        json.dump(value, handle, ensure_ascii=False, indent=2)
    os.replace(temp, path)


def get_customers():
    with _store_lock:
        value = _read(CUSTOMERS_FILE, [])
        return value if isinstance(value, list) else []


def save_customers(customers):
    with _store_lock:
        _write(CUSTOMERS_FILE, customers)


def get_emails():
    with _store_lock:
        value = _read(EMAILS_FILE, [])
        return value if isinstance(value, list) else []


def save_emails(emails):
    with _store_lock:
        _write(EMAILS_FILE, emails)


def get_templates(seed=None):
    with _store_lock:
        templates = _read(TEMPLATES_FILE, None)
        if templates is None:
            templates = seed or []
            _write(TEMPLATES_FILE, templates)
        return templates


def save_templates(templates):
    with _store_lock:
        _write(TEMPLATES_FILE, templates)


def get_settings():
    with _store_lock:
        value = _read(SETTINGS_FILE, {})
        return value if isinstance(value, dict) else {}


def set_setting(key, value):
    with _store_lock:
        settings = get_settings()
        settings[key] = str(value)
        _write(SETTINGS_FILE, settings)


def merge_customer(customer):
    """Merge an uploaded row by normalized email while preserving email history."""
    with _store_lock:
        customers = get_customers()
        email = str(customer.get("email", "")).strip().lower()
        for existing in customers:
            if str(existing.get("email", "")).strip().lower() == email:
                existing.update(customer)
                existing["email"] = email
                save_customers(customers)
                return existing
        customer["email"] = email
        customer["id"] = max([int(c.get("id", 0)) for c in customers] or [0]) + 1
        customers.append(customer)
        save_customers(customers)
        return customer


def delete_customer(email):
    with _store_lock:
        normalized = str(email).strip().lower()
        customers = get_customers()
        kept = [c for c in customers if str(c.get("email", "")).strip().lower() != normalized]
        if len(kept) == len(customers):
            return False
        save_customers(kept)
        return True


def customer_sent_count(email):
    normalized = str(email).strip().lower()
    sent_states = {"sent", "delivered", "opened"}
    return sum(1 for item in get_emails()
               if str(item.get("to_email", "")).strip().lower() == normalized
               and item.get("status") in sent_states)


def log_email(customer_id, template_id, email, subject, status, detail="", picked_by=""):
    with _store_lock:
        emails = get_emails()
        new_id = max([int(item.get("id", 0)) for item in emails] or [0]) + 1
        emails.insert(0, {
            "id": new_id,
            "customer_id": customer_id,
            "template_id": template_id,
            "to_email": str(email).strip().lower(),
            "subject": subject,
            "sent_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "status": status,
            "detail": detail,
            "picked_by": picked_by,
        })
        save_emails(emails)
        return new_id


def _import_legacy_sqlite(db_path):
    """Import legacy SQLite data into the new JSON-based store."""
    if not os.path.exists(db_path):
        return
    with sqlite3.connect(db_path) as conn:
        conn.row_factory = sqlite3.Row
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM customers")
        for row in cursor.fetchall():
            merge_customer(dict(row))
        cursor.execute("SELECT * FROM email_history")
        for row in cursor.fetchall():
            log_email(
                customer_id=row["customer_id"],
                template_id=row["template_id"],
                email=row["to_email"],
                subject=row["subject"],
                status=row["status"],
                detail=row["detail"],
                picked_by=row["picked_by"],
            )


def migrate_from_legacy_sqlite(database_path=None):
    """Best-effort, read-only migration of existing data into the JSON stores."""
    if not database_path:
        database_path = os.environ.get("DB_PATH", os.path.join(os.path.dirname(os.path.abspath(__file__)), "followup.db"))
    if not os.path.exists(database_path):
        return

    with _store_lock:
        try:
            connection = sqlite3.connect(database_path)
            connection.row_factory = sqlite3.Row

            if not get_customers():
                try:
                    customers = [dict(row) for row in connection.execute("SELECT * FROM applicants")]
                    for customer in customers:
                        customer["paid"] = bool(customer.get("paid"))
                        customer["application_status"] = customer.get("application_status") or "Unknown"
                        customer["proceed_decision"] = customer.get("proceed_decision") or "Unknown"
                        customer["training_completed"] = bool(customer.get("training_completed"))
                        customer.setdefault("customer_status", "Paid" if customer["paid"] else "Unpaid")
                    save_customers(customers)
                except sqlite3.Error:
                    pass

            if not get_emails():
                try:
                    emails = [dict(row) for row in connection.execute("SELECT * FROM emails")]
                    for email in emails:
                        if "customer_id" not in email:
                            email["customer_id"] = email.pop("applicant_id", None)
                    save_emails(emails)
                except sqlite3.Error:
                    pass

            if not get_templates():
                try:
                    templates = [dict(row) for row in connection.execute("SELECT * FROM templates")]
                    save_templates(templates)
                except sqlite3.Error:
                    pass
            connection.close()
        except sqlite3.Error:
            pass
