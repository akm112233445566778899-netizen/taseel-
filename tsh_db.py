"""طبقة قاعدة البيانات لتسهيل: حسابات + عُهد + فواتير (Supabase Postgres).

الاتصال بمستخدم محدود (tsh_app) يرى جداول tsh_ فقط.
الإعداد في Streamlit Secrets:  TSH_DB_URL = "postgresql://tsh_app.<ref>:<password>@<pooler-host>:6543/postgres"
"""
import hashlib
import hmac
import os
import re
import threading
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal
from uuid import UUID

VAT_RATE = 0.15
MAX_FAILED = 5          # محاولات دخول فاشلة قبل القفل المؤقت
LOCK_MINUTES = 15
MIN_PASSWORD = 8

_lock = threading.Lock()
_state = {"conn": None}


# ----------------------------------------------------------------------
# الاتصال
# ----------------------------------------------------------------------
def _dsn():
    try:
        import streamlit as st

        return st.secrets["TSH_DB_URL"]
    except Exception:
        return os.environ.get("TSH_DB_URL")


def enabled():
    return bool(_dsn())


def _dsn_candidates():
    """الرابط من Secrets، ثم نفس الرابط بعنوان pooler البديل (aws-0 <-> aws-1)"""
    dsn = _dsn()
    out = [dsn]
    for a, b in (("aws-0-", "aws-1-"), ("aws-1-", "aws-0-")):
        if a in dsn:
            out.append(dsn.replace(a, b, 1))
            break
    if _state.get("dsn") in out:
        out.remove(_state["dsn"])
        out.insert(0, _state["dsn"])
    return out


def _connect():
    import psycopg
    from psycopg.rows import dict_row

    last = None
    for dsn in _dsn_candidates():
        try:
            # prepare_threshold=None: ضروري مع الـ pooler (وضع transaction)
            conn = psycopg.connect(
                dsn, autocommit=True, row_factory=dict_row,
                prepare_threshold=None, connect_timeout=15,
            )
            _state["dsn"] = dsn
            return conn
        except psycopg.OperationalError as e:
            last = e
    raise last


def _clean_value(v):
    if isinstance(v, Decimal):
        return float(v)
    if isinstance(v, UUID):
        return str(v)
    return v


def _clean_row(row):
    return {k: _clean_value(v) for k, v in row.items()} if row else row


def _run(sql, params=None, fetch="all"):
    """ينفّذ استعلام واحد. fetch: all | one | none. يعيد المحاولة مرة عند انقطاع الاتصال"""
    import psycopg

    last = None
    for _ in range(2):
        try:
            with _lock:
                if _state["conn"] is None or _state["conn"].closed:
                    _state["conn"] = _connect()
                with _state["conn"].cursor() as cur:
                    cur.execute(sql, params)
                    if fetch == "none":
                        return None
                    rows = cur.fetchall() if fetch == "all" else cur.fetchone()
            if fetch == "all":
                return [_clean_row(r) for r in rows]
            return _clean_row(rows)
        except (psycopg.OperationalError, psycopg.InterfaceError) as e:
            last = e
            with _lock:
                try:
                    if _state["conn"] is not None:
                        _state["conn"].close()
                except Exception:
                    pass
                _state["conn"] = None
    raise last


def _tx(statements):
    """ينفّذ مجموعة استعلامات في معاملة وحدة: [(sql, params), ...]"""
    import psycopg

    last = None
    for _ in range(2):
        try:
            with _lock:
                if _state["conn"] is None or _state["conn"].closed:
                    _state["conn"] = _connect()
                with _state["conn"].transaction():
                    with _state["conn"].cursor() as cur:
                        for sql, params in statements:
                            cur.execute(sql, params)
            return
        except (psycopg.OperationalError, psycopg.InterfaceError) as e:
            last = e
            with _lock:
                try:
                    if _state["conn"] is not None:
                        _state["conn"].close()
                except Exception:
                    pass
                _state["conn"] = None
    raise last


# ----------------------------------------------------------------------
# كلمات السر
# ----------------------------------------------------------------------
def hash_password(password):
    salt = os.urandom(16)
    try:
        h = hashlib.scrypt(password.encode("utf-8"), salt=salt, n=2 ** 14, r=8, p=1, dklen=32)
        return f"scrypt${salt.hex()}${h.hex()}"
    except (AttributeError, ValueError):
        iters = 310_000
        h = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, iters, 32)
        return f"pbkdf2${iters}${salt.hex()}${h.hex()}"


def verify_password(password, stored):
    try:
        parts = stored.split("$")
        if parts[0] == "scrypt":
            salt, want = bytes.fromhex(parts[1]), bytes.fromhex(parts[2])
            got = hashlib.scrypt(password.encode("utf-8"), salt=salt, n=2 ** 14, r=8, p=1, dklen=len(want))
        elif parts[0] == "pbkdf2":
            salt, want = bytes.fromhex(parts[2]), bytes.fromhex(parts[3])
            got = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, int(parts[1]), len(want))
        else:
            return False
        return hmac.compare_digest(got, want)
    except Exception:
        return False


_DUMMY_HASH = hash_password("dummy-password-for-timing")
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


# ----------------------------------------------------------------------
# التدقيق
# ----------------------------------------------------------------------
def audit(user_id, action, custody_id=None, detail=None):
    import json

    try:
        _run(
            "insert into public.tsh_audit (user_id, action, custody_id, detail) values (%s,%s,%s,%s::jsonb)",
            (user_id, action, custody_id, json.dumps(detail or {}, ensure_ascii=False, default=str)),
            fetch="none",
        )
    except Exception:
        pass  # التدقيق ما يوقف العمل


# ----------------------------------------------------------------------
# الحسابات
# ----------------------------------------------------------------------
def create_user(username, full_name, password, dar=None):
    """ينشئ حساباً بحالة «معلّق». يرجع (True, رسالة) أو (False, سبب)"""
    import psycopg

    email = (username or "").strip()   # عمود email يخزّن اسم المستخدم
    full_name = (full_name or "").strip()
    phone = ""
    if not full_name:
        return False, "اكتب الاسم."
    if not (dar or "").strip():
        return False, "اختر الدار."
    if len(email) < 3 or re.search(r"\s", email):
        return False, "اسم المستخدم 3 أحرف على الأقل وبدون مسافات."
    if len(password or "") < MIN_PASSWORD:
        return False, f"كلمة السر لازم تكون {MIN_PASSWORD} أحرف أو أكثر."
    try:
        row = _run(
            "insert into public.tsh_users (email, full_name, phone, pw_hash, dar) values (%s,%s,%s,%s,%s) returning id",
            (email, full_name, phone or None, hash_password(password), dar.strip()), fetch="one",
        )
    except psycopg.errors.UniqueViolation:
        return False, "اسم المستخدم مأخوذ، اختر غيره."
    audit(row["id"], "signup")
    return True, "تم إرسال طلب إنشاء الحساب. ينتظر موافقة المشرف."


def authenticate(username, password):
    """يرجع (المستخدم, الرمز). الرمز: ok | bad | pending | rejected | disabled | locked"""
    email = (username or "").strip()
    u = _run("select * from public.tsh_users where lower(email) = lower(%s)", (email,), fetch="one")
    if not u:
        verify_password(password or "", _DUMMY_HASH)  # توقيت متقارب
        return None, "bad"
    now = datetime.now(timezone.utc)
    if u["locked_until"] and u["locked_until"] > now:
        return None, "locked"
    if not verify_password(password or "", u["pw_hash"]):
        fails = (u["failed_attempts"] or 0) + 1
        locked = (now + timedelta(minutes=LOCK_MINUTES)) if fails >= MAX_FAILED else None
        _run(
            "update public.tsh_users set failed_attempts = %s, locked_until = %s where id = %s",
            (0 if locked else fails, locked, u["id"]), fetch="none",
        )
        return None, ("locked" if locked else "bad")
    if u["status"] != "approved":
        return None, u["status"]
    _run(
        "update public.tsh_users set failed_attempts = 0, locked_until = null, last_login = now() where id = %s",
        (u["id"],), fetch="none",
    )
    u.pop("pw_hash", None)
    return u, "ok"


def get_user(user_id):
    u = _run("select id, email, full_name, phone, dar, role, status, reminder_enabled from public.tsh_users where id = %s",
             (user_id,), fetch="one")
    return u


def list_users():
    return _run(
        "select id, email, full_name, phone, dar, role, status, created_at, last_login, reminder_enabled "
        "from public.tsh_users order by created_at desc"
    )


def pending_count():
    r = _run("select count(*) as n from public.tsh_users where status = 'pending'", fetch="one")
    return int(r["n"])


def set_user_status(user_id, status, admin_id):
    if status not in ("approved", "rejected", "disabled", "pending"):
        raise ValueError("bad status")
    _run(
        "update public.tsh_users set status = %s, approved_by = %s, approved_at = now() where id = %s",
        (status, admin_id, user_id), fetch="none",
    )
    audit(admin_id, f"user_{status}", detail={"user": user_id})


def set_user_role(user_id, role, admin_id):
    if role not in ("user", "admin"):
        raise ValueError("bad role")
    _run("update public.tsh_users set role = %s where id = %s", (role, user_id), fetch="none")
    audit(admin_id, f"role_{role}", detail={"user": user_id})


def set_reminder(user_id, enabled):
    _run("update public.tsh_users set reminder_enabled = %s where id = %s", (bool(enabled), user_id), fetch="none")


# ----------------------------------------------------------------------
# العُهد
# ----------------------------------------------------------------------
_SPENT_SQL = (
    "coalesce(sum(i.amount + case when i.vat_free then 0 else round(i.amount * %s::numeric, 2) end + i.prev_balance), 0)"
)


def _is_admin(actor):
    return bool(actor) and actor.get("role") == "admin"


def _can_edit(actor, custody):
    """يعدّل العهدة صاحبها أو المشرف، وبشرط أنها مفتوحة"""
    if not custody or custody["status"] != "open":
        return False
    return _is_admin(actor) or str(custody["owner_id"]) == str(actor["id"])


def can_close(actor, custody):
    return bool(custody) and (_is_admin(actor) or str(custody["owner_id"]) == str(actor["id"]))


def create_custody(owner_id, name, dar, kind, amount):
    import psycopg

    name = (name or "").strip()
    try:
        amount = round(float(amount), 2)
    except (TypeError, ValueError):
        amount = 0.0
    if not name:
        return None, "اكتب اسم العهدة."
    if not dar:
        return None, "اختر الدار."
    if kind not in ("تصفية", "طلب"):
        return None, "اختر نوع الطلب."
    if amount <= 0:
        return None, "اكتب مبلغ العهدة المستلم (أكبر من صفر)."
    try:
        row = _run(
            "insert into public.tsh_custodies (owner_id, name, dar, kind, amount_received) "
            "values (%s,%s,%s,%s,%s) returning id",
            (owner_id, name, dar, kind, amount), fetch="one",
        )
    except psycopg.errors.UniqueViolation:
        return None, "عندك عهدة بنفس الاسم."
    audit(owner_id, "custody_create", row["id"], {"name": name, "amount": amount})
    return row["id"], "تم إنشاء العهدة."


def list_custodies(owner_id=None, status=None):
    where, params = [], [VAT_RATE]
    if owner_id:
        where.append("c.owner_id = %s")
        params.append(owner_id)
    if status:
        where.append("c.status = %s")
        params.append(status)
    w = ("where " + " and ".join(where)) if where else ""
    return _run(
        f"select c.*, u.full_name as owner_name, {_SPENT_SQL} as spent, count(i.id) as inv_count "
        "from public.tsh_custodies c join public.tsh_users u on u.id = c.owner_id "
        "left join public.tsh_invoices i on i.custody_id = c.id "
        f"{w} group by c.id, u.full_name order by c.status asc, c.created_at desc",
        tuple(params),
    )


def get_custody(custody_id):
    return _run(
        f"select c.*, u.full_name as owner_name, {_SPENT_SQL} as spent, count(i.id) as inv_count "
        "from public.tsh_custodies c join public.tsh_users u on u.id = c.owner_id "
        "left join public.tsh_invoices i on i.custody_id = c.id "
        "where c.id = %s group by c.id, u.full_name",
        (VAT_RATE, custody_id), fetch="one",
    )


def update_custody(actor, custody_id, name, dar, kind, amount):
    import psycopg

    c = get_custody(custody_id)
    if not _can_edit(actor, c):
        return False, "ما تقدر تعدّل هذي العهدة (مقفلة أو مو لك)."
    name = (name or "").strip()
    try:
        amount = round(float(amount), 2)
    except (TypeError, ValueError):
        amount = 0.0
    if not name or amount <= 0 or not dar or kind not in ("تصفية", "طلب"):
        return False, "تأكد من الاسم والمبلغ والدار ونوع الطلب."
    try:
        _run(
            "update public.tsh_custodies set name=%s, dar=%s, kind=%s, amount_received=%s, updated_at=now() "
            "where id=%s and status='open'",
            (name, dar, kind, amount, custody_id), fetch="none",
        )
    except psycopg.errors.UniqueViolation:
        return False, "عندك عهدة بنفس الاسم."
    audit(actor["id"], "custody_update", custody_id, {"name": name, "amount": amount})
    return True, "تم حفظ التعديل."


def close_custody(actor, custody_id):
    c = get_custody(custody_id)
    if not c or c["status"] != "open" or not can_close(actor, c):
        return False, "ما تقدر تقفل هذي العهدة."
    _run(
        "update public.tsh_custodies set status='closed', closed_at=now(), closed_by=%s, updated_at=now() "
        "where id=%s and status='open'", (actor["id"], custody_id), fetch="none",
    )
    audit(actor["id"], "custody_close", custody_id)
    return True, "تم إقفال العهدة."


def reopen_custody(actor, custody_id):
    if not _is_admin(actor):
        return False, "إعادة الفتح للمشرف فقط."
    _run(
        "update public.tsh_custodies set status='open', closed_at=null, closed_by=null, updated_at=now() "
        "where id=%s and status='closed'", (custody_id,), fetch="none",
    )
    audit(actor["id"], "custody_reopen", custody_id)
    return True, "تم فتح العهدة."


# ----------------------------------------------------------------------
# فواتير العهدة
# ----------------------------------------------------------------------
INVOICE_FIELDS = ("supplier", "inv_no", "inv_date", "tax_no", "account_no", "amount",
                  "prev_balance", "category", "statement", "vat_free", "written_amount")


def _inv_params(it):
    return (
        str(it.get("supplier") or ""), str(it.get("inv_no") or ""), str(it.get("inv_date") or ""),
        str(it.get("tax_no") or ""), str(it.get("account_no") or ""),
        round(float(it.get("amount") or 0), 2), round(float(it.get("prev_balance") or 0), 2),
        str(it.get("category") or "أخرى"), str(it.get("statement") or ""),
        bool(it.get("vat_free")), str(it.get("written_amount") or ""),
    )


def list_invoices(custody_id):
    return _run(
        "select id, supplier, inv_no, inv_date, tax_no, account_no, amount, prev_balance, category, "
        "statement, vat_free, written_amount, created_at from public.tsh_invoices "
        "where custody_id = %s order by created_at, id", (custody_id,),
    )


def add_invoices(actor, custody_id, items):
    c = get_custody(custody_id)
    if not _can_edit(actor, c):
        return 0, "العهدة مقفلة أو مو لك."
    items = [it for it in items if float(it.get("amount") or 0) > 0 or str(it.get("supplier") or "").strip()]
    if not items:
        return 0, "ما فيه فواتير للحفظ."
    sql = (
        "insert into public.tsh_invoices (custody_id, supplier, inv_no, inv_date, tax_no, account_no, amount, "
        "prev_balance, category, statement, vat_free, written_amount, created_by, updated_by) "
        "values (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)"
    )
    _tx([(sql, (custody_id,) + _inv_params(it) + (actor["id"], actor["id"])) for it in items])
    _run("update public.tsh_custodies set updated_at = now() where id = %s", (custody_id,), fetch="none")
    audit(actor["id"], "invoices_add", custody_id, {"count": len(items)})
    return len(items), "تم حفظ الفواتير في العهدة."


def update_invoice(actor, invoice_id, it):
    row = _run("select custody_id from public.tsh_invoices where id = %s", (invoice_id,), fetch="one")
    if not row:
        return False
    c = get_custody(row["custody_id"])
    if not _can_edit(actor, c):
        return False
    _run(
        "update public.tsh_invoices set supplier=%s, inv_no=%s, inv_date=%s, tax_no=%s, account_no=%s, amount=%s, "
        "prev_balance=%s, category=%s, statement=%s, vat_free=%s, written_amount=%s, updated_at=now(), "
        "updated_by=%s where id=%s", _inv_params(it) + (actor["id"], invoice_id), fetch="none",
    )
    audit(actor["id"], "invoice_update", row["custody_id"], {"invoice": invoice_id})
    return True


def delete_invoice(actor, invoice_id):
    row = _run("select custody_id from public.tsh_invoices where id = %s", (invoice_id,), fetch="one")
    if not row:
        return False
    c = get_custody(row["custody_id"])
    if not _can_edit(actor, c):
        return False
    _run("delete from public.tsh_invoices where id = %s", (invoice_id,), fetch="none")
    audit(actor["id"], "invoice_delete", row["custody_id"], {"invoice": invoice_id})
    return True


def invoice_total(it):
    amt = float(it.get("amount") or 0)
    vat = 0.0 if it.get("vat_free") else round(amt * VAT_RATE, 2)
    return round(amt + vat + float(it.get("prev_balance") or 0), 2)


def reminder_status(owner_id):
    """العهد المفتوحة للمستخدم مع آخر وقت أضاف فيه فاتورة (للتنبيه داخل التطبيق)"""
    return _run(
        "select c.id, c.name, max(i.created_at) as last_invoice, count(i.id) as n "
        "from public.tsh_custodies c left join public.tsh_invoices i on i.custody_id = c.id "
        "where c.owner_id = %s and c.status = 'open' group by c.id, c.name order by c.created_at",
        (owner_id,),
    )
