"""واجهة الحسابات والعُهد في تسهيل (Streamlit)."""
import streamlit as st

import tsh_db as db

KINDS = ["تصفية", "طلب"]
_MSG = {
    "bad": "اسم المستخدم أو كلمة السر غير صحيحة.",
    "pending": "حسابك ينتظر موافقة المشرف. بنتواصل معك لما يتفعّل.",
    "rejected": "تم رفض طلب إنشاء الحساب. تواصل مع المشرف.",
    "disabled": "الحساب موقوف. تواصل مع المشرف.",
    "locked": f"تم إيقاف الدخول مؤقتاً بسبب محاولات خاطئة كثيرة. حاول بعد {db.LOCK_MINUTES} دقيقة.",
}
_STATUS_AR = {"pending": "⏳ معلّق", "approved": "✅ مفعّل", "rejected": "❌ مرفوض", "disabled": "⛔ موقوف"}


def _current_user():
    uid = st.session_state.get("tsh_uid")
    if not uid:
        return None
    u = db.get_user(uid)
    if not u or u["status"] != "approved":
        st.session_state.pop("tsh_uid", None)
        return None
    return u


def _login_screen(dar_list):
    t_in, t_up = st.tabs(["🔐 تسجيل الدخول", "📝 إنشاء حساب"])
    with t_in:
        with st.form("tsh_login"):
            email = st.text_input("اسم المستخدم", key="li_email")
            pw = st.text_input("كلمة السر", type="password", key="li_pw")
            go = st.form_submit_button("دخول")
        if go:
            try:
                user, code = db.authenticate(email, pw)
            except Exception as e:
                st.error(f"تعذّر الاتصال بقاعدة البيانات: {str(e).strip()[:300]}")
                return
            if code == "ok":
                st.session_state["tsh_uid"] = user["id"]
                st.rerun()
            else:
                st.error(_MSG.get(code, "تعذّر الدخول."))
    with t_up:
        st.caption("أي شخص يقدر يطلب حساب، والحساب ما يشتغل إلا بعد موافقة مشرف تسهيل.")
        with st.form("tsh_signup"):
            name = st.text_input("الاسم الكامل *", key="su_name")
            dar = st.selectbox("الدار *", dar_list, key="su_dar")
            email = st.text_input("اسم المستخدم (للدخول، بدون مسافات) *", key="su_email")
            pw = st.text_input(f"كلمة السر ({db.MIN_PASSWORD} أحرف على الأقل)", type="password", key="su_pw")
            pw2 = st.text_input("تأكيد كلمة السر", type="password", key="su_pw2")
            go = st.form_submit_button("إرسال طلب إنشاء الحساب")
        if go:
            if pw != pw2:
                st.error("كلمتا السر غير متطابقتين.")
            else:
                try:
                    ok, msg = db.create_user(email, name, pw, dar)
                except Exception as e:
                    ok, msg = False, f"تعذّر الاتصال بقاعدة البيانات: {str(e).strip()[:300]}"
                (st.success if ok else st.error)(msg)


def _admin_panel(user):
    n = db.pending_count()
    label = f"🛡️ إدارة الحسابات ({n} طلب جديد)" if n else "🛡️ إدارة الحسابات"
    with st.expander(label, expanded=bool(n)):
        users = db.list_users()
        pend = [u for u in users if u["status"] == "pending"]
        if pend:
            st.markdown("**طلبات إنشاء حساب بانتظار الموافقة**")
        for u in pend:
            c1, c2, c3 = st.columns([3, 1, 1])
            c1.write(f"**{u['full_name']}** — {u.get('dar') or '؟'} — {u['email']}")
            if c2.button("✅ موافقة", key=f"ap_{u['id']}"):
                db.set_user_status(u["id"], "approved", user["id"])
                st.rerun()
            if c3.button("❌ رفض", key=f"rj_{u['id']}"):
                db.set_user_status(u["id"], "rejected", user["id"])
                st.rerun()
        if not pend:
            st.caption("ما فيه طلبات معلّقة.")
        st.markdown("---")
        st.markdown("**كل المستخدمين**")
        for u in users:
            if u["status"] == "pending":
                continue
            c1, c2, c3 = st.columns([3, 1.4, 1.6])
            role = "مشرف" if u["role"] == "admin" else "مستخدم"
            c1.write(f"{u['full_name']} — {u['email']} — {role}")
            c2.write(_STATUS_AR.get(u["status"], u["status"]))
            if u["id"] == user["id"]:
                c3.caption("حسابك")
                continue
            if u["status"] == "approved":
                if c3.button("إيقاف", key=f"dis_{u['id']}"):
                    db.set_user_status(u["id"], "disabled", user["id"])
                    st.rerun()
                new_role = "user" if u["role"] == "admin" else "admin"
                if c3.button("إلغاء الإشراف" if u["role"] == "admin" else "ترقية لمشرف", key=f"rl_{u['id']}"):
                    db.set_user_role(u["id"], new_role, user["id"])
                    st.rerun()
            else:
                if c3.button("تفعيل", key=f"en_{u['id']}"):
                    db.set_user_status(u["id"], "approved", user["id"])
                    st.rerun()


def _money(x):
    return f"{float(x or 0):,.2f}"


def _new_custody_form(user, dar_list, expanded=False):
    with st.expander("➕ عهدة جديدة", expanded=expanded):
        with st.form("tsh_new_custody", clear_on_submit=True):
            name = st.text_input("اسم العهدة *")
            di = dar_list.index(user["dar"]) if user.get("dar") in dar_list else 0
            dar = st.selectbox("الدار *", dar_list, index=di)
            kind = st.radio("نوع الطلب", KINDS, horizontal=True)
            amount = st.number_input("مبلغ العهدة المستلم من الجمعية *", min_value=0.0, step=100.0, format="%.2f")
            go = st.form_submit_button("إنشاء العهدة")
        if go:
            cid, msg = db.create_custody(user["id"], name, dar, kind, amount)
            if cid:
                st.session_state["tsh_cid"] = cid
                st.success(msg)
                st.rerun()
            else:
                st.error(msg)


def _custody_header(user, c, dar_list):
    spent = float(c["spent"] or 0)
    recv = float(c["amount_received"])
    left = round(recv - spent, 2)
    st.markdown(f"### 📂 {c['name']}  —  {'🟢 مفتوحة' if c['status'] == 'open' else '🔒 مقفلة'}")
    st.caption(f"{c['dar']} · {c['kind']} · صاحب العهدة: {c['owner_name']}")
    m1, m2, m3 = st.columns(3)
    m1.metric("المستلم", _money(recv))
    m2.metric("المصروف (بالضريبة)", _money(spent))
    m3.metric("المتبقي", _money(left))
    if left < 0:
        st.warning(f"⚠️ الفواتير تزيد عن مبلغ العهدة بمقدار {_money(-left)} ريال.")
    if c["status"] == "open":
        with st.expander("✏️ تعديل بيانات العهدة"):
            with st.form(f"edit_c_{c['id']}"):
                name = st.text_input("اسم العهدة", value=c["name"])
                dar = st.selectbox("الدار", dar_list, index=dar_list.index(c["dar"]) if c["dar"] in dar_list else 0)
                kind = st.radio("نوع الطلب", KINDS, index=KINDS.index(c["kind"]), horizontal=True)
                amount = st.number_input("مبلغ العهدة المستلم", min_value=0.0, value=recv, step=100.0, format="%.2f")
                go = st.form_submit_button("حفظ التعديل")
            if go:
                ok, msg = db.update_custody(user, c["id"], name, dar, kind, amount)
                (st.success if ok else st.error)(msg)
                if ok:
                    st.rerun()
    if db.can_close(user, c) and c["status"] == "open":
        sure = st.checkbox("أؤكد إقفال العهدة (ما تنعدل بعدها إلا بفتحها من المشرف)", key=f"sure_{c['id']}")
        if st.button("🔒 إقفال العهدة", disabled=not sure, key=f"close_{c['id']}"):
            ok, msg = db.close_custody(user, c["id"])
            (st.success if ok else st.error)(msg)
            if ok:
                st.rerun()
    if c["status"] == "closed" and user["role"] == "admin":
        if st.button("🔓 إعادة فتح العهدة", key=f"reopen_{c['id']}"):
            ok, msg = db.reopen_custody(user, c["id"])
            (st.success if ok else st.error)(msg)
            if ok:
                st.rerun()


def _reminder_banner(user):
    """تنبيه داخل التطبيق: عهدة مفتوحة ما أُضيف لها شيء اليوم (بتوقيت الرياض). بعد 11 مساءً يصير أوضح."""
    from datetime import datetime
    from zoneinfo import ZoneInfo

    try:
        now = datetime.now(ZoneInfo("Asia/Riyadh"))
        rows = db.reminder_status(user["id"])
    except Exception:
        return
    late = now.hour >= 23 or now.hour < 4
    for r in rows:
        last = r["last_invoice"]
        if last and last.astimezone(ZoneInfo("Asia/Riyadh")).date() == now.date():
            continue
        txt = (f"🔔 عهدة «{r['name']}» مفتوحة ولا أُضيف لها شيء اليوم. "
               "لا تنسى تضيف الفواتير والمبالغ عشان ما تضيع.")
        if r["n"] == 0:
            txt = f"🔔 عهدة «{r['name']}» مفتوحة وما فيها فواتير بعد. أضف فواتيرك لا تنساها."
        (st.error if late else st.warning)(txt)


def gate(dar_list):
    """يرجع (المستخدم, العهدة المختارة). إن لم يسجل الدخول أو لم يختر عهدة يوقف الصفحة."""
    user = _current_user()
    if not user:
        # الدخول اختياري: الأداة تشتغل للجميع، والحساب فقط لحفظ العهدة
        with st.expander("🔐 تسجيل الدخول / إنشاء حساب (لحفظ العهدة)"):
            _login_screen(dar_list)
        st.caption("تقدر تستخدم الأداة وتحمّل الإكسل بدون حساب. الحساب مطلوب فقط لحفظ العهد.")
        return None, None

    top1, top2 = st.columns([4, 1])
    top1.markdown(f"👤 **{user['full_name']}**" + (" · 🛡️ مشرف" if user["role"] == "admin" else ""))
    if top2.button("خروج", key="tsh_logout"):
        st.session_state.pop("tsh_uid", None)
        st.session_state.pop("tsh_cid", None)
        st.rerun()
    rem = st.checkbox("🔔 تنبيه التذكير بإضافة الفواتير داخل تسهيل", value=bool(user["reminder_enabled"]), key="tsh_rem")
    if rem != bool(user["reminder_enabled"]):
        db.set_reminder(user["id"], rem)

    if rem:
        _reminder_banner(user)

    if user["role"] == "admin":
        _admin_panel(user)

    st.subheader("🗂️ العُهد")
    show_all = False
    if user["role"] == "admin":
        show_all = st.checkbox("عرض عُهد كل المستخدمين", value=False, key="tsh_all")
    custodies = db.list_custodies(None if show_all else user["id"])
    _new_custody_form(user, dar_list, expanded=not custodies)

    if not custodies:
        st.info("ما عندك عهد محفوظة. أنشئ عهدة لتحفظ فواتيرك، أو كمّل بدون حفظ.")
        st.divider()
        return user, None

    ids = [c["id"] for c in custodies]
    cur = st.session_state.get("tsh_cid")
    if cur not in ids:
        cur = ids[0]

    def fmt(cid):
        c = next(x for x in custodies if x["id"] == cid)
        who = f" — {c['owner_name']}" if show_all else ""
        return f"{'🟢' if c['status'] == 'open' else '🔒'} {c['name']} · {c['dar']} · {_money(c['amount_received'])}{who}"

    cid = st.selectbox("اختر العهدة", ids, index=ids.index(cur), format_func=fmt, key="tsh_cid_sel")
    st.session_state["tsh_cid"] = cid
    c = db.get_custody(cid)
    _custody_header(user, c, dar_list)
    st.divider()
    return user, c


def saved_invoices_section(user, c, categories, export_fn):
    """جدول الفواتير المحفوظة في العهدة (تعديل/حذف) + تصدير الإكسل منها."""
    import pandas as pd

    st.subheader("🧾 الفواتير المحفوظة في العهدة")
    rows = db.list_invoices(c["id"])
    cols = ["id", "supplier", "inv_no", "inv_date", "tax_no", "account_no", "amount",
            "prev_balance", "category", "statement", "vat_free", "written_amount"]
    df = pd.DataFrame(rows, columns=cols) if rows else pd.DataFrame(columns=cols)
    editable = c["status"] == "open"
    if not rows:
        st.caption("ما فيه فواتير محفوظة بعد. ارفع الفواتير من الأسفل واضغط «حفظ في العهدة».")
    else:
        edited = st.data_editor(
            df,
            key=f"inv_ed_{c['id']}",
            num_rows="dynamic" if editable else "fixed",
            disabled=True if not editable else ["id"],
            hide_index=True,
            use_container_width=True,
            column_config={
                "id": None,
                "supplier": "المورد", "inv_no": "رقم الفاتورة", "inv_date": "التاريخ",
                "tax_no": "الرقم الضريبي", "account_no": "رقم الحساب",
                "amount": st.column_config.NumberColumn("المبلغ بدون ضريبة", format="%.2f", min_value=0.0),
                "prev_balance": st.column_config.NumberColumn("رصيد سابق", format="%.2f", min_value=0.0),
                "category": st.column_config.SelectboxColumn("البند", options=list(categories)),
                "statement": "البيان",
                "vat_free": st.column_config.CheckboxColumn("بدون ضريبة"),
                "written_amount": "التفقيط",
            },
        )
        if editable and st.button("💾 حفظ تعديلات الفواتير", key=f"save_inv_{c['id']}"):
            old = {str(r["id"]): r for r in rows}
            seen = set()
            changed = 0
            new_items = []
            for rec in edited.to_dict("records"):
                rid = rec.get("id")
                rec = {k: (None if (isinstance(v, float) and v != v) else v) for k, v in rec.items()}
                if rid and str(rid) in old:
                    seen.add(str(rid))
                    o = old[str(rid)]
                    if any(rec.get(k) != o.get(k) for k in db.INVOICE_FIELDS):
                        db.update_invoice(user, rid, rec)
                        changed += 1
                else:
                    new_items.append(rec)
            deleted = 0
            for rid in old:
                if rid not in seen:
                    db.delete_invoice(user, rid)
                    deleted += 1
            added = 0
            if new_items:
                added, _ = db.add_invoices(user, c["id"], new_items)
            st.success(f"تم الحفظ: {changed} معدّلة، {added} جديدة، {deleted} محذوفة.")
            st.rerun()
        if st.button("📤 تجهيز ملف الإكسل من الفواتير المحفوظة", key=f"exp_{c['id']}"):
            st.session_state["tsh_export"] = export_fn(rows)
        for i, (fname, data) in enumerate(st.session_state.get("tsh_export") or []):
            st.download_button(f"📥 تحميل {fname}", data=data, file_name=fname, key=f"tsh_dl_{i}",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    if not editable:
        st.info("🔒 العهدة مقفلة، تقدر تحمّل الملف فقط.")
