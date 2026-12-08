"""
tsh_scanner.py — شاشة «ماسح الفواتير الذكي» داخل تسهيل
ترفع فاتورة ← فحص الجودة ← تحسين تلقائي عند الحاجة ← قراءة ← البيانات المستخرجة
"""

import io
import re

import pdfplumber
import streamlit as st

import tsh_quality

WEB_TOOL = "https://akm112233445566778899-netizen.github.io/invoice-scanner/"


def _load(f):
    from PIL import Image, ImageOps

    f.seek(0)
    if f.name.lower().endswith(".pdf"):
        with pdfplumber.open(f) as pdf:
            return pdf.pages[0].to_image(resolution=300).original
    return ImageOps.exif_transpose(Image.open(f))


def _ocr(img):
    import pytesseract

    for lang in ("ara+eng", "eng"):
        try:
            return pytesseract.image_to_string(img, lang=lang, config="--psm 4")
        except pytesseract.TesseractError:
            continue
    return ""


def _thumb(img, size=(900, 1200)):
    t = img.copy()
    t.thumbnail(size)
    return t


def _analyze(f, extract_fn, vat_rate):
    img = _load(f)
    pr = tsh_quality.process(img)  # قص الورقة وتصحيح المنظور ثم التحسين عند الحاجة
    out, before, after, steps = pr["out"], pr["before"], pr["after"], pr["steps"]
    text = _ocr(out)
    data = extract_fn(text, "", "") if text.strip() else {}
    # رقم الفاتورة كاملاً إذا فيه حروف أو شرطات (مثل INV-2026-0418)
    m = re.search(r"(?:رقم\s*ال[فق]ا[تن]ور[ةه]|[فق]ا[تن]ور[ةه]\s*رقم|invoice\s*(?:no|number|#))\W{0,6}"
                  r"([A-Za-z]{1,6}[-/]?\d[\w\-/]{1,24})", text, re.I)
    if m and (not data.get("inv_no") or data["inv_no"] in m.group(1)):
        data["inv_no"] = m.group(1).upper()
    amount = float(data.get("amount") or 0)
    vat = 0.0 if data.get("vat_free") else round(amount * vat_rate, 2)
    return {
        "orig": _thumb(img.convert("RGB")), "out": out, "before": before, "after": after,
        "steps": steps, "text": text, "data": data, "amount": amount, "vat": vat,
        "total": round(amount + vat, 2),
    }


def page(extract_fn, vat_rate=0.15):
    st.subheader("🔎 ماسح الفواتير الذكي")
    st.caption(
        "ارفع صورة فاتورة أو PDF: يفحص الجودة أولاً، وإذا كانت رديئة يحسّنها تلقائياً "
        "(الميلان، الظلال، الخط الباهت، التشويش) ثم يقرأ بياناتها."
    )
    f = st.file_uploader(
        "صورة الفاتورة أو ملف PDF",
        type=["pdf", "png", "jpg", "jpeg"],
        key="scanner_upload",
    )
    if not f:
        st.info("ارفع فاتورة للبدء. يمكنك أيضاً استخدام النسخة المستقلة على الإنترنت: " + WEB_TOOL)
        return

    key = f"scan_{f.name}_{f.size}"
    if st.session_state.get("scanner_key") != key:
        with st.spinner("جاري فحص الجودة والتحسين والقراءة..."):
            try:
                st.session_state["scanner_res"] = _analyze(f, extract_fn, vat_rate)
            except Exception as e:
                st.session_state["scanner_res"] = {"error": str(e)}
        st.session_state["scanner_key"] = key
    r = st.session_state["scanner_res"]
    if r.get("error"):
        st.error(f"تعذّرت معالجة الملف: {r['error']}")
        return

    b, a = r["before"], r["after"]

    # ---- تقرير الجودة
    st.markdown("#### 1️⃣ فحص الجودة")
    c1, c2, c3 = st.columns(3)
    c1.metric("الجودة قبل", f"{b['overall']} / 100", tsh_quality.VERDICT[b["verdict"]], delta_color="off")
    if a:
        c2.metric("الجودة بعد التحسين", f"{a['overall']} / 100", f"+{a['overall'] - b['overall']}")
    else:
        c2.metric("التحسين", "غير مطلوب", "الفاتورة واضحة", delta_color="off")
    c3.metric("المشاكل المكتشفة", len(b["issues"]) + (1 if r["steps"][:1] == ["قص حدود الورقة وتصحيح المنظور"] else 0))

    rows = []
    for i, c in enumerate(b["checks"]):
        row = {"المؤشر": c["label"], "قبل": c["score"]}
        if a:
            row["بعد"] = a["checks"][i]["score"]
        row["الحالة"] = "✅ سليم" if c["ok"] else "⚠️ " + c["issue"]
        rows.append(row)
    cfg = {"قبل": st.column_config.ProgressColumn("قبل", min_value=0, max_value=100, format="%d")}
    if a:
        cfg["بعد"] = st.column_config.ProgressColumn("بعد", min_value=0, max_value=100, format="%d")
    st.dataframe(rows, hide_index=True, column_config=cfg)

    # ---- التحسين
    st.markdown("#### 2️⃣ التحسين")
    if r["steps"]:
        st.success("تم تلقائياً: " + "، ".join(r["steps"]))
    else:
        st.success("الفاتورة واضحة، قُرئت مباشرة بدون تحسين.")
    col_a, col_b = st.columns(2)
    with col_a:
        st.caption("الأصلية")
        st.image(r["orig"])
    with col_b:
        st.caption("المحسّنة (التي قُرئت)" if r["steps"] else "كما قُرئت")
        st.image(_thumb(r["out"]))
    buf = io.BytesIO()
    r["out"].save(buf, format="PNG")
    st.download_button("⬇️ تنزيل النسخة المحسّنة", buf.getvalue(),
                       file_name=f.name.rsplit(".", 1)[0] + "_محسنة.png", mime="image/png")

    # ---- البيانات
    st.markdown("#### 3️⃣ البيانات المستخرجة")
    d = r["data"]
    if not r["text"].strip():
        st.warning("ما قدرت أقرأ نص من الفاتورة.")
        return
    c1, c2 = st.columns(2)
    c1.text_input("اسم المورد", d.get("supplier", ""), key=f"sc_sup_{key}")
    c2.text_input("الرقم الضريبي", d.get("tax_no", ""), key=f"sc_tax_{key}")
    c1.text_input("رقم الفاتورة", d.get("inv_no", ""), key=f"sc_inv_{key}")
    c2.text_input("التاريخ", d.get("inv_date", ""), key=f"sc_date_{key}")
    c1, c2, c3 = st.columns(3)
    c1.text_input("المبلغ قبل الضريبة", f"{r['amount']:,.2f}" if r["amount"] else "", key=f"sc_amt_{key}")
    c2.text_input("الضريبة", f"{r['vat']:,.2f}" if r["amount"] else "", key=f"sc_vat_{key}")
    c3.text_input("الإجمالي", f"{r['total']:,.2f}" if r["amount"] else "", key=f"sc_tot_{key}")
    if d.get("note"):
        st.info(d["note"])
    with st.expander("النص المقروء كاملاً"):
        st.text(r["text"])
    st.caption("لإضافة الفاتورة إلى العهدة، ارجع إلى «تفريغ العهود» وارفعها هناك: تُحسّن وتُقرأ بنفس الطريقة.")
