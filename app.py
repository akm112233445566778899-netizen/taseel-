import base64
import io
import zlib
import json
import os
import re
from datetime import datetime

import openpyxl
import pdfplumber
import streamlit as st

import tsh_quality  # فحص جودة الفاتورة وتحسينها قبل القراءة

st.set_page_config(
    page_title="نظام تسهيل - تفريغ العهود 2026",
    page_icon="⚡",
    layout="centered",
)

# --- عرض الشعار واسم البرنامج "تسهيل" أعلى الواجهة ---
if os.path.exists("logo.png"):
    col_logo, col_title = st.columns([1, 3.5])
    with col_logo:
        st.image("logo.png", width=120)
    with col_title:
        st.title("⚡ نظام تسهيل")
        st.subheader("أداة تفريغ العهود وإصدار أمر الصرف")
        st.caption(
            "الجمعية الخيرية لتحفيظ القرآن ببريدة - نموذج الإدارة العامة 2026"
        )
else:
    st.title("⚡ نظام تسهيل")
    st.subheader("أداة تفريغ العهود وإصدار أمر الصرف")
    st.caption(
        "الجمعية الخيرية لتحفيظ القرآن ببريدة - نموذج الإدارة العامة 2026"
    )

st.caption("🔎 جديد: فحص جودة الفاتورة وتحسينها تلقائياً قبل القراءة (الميلان، الظلال، الخط الباهت، التشويش)")

st.divider()

VAT_RATE = 0.15

# ----------------------------------------------------------------------
# أنواع الفواتير: لإضافة نوع جديد أضف سطر هنا فقط
#   category : بند الحساب (لازم يكون من CATEGORIES)
#   statement: (غير مستخدم، البيان صار «سداد فاتورة» + اسم المورد)
#   supplier : اسم المورد الافتراضي
#   tax_no   : الرقم الضريبي الافتراضي
#   electric : True = يستخدم الاستخراج المخصص لفواتير الكهرباء
# ----------------------------------------------------------------------
CATEGORIES = [
    "الهاتف والبريد",
    "الكهرباء",
    "المياة",
    "الأصول",
    "اثاث وتجهيزات مكتبية",
    "الحاسب الالي",
    "صيانة مباني",
    "قرطاسيات ومطبوعات",
    "دعاية وإعلان",
    "نظافة",
    "ضيافة و بوفية",
    "هدايا",
    "المحروقات",
    "صيانة سيارات",
    "أخرى",
]


def _t(category, statement, supplier="", tax_no="", electric=False):
    return {"category": category, "statement": statement + " - {dar}",
            "supplier": supplier, "tax_no": tax_no, "electric": electric}


INVOICE_TYPES = {
    "فاتورة كهرباء": _t("الكهرباء", "سداد فاتورة كهرباء",
                        "الشركة السعودية للكهرباء", "300000361310003", True),
    "فاتورة مياه": _t("المياة", "سداد فاتورة مياه", "شركة المياه الوطنية"),
    "فاتورة هاتف / إنترنت": _t("الهاتف والبريد", "سداد فاتورة هاتف وإنترنت"),
    "فاتورة صيانة": _t("صيانة مباني", "سداد فاتورة صيانة"),
    "صيانة سيارات": _t("صيانة سيارات", "سداد فاتورة صيانة سيارات"),
    "قرطاسيات ومطبوعات": _t("قرطاسيات ومطبوعات", "شراء قرطاسيات ومطبوعات"),
    "فاتورة نظافة": _t("نظافة", "سداد فاتورة نظافة"),
    "ضيافة وبوفية": _t("ضيافة و بوفية", "شراء ضيافة وبوفية"),
    "هدايا": _t("هدايا", "شراء هدايا"),
    "دعاية وإعلان": _t("دعاية وإعلان", "سداد فاتورة دعاية وإعلان"),
    "محروقات": _t("المحروقات", "شراء محروقات"),
    "أثاث وتجهيزات مكتبية": _t("اثاث وتجهيزات مكتبية", "شراء أثاث وتجهيزات مكتبية"),
    "حاسب آلي وملحقاته": _t("الحاسب الالي", "شراء حاسب آلي وملحقاته"),
    "أصول": _t("الأصول", "شراء أصول"),
    "أخرى": _t("أخرى", "سداد فاتورة"),
}


# ----------------------------------------------------------------------
# دوال مساعدة
# ----------------------------------------------------------------------
def convert_arabic_digits(text):
    """تحويل الأرقام العربية الشرقية (٠١٢٣٤٥٦٧٨٩) إلى أرقام إنجليزية"""
    if not text:
        return ""
    arabic_digits = "٠١٢٣٤٥٦٧٨٩"
    english_digits = "0123456789"
    return str(text).translate(str.maketrans(arabic_digits, english_digits))


def tafqeet_arabic(amount):
    """تحويل المبلغ إلى كلمات (صيغة مبسطة: أرقام + فقط لا غير)"""
    try:
        if amount <= 0:
            return ""
        amount = round(amount, 2)
        riyal = int(amount)
        halalas = int(round((amount - riyal) * 100))
        text = f"{riyal} ريال سعودي"
        if halalas > 0:
            text += f" و {halalas} هللة"
        return text + " فقط لا غير"
    except Exception:
        return ""


def get_arabic_month(month_num):
    months = {
        1: "يناير",
        2: "فبراير",
        3: "مارس",
        4: "أبريل",
        5: "مايو",
        6: "يونيو",
        7: "يوليو",
        8: "أغسطس",
        9: "سبتمبر",
        10: "أكتوبر",
        11: "نوفمبر",
        12: "ديسمبر",
    }
    return months.get(month_num, "")


def to_float(s):
    return float(convert_arabic_digits(s).replace(",", "").strip())


MONTH_NAMES = {
    "يناير": 1, "فبراير": 2, "مارس": 3, "أبريل": 4, "ابريل": 4, "مايو": 5,
    "يونيو": 6, "يوليو": 7, "أغسطس": 8, "اغسطس": 8, "سبتمبر": 9,
    "أكتوبر": 10, "اكتوبر": 10, "نوفمبر": 11, "ديسمبر": 12,
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}


def find_all_dates(full_text):
    """كل التواريخ الميلادية الصالحة في النص، بترتيب ظهورها"""
    result = []
    full_text = re.sub(r"(?<=\d)\s*/\s*(?=\d)", "/", full_text)

    def add(y, m, d):
        try:
            dt = datetime(int(y), int(m), int(d))
            if 2024 <= dt.year <= 2027:
                result.append(dt)
        except ValueError:
            pass

    # DD-MM-YYYY أو DD/MM/YYYY أو DD.MM.YYYY
    for d, m, y in re.findall(r"(?<!\d)(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})(?!\d)", full_text):
        add(y, m, d)
    # YYYY-MM-DD أو YYYY/MM/DD أو YYYY.MM.DD
    for y, m, d in re.findall(r"(?<!\d)(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?!\d)", full_text):
        add(y, m, d)
    # 24 أكتوبر 2026 / 24-Oct-2026
    names = "|".join(sorted(MONTH_NAMES, key=len, reverse=True))
    for d, name, y in re.findall(
        rf"(?<!\d)(\d{{1,2}})\s*[-/ ]?\s*({names})\w*\.?\s*[-/,]?\s*(\d{{4}})(?!\d)",
        full_text, re.I,
    ):
        add(y, MONTH_NAMES[name.lower()], d)
    # Oct 24, 2026
    for name, d, y in re.findall(
        rf"(?<![\w])({names})\w*\.?\s*(\d{{1,2}}),?\s*(\d{{4}})(?!\d)",
        full_text, re.I,
    ):
        add(y, MONTH_NAMES[name.lower()], d)
    return result


# ----------------------------------------------------------------------
# استخراج التاريخ (كهرباء)
# ----------------------------------------------------------------------
def extract_invoice_date(full_text):
    """
    يستخرج تاريخ فاتورة الكهرباء بدون الاعتماد على الكلمات العربية
    (لأن خط الـ PDF أحياناً يطلع حروف مشوهة).

    الفاتورة فيها 4 تواريخ:
      بداية الفترة < نهاية الفترة <= تاريخ الفاتورة < تاريخ بداية الاستحقاق
    فتاريخ الفاتورة هو ثاني أكبر تاريخ.
    يرجع نص بصيغة YYYY-MM-DD أو "" إذا ما لقى.
    """
    # الطريقة الأولى (الأدق): تاريخ الفاتورة يكون في نفس سطر رقم الحساب
    for line in full_text.split("\n"):
        if re.search(r"(?<!\d)30\d{9}(?!\d)", line):
            line_dates = find_all_dates(line)
            if len(line_dates) == 1:
                return line_dates[0].strftime("%Y-%m-%d")

    # الطريقة الاحتياطية: ثاني أكبر تاريخ في الفاتورة
    dates = sorted(set(find_all_dates(full_text)))
    if not dates:
        return ""
    if len(dates) == 1:
        return dates[0].strftime("%Y-%m-%d")
    return dates[-2].strftime("%Y-%m-%d")


# ----------------------------------------------------------------------
# استخراج المبلغ
# ----------------------------------------------------------------------
def extract_net_amount(full_text):
    """
    يبحث عن ثلاثية متطابقة حسابياً:
      صافي + ضريبة (15%) = إجمالي
    ويأخذ أكبر صافي يحقق الشرط (وهو إجمالي الفاتورة، مو بنود الجدول).
    """
    amt_re = r"(?<![\d,.])(?:\d{1,3}(?:,\d{3})+|\d+)\.\d{2}(?!\d)"
    nums = set()
    for x in re.findall(amt_re, full_text):
        try:
            nums.add(to_float(x))
        except ValueError:
            pass

    best = 0.0
    for net in nums:
        if net < 1:
            continue
        vat = round(net * VAT_RATE, 2)
        total = round(net + vat, 2)
        has_vat = any(abs(vat - x) < 0.02 for x in nums)
        has_total = any(abs(total - x) < 0.02 for x in nums)
        if has_vat and has_total and net > best:
            best = net
    return best


# ----------------------------------------------------------------------
# القراءة المجانية من الصورة (OCR) + استخراج عام
# لفواتير الـ PDF اللي نصها تالف (أرقام معكوسة) أو الصور الممسوحة
# ----------------------------------------------------------------------
# الرقم الضريبي للجمعية (المشتري) لاستبعاده عند البحث عن رقم المورد
BUYER_TAX = "310834779300003"


def _page_image(uploaded_file, page=0):
    """أول صفحة (أو صفحة محددة) كصورة PIL بدقة 300، مع تصحيح اتجاه صور الجوال"""
    from PIL import Image, ImageOps

    uploaded_file.seek(0)
    if uploaded_file.name.lower().endswith(".pdf"):
        with pdfplumber.open(uploaded_file) as pdf:
            return pdf.pages[page].to_image(resolution=300).original
    return ImageOps.exif_transpose(Image.open(uploaded_file))


def quality_page(uploaded_file):
    """يفحص جودة الصفحة الأولى ويحسّنها إذا احتاجت (للصور والـ PDF الممسوح فقط).
    يرجع dict فيه الصورة المحسّنة (img) ودرجة الجودة قبل/بعد والخطوات، أو None للـ PDF النصي"""
    ck = f"qual_{uploaded_file.name}_{getattr(uploaded_file, 'size', 0)}"
    if ck not in st.session_state:
        res = None
        try:
            name = uploaded_file.name.lower()
            scanned = name.endswith((".png", ".jpg", ".jpeg")) or (
                name.endswith(".pdf") and not pdf_info(uploaded_file)[1]
            )
            if scanned:
                img, info = tsh_quality.improve(_page_image(uploaded_file))
                res = dict(info, img=img)
        except Exception:
            res = None
        st.session_state[ck] = res
    return st.session_state[ck]


def ocr_text(uploaded_file):
    """يحوّل الصفحة لصورة ويقرأها بـ Tesseract. يرجع "" إذا الأداة غير متوفرة"""
    ck = f"ocrT_{uploaded_file.name}_{getattr(uploaded_file, 'size', 0)}"
    if ck in st.session_state:
        return st.session_state[ck]
    st.session_state[ck] = _ocr_text(uploaded_file)
    return st.session_state[ck]


def _ocr_text(uploaded_file):
    try:
        import pytesseract
        from PIL import Image

        uploaded_file.seek(0)
        images = []
        if uploaded_file.name.lower().endswith(".pdf"):
            with pdfplumber.open(uploaded_file) as pdf:
                for page in pdf.pages[:3]:
                    images.append(page.to_image(resolution=300).original.convert("L"))
        else:
            images.append(Image.open(uploaded_file).convert("L"))

        # تحسين الجودة قبل القراءة (الصفحة الأولى محفوظة مسبقاً، والباقي يُحسّن هنا)
        q = quality_page(uploaded_file)
        for i in range(len(images)):
            if i == 0 and q and q.get("img") is not None:
                images[0] = q["img"]
            else:
                images[i] = tsh_quality.improve(images[i])[0]

        out = ""
        for img in images:
            for psm in (4, 3):  # وضعين يكملون بعض في الجداول
                for lang in ("ara+eng", "eng"):
                    try:
                        out += pytesseract.image_to_string(
                            img, lang=lang, config=f"--psm {psm}"
                        ) + "\n"
                        break
                    except pytesseract.TesseractError:
                        continue
        return out
    except Exception:
        return ""


def ocr_header(uploaded_file):
    """يقرأ أعلى الصفحة بحجم مكبّر (فيه غالباً رقم الفاتورة والتاريخ)"""
    ck = f"ocrH_{uploaded_file.name}_{getattr(uploaded_file, 'size', 0)}"
    if ck in st.session_state:
        return st.session_state[ck]
    st.session_state[ck] = _ocr_header(uploaded_file)
    return st.session_state[ck]


def _ocr_header(uploaded_file):
    try:
        import pytesseract
        from PIL import Image

        uploaded_file.seek(0)
        if uploaded_file.name.lower().endswith(".pdf"):
            with pdfplumber.open(uploaded_file) as pdf:
                img = pdf.pages[0].to_image(resolution=300).original.convert("L")
        else:
            img = Image.open(uploaded_file).convert("L")
        q = quality_page(uploaded_file)
        if q and q.get("img") is not None:
            img = q["img"]
        w, h = img.size
        out = ""
        for a, b in ((0.15, 0.24), (0.17, 0.21)):
            crop = img.crop((0, int(h * a), w, int(h * b)))
            crop = crop.resize((crop.width * 2, crop.height * 2))
            out += pytesseract.image_to_string(crop, lang="eng", config="--psm 4") + "\n"
        return out
    except Exception:
        return ""


# موردين معروفين: الرقم الضريبي -> (الاسم، نوع الفاتورة). أضف موردينك هنا
KNOWN_SUPPLIERS = {
    "300000157210003": ("شركة الاتصالات السعودية", "فاتورة هاتف / إنترنت"),
    "300000361310003": ("الشركة السعودية للكهرباء", "فاتورة كهرباء"),
}


def decode_cid(text):
    """بعض الـ PDF (مثل فواتير STC) تخزّن الأرقام بأكواد (cid:NN). هنا نفك الأرقام منها"""
    if not text or "(cid:" not in text:
        return text or ""

    def r(m):
        n = int(m.group(1))
        if 19 <= n <= 28:
            return str(n - 19)
        return {15: ".", 16: "-", 17: ".", 18: "/", 3: " "}.get(n, "\u2022")

    out = re.sub(r"\(cid:(\d+)\)", r, text)
    return re.sub(r"\u2022+", " ", out)


def normalize_decimals(text):
    """الفاصلة العشرية (409,00) -> نقطة (409.00). ما تلمس الآلاف (1,000)"""
    return re.sub(r"(?<=\d),(?=\d{2}(?!\d))", ".", text or "")


def clean_supplier(name):
    """ينظّف اسم المورد المقروء بالـ OCR: يشيل الحروف اللاتينية والرموز الغريبة،
    وإذا ما بقي اسم مفهوم (كلمتين عربي على الأقل) يرجّع فاضي بدل ما نكتب كلام خربان"""
    name = re.sub(r"[\u200e\u200f\u202a-\u202e\u2066-\u2069]", "", name or "")
    name = re.sub(r"[A-Za-z0-9_|\\/\[\]{}()<>@#$%^&*=+~`\"]+", " ", name)
    name = re.sub(r"\s+", " ", name).strip(" -:.,،؛")
    words = [w for w in name.split() if re.search(r"[\u0600-\u06FF]", w)]
    return " ".join(words) if len(words) >= 2 else ""


def near_buyer_tax(t):
    """رقم يختلف عن الرقم الضريبي للجمعية بخانة أو خانتين = غالباً هو نفسه بغلط OCR"""
    return len(t) == len(BUYER_TAX) and sum(a != b for a, b in zip(t, BUYER_TAX)) <= 2


BIZ_KEYS = r"(?:مؤسسة|شركة|مصنع|مكتب|مركز|معرض|ورشة|مطبعة|مكتبة|محلات|محل|للتجارة|للمقاولات|لحلول)"
NOT_SUPPLIER = ("الجمعية", "جمعية", "الدور", "العميل", "فاتورة", "ضريبية", "تقرير", "الضمان", "الملاحظات")
CUR = r"(?:\bSAR\b|\bSR\b|ر\.\s?س|ريال)"


def generic_extract(text, text_layer="", header=""):
    """استخراج عام من أي نص فاتورة. القيم الناقصة تبقى فاضية"""
    text = convert_arabic_digits(text)
    layer = normalize_decimals(convert_arabic_digits(decode_cid(text_layer or "")))
    res = {"inv_no": "", "account_no": "", "inv_date": "", "tax_no": "",
           "supplier": "", "amount": 0.0, "note": "", "vat_free": False}

    # مصادر النص بالترتيب: OCR، أعلى الصفحة، نص الـ PDF معكوس، نص الـ PDF
    # (عكس السطر يقلب الأرقام أيضاً، فنرجّع كل رقم لوضعه الصحيح)
    rev_layer = "\n".join(
        re.sub(r"[0-9][0-9./:\-]*", lambda m: m.group(0)[::-1], ln[::-1])
        for ln in (text_layer or "").split("\n")
    )
    srcs = [text, convert_arabic_digits(header), convert_arabic_digits(rev_layer), layer]

    # الرقم الضريبي للمورد (نستبعد رقم الجمعية)
    for t in re.findall(r"(?<!\d)(3\d{14})(?!\d)", text + "\n" + layer):
        if t != BUYER_TAX and not near_buyer_tax(t):
            res["tax_no"] = t
            break
    if not res["tax_no"] and re.search(r"stc\.com\.sa", text + layer, re.I):
        res["tax_no"] = "300000157210003"
    known = KNOWN_SUPPLIERS.get(res["tax_no"])

    # المبلغ قبل الضريبة
    # 1) ثلاثية متطابقة: صافي + 15% = إجمالي
    amount = extract_net_amount(text) or extract_net_amount(layer)
    if not amount:
        # 2) مبالغ مكتوبة بجانب عملة (SAR 110 / 110 ريال / ر.س)، بدون اشتراط كسور
        cur_vals = []
        for src in (text, layer):
            for a, b in re.findall(rf"{CUR}\s*:?\s*(\d[\d,]*(?:\.\d+)?)|(\d[\d,]*(?:\.\d+)?)\s*{CUR}", src, re.I):
                try:
                    cur_vals.append(to_float(a or b))
                except ValueError:
                    pass
        # 3) أكبر مبلغ بكسور
        dec_vals = []
        amt_re = r"(?<![\d,.])(?:\d{1,3}(?:,\d{3})+|\d+)\.\d{2}(?!\d)"
        for x in re.findall(amt_re, text):
            try:
                dec_vals.append(to_float(x))
            except ValueError:
                pass
        total = max(cur_vals) if cur_vals else (max(dec_vals) if dec_vals else 0.0)
        if total:
            if res["tax_no"]:
                amount = round(total / (1 + VAT_RATE), 2)
                res["note"] = "تم حساب المبلغ قبل الضريبة من الإجمالي (÷1.15)، تأكد منه."
            else:
                amount = total
                res["vat_free"] = True
                res["note"] = "الفاتورة بدون رقم ضريبي: اعتُمد الإجمالي كمبلغ بدون ضريبة، تأكد منه."
    res["amount"] = amount

    # التاريخ: أول مصدر فيه تاريخ ميلادي
    for src in srcs:
        dates = find_all_dates(src)
        if dates:
            res["inv_date"] = dates[0].strftime("%Y-%m-%d")
            break

    # رقم الفاتورة: الأدق أولاً (OCR ثم أعلى الصفحة)، وبعدها نص الـ PDF (قد يكون تالف)
    inv_patterns = [
        r"Invoice\s*(?:Number|No\.?|#)\D{0,15}(\d{3,15})",
        r"(?:رقم\s*الفاتورة|فاتورة\s*رقم|رقم\s*الفاتوره)\D{0,15}(\d{1,15})",
    ]

    def find_inv(sources):
        for src in sources:
            for pat in inv_patterns:
                m = re.search(pat, src, re.I)
                if m:
                    return m.group(1)
        return ""

    res["inv_no"] = find_inv(srcs[:2])
    if not res["inv_no"] and header:
        m = re.search(r"^\s*(\d{6,10})\s*$", convert_arabic_digits(header), re.M)
        if m:
            res["inv_no"] = m.group(1)
    if not res["inv_no"]:
        # رقم تسلسلي بصيغة حساب-رقم مثل 634205470-182 (فواتير الاتصالات)
        m = re.search(r"(?<!\d)(\d{9})\s*-\s*(\d{1,4})(?!\d)", layer)
        if m:
            res["inv_no"], res["account_no"] = f"{m.group(1)}-{m.group(2)}", m.group(1)
        else:
            m = re.search(r"(?<!\d)(\d{1,4})\s*-\s*(\d{9})(?!\d)", layer)
            if m:
                res["inv_no"], res["account_no"] = f"{m.group(2)}-{m.group(1)}", m.group(2)
    if not res["inv_no"]:
        res["inv_no"] = find_inv(srcs[2:])

    # اسم المورد
    def clean_name(n):
        return re.sub(r"\s*الاسم\s*", " ", n).strip()

    def ok_name(n):
        return len(n) > 6 and not any(w in n for w in NOT_SUPPLIER)

    if known:
        res["supplier"] = known[0]
        return res
    # نص الـ PDF أدق من OCR إذا كان سليم، فنجرّبه أول (معكوس ثم عادي)، وبعدها OCR
    lines = ([ln[::-1] for ln in (text_layer or "").split("\n")]
             + (text_layer or "").split("\n") + text.split("\n"))
    # أ) سطر فيه كلمة نشاط (مؤسسة/شركة/لحلول...): نأخذ السطر كامل إذا قصير ونظيف
    for line in lines:
        mk = re.search(BIZ_KEYS, line)
        if not mk:
            continue
        if len(line.split()) <= 8 and not re.search(r"[\d:|]", line):
            cand = clean_name(line)
        else:
            sl = re.search(BIZ_KEYS + r"[^\n\d|:]{3,50}", line)
            cand = clean_name(sl.group(0)) if sl else ""
        if cand and ok_name(cand):
            res["supplier"] = cand
            break
    # ب) احتياطي: أول سطر عربي نظيف في أعلى نص الـ PDF (غالباً اسم المنشأة)
    if not res["supplier"]:
        for line in (text_layer or "").split("\n")[:4]:
            ln = line.strip()
            if re.fullmatch(r"[\u0600-\u06FF\s]+", ln) and 2 <= len(ln.split()) <= 8 and ok_name(ln):
                res["supplier"] = ln
                break

    res["supplier"] = clean_supplier(res["supplier"])

    return res


# ----------------------------------------------------------------------
# تحليل الفاتورة
# ----------------------------------------------------------------------
def parse_pdf_invoice_robust(uploaded_file, inv_type):
    cfg = INVOICE_TYPES[inv_type]
    data = {
        "inv_no": "",
        "account_no": "",
        "inv_date": "",
        "amount": 0.0,
        "tax_no": cfg["tax_no"],
        "supplier": cfg["supplier"],
        "raw_text": "",
        "error": "",
    }

    if not uploaded_file.name.lower().endswith(".pdf"):
        data["error"] = "الاستخراج التلقائي يعمل مع ملفات PDF فقط، أدخل البيانات يدوياً."
        return data

    try:
        uploaded_file.seek(0)
        full_text_raw = ""
        with pdfplumber.open(uploaded_file) as pdf:
            for page in pdf.pages:
                full_text_raw += (page.extract_text() or "") + "\n"

        data["raw_text"] = full_text_raw
        full_text = convert_arabic_digits(full_text_raw)

        if cfg["electric"]:
            # فواتير الكهرباء: استخراج مخصص
            m = re.search(r"(?<!\d)(2[05]\d{10})(?!\d)", full_text)
            if m:
                data["inv_no"] = m.group(1)

            m = re.search(r"(?<!\d)(30\d{9})(?!\d)", full_text)
            if m:
                data["account_no"] = m.group(1)

            m = re.search(r"(?<!\d)(3000\d{11})(?!\d)", full_text)
            if m:
                data["tax_no"] = m.group(1)

            data["inv_date"] = extract_invoice_date(full_text)

            # لو ما لقى شي (نص تالف أو الفاتورة مو كهرباء) نجرب القراءة من الصورة
            if not data["inv_date"] and not extract_net_amount(full_text):
                ocr = ocr_text(uploaded_file)
                if ocr.strip():
                    g = generic_extract(ocr, full_text_raw, ocr_header(uploaded_file))
                    data["raw_text"] = (
                        "--- نص OCR ---\n" + ocr + "\n--- نص PDF ---\n" + full_text_raw
                    )
                    data["inv_no"] = g["inv_no"] or data["inv_no"]
                    data["account_no"] = g["account_no"] or data["account_no"]
                    data["inv_date"] = g["inv_date"]
                    data["tax_no"] = g["tax_no"]
                    data["supplier"] = g["supplier"]
                    data["amount"] = g["amount"]
                    data["note"] = g["note"]
                    data["vat_free"] = g["vat_free"]
                    return data
        else:
            # باقي الأنواع: نقرأ الصورة بالـ OCR إذا متوفر (أدق من نص PDF التالف)
            ocr = ocr_text(uploaded_file)
            g = generic_extract(
                ocr if ocr.strip() else full_text,
                full_text_raw,
                ocr_header(uploaded_file) if (ocr.strip() and len(full_text_raw.strip()) > 30) else "",
            )
            data["raw_text"] = (
                "--- نص OCR ---\n" + ocr + "\n--- نص PDF ---\n" + full_text_raw
                if ocr.strip() else full_text_raw
            )
            data["inv_no"] = g["inv_no"]
            data["account_no"] = g["account_no"]
            data["inv_date"] = g["inv_date"]
            data["tax_no"] = g["tax_no"] or cfg["tax_no"]
            data["supplier"] = g["supplier"] or cfg["supplier"]
            data["amount"] = g["amount"]
            data["note"] = g["note"]
            data["vat_free"] = g["vat_free"]
            return data

        data["amount"] = extract_net_amount(full_text)

    except Exception as e:
        data["error"] = f"تعذر قراءة الملف: {e}"

    return data


def detect_type_free(uploaded_file):
    """بدون ذكاء اصطناعي: يميّز فاتورة الكهرباء من نمط أرقامها، وغيرها يرجع "أخرى" """
    key = f"dt_{uploaded_file.name}_{uploaded_file.size}"
    if key not in st.session_state:
        t = "أخرى"
        try:
            uploaded_file.seek(0)
            if uploaded_file.name.lower().endswith(".pdf"):
                with pdfplumber.open(uploaded_file) as pdf:
                    txt = convert_arabic_digits(
                        "\n".join((pg.extract_text() or "") for pg in pdf.pages[:4])
                    )
                dec = convert_arabic_digits(decode_cid(txt))
                hit = next((v[1] for k, v in KNOWN_SUPPLIERS.items() if k in dec), None)
                if hit:
                    t = hit
                elif re.search(r"(?<!\d)(2[05]\d{10})(?!\d)", txt) and re.search(
                    r"(?<!\d)30\d{9}(?!\d)", txt
                ):
                    t = "فاتورة كهرباء"
        except Exception:
            pass
        st.session_state[key] = t
    return st.session_state[key]


# ----------------------------------------------------------------------
# القراءة بالذكاء الاصطناعي (تقرأ أي فاتورة: PDF أو صورة)
# مفتاح GEMINI_API_KEY (مجاني) أو ANTHROPIC_API_KEY في Secrets، وإذا ما وُجد يرجع للاستخراج القديم
# ----------------------------------------------------------------------
AI_MODEL = "claude-sonnet-5-5"
# موديلات Gemini بالترتيب (إذا الأول مشغول أو غير متاح يجرب الثاني)
GEMINI_MODELS = ["gemini-2.5-flash", "gemini-2.0-flash"]


def _ai_prompt():
    types_list = " | ".join(INVOICE_TYPES.keys())
    return f"""اقرأ هذه الفاتورة (سعودية غالباً، قد تكون صورة جوال لإيصال أو فاتورة ضريبية مبسطة) وأرجع JSON فقط بدون أي شرح أو علامات ```.
المفاتيح:
- "supplier": اسم المورد/المحل البائع (مو اسم الجمعية العميلة) منسوخاً حرفياً كما هو مطبوع في الفاتورة بدون اختصار أو تصحيح أو ترجمة أو إعادة صياغة، وإذا مكتوب بالعربي والإنجليزي خذ العربي كاملاً
- "inv_no": رقم الفاتورة نفسها، وليس الرقم الضريبي ولا السجل التجاري ولا رقم الجوال ولا الباركود
- "account_no": رقم الحساب أو العقد أو الاشتراك إن وُجد، وإلا ""
- "inv_date": تاريخ الفاتورة الميلادي بصيغة YYYY-MM-DD (تجاهل الهجري وتواريخ الاستحقاق وفترة الاستهلاك). التواريخ المكتوبة يوم/شهر/سنة
- "tax_no": الرقم الضريبي للمورد (15 رقم يبدأ بـ 3) وليس رقم الجمعية 310834779300003، وإلا ""
- "vat_free": true إذا الفاتورة ما فيها ضريبة قيمة مضافة، وإلا false
- "amount": مبلغ الفاتورة الحالية فقط قبل ضريبة القيمة المضافة (رقم فقط)، بدون أي رصيد سابق. إذا الفاتورة بدون ضريبة فهو الإجمالي
- "previous_balance": الرصيد أو الفاتورة السابقة غير المسددة المرحّلة وتُضاف للمبلغ المستحق (مثل فواتير الاتصالات)، رقم فقط، وإلا 0. لا تحسب عليه ضريبة جديدة. في فواتير الكهرباء والمياه والاتصالات ابحث عن: الرصيد السابق، المبلغ المتبقي، المتأخرات، الفاتورة السابقة
- "total": المبلغ المستحق الكلي الذي يُدفع فعلاً (يشمل الرصيد السابق إن وُجد) (رقم فقط)
- "type": نوع الفاتورة، اختر واحداً بالضبط من: {types_list}
- "confidence": "high" إذا كل الحقول واضحة ومقروءة بيقين، أو "low" إذا الصورة باهتة/مائلة/مقصوصة أو خمّنت أي حقل
- "doubtful_fields": قائمة بأسماء الحقول (من المفاتيح أعلاه) اللي غير متأكد منها أو غير واضحة، أو []
اقرأ الأرقام خانة خانة ببطء (مبالغ، تواريخ، أرقام فواتير، أرقام ضريبية) ولا تكمل رقماً ناقصاً من عندك. قبل الرد تحقق: المبلغ × 1.15 + الرصيد السابق = الإجمالي (إلا للفاتورة بدون ضريبة)، وإذا ما تطابق أعد قراءة الأرقام.
حوّل الأرقام العربية (٠١٢٣) إلى إنجليزية. إذا لم تجد قيمة اتركها "" أو 0، ولا تخمّن."""


def _clean_json(text):
    text = text.replace("```json", "").replace("```", "").strip()
    a, b = text.find("{"), text.rfind("}")
    if a != -1 and b != -1:
        text = text[a:b + 1]
    return json.loads(text)


def _secret(name):
    try:
        return st.secrets[name]
    except Exception:
        return None


def _gemini_extract(raw, name, api_key):
    """Google Gemini (فيه باقة مجانية). نستخدم REST مباشرة بدون مكتبات إضافية"""
    import urllib.request
    import urllib.error

    if name.endswith(".pdf"):
        mime = "application/pdf"
    elif name.endswith(".png"):
        mime = "image/png"
    else:
        mime = "image/jpeg"
    body = {
        "contents": [{"parts": [
            {"inline_data": {"mime_type": mime, "data": base64.standard_b64encode(raw).decode()}},
            {"text": _ai_prompt()},
        ]}],
        "generationConfig": {"temperature": 0, "responseMimeType": "application/json"},
    }
    last_err = None
    for model in GEMINI_MODELS:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
        req = urllib.request.Request(
            url, data=json.dumps(body).encode(), method="POST",
            headers={"Content-Type": "application/json", "x-goog-api-key": api_key},
        )
        try:
            with urllib.request.urlopen(req, timeout=90) as r:
                data = json.loads(r.read().decode())
            parts = data["candidates"][0]["content"]["parts"]
            return _clean_json("".join(p.get("text", "") for p in parts))
        except urllib.error.HTTPError as e:
            last_err = f"{model}: HTTP {e.code} {e.read().decode(errors='ignore')[:200]}"
            if e.code in (400, 401, 403):
                break  # مفتاح غلط أو طلب غلط: ما يفيد نجرب موديل ثاني
        except Exception as e:
            last_err = f"{model}: {e}"
    raise RuntimeError(last_err or "unknown")


def _claude_extract(raw, name, api_key):
    import anthropic

    b64 = base64.standard_b64encode(raw).decode()
    if name.endswith(".pdf"):
        block = {"type": "document",
                 "source": {"type": "base64", "media_type": "application/pdf", "data": b64}}
    else:
        media = "image/png" if name.endswith(".png") else "image/jpeg"
        block = {"type": "image", "source": {"type": "base64", "media_type": media, "data": b64}}
    client = anthropic.Anthropic(api_key=api_key)
    last = None
    for attempt in range(2):
        resp = client.messages.create(
            model=AI_MODEL, max_tokens=4000,
            messages=[{"role": "user", "content": [block, {"type": "text", "text": _ai_prompt()}]}],
        )
        text = "".join(getattr(b, "text", "") or "" for b in resp.content if b.type == "text")
        if "{" in text:
            return _clean_json(text)
        kinds = ",".join(b.type for b in resp.content) or "فاضي"
        last = f"رد فاضي من Claude (سبب التوقف: {resp.stop_reason}، أنواع المحتوى: {kinds})"
    raise RuntimeError(last)


def _shrink_for_ai(raw, name):
    """يحوّل الصفحة لصورة JPEG بحجم معقول قبل الإرسال (يقلل التوكنز). إذا فشل يرجع الأصل"""
    try:
        from PIL import Image

        if name.endswith(".pdf"):
            with pdfplumber.open(io.BytesIO(raw)) as pdf:
                img = pdf.pages[0].to_image(resolution=170).original.convert("RGB")
        else:
            img = Image.open(io.BytesIO(raw)).convert("RGB")
        img.thumbnail((1800, 1800))
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=90)
        return buf.getvalue(), "page.jpg"
    except Exception:
        return raw, name


def ai_extract(uploaded_file):
    gem_key = _secret("GEMINI_API_KEY")
    claude_key = _secret("ANTHROPIC_API_KEY")
    if not gem_key and not claude_key:
        return {"error": "no_key"}
    try:
        uploaded_file.seek(0)
        raw = uploaded_file.read()
        name = uploaded_file.name.lower()
        q = quality_page(uploaded_file)
        if q and q.get("steps") and q.get("img") is not None:
            # الفاتورة كانت رديئة: نرسل النسخة المحسّنة (مستقيمة وبدون ظلال)
            img = q["img"].copy()
            img.thumbnail((1800, 1800))
            buf = io.BytesIO()
            img.convert("RGB").save(buf, format="JPEG", quality=90)
            raw, name = buf.getvalue(), "page.jpg"
        else:
            raw, name = _shrink_for_ai(raw, name)
        if gem_key:
            return _gemini_extract(raw, name, gem_key)
        return _claude_extract(raw, name, claude_key)
    except Exception as e:
        return {"error": f"تعذرت القراءة بالذكاء الاصطناعي: {e}"}


def get_ai_data(uploaded_file):
    """يحفظ النتيجة عشان ما تنعاد القراءة (وتنحسب تكلفتها) مع كل تحديث للصفحة"""
    key = f"ai_{uploaded_file.name}_{uploaded_file.size}"
    if key not in st.session_state:
        st.session_state[key] = ai_extract(uploaded_file)
    return st.session_state[key]


# تخطيط النموذج القديم (احتياطي إذا ما انلقى صف عناوين في الملف)
OLD_LAYOUT = {
    "start": 6,
    "fields": {"statement": "C", "account_no": "D", "inv_no": "E",
               "inv_date": "F", "tax_no": "G", "supplier": "H"},
    "cats": {"الهاتف والبريد": "I", "الكهرباء": "J", "المياة": "K",
             "صيانة مباني": "O", "قرطاسيات ومطبوعات": "P", "نظافة": "R", "أخرى": "W"},
    "tax_col": None,
}

# أسماء بديلة لعناوين الأعمدة
HEADER_ALIASES = {"الصيانة": "صيانة مباني", "المياه": "المياة"}


def norm(t):
    """توحيد النص العربي للمقارنة (مسافات، همزات، ة/ه)"""
    t = re.sub(r"\s+", "", str(t or ""))
    for ch in "أإآ":
        t = t.replace(ch, "ا")
    return t.replace("ة", "ه").replace("ى", "ي")


def detect_layout(ws):
    """يقرأ صف العناوين (اللي فيه «البيان») ويحدد عمود كل حقل وكل بند"""
    for hr in range(1, 15):
        row_map = {}
        for c in ws[hr]:
            if c.value is not None:
                row_map[norm(c.value)] = c.column_letter
        if "البيان" not in row_map:
            continue
        lay = {"start": hr + 1, "fields": {}, "cats": {}, "tax_col": None}
        for key, name in (("statement", "البيان"), ("inv_no", "رقمالفاتوره"),
                          ("inv_date", "التاريخ"), ("tax_no", "الرقمالضريبي"),
                          ("supplier", "اسمالمورد"), ("account_no", "رقمالحساب")):
            if name in row_map:
                lay["fields"][key] = row_map[name]
        for cat in CATEGORIES:
            if norm(cat) in row_map:
                lay["cats"][cat] = row_map[norm(cat)]
        for alias, cat in HEADER_ALIASES.items():
            if norm(alias) in row_map and cat not in lay["cats"]:
                lay["cats"][cat] = row_map[norm(alias)]
        for k, v in row_map.items():
            if "ضريبه" in k and "مشتريات" in k:
                lay["tax_col"] = v
        return lay
    return None


def _data_end_row(ws, lay):
    """آخر صف بيانات: الصفوف المرقّمة في عمود A، وإلا آخر صف في الورقة"""
    start = lay["start"]
    if isinstance(ws[f"A{start}"].value, (int, float)):
        r = start
        while isinstance(ws[f"A{r + 1}"].value, (int, float)):
            r += 1
        return r
    return ws.max_row


def expand_prev_balance(items):
    """الرصيد السابق يُجمع مع مبلغ الشهر في نفس الصف (الضريبة على مبلغ الشهر فقط، تُحسب في fill_workbook)"""
    return list(items)


def fill_workbook(wb, dar_name, group, kind="تصفية"):
    """يضيف فواتير تصنيف واحد بعد البنود الموجودة في الملف. يرجع True إذا التاريخ صالح"""
    ws = wb.active
    lay = detect_layout(ws) or OLD_LAYOUT
    fields, cats = lay["fields"], lay["cats"]
    end = _data_end_row(ws, lay)
    check_cols = list(fields.values()) + list(cats.values())

    def is_empty(r):
        return all(ws[f"{c}{r}"].value in (None, "") for c in check_cols)

    date_ok = True
    try:
        parsed = datetime.strptime(group[0]["inv_date"].strip(), "%Y-%m-%d")
    except Exception:
        parsed = datetime.today()
        date_ok = False
    month_name = get_arabic_month(parsed.month)

    # العنوان (A2): النموذج الجديد له صيغة، والقديم صيغة ثانية
    a2 = str(ws["A2"].value or "")
    if "عهدة دار" in a2 or "طلب - تصفية" in a2:
        ws["A2"] = f"عهدة دار ({dar_name}) : ({kind}) شهر ({month_name}) {parsed.year} م - "
    else:
        ws["A2"] = f"تفريغ عهدة : {dar_name} شهر {month_name} {parsed.year} م -"

    row = lay["start"]
    for item in group:
        while row <= end and not is_empty(row):
            row += 1
        if row > end:
            raise ValueError(
                f"الملف ما فيه صفوف فاضية كافية (آخر صف بيانات {end}). "
                "استخدم ملف ثاني أو قسّم الفواتير."
            )

        statement = item["statement"]
        # النموذج الجديد ما فيه عمود رقم الحساب، فنضيفه للبيان عشان ما يضيع
        if item["account_no"] and "account_no" not in fields:
            statement = f"{statement} - حساب رقم {item['account_no']}"

        def put(key, value):
            col = fields.get(key)
            if col:
                ws[f"{col}{row}"] = value
            return col

        if float(item.get("prev_balance") or 0) > 0:
            statement = f"{statement} (شامل رصيد سابق {float(item['prev_balance']):g})"
        put("statement", statement)
        put("account_no", item["account_no"])

        raw_inv = str(item["inv_no"]).strip()
        put("inv_no", int(raw_inv) if raw_inv.isdigit() else raw_inv)

        col = fields.get("inv_date")
        if col:
            cell = ws[f"{col}{row}"]
            try:
                cell.value = datetime.strptime(item["inv_date"].strip(), "%Y-%m-%d")
                if cell.number_format == "General":
                    cell.number_format = "yyyy-mm-dd"
            except Exception:
                cell.value = item["inv_date"]

        col = fields.get("tax_no")
        if col:
            cell = ws[f"{col}{row}"]
            cell.value = str(item["tax_no"])
            if cell.number_format == "General":
                cell.number_format = "@"

        put("supplier", item["supplier"])

        cat_col = cats.get(item["category"]) or cats.get("أخرى")
        if not cat_col:
            raise ValueError(f"ما لقيت عمود لبند «{item['category']}» في الملف.")
        month_amt = float(item["amount"])
        prev = float(item.get("prev_balance") or 0)
        ws[f"{cat_col}{row}"] = round(month_amt + prev, 2)

        # عمود الضريبة في النموذج معادلة (15% من مجموع الصف)، فلو الفاتورة بدون ضريبة
        # أو فيها رصيد سابق (لا ضريبة عليه) نكتب الضريبة صراحةً على مبلغ الشهر فقط
        if lay.get("tax_col"):
            if item.get("vat_free"):
                ws[f"{lay['tax_col']}{row}"] = 0
            elif prev > 0:
                # معادلة حيّة (مو رقم ثابت): الضريبة = (المبلغ في عمود البند - الرصيد السابق) × نسبة الضريبة
                tcell = ws[f"{lay['tax_col']}{row}"]
                m = re.search(r"\$[A-Z]+\$\d+", str(tcell.value or ""))
                rate = m.group(0) if m else str(VAT_RATE)
                tcell.value = f"=({cat_col}{row}-{round(prev, 2)})*{rate}"

        row += 1
    return date_ok


# ----------------------------------------------------------------------
# ملف PDF فيه عدة فواتير: نقسمه صفحة = فاتورة
# ----------------------------------------------------------------------
class PageUnit(io.BytesIO):
    """صفحة وحدة من PDF، تتصرف مثل ملف مرفوع (لها name و size)"""

    def __init__(self, data, name):
        super().__init__(data)
        self.name = name
        self.size = len(data)


def pdf_info(uploaded_file):
    """(عدد الصفحات، هل الملف فيه نص قابل للقراءة). الملفات الممسوحة ضوئياً ما فيها نص"""
    key = f"info_{uploaded_file.name}_{uploaded_file.size}"
    if key not in st.session_state:
        n, has_text = 1, True
        try:
            uploaded_file.seek(0)
            with pdfplumber.open(uploaded_file) as pdf:
                n = len(pdf.pages)
                has_text = any(
                    len((pg.extract_text() or "").strip()) > 30 for pg in pdf.pages[:3]
                )
        except Exception:
            pass
        st.session_state[key] = (n, has_text)
    return st.session_state[key]


def split_pdf(uploaded_file):
    """يقسم PDF إلى ملفات من صفحة وحدة. يرجع [] إذا فشل (يُعامل كفاتورة وحدة)"""
    key = f"split_{uploaded_file.name}_{uploaded_file.size}"
    if key not in st.session_state:
        units = []
        try:
            from pypdf import PdfReader, PdfWriter

            uploaded_file.seek(0)
            reader = PdfReader(uploaded_file)
            base = uploaded_file.name.rsplit(".", 1)[0]
            for i, page in enumerate(reader.pages):
                w = PdfWriter()
                w.add_page(page)
                buf = io.BytesIO()
                w.write(buf)
                units.append(PageUnit(buf.getvalue(), f"{base} - صفحة {i + 1}.pdf"))
        except Exception:
            units = []
        st.session_state[key] = units
    return st.session_state[key]


def show_quality(file, fk):
    """سطر جودة الفاتورة تحت صورتها، مع خيار عرض النسخة المحسّنة"""
    q = quality_page(file)
    if q is None:
        name = file.name.lower()
        if name.endswith(".pdf"):
            st.caption("✅ ملف PDF رقمي: النص واضح ومقروء مباشرة، لا يحتاج تحسين.")
        return
    if "before" not in q:
        st.caption("⚠️ تعذر فحص جودة هذه الفاتورة، قُرئت كما هي.")
        return
    if q.get("steps"):
        st.caption(
            f"🔎 جودة الفاتورة {tsh_quality.VERDICT.get(q['verdict'], '')}: "
            f"من {q['before']} إلى {q['after']} من 100 بعد التحسين التلقائي. "
            f"المشاكل: {'، '.join(q['issues'])}. "
            f"تم: {'، '.join(q['steps'])}."
        )
        if st.toggle("عرض النسخة المحسّنة التي قُرئت", key=f"enh_{fk}"):
            thumb = q["img"].copy()
            thumb.thumbnail((900, 1200))
            st.image(thumb)
    else:
        st.caption(f"✅ جودة الفاتورة {q['before']} من 100: واضحة، قُرئت مباشرة بدون تحسين.")


def page_preview(uploaded_file):
    """صورة مصغّرة للفاتورة (أول صفحة) عشان تقارنها بالبيانات المقروءة"""
    key = f"prev_{uploaded_file.name}_{getattr(uploaded_file, 'size', 0)}"
    if key not in st.session_state:
        png = None
        try:
            uploaded_file.seek(0)
            if uploaded_file.name.lower().endswith(".pdf"):
                with pdfplumber.open(uploaded_file) as pdf:
                    img = pdf.pages[0].to_image(resolution=90).original.convert("RGB")
            else:
                from PIL import Image

                img = Image.open(uploaded_file).convert("RGB")
                img.thumbnail((900, 1200))
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=70)
            png = buf.getvalue()
        except Exception:
            pass
        st.session_state[key] = png
    return st.session_state[key]


# ----------------------------------------------------------------------
# سجل الفواتير المشترك: يمنع استخدام نفس الفاتورة في عهدتين
# يعتمد على Google Sheet + Apps Script (الإعدادات DUP_URL و DUP_TOKEN في Secrets)
# ----------------------------------------------------------------------
def dup_enabled():
    return bool(_secret("DUP_URL") and _secret("DUP_TOKEN"))


def invoice_key(it):
    """مفتاح الفاتورة: الرقم الضريبي للمورد + رقم الفاتورة. يرجع (المفتاح، هل هو ضعيف)"""
    tax = re.sub(r"\D", "", str(it.get("tax_no") or ""))
    inv = re.sub(r"[^0-9A-Za-z]", "", str(it.get("inv_no") or "")).upper().lstrip("0")
    who = tax or norm(it.get("supplier") or "")
    if inv:
        return f"{who}|{inv}", not tax
    amt = float(it.get("amount") or 0)
    return f"{who}|{str(it.get('inv_date') or '').strip()}|{amt:.2f}", True


def dup_call(payload):
    """يرسل طلب للسجل ويرجع الرد. عند أي خطأ يرجع {"error": ...}"""
    import urllib.request

    try:
        body = dict(payload, token=_secret("DUP_TOKEN"))
        req = urllib.request.Request(
            _secret("DUP_URL"), data=json.dumps(body).encode("utf-8"), method="POST",
            headers={"Content-Type": "text/plain;charset=utf-8"},
        )
        with urllib.request.urlopen(req, timeout=40) as r:
            return json.loads(r.read().decode("utf-8"))
    except Exception as e:
        return {"error": str(e)}


def _batch_id():
    if "batch_id" not in st.session_state:
        st.session_state["batch_id"] = f"{datetime.now():%Y%m%d%H%M%S}-{os.urandom(3).hex()}"
    return st.session_state["batch_id"]


def check_duplicates(items):
    """يفحص فواتير الدفعة: (مكرر داخل الدفعة, مسجّل سابقاً عند غيرك, ضعيف, خطأ)"""
    keys = []
    for i, it in enumerate(items):
        k, weak = invoice_key(it)
        keys.append((i, k, weak))
    seen, local_dup = {}, {}
    for i, k, _ in keys:
        if k in seen:
            local_dup[i] = seen[k]
        else:
            seen[k] = i
    remote, err = {}, ""
    uniq = sorted(set(k for i, k, _ in keys if i not in local_dup))
    if uniq:
        ck = "dupchk_" + str(zlib.crc32("|".join(uniq).encode("utf-8")))
        if ck not in st.session_state:
            st.session_state[ck] = dup_call({"action": "check", "keys": uniq, "batch": _batch_id()})
        res = st.session_state[ck]
        if res.get("error"):
            err = res["error"]
        else:
            remote = res.get("found", {})
    weak_idx = [i for i, k, w in keys if w]
    return keys, local_dup, remote, weak_idx, err


def register_invoices(items, dar):
    """يحجز الفواتير في السجل. يرجع (الفواتير المتعارضة {مفتاح: بيانات}, خطأ)"""
    rows = []
    for it in items:
        k, weak = invoice_key(it)
        rows.append({
            "key": k, "supplier": it.get("supplier", ""), "tax_no": str(it.get("tax_no") or ""),
            "inv_no": str(it.get("inv_no") or ""), "inv_date": str(it.get("inv_date") or ""),
            "amount": float(it.get("amount") or 0), "dar": dar, "weak": bool(weak),
        })
    res = dup_call({"action": "register", "rows": rows, "batch": _batch_id()})
    if res.get("error"):
        return {}, res["error"]
    return res.get("conflicts", {}), ""


def admin_login_ui():
    """صفحة سجل الفواتير في الشريط الجانبي، لا تظهر إلا للمشرفين (رمز لكل مشرف في Secrets)"""
    import hmac

    admins = _secret("admins")
    try:
        admins = dict(admins) if admins else {}
    except Exception:
        admins = {}
    if not admins or not dup_enabled():
        missing = [n for n, ok in (("DUP_URL", bool(_secret("DUP_URL"))), ("DUP_TOKEN", bool(_secret("DUP_TOKEN"))),
                                   ("[admins]", bool(admins))) if not ok]
        with st.sidebar:
            st.caption("📒 سجل الفواتير غير مفعّل. الناقص في Secrets: " + "، ".join(missing)
                       + " (تأكد إنها فوق [admins] وأن الحفظ والـ Reboot تمّوا)")
        return
    with st.sidebar:
        with st.expander("📒 سجل الفواتير (للمشرفين)"):
            if "admin_name" not in st.session_state:
                pin = st.text_input("رمز المشرف", type="password", key="admin_pin_in")
                if pin:
                    for name, real in admins.items():
                        if hmac.compare_digest(str(pin), str(real)):
                            st.session_state["admin_name"] = name
                            st.rerun()
                    st.error("الرمز غير صحيح.")
                return
            st.success(f"مرحباً {st.session_state['admin_name']}")
            if st.button("🔄 تحديث السجل", key="admin_refresh"):
                st.session_state.pop("admin_log", None)
            if "admin_log" not in st.session_state:
                st.session_state["admin_log"] = dup_call({"action": "list"})
            res = st.session_state["admin_log"]
            if res.get("error"):
                st.error(f"تعذّر قراءة السجل: {res['error']}")
            else:
                import pandas as pd

                df = pd.DataFrame(res.get("rows", []), columns=res.get("head"))
                keys_all = df["المفتاح"].tolist() if "المفتاح" in df.columns else []
                df = df.drop(columns=[c for c in ("الدفعة",) if c in df.columns])
                q = st.text_input("بحث (مورد، رقم فاتورة، دار...)", key="admin_q")
                if q:
                    mask = df.apply(lambda r: q in " ".join(r.astype(str)), axis=1)
                    df = df[mask]
                st.caption(f"{len(df)} فاتورة")
                st.dataframe(df.drop(columns=["المفتاح"], errors="ignore"), hide_index=True)
                with st.expander("🗑️ حذف فواتير من السجل"):
                    st.caption("الحذف يرجّع الفاتورة متاحة للاستخدام من جديد. تنحفظ نسخة منها في ورقة «المحذوف».")
                    labels = {}
                    for _, r in df.iterrows():
                        lab = (f"{r.get('المورد', '')} — {r.get('رقم الفاتورة', '')} — "
                               f"{r.get('الدار', '')} — {r.get('المبلغ', '')}")
                        labels[lab + f" ‏#{len(labels) + 1}"] = r.get("المفتاح", "")
                    pick = st.multiselect("اختر الفواتير", list(labels), key="admin_del_pick")
                    sure = st.checkbox("أؤكد حذف الفواتير المختارة من السجل", key="admin_del_sure")
                    if st.button("🗑️ حذف", disabled=not (pick and sure), key="admin_del_go"):
                        r2 = dup_call({"action": "delete", "keys": [labels[x] for x in pick],
                                       "by": st.session_state["admin_name"]})
                        if r2.get("error"):
                            st.error(f"تعذّر الحذف: {r2['error']} (تأكد إنك حدّثت كود Apps Script ونشرت نسخة جديدة)")
                        else:
                            st.success(f"تم حذف {r2.get('deleted', 0)} فاتورة من السجل.")
                            st.session_state.pop("admin_log", None)
                            st.rerun()
                st.download_button(
                    "📥 تحميل السجل (CSV)",
                    df.to_csv(index=False).encode("utf-8-sig"),
                    "سجل_الفواتير.csv",
                    "text/csv",
                    key="admin_dl",
                )
            if st.button("🚪 خروج", key="admin_out"):
                st.session_state.pop("admin_name", None)
                st.session_state.pop("admin_log", None)
                st.rerun()


# ----------------------------------------------------------------------
# الواجهة
# ----------------------------------------------------------------------
dar_list = [
    "إدارة الدور النسائية",
    "دار آسية بنت مزاحم",
    "دار آيات",
    "دار أسماء بنت أبي بكر",
    "دار الإتقان",
    "دار الإحسان",
    "دار الإسكان",
    "دار الأفق",
    "دار الأنوار",
    "دار الإيمان",
    "دار البرهان",
    "دار البشائر",
    "دار البصائر",
    "دار البيان",
    "دار التاليات",
    "دار التحبير",
    "دار التقوى",
    "دار التميز",
    "دار التيسير",
    "دار الحكمة",
    "دار الحمر",
    "دار الحي الأخضر",
    "دار الخنساء",
    "دار الذكر",
    "دار الرابية",
    "دار الرمال / لولوة الرشودي",
    "دار الروضة",
    "دار الريان",
    "دار الزرقاء",
    "دار الشروق",
    "دار الصفا",
    "دار محمد عبدالرحمان الربدي",
    "دار الضياء",
    "دار الطرفية",
    "دار العليا",
    "دار الفايزية",
    "دار الفتاة",
    "دار الفرقان",
    "دار الفضيلة",
    "دار القرآن",
    "دار المودة",
    "دار النور",
    "دار الهداية",
    "دار الهدى",
    "دار الوقار",
    "دار أم سلمة",
    "دار أم هانئ",
    "دار بينات",
    "دار حصة البابطين",
    "دار حفصة بنت عمر",
    "دار حواء بنت يزيد",
    "دار خديجة بنت خويلد",
    "دار خولة بنت حكيم",
    "دار زينب بنت جحش",
    "دار سمية بنت الخياط",
    "دار شري",
    "دار صفية بنت حيي",
    "دار ضراس",
    "دار عائشة بنت أبي بكر",
    "دار فاطمة بنت محمد",
    "دار لطيفة القرعاوي",
    "دار لولوة الرواف",
    "دار محمد السليم",
    "دار عبق",
    "دار منيرة الصانع",
    "دار ميمونة بنت الحارث",
    "دار نسيبة بنت كعب",
    "دار نورة السويلم",
    "دار هاجر",
    "دار نورة الجربوع",
    "مركز محكم",
    "دار عبدالعزيز القرعاوي",
]

admin_login_ui()

# ---- الحسابات والعُهد (تعمل لما يكون TSH_DB_URL موجود في Secrets) ----
import tsh_db

tsh_user, tsh_custody = None, None
if tsh_db.enabled():
    import tsh_ui

    tsh_user, tsh_custody = tsh_ui.gate(dar_list)

# ---- اختيار الأداة: تفريغ العهود أو ماسح الفواتير الذكي ----
tool = st.radio(
    "الأداة",
    ["📑 تفريغ العهود", "🔎 ماسح الفواتير الذكي"],
    horizontal=True,
    key="tool_choice",
    label_visibility="collapsed",
)
if tool.startswith("🔎"):
    import tsh_scanner

    tsh_scanner.page(generic_extract, VAT_RATE)
    st.stop()
st.divider()

if tsh_custody:
    # الدار ونوع الطلب يجون من العهدة، ودفعة السجل المشترك = رقم العهدة
    dar_name = tsh_custody["dar"]
    st.session_state["batch_id"] = f"custody-{tsh_custody['id']}"

    def _export_saved(rows):
        items = [dict(r) for r in rows]
        cats = []
        for it in items:
            it["amount"] = float(it.get("amount") or 0)
            it["prev_balance"] = float(it.get("prev_balance") or 0)
            if it["category"] not in cats:
                cats.append(it["category"])
        group = expand_prev_balance([it for c_ in cats for it in items if it["category"] == c_])
        tpl = None
        for f in sorted(x for x in os.listdir(".") if x.lower().endswith(".xlsx") and not x.startswith("~$")):
            if "طلب" in f and "صرف" in f:
                tpl = f
                break
        if not tpl:
            st.error("ما لقيت ملف نموذج الإكسل في مجلد التطبيق.")
            return []
        wb = openpyxl.load_workbook(tpl)
        if not fill_workbook(wb, dar_name, group, tsh_custody["kind"]):
            st.warning("⚠️ تاريخ الفاتورة الأولى غير صالح، تم استخدام تاريخ اليوم في العنوان.")
        buf = io.BytesIO()
        wb.calculation.fullCalcOnLoad = True
        wb.save(buf)
        return [(f"تفريغ_عهدة_{dar_name}_{tsh_custody['name']}_2026.xlsx", buf.getvalue())]

    if st.session_state.get("tsh_flash"):
        st.success(st.session_state.pop("tsh_flash"))
    tsh_ui.saved_invoices_section(tsh_user, tsh_custody, CATEGORIES, _export_saved)
    if tsh_custody["status"] != "open":
        st.stop()
    st.divider()
else:
    if str(st.session_state.get("batch_id", "")).startswith("custody-"):
        st.session_state.pop("batch_id")
    st.subheader("اختر الدار")
    _di = dar_list.index(tsh_user["dar"]) if tsh_user and tsh_user.get("dar") in dar_list else 0
    dar_name = st.selectbox("اختر اسم الدار المعنية", dar_list, index=_di)

st.subheader("1️⃣ رفع الفواتير")
uploaded_files = st.file_uploader(
    "التقط صور الفواتير أو اسحب ملفات الـ PDF هنا",
    type=["pdf", "png", "jpg", "jpeg"],
    accept_multiple_files=True,
    key=f"uploader_{st.session_state.get('up_n', 0)}",
)

if uploaded_files:
    # نحوّل الملفات إلى «فواتير»: ملف PDF فيه عدة صفحات ممكن يكون كل صفحة فاتورة
    units = []
    for up in uploaded_files:
        is_pdf = up.name.lower().endswith(".pdf")
        n_pages, has_text = pdf_info(up) if is_pdf else (1, True)
        multi = False
        if is_pdf and n_pages > 1:
            multi = st.checkbox(
                f"📑 «{up.name}» فيه {n_pages} صفحات، اعتبر كل صفحة فاتورة مستقلة",
                value=not has_text,  # الممسوح ضوئياً غالباً فواتير مجمّعة
                key=f"multi_{up.name}_{up.size}",
            )
        pages = split_pdf(up) if multi else []
        units.extend(pages if pages else [up])

    st.success(f"✅ تم استلام {len(units)} فاتورة بنجاح!")

    # قراءة الصور (OCR) تاخذ وقت، فنسويها مرة وحدة مع شريط تقدم، وتنحفظ ما تنعاد
    def needs_ocr(u):
        name = u.name.lower()
        if name.endswith(".pdf"):
            return not pdf_info(u)[1]  # ملف بدون نص = ممسوح ضوئياً
        return name.endswith((".png", ".jpg", ".jpeg"))

    todo = [u for u in units if needs_ocr(u) and f"ocrT_{u.name}_{u.size}" not in st.session_state]
    if todo:
        bar = st.progress(0, text="جاري قراءة الفواتير...")
        for i, u in enumerate(todo):
            quality_page(u)
            ocr_text(u)
            page_preview(u)
            bar.progress((i + 1) / len(todo), text=f"جاري قراءة الفاتورة {i + 1} من {len(todo)}...")
        bar.empty()

    st.divider()

    st.subheader("2️⃣ مراجعة وتحديد البيانات")

    invoices_data = []
    type_names = list(INVOICE_TYPES.keys())

    for idx, file in enumerate(units):
        fk = f"{idx}_{file.size}_{zlib.crc32(file.name.encode('utf-8'))}"
        include = st.checkbox(
            f"📄 الفاتورة رقم ({idx + 1}): {file.name} — أدرجها في الملف",
            value=True,
            key=f"inc_{fk}",
        )
        if not include:
            continue
        with st.expander("👁️ صورة الفاتورة للمقارنة", expanded=True):
            prev = page_preview(file)
            if prev:
                st.image(prev)
            show_quality(file, fk)

        with st.spinner(f"🔍 جاري قراءة الفاتورة #{idx + 1}..."):
            ai = get_ai_data(file)
        ai_ok = bool(ai) and not ai.get("error")

        # النوع يُقترح تلقائياً من الذكاء الاصطناعي وتقدر تغيره
        detected = ai.get("type") if ai_ok else None
        if detected not in INVOICE_TYPES:
            detected = detect_type_free(file) if not ai_ok else "أخرى"

        inv_type = st.selectbox(
            f"نوع الفاتورة #{idx+1}",
            type_names,
            index=type_names.index(detected),
            key=f"type_{idx}_{file.name}",
        )
        cfg = INVOICE_TYPES[inv_type]

        if ai_ok:
            try:
                amt = float(ai.get("amount") or 0)
                tot = float(ai.get("total") or 0)
                prev_bal = float(ai.get("previous_balance") or 0)
            except (TypeError, ValueError):
                amt, tot, prev_bal = 0.0, 0.0, 0.0
            ext_data = {
                "supplier": ai.get("supplier") or cfg["supplier"],
                "inv_no": ai.get("inv_no") or "",
                "account_no": ai.get("account_no") or "",
                "inv_date": ai.get("inv_date") or "",
                "tax_no": ai.get("tax_no") or cfg["tax_no"],
                "amount": amt,
                "prev_balance": prev_bal,
                "vat_free": bool(ai.get("vat_free")),
                "confidence": str(ai.get("confidence") or "").lower(),
                "doubtful": ai.get("doubtful_fields") if isinstance(ai.get("doubtful_fields"), list) else [],
                "raw_text": json.dumps(ai, ensure_ascii=False, indent=2),
                "error": "",
            }
            # مطابقة تلقائية مع الإجمالي المقروء: الملف يحسب الضريبة، فنحط الصافي بدون ضريبة
            if tot and tot > prev_bal:
                due = round(tot - prev_bal, 2)  # مبلغ الشهر الحالي شامل ضريبته إن وُجدت
                if ext_data["vat_free"]:
                    if not amt or abs(amt - due) > 0.05:
                        ext_data["amount"] = due
                        st.info(f"ℹ️ فاتورة بدون ضريبة: المبلغ = الإجمالي {due:,.2f}.")
                else:
                    net = round(due / (1 + VAT_RATE), 2)
                    if abs(round(amt * (1 + VAT_RATE), 2) - due) <= 0.05 and amt:
                        pass  # المبلغ المقروء صافي ويطابق الإجمالي
                    elif not amt or abs(amt - due) <= 0.05 or abs(amt - tot) <= 0.05:
                        ext_data["amount"] = net
                        st.info(f"ℹ️ المبلغ في الفاتورة شامل الضريبة ({due:,.2f})، خصمنا الضريبة تلقائياً "
                                f"والصافي {net:,.2f} (الملف يحسب الضريبة).")
                    else:
                        st.warning("⚠️ المبلغ + الضريبة 15% لا يطابق الإجمالي في الفاتورة، راجع المبلغ.")
        else:
            if ai and ai.get("error") not in (None, "no_key"):
                st.warning(f"⚠️ {ai['error']} (تم استخدام الاستخراج العادي)")
            ext_data = parse_pdf_invoice_robust(file, inv_type)
            if ext_data.get("note"):
                st.info(f"ℹ️ {ext_data['note']}")
            if file.name.lower().endswith((".png", ".jpg", ".jpeg")) or (
                file.name.lower().endswith(".pdf") and not pdf_info(file)[1]
            ):
                st.warning(
                    "⚠️ فاتورة ممسوحة/مصوّرة: القراءة المجانية غير دقيقة، قارن المبلغ "
                    "والتاريخ ورقم الفاتورة بالصورة تحت قبل ما تكمل."
                )

        if ext_data.get("error"):
            st.warning(f"⚠️ {ext_data['error']}")
        else:
            if not ext_data["inv_date"]:
                st.warning("⚠️ لم يتم العثور على تاريخ الفاتورة، أدخله يدوياً.")
            if not ext_data["amount"]:
                st.warning("⚠️ لم يتم العثور على المبلغ، أدخله يدوياً.")
            if ext_data.get("confidence") == "low" or ext_data.get("doubtful"):
                _names = {"supplier": "المورد", "inv_no": "رقم الفاتورة", "account_no": "رقم الحساب",
                          "inv_date": "التاريخ", "tax_no": "الرقم الضريبي", "amount": "المبلغ",
                          "previous_balance": "الرصيد السابق", "total": "الإجمالي", "vat_free": "الضريبة"}
                _d = "، ".join(_names.get(str(x), str(x)) for x in ext_data.get("doubtful") or [])
                st.warning("⚠️ القراءة غير مؤكدة" + (f" في: {_d}" if _d else "")
                           + ". قارن مع صورة الفاتورة قبل الحفظ.")
            _tx = re.sub(r"\D", "", str(ext_data.get("tax_no") or ""))
            if not ext_data.get("vat_free") and _tx and not (len(_tx) == 15 and _tx.startswith("3")):
                st.warning("⚠️ الرقم الضريبي المقروء ما يبدو صحيحاً (لازم 15 رقم يبدأ بـ 3).")
            if not ext_data.get("vat_free") and not str(ext_data.get("inv_no") or "").strip():
                st.warning("⚠️ ما انقرأ رقم الفاتورة، والتحقق من التكرار بيكون ضعيف.")

        with st.expander(f"عرض النص المستخرج للفاتورة #{idx + 1} (للفحص)"):
            st.text(ext_data.get("raw_text", ""))

        # المفاتيح تحتوي على نوع الفاتورة عشان القيم الافتراضية تتحدث عند تغيير النوع
        col1, col2 = st.columns(2)
        with col1:
            supplier = st.text_input(
                f"اسم المورد #{idx+1}",
                value=ext_data.get("supplier", ""),
                key=f"sup_{fk}_{inv_type}",
            )
            inv_no = st.text_input(
                f"رقم الفاتورة #{idx+1}",
                value=str(ext_data.get("inv_no", "")),
                key=f"inv_{fk}_{inv_type}",
            )
            account_no = st.text_input(
                f"رقم الحساب #{idx+1}",
                value=str(ext_data.get("account_no", "")),
                key=f"acc_{fk}_{inv_type}",
            )
            inv_date = st.text_input(
                f"تاريخ الفاتورة #{idx+1} (YYYY-MM-DD)",
                value=str(ext_data.get("inv_date", "")),
                key=f"date_{fk}_{inv_type}",
            )

        with col2:
            tax_no = st.text_input(
                f"الرقم الضريبي #{idx+1}",
                value=str(ext_data.get("tax_no", "")),
                key=f"tax_{fk}_{inv_type}",
            )
            amount = st.number_input(
                f"المبلغ بدون الضريبة #{idx+1}",
                value=float(ext_data.get("amount", 0.0) or 0.0),
                step=0.01,
                key=f"amt_{fk}_{inv_type}",
            )

            prev_balance = st.number_input(
                f"الرصيد السابق (بدون ضريبة) #{idx+1} — إن وُجد",
                value=float(ext_data.get("prev_balance", 0.0) or 0.0),
                min_value=0.0,
                step=0.01,
                key=f"prev_{fk}_{inv_type}",
                help="مثل فواتير الاتصالات: المبلغ المستحق = الفاتورة الحالية + ضريبتها + الرصيد السابق. يُضاف كصف مستقل بدون ضريبة.",
            )

            # البيان: "سداد فاتورة" + اسم المورد (يتحدث لما تغيّر اسم المورد)
            statement = st.text_input(
                f"البيان #{idx+1}",
                value=f"سداد فاتورة {supplier.strip()}".strip(),
                key=f"st_{fk}_{zlib.crc32(supplier.strip().encode('utf-8'))}",
            )

            category = st.selectbox(
                f"بند الحساب #{idx+1}",
                CATEGORIES,
                index=CATEGORIES.index(cfg["category"]),
                key=f"cat_{fk}_{inv_type}",
            )

            vat_free = st.checkbox(
                f"الفاتورة بدون ضريبة #{idx+1}",
                value=bool(ext_data.get("vat_free", False)),
                key=f"vf_{fk}_{inv_type}",
            )
            vat_part = 0.0 if vat_free else round(amount * VAT_RATE, 2)
            # الرصيد السابق يُجمع مع مبلغ الشهر في صف واحد (الضريبة على مبلغ الشهر فقط)
            estimated_total = round(amount + vat_part + prev_balance, 2)
            if estimated_total > 1500:
                st.warning("⚠️ الفاتورة تزيد عن 1500 ريال، لازم ترفق عروض أسعار.")
            if prev_balance > 0:
                st.info(f"↩️ الإجمالي {estimated_total:,.2f} = مبلغ الشهر {amount:,.2f} + ضريبته {vat_part:,.2f} "
                        f"+ رصيد سابق {prev_balance:,.2f} (بدون ضريبة) في صف واحد.")
            written_amount = tafqeet_arabic(estimated_total)
            written_text = st.text_input(
                f"المبلغ كتابةً (تفقيط) #{idx+1}",
                value=written_amount,
                key=f"writ_{fk}_{amount}_{vat_free}",
            )

        invoices_data.append({
            "supplier": supplier,
            "inv_no": inv_no,
            "account_no": account_no,
            "inv_date": inv_date,
            "amount": amount,
            "prev_balance": prev_balance,
            "tax_no": tax_no,
            "statement": statement,
            "category": category,
            "written_amount": written_text,
            "vat_free": vat_free,
        })
        st.markdown("---")

    st.subheader("3️⃣ المعالجة والإرسال")

    # تصنيفات الفواتير المرفوعة (بالترتيب)
    cats_used = []
    for item in invoices_data:
        if item["category"] not in cats_used:
            cats_used.append(item["category"])

    # ملفات الإكسل الموجودة في مجلد التطبيق (نفس مكان app.py على GitHub)
    DEFAULT_TEMPLATE = "نموذج عهدة الادارة العامة 2026.xlsx.xlsx"
    xlsx_files = sorted(
        f for f in os.listdir(".")
        if f.lower().endswith(".xlsx") and not f.startswith("~$")
    )
    if not xlsx_files:
        st.error("ما فيه أي ملف إكسل في مجلد التطبيق. أضف النموذج على GitHub بجانب app.py.")

    # الأفضل نموذج «طلب صرف عهدة / تصفية عهدة» إذا موجود، وإلا النموذج القديم
    default_idx = 0
    for i, f in enumerate(xlsx_files):
        if "طلب" in f and "صرف" in f:
            default_idx = i
            break
    else:
        if DEFAULT_TEMPLATE in xlsx_files:
            default_idx = xlsx_files.index(DEFAULT_TEMPLATE)

    if tsh_custody:
        kind = tsh_custody["kind"]
        st.caption(f"نوع الطلب: {kind} (من بيانات العهدة)")
    else:
        kind = st.radio("نوع الطلب (للنموذج الجديد)", ["تصفية", "طلب"], horizontal=True)

    merge_all = st.checkbox(
        "📎 ملف إكسل واحد لكل الفواتير (النموذج الجديد فيه كل التصنيفات أعمدة)",
        value=True,
        key="merge_all",
    )
    chosen_files = {}
    if merge_all:
        st.caption(f"{len(invoices_data)} فاتورة من {len(cats_used)} تصنيف تنحط في ملف واحد، مرتّبة تصنيف تصنيف، وكل مبلغ في عمود تصنيفه.")
        if xlsx_files:
            merged_path = st.selectbox("📂 ملف الإكسل", xlsx_files, index=default_idx, key="tpl_all")
    else:
        st.caption("اختر ملف الإكسل لكل تصنيف من الملفات الموجودة في التطبيق.")
        for cat in cats_used:
            n = sum(1 for it in invoices_data if it["category"] == cat)
            if xlsx_files:
                chosen_files[cat] = st.selectbox(
                    f"📂 ملف الإكسل لتصنيف «{cat}» ({n} فاتورة)",
                    xlsx_files,
                    index=default_idx,
                    key=f"tpl_{cat}",
                )

    # ---- فحص الفواتير المكررة (السجل المشترك) ----
    def _blank_item(it):
        return not (float(it["amount"] or 0) > 0 or it["supplier"].strip()
                    or str(it["inv_no"]).strip() or it["inv_date"].strip())

    live_items = [it for it in invoices_data if not _blank_item(it)]
    blocked_ids = set()
    if dup_enabled():
        keys, local_dup, remote, weak_idx, dup_err = check_duplicates(live_items)
        if dup_err:
            st.error(f"⚠️ تعذّر الاتصال بسجل الفواتير، ما أقدر أتأكد من التكرار: {dup_err}")
        for i, first in local_dup.items():
            st.error(f"🚫 فاتورة {live_items[i]['supplier']} ({live_items[i]['inv_no']}) مكررة داخل نفس الدفعة، "
                     "لن تُضاف مرتين.")
            blocked_ids.add(id(live_items[i]))
        for i, k, _ in keys:
            if i in local_dup:
                continue
            info = remote.get(k)
            if info:
                st.error(
                    f"🚫 فاتورة {live_items[i]['supplier']} ({live_items[i]['inv_no']}) مستخدمة سابقاً "
                    f"في عهدة «{info.get('dar', '؟')}» بتاريخ {info.get('at', '؟')}، ما تنقبل مرة ثانية."
                )
                blocked_ids.add(id(live_items[i]))
        for i in weak_idx:
            if i not in local_dup and id(live_items[i]) not in blocked_ids:
                st.warning(
                    f"⚠️ فاتورة {live_items[i]['supplier']}: ما فيها رقم فاتورة أو رقم ضريبي واضح، "
                    "فالتحقق من التكرار ضعيف. أكمل الرقم لو تقدر."
                )
    else:
        st.caption("🔕 فحص الفواتير المكررة غير مفعّل (يحتاج DUP_URL و DUP_TOKEN في Secrets).")

    if tsh_custody:
        if st.button("💾 حفظ هذه الفواتير في العهدة", type="primary", key="save_to_custody"):
            to_save = [it for it in live_items if id(it) not in blocked_ids]
            if dup_enabled() and to_save:
                conflicts, reg_err = register_invoices(to_save, dar_name)
                if reg_err:
                    st.error(f"⚠️ تعذّر حجز الفواتير في السجل، ما تم الحفظ: {reg_err}")
                    to_save = []
                elif conflicts:
                    for k, info in conflicts.items():
                        st.error(f"🚫 فاتورة ({k.split('|')[-1]}) محجوزة في عهدة «{info.get('dar', '؟')}»، تم استبعادها.")
                    to_save = [it for it in to_save if invoice_key(it)[0] not in conflicts]
            if blocked_ids:
                st.warning(f"تم استبعاد {len(blocked_ids)} فاتورة مكررة.")
            n, msg = tsh_db.add_invoices(tsh_user, tsh_custody["id"], to_save)
            if n:
                st.session_state["tsh_flash"] = f"✅ تم حفظ {n} فاتورة في العهدة."
                st.session_state["up_n"] = st.session_state.get("up_n", 0) + 1  # يفرّغ منطقة الرفع
                st.session_state.pop("outputs", None)
                st.rerun()
            else:
                st.info(msg)

    if st.button("🚀 تفريغ العهدة والتجهيز لمنصة فنار"):
        outputs = []
        export_items = [it for it in invoices_data if id(it) not in blocked_ids]
        if dup_enabled() and blocked_ids:
            st.warning(f"تم استبعاد {len(blocked_ids)} فاتورة مكررة من الملف.")
        if dup_enabled():
            live_ok = [it for it in export_items if not _blank_item(it)]
            conflicts, reg_err = register_invoices(live_ok, dar_name)
            if reg_err:
                st.error(f"⚠️ تعذّر حجز الفواتير في السجل، ما تم التفريغ لتجنّب التكرار: {reg_err}")
                export_items = []
            elif conflicts:
                for k, info in conflicts.items():
                    st.error(f"🚫 فاتورة ({k.split('|')[-1]}) انحجزت للتو في عهدة «{info.get('dar', '؟')}»، تم استبعادها.")
                export_items = [it for it in export_items if invoice_key(it)[0] not in conflicts]

        def _is_blank(it):
            return not (float(it["amount"] or 0) > 0 or it["supplier"].strip()
                        or str(it["inv_no"]).strip() or it["inv_date"].strip())

        if merge_all:
            # نرتّب حسب التصنيف عشان صفوف كل تصنيف تجي مع بعض (الترتيب داخل التصنيف يبقى نفسه)
            group = expand_prev_balance(
                [it for c in cats_used for it in export_items
                 if it["category"] == c and not _is_blank(it)])
            skipped = len(export_items) - len(group)
            if skipped:
                st.info(f"تم تجاهل {skipped} فاتورة فاضية (بدون مبلغ ولا مورد ولا تاريخ).")
            try:
                if not group:
                    st.error("ما فيه فواتير للتفريغ.")
                elif not merged_path or not os.path.exists(merged_path):
                    st.error("ملف الإكسل المختار غير موجود في مجلد التطبيق.")
                else:
                    wb = openpyxl.load_workbook(merged_path)
                    if not fill_workbook(wb, dar_name, group, kind):
                        st.warning(
                            "⚠️ تاريخ الفاتورة الأولى غير صالح (الصيغة YYYY-MM-DD)،"
                            " تم استخدام تاريخ اليوم في العنوان."
                        )
                    buf = io.BytesIO()
                    wb.calculation.fullCalcOnLoad = True
                    wb.save(buf)
                    outputs.append((f"تفريغ_عهدة_{dar_name}_2026.xlsx", buf.getvalue()))
            except Exception as e:
                st.error(f"حدث خطأ أثناء تجهيز الملف: {e}")

        for cat in ([] if merge_all else cats_used):
            group = [it for it in export_items if it["category"] == cat]
            blank = [it for it in group if not (
                float(it["amount"] or 0) > 0 or it["supplier"].strip()
                or str(it["inv_no"]).strip() or it["inv_date"].strip())]
            if blank:
                st.info(f"تصنيف «{cat}»: تم تجاهل {len(blank)} فاتورة فاضية (بدون مبلغ ولا مورد ولا تاريخ).")
                group = [it for it in group if it not in blank]
            if not group:
                continue
            group = expand_prev_balance(group)
            path = chosen_files.get(cat)
            try:
                if not path or not os.path.exists(path):
                    st.error(f"تصنيف «{cat}»: ملف الإكسل المختار غير موجود في مجلد التطبيق.")
                    continue
                wb = openpyxl.load_workbook(path)

                if not fill_workbook(wb, dar_name, group, kind):
                    st.warning(
                        f"⚠️ تصنيف «{cat}»: تاريخ الفاتورة الأولى غير صالح (الصيغة"
                        " YYYY-MM-DD)، تم استخدام تاريخ اليوم في العنوان."
                    )

                buf = io.BytesIO()
                wb.calculation.fullCalcOnLoad = True
                wb.save(buf)
                suffix = f"_{cat}" if len(cats_used) > 1 else ""
                outputs.append(
                    (f"تفريغ_عهدة_{dar_name}{suffix}_2026.xlsx", buf.getvalue())
                )
            except Exception as e:
                st.error(f"حدث خطأ أثناء معالجة ملف تصنيف «{cat}»: {e}")

        # نحفظها في session_state عشان تبقى أزرار التحميل بعد أي تحديث للصفحة
        st.session_state["outputs"] = outputs

    outputs = st.session_state.get("outputs", [])
    if outputs:
        st.success(f"🎉 تم تجهيز {len(outputs)} ملف!")
        for i, (fname, data) in enumerate(outputs):
            st.download_button(
                label=f"📥 تحميل {fname}",
                data=data,
                file_name=fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"dl_{i}",
            )
        st.link_button(
            "🌐 الذهاب إلى منصة فنار لإنشاء أمر الصرف",
            "https://fanar.gqb.org.sa/requests/home",
        )
