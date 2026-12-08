"""
tsh_quality.py — فحص جودة صورة الفاتورة وتحسينها تلقائياً قبل القراءة
مأخوذ من «ماسح الفواتير الذكي»: https://github.com/akm112233445566778899-netizen/invoice-scanner

الاستخدام:
    from tsh_quality import improve
    img2, info = improve(img)      # img: صورة PIL (أي وضع)
    info = {"before": 49, "after": 100, "verdict": "poor", "issues": [...], "steps": [...]}

الفاتورة الواضحة ترجع كما هي (رمادية). الرديئة تمر فقط بالخطوات التي تحتاجها:
رفع الدقة، تعديل الميلان، إزالة التشويش، إزالة الظلال، توضيح الخط الباهت، زيادة الحدة.
أي خطأ داخلي = ترجع الصورة الأصلية بدون تعديل (لا يتعطل البرنامج أبداً).
"""

import numpy as np
from PIL import Image, ImageFilter

# ---------------------------------------------------------------- أدوات

def _arr(img):
    return np.asarray(img.convert("L"), dtype=np.float32)


def _img(a):
    return Image.fromarray(np.clip(a, 0, 255).astype(np.uint8), "L")


def _to_width(img, w):
    if img.width == w:
        return img
    h = max(1, round(img.height * w / img.width))
    return img.resize((w, h), Image.BICUBIC if w > img.width else Image.BOX)


def _otsu(a):
    hist = np.bincount(np.clip(a, 0, 255).astype(np.uint8).ravel(), minlength=256).astype(np.float64)
    total = hist.sum()
    lv = np.arange(256)
    wB = np.cumsum(hist)
    sB = np.cumsum(hist * lv)
    wF = total - wB
    with np.errstate(divide="ignore", invalid="ignore"):
        mB = sB / wB
        mF = (sB[-1] - sB) / wF
        var = wB * wF * (mB - mF) ** 2
    var[~np.isfinite(var)] = 0
    t = int(np.argmax(var))
    dark = sB[t] / wB[t] if wB[t] else 0.0
    light = (sB[-1] - sB[t]) / wF[t] if wF[t] else 255.0
    return t, float(dark), float(light), float(wB[t] / total)


def _box1(a, r, axis):
    """متوسط متحرك بعرض 2r+1 على محور واحد (الحواف مكررة)"""
    pad = [(0, 0), (0, 0)]
    pad[axis] = (r + 1, r)
    c = np.cumsum(np.pad(a, pad, mode="edge"), axis=axis, dtype=np.float64)
    n = a.shape[axis]
    hi = np.take(c, np.arange(2 * r + 1, 2 * r + 1 + n), axis=axis)
    lo = np.take(c, np.arange(0, n), axis=axis)
    return ((hi - lo) / (2 * r + 1)).astype(np.float32)


def _box(a, r):
    return _box1(_box1(a, r, 1), r, 0) if r >= 1 else a.copy()


def _max(a, r):
    v = np.lib.stride_tricks.sliding_window_view
    t = v(np.pad(a, ((0, 0), (r, r)), mode="edge"), 2 * r + 1, axis=1).max(axis=-1)
    return v(np.pad(t, ((r, r), (0, 0)), mode="edge"), 2 * r + 1, axis=0).max(axis=-1)


def _median3(a):
    return _arr(_img(a).filter(ImageFilter.MedianFilter(3)))


def _noise(a):
    """مقدّر Immerkær بالوسيط: الورق هو الأغلب فلا تؤثر حواف الحروف"""
    v = (a[:-2, :-2] - 2 * a[:-2, 1:-1] + a[:-2, 2:]
         - 2 * a[1:-1, :-2] + 4 * a[1:-1, 1:-1] - 2 * a[1:-1, 2:]
         + a[2:, :-2] - 2 * a[2:, 1:-1] + a[2:, 2:])[::2, ::2]
    return float(np.median(np.abs(v))) / (0.6745 * 6) if v.size else 0.0



# ---------------------------------------------------------------- حدود الورقة

def _order(pts):
    pts = np.asarray(pts, dtype=np.float32).reshape(4, 2)
    s, d = pts.sum(1), np.diff(pts, axis=1).ravel()
    return np.array([pts[np.argmin(s)], pts[np.argmin(d)], pts[np.argmax(s)], pts[np.argmax(d)]], dtype=np.float32)


def find_document(img):
    """يكتشف الورقة داخل صورة الجوال (مكتب، يد، خلفية) ويقصها ويصحح المنظور.
    يرجع الصورة المقصوصة أو None إذا الصورة أصلاً ورقة كاملة أو ما لقى ورقة واضحة."""
    try:
        import cv2
    except Exception:
        return None
    rgb = np.asarray(img.convert("RGB"))
    H, W = rgb.shape[:2]
    f = 800.0 / max(H, W)
    small = cv2.resize(rgb, (max(1, int(W * f)), max(1, int(H * f))), interpolation=cv2.INTER_AREA)
    hsv = cv2.cvtColor(small, cv2.COLOR_RGB2HSV)
    v = cv2.GaussianBlur(hsv[:, :, 2], (5, 5), 0)
    t, _ = cv2.threshold(v, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    # الورق: فاتح وقليل التشبع (يستبعد اليد والخشب والخلفيات الملونة)
    mask = ((v > t) & (hsv[:, :, 1] < 70)).astype(np.uint8)
    # نقطع القناع عند الحواف: يفصل الورقة عن مكتب أبيض ملاصق لها
    edges = cv2.dilate(cv2.Canny(v, 20, 60), np.ones((3, 3), np.uint8))
    mask = (mask & (edges == 0)).astype(np.uint8)
    mask = cv2.morphologyEx(mask, cv2.MORPH_OPEN, np.ones((7, 7), np.uint8))
    n, lab, stats, _ = cv2.connectedComponentsWithStats(mask, 8)
    if n < 2:
        return None
    i = 1 + int(np.argmax(stats[1:, cv2.CC_STAT_AREA]))
    comp = (lab == i).astype(np.uint8) * 255
    cnts, _ = cv2.findContours(comp, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    c = max(cnts, key=cv2.contourArea)
    hull = cv2.convexHull(c)
    area = cv2.contourArea(hull) / float(small.shape[0] * small.shape[1])
    if area < 0.15 or area > 0.95:
        return None  # ما فيه ورقة واضحة، أو الصورة كلها ورقة (مسح ضوئي)
    peri = cv2.arcLength(hull, True)
    quad = None
    for eps in (0.02, 0.03, 0.05, 0.07, 0.09):
        ap = cv2.approxPolyDP(hull, eps * peri, True)
        if len(ap) == 4:
            quad = ap.reshape(4, 2)
            break
    if quad is None:
        return None
    # تحقق: زوايا الشكل قريبة من القائمة، وإلا لا نقص (أفضل من قص خاطئ)
    oq = _order(quad)
    for k in range(4):
        p0, p1, p2 = oq[k - 1], oq[k], oq[(k + 1) % 4]
        u, w2 = p0 - p1, p2 - p1
        cosv = float(np.dot(u, w2) / (np.linalg.norm(u) * np.linalg.norm(w2) + 1e-9))
        if not (-0.5 < cosv < 0.5):  # بين 60° و120°
            return None
    q = _order(quad) / f
    tl, tr, br, bl = q
    w = int(max(np.linalg.norm(tr - tl), np.linalg.norm(br - bl)))
    h = int(max(np.linalg.norm(bl - tl), np.linalg.norm(br - tr)))
    if w < 50 or h < 50:
        return None
    M = cv2.getPerspectiveTransform(q, np.array([[0, 0], [w - 1, 0], [w - 1, h - 1], [0, h - 1]], dtype=np.float32))
    out = cv2.warpPerspective(rgb, M, (w, h), flags=cv2.INTER_CUBIC, borderMode=cv2.BORDER_REPLICATE)
    # نقص هامش صغير يتخلص من بقايا الخلفية على الحواف
    mx, my = int(w * 0.012), int(h * 0.012)
    out = out[my:h - my, mx:w - mx]
    return Image.fromarray(out)


# ---------------------------------------------------------------- الميلان

def _skew(img):
    """زاوية الميلان (درجات) بالإسقاط الأفقي على بكسلات الحبر فقط"""
    small = _to_width(img, 1000) if img.width > 1000 else img
    d = _median3(_arr(small))
    local = _box(d, 12)
    h, w = d.shape
    stride = max(1, round(((w * h) / 400000) ** 0.5))
    m = (d < local - 22)[::stride, ::stride]
    ys, xs = np.nonzero(m)
    if xs.size < 50:
        return 0.0, 0.0
    xs = xs * stride - w / 2.0
    ys = ys * stride - h / 2.0
    diag = int(np.ceil(np.hypot(w, h))) + 4

    def score(deg):
        a = np.deg2rad(deg)
        yy = (ys * np.cos(a) - xs * np.sin(a) + diag / 2).astype(np.int64)
        yy = yy[(yy >= 0) & (yy < diag)]
        b = np.bincount(yy, minlength=diag).astype(np.float64)
        return float((b * b).sum())

    coarse = np.arange(-15, 15.0001, 0.5)
    sc = [score(x) for x in coarse]
    best = float(coarse[int(np.argmax(sc))])
    best_s, mean = max(sc), float(np.mean(sc))
    fine = best
    for x in np.arange(best - 0.5, best + 0.5001, 0.05):
        s = score(x)
        if s > best_s:
            best_s, fine = s, float(x)
    conf = min(1.0, max(0.0, (best_s / mean - 1) / 0.5)) if mean else 0.0
    return round(fine, 2), conf


# ---------------------------------------------------------------- القياس

def _lerp(v, bad, good):
    return int(round(min(1.0, max(0.0, (v - bad) / (good - bad))) * 100))


CHECKS = [
    # المفتاح، الاسم، الوزن، الدرجة، أقل درجة مقبولة، وصف المشكلة
    ("sharpness", "حدة النص", 0.25, lambda m: _lerp(m["sharpness"], 0.30, 0.75), 55, "النص ضبابي"),
    ("contrast", "التباين", 0.20, lambda m: _lerp(m["contrast"], 45, 150), 55, "الخط باهت"),
    ("paper", "الإضاءة", 0.10, lambda m: _lerp(m["paper"], 120, 205), 60, "الصورة مظلمة"),
    ("shadow", "تجانس الإضاءة", 0.15, lambda m: 100 - _lerp(m["shadow"], 15, 80), 65, "ظلال"),
    ("skew", "الاستقامة", 0.15,
     lambda m: 100 if m["skew_conf"] < 0.05 else 100 - _lerp(abs(m["skew"]), 0.3, 6), 88, "مائلة"),
    ("noise", "النقاء", 0.10, lambda m: 100 - _lerp(m["noise"], 3, 15), 70, "تشويش"),
    ("width", "الدقة", 0.05, lambda m: _lerp(m["width"], 600, 1600), 50, "دقة منخفضة"),
]
VERDICT = {"clear": "واضحة", "fair": "متوسطة", "poor": "رديئة"}


def measure(img):
    full = img.convert("L")
    small = _to_width(full, 1200)
    g = _arr(small)
    t, dark, light, _ = _otsu(g)

    noise = _noise(_arr(_to_width(full, 2400) if full.width > 2600 else full))
    noise_here = _noise(g)

    # الحدة: مقياس Crété-Roffet بعد إزالة التشويش
    dg = _median3(g)
    if noise_here > 2:
        dg = _box(dg, 1)
    if noise_here > 5:
        dg = _median3(dg)
    edge_min = max(4.0, 3 * _noise(dg))
    blurs = []
    for axis in (1, 0):
        bm = _box1(dg, 4, axis)
        if axis == 1:
            dv, db = np.abs(np.diff(dg, axis=1)), np.abs(np.diff(bm, axis=1))
        else:
            dv, db = np.abs(np.diff(dg, axis=0)), np.abs(np.diff(bm, axis=0))
        dv, db = dv[5:-5, 5:-5], db[5:-5, 5:-5]
        mask = dv >= edge_min
        sd = float(dv[mask].sum())
        sv = float(np.maximum(0, dv[mask] - db[mask]).sum())
        blurs.append((sd - sv) / sd if sd > 0 else 1.0)
    sharpness = 1 - max(blurs)

    # تجانس الإضاءة: لون الورق في شبكة 6×8
    h, w = g.shape
    blocks = []
    for by in range(8):
        for bx in range(6):
            blk = g[by * h // 8:(by + 1) * h // 8:2, bx * w // 6:(bx + 1) * w // 6:2]
            blocks.append(float(np.percentile(blk, 95)) if blk.size else 255.0)
    blocks.sort()
    shadow = blocks[int(len(blocks) * 0.9)] - blocks[int(len(blocks) * 0.1)]

    skew, conf = _skew(small)
    return {
        "sharpness": round(sharpness, 3), "contrast": round(light - dark), "paper": round(light),
        "shadow": round(shadow), "skew": skew, "skew_conf": conf,
        "noise": round(noise, 1), "width": full.width,
    }


def assess(img):
    m = measure(img)
    checks, total = [], 0.0
    for key, label, weight, fn, mn, issue in CHECKS:
        s = fn(m)
        total += s * weight
        checks.append({"key": key, "label": label, "score": s, "ok": s >= mn, "issue": issue})
    overall = int(round(total))
    issues = [c["key"] for c in checks if not c["ok"]]
    if not issues and overall >= 75:
        verdict = "clear"
    elif overall >= 55 and len(issues) <= 2:
        verdict = "fair"
    else:
        verdict = "poor"
    return {"metrics": m, "checks": checks, "overall": overall, "issues": issues, "verdict": verdict}


# ---------------------------------------------------------------- التحسين

def _flatten(a):
    """إزالة الظلال: تقدير لون الورق (تمدد ثم تنعيم) ثم القسمة عليه"""
    h, w = a.shape
    small = _to_width(_img(a), min(w, 700))
    s = _arr(small)
    r = max(3, round(small.width / 45))
    bg = _box(_max(s, r), r * 2)
    bg = np.asarray(Image.fromarray(bg, "F").resize((w, h), Image.BILINEAR), dtype=np.float32)
    return np.clip(a / np.maximum(bg, 1) * 250, 0, 255)


def _stretch(a, gamma):
    t, dark, light, ink = _otsu(a)
    lo = float(np.quantile(a[::2, ::2], min(0.01, ink * 0.2)))
    hi = max(lo + 20, light - (light - t) * 0.25)
    v = np.clip((a - lo) / (hi - lo), 0, 1)
    return 255 * v ** gamma


def _ink(img):
    """نسبة بكسلات الحبر (أغمق من محيطها بوضوح) — لكشف ضياع النص بعد التحسين"""
    d = _arr(_to_width(img, 1000))
    return float(np.mean(d < _box(d, 12) - 25))


def enhance(img, report, force=False, gentle=False, skip_skew=False):
    need = lambda k: force or k in report["issues"]
    m = report["metrics"]
    steps = []
    cur = img.convert("L")

    if cur.width < 1500:
        cur = _to_width(cur, 2000)
        steps.append("رفع الدقة")
    elif cur.width > 2600:
        cur = _to_width(cur, 2400)

    # بعد تصحيح المنظور الأسطر مستقيمة أصلاً: لا ندوّر إلا لميلان واضح جداً وبثقة عالية
    if skip_skew and (abs(m["skew"]) < 2.5 or m["skew_conf"] < 0.5):
        pass
    elif need("skew") and abs(m["skew"]) >= 0.3 and m["skew_conf"] >= 0.05:
        cur = cur.rotate(m["skew"], resample=Image.BICUBIC, expand=True, fillcolor=255)
        steps.append(f"تعديل الميلان {abs(m['skew']):.1f}°")

    a = _arr(cur)
    if need("noise"):
        a = _median3(a)
        if m["noise"] > 9:
            a = _box(_median3(a), 1)
        steps.append("إزالة التشويش")

    if need("shadow") or need("paper"):
        a = _flatten(a)
        steps.append("إزالة الظلال")

    if not gentle and (need("contrast") or need("paper") or need("shadow")):
        faded = m["contrast"] < 100
        a = _stretch(a, 1.6 if faded else 1.25)
        steps.append("توضيح الخط الباهت" if faded else "ضبط التباين")

    if not gentle and need("sharpness"):
        b = _box(_box(a, 1), 1)
        a = np.clip(a + (1.6 if m["sharpness"] < 0.45 else 1.0) * (a - b), 0, 255)
        steps.append("زيادة الحدة")

    return _img(a), steps


def process(img):
    """المسار الكامل: قص الورقة ← فحص ← تحسين عند الحاجة. يرجع تقارير كاملة"""
    before = assess(img)
    steps = []
    doc = find_document(img)
    work = img
    if doc is not None:
        work = doc
        steps.append("قص حدود الورقة وتصحيح المنظور")
    rep = assess(work) if doc is not None else before
    if doc is not None and "shadow" not in rep["issues"] and rep["metrics"]["shadow"] > 12:
        # صور الجوال: الإضاءة نادراً ما تكون متساوية، وتوحيدها آمن على المستندات
        rep = dict(rep, issues=rep["issues"] + ["shadow"])
    if rep["issues"]:
        out, more = enhance(work, rep, skip_skew=doc is not None)
        # حماية: إذا ضاع جزء من النص بعد التحسين نعيده بخطوات ألطف
        if _ink(out) < 0.6 * _ink(work):
            out, more = enhance(work, rep, gentle=True, skip_skew=doc is not None)
        steps += more
    else:
        out = work.convert("L")
    after = assess(out) if steps else None
    return {"out": out, "before": before, "after": after, "steps": steps, "cropped": doc is not None}


def improve(img):
    """يفحص الصورة ويحسّنها عند الحاجة. لا يرمي أخطاء أبداً."""
    try:
        r = process(img)
        b, a = r["before"], r["after"]
        issues = [c["issue"] for c in b["checks"] if not c["ok"]]
        if r["cropped"]:
            issues = ["خلفية حول الورقة"] + issues
        return r["out"], {"before": b["overall"], "after": a["overall"] if a else None, "verdict": b["verdict"],
                          "verdict_after": a["verdict"] if a else None, "issues": issues, "steps": r["steps"]}
    except Exception as e:  # أي مشكلة: نكمل بالصورة الأصلية
        try:
            return img.convert("L"), {"error": str(e), "steps": []}
        except Exception:
            return img, {"error": str(e), "steps": []}
