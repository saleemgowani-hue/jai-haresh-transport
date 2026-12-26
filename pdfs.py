"""PDF: રસીદ (LR), મેમો (ટ્રીપ સ્લીપ), બિલ, ટ્રક રિપોર્ટ - ગુજરાતીમાં, મૂળ છાપેલી પરચી જેવા."""
import io, os, re
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader
import guj
from guj import gd, inr

HERE = os.path.dirname(os.path.abspath(__file__))
LOGO, SIGN, STAMP = (os.path.join(HERE, f) for f in ("logo.png", "signature.png", "stamp.png"))
HEAD, BOLD, TEXT = "GujHead", "GujBold", "GujText"
PINK, NAVY, INK, RED = (0.62, 0.09, 0.36), (0.17, 0.22, 0.47), (0.07, 0.12, 0.45), (0.78, 0.10, 0.10)
A4 = (595.28, 841.89)


def num(x):
    try:
        return float(guj.ed(x).replace(",", "").strip() or 0)
    except ValueError:
        return 0.0


def fmt_d(x, sep="-"):
    m = re.match(r"(\d{4})-(\d\d)-(\d\d)$", str(x or ""))
    return sep.join((m[3], m[2], m[1])) if m else str(x or "")


def truck_fmt(t):
    """GJ03AB1234 -> GJ-03-AB-1234"""
    m = re.match(r"^([A-Z]{2})(\d{1,2})([A-Z]{0,3})(\d{1,4})$", str(t or ""))
    return "-".join(x for x in m.groups() if x) if m else str(t or "")


def qr_matrix(text):
    from reportlab.graphics.barcode import qrencoder
    q = qrencoder.QRCode(None, qrencoder.QRErrorCorrectLevel.L)
    q.addData(str(text).encode("utf-8").decode("latin-1") if not str(text).isascii() else text)
    q.make()
    n = q.getModuleCount()
    return [[bool(q.isDark(r, c)) for c in range(n)] for r in range(n)]


def draw_qr(c, text, x, y, size):
    """x,y = નીચે-ડાબો ખૂણો."""
    m = qr_matrix(text); n = len(m); q = size / n
    c.setFillColorRGB(0, 0, 0)
    for r, row in enumerate(m):
        k = 0
        while k < n:
            if row[k]:
                e = k
                while e < n and row[e]:
                    e += 1
                c.rect(x + k * q, y + size - (r + 1) * q, (e - k) * q, q + 0.05, stroke=0, fill=1)
                k = e
            else:
                k += 1


def qr_png(text, box=12, border=4):
    from PIL import Image
    m = qr_matrix(text); n = len(m)
    im = Image.new("L", (n + 2 * border,) * 2, 255)
    for r, row in enumerate(m):
        for c, v in enumerate(row):
            if v:
                im.putpixel((c + border, r + border), 0)
    b = io.BytesIO(); im.resize((im.width * box,) * 2, Image.NEAREST).save(b, "PNG")
    return b.getvalue()


def _img(c, path, x, y, w, h, anchor="c"):
    if os.path.exists(path):
        try:
            c.drawImage(ImageReader(path), x, y, w, h, preserveAspectRatio=True, anchor=anchor, mask="auto")
        except Exception:
            pass


class Pen:
    """ઉપરથી નીચે y વાળા (ફોટા જેવા) માપમાં દોરવા માટે."""
    def __init__(s, c, ox, top, kx, ky, x0=0, y0=0, col=PINK):
        s.c, s.ox, s.top, s.kx, s.ky, s.x0, s.y0, s.col = c, ox, top, kx, ky, x0, y0, col

    def X(s, x): return s.ox + (x - s.x0) * s.kx
    def Y(s, y): return s.top - (y - s.y0) * s.ky

    def t(s, x, y, txt, sz, f=BOLD, col=None, al="l", maxw=None, hs=1.0):
        s.c.setFillColorRGB(*(col or s.col))
        return guj.draw(s.c, s.X(x), s.Y(y), txt, f, sz, hs, al, maxw * s.kx if maxw else None)

    def line(s, x1, y1, x2, y2, w=0.9, col=None):
        s.c.setStrokeColorRGB(*(col or s.col)); s.c.setLineWidth(w)
        s.c.line(s.X(x1), s.Y(y1), s.X(x2), s.Y(y2))

    def box(s, x1, y1, x2, y2, r=0, w=0.9, fill=None):
        c = s.c
        c.setStrokeColorRGB(*s.col); c.setLineWidth(w)
        if fill:
            c.setFillColorRGB(*fill)
        a = (s.X(x1), s.Y(y2), (x2 - x1) * s.kx, (y2 - y1) * s.ky)
        c.roundRect(*a, r, stroke=1, fill=1 if fill else 0) if r else c.rect(*a, stroke=1, fill=1 if fill else 0)


# ==================== રસીદ (LR) ====================
FT_SHORT = {"TOPAY": "TO PAY", "PAID": "PAID", "TBB": "ખાતે"}


BLACK = (0.10, 0.09, 0.09)


def main_col(cfg):
    return PINK if cfg("LR_COLOR") == "pink" else BLACK


def tm(x):
    """'14:16' -> '02:16 PM'"""
    m = re.match(r"(\d\d?):(\d\d)", str(x or ""))
    return f"{(int(m[1]) % 12) or 12:02d}:{m[2]} {'PM' if int(m[1]) > 11 else 'AM'}" if m else ""


def is_main(office, cfg):
    """યાદીની પહેલી ઓફીસ = મુખ્ય (સીટી)."""
    return office == str(cfg("OFFICES")).split(",")[0].strip()


def lr_page(c, d, ox, oy, cfg, copy="", qr=None):
    """એક રસીદ: 595 x 421 pt (A5 આડી). ox, oy = નીચે-ડાબો ખૂણો. માપ = ગ્રાહકે આપેલા ફોર્મેટ (1540 x 970) પ્રમાણે."""
    D = gd if cfg("DIGITS") != "en" else guj.ed
    col = main_col(cfg)
    p = Pen(c, ox + 15, oy + 404, 0.3885, 0.415, 28, 38, col)
    t, line, box = p.t, p.line, p.box
    c.setLineCap(1)
    # ---- ડાબી પટ્ટી: ગામ અને ફોન ----
    box(29, 45, 280, 864, 10, 1.1)
    side = [x for x in str(cfg("SIDE")).split("\n") if x.strip()]
    pitch = min(819 / max(2 * len(side), 1), 42)
    fs = 10.4 * min(1, pitch / 34)
    y = 45 + (819 - pitch * 2 * len(side)) / 2 - 8
    for ln in side:
        nm, _, ph = ln.partition(":")
        y += pitch
        w = min(guj.width(nm.strip(), BOLD, fs) / p.kx, 180)
        t(154, y, nm.strip(), fs, BOLD, al="c", maxw=180)
        c.setFillColorRGB(*col)
        for x_ in (154 - w / 2 - 20, 154 + w / 2 + 20):
            c.circle(p.X(x_), p.Y(y - 8), 2.3, stroke=0, fill=1)
        y += pitch
        t(154, y, D(ph.strip()), fs, BOLD, al="c", maxw=232, hs=1.08)
    # ---- હેડર ----
    t(760, 63, cfg("TOP_LINE"), 9.5, al="c")
    t(785, 137, cfg("COMPANY_NAME"), 29, HEAD, al="c", maxw=880, hs=1.45)
    w = t(309, 209, "H.O. ", 11.5) / p.kx
    t(309 + w, 209, D(cfg("LR_ADDRESS")), 10.4, maxw=955 - 309 - w)
    t(620, 245, D(cfg("LR_PHONE")), 10.4, al="c", maxw=300)
    box(966, 166, 1308, 258, 7)
    t(980, 222, "No. :", 10)
    c.setFillColorRGB(*RED); c.setFont("Times-Roman", 21)
    no = guj.ed(d.get("lr_no", ""))
    if no.isascii():
        c.drawString(p.X(1062), p.Y(227), no[:14])
    else:
        t(1062, 227, no, 16, BOLD, RED, maxw=235)
    box(1323, 38, 1470, 278, 8)
    _img(c, LOGO, p.X(1331), p.Y(270), 131 * p.kx, 224 * p.ky)
    # ---- બુકીંગ ઓફીસ: સીટી = ખાલી ખાનું, નવાગામ = કાળું ખાનું (દૂરથી ઓળખાય) ----
    of = str(d.get("office") or "")
    if of:
        mn = is_main(of, cfg)
        box(292, 222, 468, 280, 4, 1.1, fill=(1, 1, 1) if mn else col)
        t(380, 260, of, 11, HEAD, col if mn else (1, 1, 1), "c", maxw=160)
    # ---- પાર્ટી ----
    frm = str(d.get("frm") or cfg("FROM_DEFAULT") or "").strip()
    tms = D(tm(d.get("time")))
    for x1, x2, y1, y2, lab, val in ((286, 877, 291, 356, "મોકલનાર :", d.get("consignor")), (884, 1475, 291, 356, "લેનાર :", d.get("consignee")),
                                     (286, 877, 357, 422, f"{frm} તા. :", D(fmt_d(d.get("date")))), (884, 1475, 357, 422, "ગામનું નામ :", d.get("to"))):
        box(x1, y1, x2, y2, 7)
        lw = t(x1 + 12, y2 - 20, lab, 10.6, maxw=270) / p.kx
        rt = 0
        if y1 == 357 and x1 == 286 and tms:
            rt = t(x2 - 14, y2 - 20, "સમય: " + tms, 9.6, BOLD, INK, "r") / p.kx + 10
        vx, vw = x1 + 12 + lw + 18, x2 - x1 - lw - 42 - rt
        mob = str(d.get("consignor_mob" if x1 == 286 else "consignee_mob") or "").strip() if y1 == 291 else ""
        if mob:                                              # નામ ઉપર, મોબાઈલ નીચે
            m_ = guj.ed(mob); m_ = m_[:5] + " " + m_[5:] if re.fullmatch(r"\d{10}", m_) else m_
            t(vx, y1 + 29, val, 11.5, BOLD, INK, maxw=vw)
            t(vx, y2 - 9, "મો. " + D(m_), 9.4, BOLD, INK, maxw=vw)
        elif guj.width(val, BOLD, 13) > vw * p.kx * 1.25:    # લાંબું નામ: બે લીટી
            for k, s_ in enumerate(guj.wrap(val, BOLD, 9.5, vw * p.kx, 2)):
                t(vx, y1 + 27 + 27 * k, s_, 9.5, BOLD, INK, maxw=vw)
        else:
            t(vx, y2 - 19, val, 13, BOLD, INK, maxw=vw)
    # ---- કોઠો ----
    tint = (0.90, 0.80, 0.86) if col == PINK else (0.86, 0.86, 0.86)
    box(286, 433, 1475, 490, 7, fill=tint); box(286, 490, 1475, 864, 7)
    for x in (793, 922, 1104, 1328):
        line(x, 433, x, 864)
    line(1259, 490, 1259, 864)
    for y_ in (680, 743, 807):
        line(1104, y_, 1328, y_)
    for x, s_ in ((544, "માલની વિગત"), (857, "દાગીના"), (1013, "૧ કિ.ગ્રા. ભાવ"), (1199, "રૂા."), (1299, "પૈ."), (1399, "રીમાર્ક")):
        t(x, 473, s_, 10.6, al="c", maxw=174 if x == 1013 else None)
    for y_, s_ in ((722, "રસીદ ચાર્જ..."), (781, "હમાલી..."), (842, "ટોટલ...")):
        if "ટોટલ" in s_:   # ટોટલ મોટું અને બોલ્ડ
            t(1089, y_, s_, 14, BOLD, al="r", maxw=162)
        else:
            t(1089, y_, s_, 10.4, al="r", maxw=162)

    def money(v, y_, sz=11.5, zero=False):
        if v or zero:
            r, ps = f"{round(v + 1e-9, 2):.2f}".split(".")
            t(1252, y_, D(inr(float(r), False)), sz, BOLD, INK, "r", maxw=142)
            t(1294, y_, D(ps), sz, BOLD, INK, "c", maxw=60)
    items = d.get("items") or []
    n = max(len(items), 1)
    step = min(46, 190 / n); sz = 13 if n <= 3 else 11.5 if n <= 5 else 9.3
    y = 490 + max(step * 0.72, 24) + (16 if n <= 2 else 0)
    if num(d.get("freight")):      # PAID: ભાવ વગર ફક્ત મળેલ રકમ લખી હોય
        money(num(d["freight"]), y, min(sz, 12))
    for it in items:
        ds = str(it.get("descr", ""))
        if num(it.get("kg")):
            ds += f"  ({D(f'{num(it.get('kg')):g}')} કિ.ગ્રા.)"
        t(302, y, ds, sz, BOLD, INK, maxw=482)
        t(857, y, D(it.get("nang", "")), sz, BOLD, INK, "c", maxw=116)
        rt = D(f"{num(it.get('rate')):g}") if num(it.get("rate")) else ""
        if rt:
            rt += {"NANG": "/દાગીનો", "FIX": " ફિક્સ", "MT": "/ટન"}.get(it.get("runit"), "")
        t(1013, y, rt, min(sz, 11), BOLD, INK, "c", maxw=170)
        money(num(it.get("amount")), y, min(sz, 12)); y += step
    nang = sum(num(i.get("nang")) for i in items)
    if nang:
        line(812, 790, 902, 790, 0.8, INK)
        t(857, 838, D(f"{nang:g}"), 14, BOLD, INK, "c", maxw=116)
    money(num(d.get("rasid")), 724); money(num(d.get("hamali")), 786); money(num(d.get("total")), 849, 16)
    # ટ્રક / ઇન્વોઇસ (ભર્યું હોય તો જ)
    ex = [f"{k} {v}" for k, v in (("ટ્રક નં.", truck_fmt(d.get("truck"))), ("ઇન્વોઇસ:", d.get("invoice")), ("PO:", d.get("po_no")), ("કિંમત રૂા.", d.get("value"))) if v]
    ln2 = guj.wrap("   ".join(ex), TEXT, 7.6, 480 * p.kx, 2) if ex else []
    for i, s_ in enumerate(ln2):
        t(300, 736 - 23 * (len(ln2) - 1 - i), s_, 7.6, BOLD, INK, maxw=484)
    t(300, 782, cfg("LR_NOTE"), 10.6, maxw=484); t(300, 830, "ડીલેવરી", 10.6)
    # રીમાર્ક: ભાડાનો પ્રકાર, એડવાન્સ, નોંધ, QR
    y = 522
    t(1401, y, FT_SHORT.get(d.get("ftype"), ""), 11, HEAD, INK, "c", maxw=138); y += 27
    if d.get("ftype") == "PAID" and received(d):
        t(1401, y, D(f"રૂા. {inr(received(d), False)}"), 9.5, BOLD, INK, "c", maxw=138); y += 23
        if balance(d) > 0:
            t(1401, y, D(f"બાકી {inr(balance(d), False)}"), 7.6, BOLD, INK, "c", maxw=138); y += 21
    adv = num(d.get("advance")) if d.get("ftype") != "PAID" else 0
    if adv:
        t(1401, y, D(f"એડ. {inr(adv, False)}"), 7.6, BOLD, INK, "c", maxw=138); y += 21
        t(1401, y, D(f"બાકી {inr(num(d.get('total')) - adv, False)}"), 7.6, BOLD, INK, "c", maxw=138); y += 21
    for s_ in guj.wrap(d.get("remark"), TEXT, 7.4, 136 * p.kx)[:max(1, int((712 - y) / 20) + 1)]:
        t(1401, y, s_, 7.4, BOLD, INK, "c", maxw=138); y += 20
    if qr:
        try:
            draw_qr(c, qr, p.X(1401.5) - 25.5, p.Y(856), 51)
        except Exception:
            pass
    # ---- નીચે ----
    t(48, 898, cfg("JURIS"), 9)
    lw = t(42, 941, "ડીલીવરી લેનારની સહી", 10.4) / p.kx
    line(42 + lw + 8, 924, 641, 924)
    t(673, 903, "રસીદ બનાવનાર", 10.4)
    t(673, 940, d.get("maker"), 9.5, BOLD, INK, maxw=330)
    if d.get("sign") and os.path.exists(SIGN):
        _img(c, SIGN, p.X(870), p.Y(945), 140 * p.kx, 66 * p.ky)
    t(1019, 903, "(શરતો માટે પાછળ જુઓ)", 10.4, maxw=450)
    if copy:
        t(1470, 940, copy, 8.6, HEAD, al="r")


def make_lr(ds, cfg, qr_of, copies=None, paper=None):
    """એક કે વધુ રસીદ. paper: A5 (એક પાને એક) | A4 (એક પાને બે)."""
    ds = [norm(d) for d in (ds if isinstance(ds, list) else [ds])]
    paper = paper or cfg("LR_PAPER")
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(595.28, 420.94) if paper != "A4" else A4)
    c.setTitle("LR " + ", ".join(str(d.get("lr_no", "")) for d in ds)[:80])
    jobs = [(d, cp) for d in ds for cp in (copies or [""])]
    for i, (d, cp) in enumerate(jobs):
        up = paper == "A4" and i % 2 == 0
        lr_page(c, d, 0, 420.94 if up else 0, cfg, cp, qr_of(d))
        if up:
            c.setStrokeColorRGB(.6, .6, .6); c.setLineWidth(.4); c.setDash(3, 3); c.line(10, 420.94, 585, 420.94); c.setDash()
        if not up or i == len(jobs) - 1:
            c.showPage()
    c.save()
    return buf.getvalue()


# ==================== મેમો (ટ્રીપ સ્લીપ) ====================
def norm(d):
    """PAID માં ભાડું ન લખ્યું હોય અને ફક્ત 'મળેલ રકમ' લખી હોય તો તે જ રસીદનો ટોટલ.
    મળેલ 500 = ભાડું 495 + રસીદ ચાર્જ 5. જૂની સેવ થયેલી રસીદ પણ આનાથી સાચી દેખાય."""
    if d.get("ftype") == "PAID" and num(d.get("received")) and not any(num(i.get("amount")) for i in d.get("items") or []):
        base = num(d.get("rasid")) + num(d.get("hamali"))
        fr = max(round(num(d["received"]) - base, 2), 0)
        return {**d, "freight": fr, "total": round(base + fr, 2)}
    return {**d, "freight": ""} if d.get("freight") else d


def charged(d):
    """ભાડું કે હમાલી લખેલી છે? (ફક્ત આપોઆપ આવતો રસીદ ચાર્જ હોય તો ના)"""
    return any(num(i.get("amount")) for i in d.get("items") or []) or num(d.get("hamali")) > 0


def received(d):
    """PAID રસીદમાં મળેલ રકમ. ન લખી હોય તો પૂરો ટોટલ મળ્યો ગણાય."""
    if d.get("ftype") != "PAID":
        return 0.0
    return num(d.get("received")) or (num(d.get("total")) if charged(d) else 0.0)


def balance(d):
    """ગ્રાહક પાસે બાકી."""
    if d.get("ftype") == "PAID":
        return max(num(d.get("total")) - received(d), 0) if charged(d) or received(d) else 0.0
    return num(d.get("total")) - num(d.get("advance"))


def recover(d):
    """વસુલ કરવાની રકમ: ફક્ત To Pay રસીદની બાકી. ભાડું ન લખ્યું હોય તો એકલો રસીદ ચાર્જ (રૂા. 5) ન આવે."""
    if not charged(d):
        return 0.0
    return max(num(d.get("total")) - num(d.get("advance")), 0) if d.get("ftype", "TOPAY") == "TOPAY" else 0.0


def goods(d):
    return ", ".join(dict.fromkeys(str(i.get("descr", "")).strip() for i in d.get("items") or [] if str(i.get("descr", "")).strip()))


def nangs(d):
    return sum(num(i.get("nang")) for i in d.get("items") or [])


def kgs(d):
    return sum(num(i.get("kg")) for i in d.get("items") or [])


def make_memo(m, lrs, cfg, qr=None):
    D = gd if cfg("DIGITS") != "en" else guj.ed
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4); c.setTitle(f"Memo {m.get('no')}")
    ROWS = 21
    pages = [lrs[i:i + ROWS - 1] for i in range(0, len(lrs), ROWS - 1)] or [[]]
    if len(pages) > 1:   # વચ્ચેના પાને 'કુલ' નથી એટલે પૂરી 21 લીટી
        pages, rest = [], list(lrs)
        while len(rest) > ROWS - 1:
            k = min(ROWS, len(rest) - 1) if len(rest) == ROWS else ROWS
            pages.append(rest[:k]); rest = rest[k:]
        pages.append(rest)
    for pi, rows in enumerate(pages):
        p = Pen(c, 20, A4[1] - 18, 0.855, 0.935, 40, 178, NAVY)
        t, line, box = p.t, p.line, p.box
        for x, k, cx in ((42, "MEMO_LEFT", 82), (553, "MEMO_RIGHT", 604)):
            t(x, 191, "બ્રાંચ ઓફીસ :", 8.6)
            for i, ln in enumerate([z for z in str(cfg(k)).split("\n") if z.strip()][:5]):
                nm, _, ph = ln.partition(":")
                t(x, 203.5 + 11 * i, nm.strip(), 7.4, maxw=cx - x - 3)
                t(cx, 203.5 + 11 * i, ": " + D(("મો. " if ph.strip() else "") + ph.strip()), 7.4, maxw=690 - cx if cx > 500 else 95)
        c.setFillColorRGB(*NAVY); c.roundRect(p.X(364) - 30, p.Y(194), 60, 14, 4, stroke=0, fill=1)
        t(364, 190.5, cfg("MEMO_TITLE"), 8.8, HEAD, (1, 1, 1), "c", maxw=66)
        t(364, 224, cfg("COMPANY_NAME"), 26, HEAD, al="c", maxw=285, hs=1.02)
        t(364, 241.5, ":: હેડ ઓફીસ ::", 9.2, HEAD, al="c")
        t(364, 258, D(cfg("MEMO_ADDRESS")), 9.8, al="c", maxw=300)
        c.setFillColorRGB(*NAVY); c.rect(p.X(243), p.Y(287), 242 * p.kx, 21 * p.ky, stroke=0, fill=1)
        t(364, 281.5, cfg("MEMO_BAND"), 11.8, HEAD, (1, 1, 1), "c", maxw=232)
        t(41, 290, "No.", 12)
        c.setFillColorRGB(*RED); c.setFont("Times-Bold", 17); c.drawString(p.X(88), p.Y(290), guj.ed(m.get("no", ""))[:12])
        t(688, 290, D(f"તા. : {fmt_d(m.get('date'))}"), 10.5, al="r")
        y = 316
        for x1, x2, lab, val in ((41, 206, "ટ્રક નં.", truck_fmt(m.get("truck"))),
                                 (212, 518, "ડ્રાઈવરનું નામ", "  ".join(z for z in (m.get("driver"), D(m.get("driver_mob") or "")) if z)),
                                 (524, 688, "ગામ", m.get("to"))):
            w = t(x1, y, lab, 9.8) / p.kx
            line(x1 + w + 4, y + 2, x2, y + 2, 0.8)
            t(x1 + w + 8, y - 1, val, 11.5, BOLD, INK, maxw=x2 - x1 - w - 12)
        # કોઠો
        C = (40, 93, 208, 419, 519, 569, 628, 689)
        H0, H1, PT = 330, 366, 29.7
        box(C[0], H0, C[-1], H1, 0, 1, fill=(0.80, 0.83, 0.90))
        END = H1 + PT * ROWS
        for x in C[1:-1]:
            line(x, H0, x, END, 0.9)
        for i in range(1, ROWS + 1):
            line(C[0] - 2, H1 + PT * i, C[-1], H1 + PT * i, 0.7)
        for i, s_ in enumerate(("રસીદ નં.", "મોકલનાર", "લેનાર", "દાગીના", "નંગ", None, "રીમાર્ક")):
            if s_:
                t((C[i] + C[i + 1]) / 2, 352.5, s_, 9.8, al="c", maxw=C[i + 1] - C[i] - 5)
        t(598.5, 345, "વસુલી", 9.5, al="c"); t(573, 361, "રૂા.", 8.6); t(625, 361, "પૈ.", 8.6, al="r")

        def cell(i, y_, v, sz=10.5, al="l", f=BOLD, two=False):
            w = C[i + 1] - C[i] - 7
            x = C[i] + 4 if al == "l" else (C[i] + C[i + 1]) / 2 if al == "c" else C[i + 1] - 4
            if two and guj.width(v, f, sz) > w * p.kx:
                ls = guj.wrap(v, f, sz - 2.3, w * p.kx, 2)
                for k, s_ in enumerate(ls):
                    t(x, y_ - (7 if len(ls) > 1 else 0) + 12 * k, s_, sz - 2.3, f, INK, al, w)
            else:
                t(x, y_, v, sz, f, INK, al, w)
        for i, d in enumerate(rows):
            y = H1 + PT * i + 19.5
            of = str(d.get("office") or "")         # માલ ક્યાંથી બુક થયો
            cell(0, y - (6 if of else 0), D(d.get("lr_no")), 10.5, "c")
            if of:
                if not is_main(of, cfg):
                    c.setFillColorRGB(*INK); c.rect(p.X(C[0] + 4), p.Y(y + 8), (C[1] - C[0] - 8) * p.kx, 9.2, stroke=0, fill=1)
                t((C[0] + C[1]) / 2, y + 5.5, of, 7, BOLD, INK if is_main(of, cfg) else (1, 1, 1), "c", C[1] - C[0] - 10)
            cell(1, y, d.get("consignor"), two=True)
            g = d.get("to") or ""
            cell(2, y, str(d.get("consignee") or "") + (f"  ({g})" if g and g != m.get("to") else ""), two=True)
            cell(3, y, goods(d), 9.5, two=True); cell(4, y, D(f"{nangs(d):g}") if nangs(d) else "", 11, "c")
            rv, pd = recover(d), d.get("ftype") == "PAID"
            cell(5, y, D(inr(rv)) if rv else "PAID" if pd else "", 10, "r" if rv else "c", HEAD if pd else BOLD)
            rm = str(d.get("remark") or "")
            if pd:         # PAID: રકમના ખાનામાં PAID, રીમાર્કમાં મળેલ રકમ
                rm = (D(f"રૂા. {inr(received(d), False)}") if received(d) else "") + ("\n" + rm if rm else "")
            elif not rm and d.get("ftype") == "TBB":
                rm = FT_SHORT["TBB"]
            cell(6, y, rm.replace("\n", "  "), 9.5 if pd else 8.8, two=True)
        if pi == len(pages) - 1:
            y = H1 + PT * (ROWS - 1) + 19.5
            t((C[0] + C[1]) / 2, y, "કુલ", 11, HEAD, al="c")
            cell(1, y, D(f"{len(lrs)} રસીદ"), 11); cell(4, y, D(f"{sum(map(nangs, lrs)):g}"), 12, "c", HEAD)
            cell(5, y, D(inr(sum(map(recover, lrs)))), 10.5, "r", HEAD)
            if sum(map(received, lrs)):
                cell(6, y, D(f"PAID રૂા. {inr(sum(map(received, lrs)), False)}"), 9, "l", HEAD, two=True)
            if m.get("remark"):
                cell(2, y, m["remark"], 9.5, two=True)
        yb = END + 14
        t(38, yb, "માલ જોઈ તપાસીને લીધેલ છે.", 9.5)
        w = t(395, yb, "માલ સંભાળનારની સહી", 9.5) / p.kx
        line(395 + w + 5, yb + 1, 640, yb + 1, 0.8)
        if len(pages) > 1:
            t(300, yb, D(f"પાનું {pi + 1}/{len(pages)}"), 8, al="c")
        if qr and pi == 0:
            try:
                draw_qr(c, qr, p.X(689) - 40, p.Y(END + 3) - 40, 40)
            except Exception:
                pass
        c.showPage()
    c.save()
    return buf.getvalue()


# ==================== ટ્રક રિપોર્ટ ====================
def due_text(d, D=str):
    """વસુલીનું ખાનું: રકમ / PAID + મળેલ રકમ / ખાતે / ખાલી."""
    if recover(d):
        return D(inr(recover(d)))
    if d.get("ftype") == "PAID":
        return "PAID " + D(inr(received(d), False)) if received(d) else "PAID"
    return FT_SHORT["TBB"] if d.get("ftype") == "TBB" else ""


def make_truck(truck, rows, period, cfg, driver=""):
    """rows: રસીદો (લોડ તારીખ 'ld' સાથે). ગામ પ્રમાણે જૂથ, છેલ્લે ગામવાર સારાંશ."""
    D = gd if cfg("DIGITS") != "en" else guj.ed
    W, H = A4[1], A4[0]
    buf = io.BytesIO(); c = canvas.Canvas(buf, pagesize=(W, H)); c.setTitle(f"Truck {truck}")
    X0, X1 = 24, W - 24
    COLS = [("ક્રમ", 28, "c"), ("રસીદ નં.", 52, "c"), ("લોડ તારીખ", 62, "c"), ("મેમો નં.", 42, "c"), ("બુકીંગ", 54, "c"), ("મોકલનાર", 118, "l"), ("લેનાર", 118, "l"), ("ગામ", 74, "l"),
            ("માલની વિગત", 116, "l"), ("નંગ", 36, "c"), ("વજન (કિ.)", 50, "r"), ("વસુલી રૂા.", 0, "r")]
    used = sum(w for _, w, _ in COLS); COLS[-1] = (COLS[-1][0], X1 - X0 - used, "r")
    xs = [X0]
    for _, w, _ in COLS:
        xs.append(xs[-1] + w)
    st = {"y": 0, "pg": 0}

    def T(x, y, s_, sz=9, f=BOLD, col=(0, 0, 0), al="l", maxw=None):
        c.setFillColorRGB(*col); return guj.draw(c, x, y, s_, f, sz, 1.0, al, maxw)

    def head():
        st["pg"] += 1
        T(W / 2, H - 42, cfg("COMPANY_NAME"), 24, HEAD, NAVY, "c")
        T(W / 2, H - 58, D(cfg("MEMO_ADDRESS")), 9, BOLD, NAVY, "c")
        c.setFillColorRGB(*NAVY); c.rect(X0, H - 86, X1 - X0, 21, stroke=0, fill=1)
        T(X0 + 8, H - 80, f"ટ્રક નં. {truck_fmt(truck)}  -  લોડ થયેલ માલનો રિપોર્ટ", 12, HEAD, (1, 1, 1))
        T(X1 - 8, H - 80, D(period), 10, BOLD, (1, 1, 1), "r")
        y = H - 100
        T(X0, y, D(f"કુલ રસીદ: {len(rows)}     કુલ નંગ: {sum(map(nangs, rows)):g}     કુલ વજન: {sum(map(kgs, rows)):g} કિ.ગ્રા.     કુલ વસુલી: રૂા. {inr(sum(map(recover, rows)))}"), 10, BOLD, INK)
        if driver:
            T(X1, y, "ડ્રાઈવર: " + D(driver), 10, BOLD, INK, "r", 260)
        y -= 8
        c.setFillColorRGB(0.80, 0.83, 0.90); c.setStrokeColorRGB(*NAVY); c.setLineWidth(.7); c.rect(X0, y - 18, X1 - X0, 18, stroke=1, fill=1)
        for i, (h, w, _) in enumerate(COLS):
            T((xs[i] + xs[i + 1]) / 2, y - 12.5, h, 8.8, BOLD, NAVY, "c", w - 3)
            if i:
                c.line(xs[i], y - 18, xs[i], y)
        st["y"] = y - 18

    def foot():
        T(W / 2, 14, D(f"પાનું {st['pg']}"), 7.5, TEXT, (.35, .35, .35), "c")

    def need(h):
        if st["y"] - h < 28:
            foot(); c.showPage(); head()

    def row(vals, h=17, fill=None, f=BOLD):
        need(h); y = st["y"]
        if fill:
            c.setFillColorRGB(*fill); c.rect(X0, y - h, X1 - X0, h, stroke=0, fill=1)
        c.setStrokeColorRGB(*NAVY); c.setLineWidth(.45); c.rect(X0, y - h, X1 - X0, h, stroke=1, fill=0)
        for i, v in enumerate(vals):
            w, al = COLS[i][1], COLS[i][2]
            if i:
                c.line(xs[i], y - h, xs[i], y)
            T(xs[i] + 3 if al == "l" else (xs[i] + xs[i + 1]) / 2 if al == "c" else xs[i + 1] - 3, y - h / 2 - 3, v, 8.8, f, (0, 0, 0), al, w - 5)
        st["y"] = y - h
    head()
    vil = {}
    for d in rows:
        vil.setdefault(d.get("to") or "-", []).append(d)
    n = 0
    for v, ls in vil.items():
        for d in ls:
            n += 1
            row([D(n), D(d.get("lr_no")), D(fmt_d(d.get("ld"))), D(d.get("memo_no") or ""), d.get("office") or "", d.get("consignor"), d.get("consignee"), v, goods(d), D(f"{nangs(d):g}"),
                 D(f"{kgs(d):g}") if kgs(d) else "", due_text(d, D)], fill=(0.965, 0.97, 0.985) if n % 2 == 0 else None)
        if len(vil) > 1:
            row(["", "", "", "", "", "", D(f"{v} - કુલ {len(ls)} રસીદ"), "", "", D(f"{sum(map(nangs, ls)):g}"), D(f"{sum(map(kgs, ls)):g}"), D(inr(sum(map(recover, ls))))], fill=(0.98, 0.93, 0.80))
    row(["", "", "", "", "", "", D(f"કુલ {len(rows)} રસીદ"), "", "", D(f"{sum(map(nangs, rows)):g}"), D(f"{sum(map(kgs, rows)):g}"), D(inr(sum(map(recover, rows))))], h=20, fill=(0.80, 0.83, 0.90), f=HEAD)
    foot(); c.showPage(); c.save()
    return buf.getvalue()


# ==================== બિલ ====================
def bill_calc(b, cfg):
    """(ટેક્ષ ટકા, IGST?, રકમ, ટેક્ષ) - RCM ટેક્ષ કુલમાં ઉમેરાતો નથી."""
    amt = round(sum(num(x.get("amount")) for x in b.get("lines") or []), 2)
    rate = 5 if b.get("tax") == "RCM5" else 0
    comp = (str(cfg("GSTIN")).strip() or "24")[:2]
    return rate, (b.get("buyer_state") or comp) != comp, amt, round(amt * rate / 100, 2)


def make_bill(b, cfg, states, qr=None):
    D = gd if cfg("DIGITS") != "en" else guj.ed
    W, H = A4
    X0, X1 = 26, W - 26
    buf = io.BytesIO(); c = canvas.Canvas(buf, pagesize=A4); c.setTitle(f"Bill {b.get('inv_no')}")
    PINK = main_col(cfg); tint = (0.95, 0.88, 0.92) if cfg("LR_COLOR") == "pink" else (0.91, 0.91, 0.91)
    lines = b.get("lines") or []
    rate, igst, amt, tax = bill_calc(b, cfg)

    def T(x, y, s_, sz=9.5, f=BOLD, col=(0, 0, 0), al="l", maxw=None, hs=1.0):
        c.setFillColorRGB(*col); return guj.draw(c, x, y, s_, f, sz, hs, al, maxw)

    def L(x1, y1, x2, y2, w=.7):
        c.setStrokeColorRGB(*PINK); c.setLineWidth(w); c.line(x1, y1, x2, y2)

    def R(x, y, w, h, fill=None, r=0):
        c.setStrokeColorRGB(*PINK); c.setLineWidth(.8)
        if fill:
            c.setFillColorRGB(*fill)
        c.roundRect(x, y, w, h, r, stroke=1, fill=1 if fill else 0)

    def KV(x, y, k, v, maxw):
        if v:
            w = T(x, y, k + " ", 8.8, BOLD, PINK)
            T(x + w + 2, y, v, 9.2, BOLD, maxw=maxw - w - 2)
    COL = [X0, X0 + 26, X0 + 78, X0 + 134, X0 + 336, X0 + 396, X0 + 460, X1]
    bank = [(k, cfg(f).strip()) for k, f in (("ખાતાધારક:", "BANK_HOLDER"), ("બેંક:", "BANK_NAME"), ("ખાતા નં.:", "BANK_AC"), ("શાખા:", "BANK_BRANCH"), ("IFSC:", "BANK_IFSC")) if cfg(f).strip()]
    BOT = 40 + 74 + (52 if rate else 0) + 24 + 80     # છેલ્લા પાને નીચેનો ભાગ
    for COPY in [x.strip() for x in str(cfg("BILL_COPIES")).split(",") if x.strip()] or [""]:
        i, pg = 0, 0
        while True:
            pg += 1
            T(W / 2, H - 28, cfg("TOP_LINE"), 8.5, BOLD, PINK, "c")
            T(W / 2 + 14, H - 58, cfg("COMPANY_NAME"), 28, HEAD, PINK, "c", 420, 1.15)
            T(W / 2 + 14, H - 75, "H.O. " + D(cfg("LR_ADDRESS")) + "  " + D(cfg("LR_PHONE")), 9, BOLD, PINK, "c", 440)
            g = str(cfg("GSTIN")).strip().upper()
            if g:
                T(W / 2 + 14, H - 88, "GSTIN: " + g, 9, BOLD, PINK, "c")
            _img(c, LOGO, X0, H - 92, 50, 74)
            c.setFillColorRGB(*PINK); c.roundRect(X0, H - 113, X1 - X0, 17, 4, stroke=0, fill=1)
            T(W / 2, H - 108.5, "બિલ" + (" (GST - RCM)" if rate else ""), 11, HEAD, (1, 1, 1), "c")
            if COPY:
                T(X1 - 8, H - 108, COPY, 8, BOLD, (1, 1, 1), "r")
            top = H - 118; xm = X0 + 312
            R(X0, top - 84, 308, 84, r=5); R(xm, top - 84, X1 - xm, 84, r=5)
            T(X0 + 8, top - 13, "બિલ કોના નામે:", 9, BOLD, PINK)
            T(X0 + 8, top - 28, b.get("buyer"), 12, HEAD, maxw=292)
            y = top - 41
            for ln in guj.wrap(b.get("buyer_addr"), TEXT, 8.8, 292, 2):
                T(X0 + 8, y, ln, 8.8, TEXT, maxw=292); y -= 11.5
            KV(X0 + 8, top - 66, "GSTIN:", b.get("buyer_gstin"), 292)
            if b.get("buyer_state") in states and b.get("buyer_gstin"):
                KV(X0 + 8, top - 78, "રાજ્ય:", f"{states[b['buyer_state']]} ({b['buyer_state']})", 292)
            y = top - 14
            for k, v in (("બિલ નં.:", b.get("inv_no")), ("તારીખ:", D(fmt_d(b.get("inv_date")))), ("ટ્રક નં.:", b.get("vehicle")), ("ગામ:", b.get("dest")),
                         ("ઓર્ડર / સંદર્ભ:", "  ".join(z for z in (b.get("order"), b.get("ref")) if z)), ("HSN/SAC:", b.get("hsn") if rate else "")):
                if v:
                    KV(xm + 8, y, k, v, X1 - xm - 14); y -= 13
            y = top - 88
            if not b.get("ship_same", True) and b.get("shipto"):
                R(X0, y - 28, X1 - X0, 28, tint, 4)
                KV(X0 + 8, y - 11, "માલ મોકલવાનું સ્થળ:", b.get("shipto"), X1 - X0 - 16)
                T(X0 + 8, y - 23, "  ".join(z for z in (str(b.get("ship_addr") or "").replace("\n", ", "), ("GSTIN: " + b["ship_gstin"]) if b.get("ship_gstin") else "") if z), 8.5, TEXT, maxw=X1 - X0 - 16)
                y -= 32
            R(X0, y - 20, X1 - X0, 20, tint)
            for k, h in enumerate(("ક્રમ", "રસીદ નં.", "તારીખ", "વિગત", "જથ્થો", "ભાવ", "રકમ રૂા.")):
                T((COL[k] + COL[k + 1]) / 2, y - 14, h, 9.3, BOLD, PINK, "c")
            ty = y; y -= 20
            while i < len(lines):
                x = lines[i]
                w = guj.wrap(x.get("descr"), BOLD, 9, COL[4] - COL[3] - 10, 2)
                h = 8 + 12 * len(w)
                if y - h < (BOT if i == len(lines) - 1 else 60):
                    break
                yy = y - 12.5
                T((COL[0] + COL[1]) / 2, yy, D(i + 1), 9, al="c"); T((COL[1] + COL[2]) / 2, yy, D(x.get("lr_no")), 9, al="c", maxw=48)
                T((COL[2] + COL[3]) / 2, yy, D(fmt_d(x.get("date"))), 8.3, al="c", maxw=53)
                for k, ln in enumerate(w):
                    T(COL[3] + 5, yy - 12 * k, ln, 9, maxw=COL[4] - COL[3] - 9)
                T((COL[4] + COL[5]) / 2, yy, D(x.get("qty")), 8.8, al="c", maxw=56); T((COL[5] + COL[6]) / 2, yy, D(x.get("rate")), 8.8, al="c", maxw=58)
                T(X1 - 5, yy, D(inr(num(x.get("amount")))), 9.8, al="r", maxw=X1 - COL[6] - 9)
                y -= h; i += 1
                c.setStrokeColorRGB(.8, .8, .8); c.setLineWidth(.4); c.line(X0, y, X1, y)
            last = i >= len(lines)
            end = BOT if last else 46
            for xv in COL:
                L(xv, ty, xv, end)
            L(X0, end, X1, end)
            if last:
                break
            T(W / 2, 30, D(f"પાનું {pg} - આગળ ચાલુ..."), 8.5, TEXT, al="c"); c.showPage()
        # ---- કુલ ----
        y = BOT
        R(X0, y - 24, X1 - X0, 24, tint)
        T(X0 + 8, y - 16, "શબ્દોમાં: " + guj.amount_words(amt), 9, maxw=345)
        T(COL[6] - 6, y - 15.5, "કુલ રૂા.", 14, HEAD, PINK, "r"); T(X1 - 5, y - 15.5, D(inr(amt)), 15.5, HEAD, al="r", maxw=X1 - COL[6] - 8)
        y -= 24
        if rate:
            half = round(tax / 2, 2)
            R(X0, y - 52, X1 - X0, 52)
            T(X0 + 8, y - 14, "ટેક્ષ વિગત (રિવર્સ ચાર્જ - કુલ રકમમાં ઉમેરેલ નથી)", 9, BOLD, PINK)
            s_ = f"IGST 5%: રૂા. {inr(tax)}" if igst else f"CGST 2.5%: રૂા. {inr(half)}      SGST 2.5%: રૂા. {inr(tax - half)}"
            T(X0 + 8, y - 29, D(f"કરપાત્ર રકમ: રૂા. {inr(amt)}      {s_}      કુલ ટેક્ષ: રૂા. {inr(tax)}"), 9, maxw=X1 - X0 - 16)
            T(X0 + 8, y - 44, "Amount of tax subject to Reverse Charge: Yes (GST payable by recipient)", 8.3, TEXT)
            y -= 52
        R(X0, y - 80, X1 - X0, 80)
        yy = y - 13
        for k, v in bank:
            KV(X0 + 8, yy, k, v, 400); yy -= 12.5
        if b.get("remarks"):
            KV(X0 + 8, y - 75 if len(bank) > 3 else yy - 2, "નોંધ:", b["remarks"], 400)
        if qr:
            try:
                draw_qr(c, qr, X1 - 74, y - 76, 70); T(X1 - 80, y - 72, "બિલ જોવા સ્કેન કરો", 7.5, TEXT, PINK, "r")
            except Exception:
                pass
        y -= 80
        R(X0, y - 70, X1 - X0, 70); L(W / 2, y, W / 2, y - 70)
        T(X0 + 8, y - 62, "લેનારની સહી / સિક્કો", 9, BOLD, PINK)
        T(X1 - 8, y - 13, "વતી " + cfg("COMPANY_NAME"), 9.5, HEAD, PINK, "r")
        if os.path.exists(STAMP):
            _img(c, STAMP, X1 - 245, y - 60, 110, 46)
        if b.get("sign", True) and os.path.exists(SIGN):
            _img(c, SIGN, X1 - 125, y - 53, 115, 36)
        T(X1 - 8, y - 62, "અધિકૃત સહી", 9, BOLD, PINK, "r")
        T(W / 2, y - 80, cfg("JURIS") + "   |   E. & O.E.", 7.8, TEXT, PINK, "c")
        c.showPage()
    c.save()
    return buf.getvalue()


def to_png(pdf, dpi=140, page=0):
    import pymupdf
    return pymupdf.open(stream=pdf, filetype="pdf")[page].get_pixmap(dpi=dpi).tobytes("png")
