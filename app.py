"""જય હરેશ ટ્રાન્સપોર્ટ - બોલીને / લખીને ગુજરાતી રસીદ (LR), મેમો, ટ્રક રિપોર્ટ અને બિલ.
SSG Softech Solution"""
import base64, datetime as dt, difflib, hashlib, hmac, io, json, os, re, secrets as _sec
from urllib.parse import quote
import pandas as pd
import streamlit as st

st.set_page_config(page_title="જય હરેશ ટ્રાન્સપોર્ટ", page_icon="🚚", layout="centered")


def _fresh_modules():
    """GitHub થી update આવે ત્યારે ચાલુ server જૂની pdfs.py વગેરે પકડી ન રાખે: file બદલાઈ હોય તો બધી ફરી load કરો."""
    import importlib, sys, threading
    lock = sys.__dict__.setdefault("_jh_lock", threading.RLock())
    names = ("company", "guj", "store", "pdfs", "excel", "rep", "ai")      # ક્રમ મહત્વનો: પહેલાં આધાર, પછી વાપરનાર
    here = os.path.dirname(os.path.abspath(__file__))
    with lock:
        now = tuple((f.st_mtime_ns, f.st_size) for f in (os.stat(os.path.join(here, n + ".py")) for n in names))
        if sys.__dict__.get("_jh_seen") != now:
            importlib.invalidate_caches()
            for n in names:
                if n in sys.modules:
                    importlib.reload(sys.modules[n])
                else:
                    importlib.import_module(n)
            sys._jh_seen = now


_fresh_modules()
import ai, excel, guj, pdfs, rep, store
from company import DEFAULTS
from guj import gd, ed, inr
from pdfs import num, fmt_d, truck_fmt, recover, goods, nangs, kgs
from store import S, Dup

ss = st.session_state
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
BILL_ON = str(S.get("BILL", "on")).strip().lower() not in ("off", "no", "false", "0")   # બિલ વિભાગ ચાલુ/બંધ (secrets માંથી)
GSTIN_RE = re.compile(r"^\d{2}[A-Z]{5}\d{4}[A-Z][1-9A-Z]Z[0-9A-Z]$")
STATES = {"24": "ગુજરાત", "27": "મહારાષ્ટ્ર", "08": "રાજસ્થાન", "23": "મધ્ય પ્રદેશ", "26": "દાદરા નગર હવેલી, દમણ દીવ", "07": "દિલ્હી", "09": "ઉત્તર પ્રદેશ",
          "06": "હરિયાણા", "03": "પંજાબ", "29": "કર્ણાટક", "33": "તામિલનાડુ", "36": "તેલંગાણા", "37": "આંધ્ર પ્રદેશ", "32": "કેરળ", "30": "ગોવા",
          "22": "છત્તીસગઢ", "19": "પશ્ચિમ બંગાળ", "10": "બિહાર", "20": "ઝારખંડ", "21": "ઓડિશા", "18": "આસામ", "05": "ઉત્તરાખંડ", "02": "હિમાચલ પ્રદેશ",
          "01": "જમ્મુ કાશ્મીર", "04": "ચંદીગઢ", "11": "સિક્કિમ", "12": "અરુણાચલ પ્રદેશ", "13": "નાગાલેન્ડ", "14": "મણિપુર", "15": "મિઝોરમ", "16": "ત્રિપુરા",
          "17": "મેઘાલય", "31": "લક્ષદ્વીપ", "34": "પુડુચેરી", "35": "આંદામાન નિકોબાર", "38": "લદ્દાખ", "97": "અન્ય"}
FT = {"TOPAY": "TO PAY (વસુલી)", "PAID": "PAID (ભરેલ)", "TBB": "ખાતે (TBB)"}
RU = {"KG": "૧ કિ.ગ્રા.", "NANG": "૧ દાગીનો", "MT": "૧ ટન", "FIX": "ફિક્સ"}
TAX = {"NONE": "GST વગર", "RCM5": "GST (RCM 5%)"}
MAXI = 8


def today():
    return (dt.datetime.now(dt.timezone.utc) + dt.timedelta(hours=5, minutes=30)).date()   # સર્વર ગમે ત્યાં હોય, ભારતની તારીખ


def now_t():
    """LR બનાવવાનો સમય - system માંથી (ભારતનો સમય)."""
    return (dt.datetime.now(dt.timezone.utc) + dt.timedelta(hours=5, minutes=30)).strftime("%H:%M")


def cfg(k, default=""):
    v = store.kv("settings").get(k)
    return str(v) if v is not None else str(S.get(k, DEFAULTS.get(k, default)))


def D(x):
    return gd(x) if cfg("DIGITS") != "en" else ed(x)


def tnorm(t):
    """'gj-03 ab 1234' -> GJ03AB1234"""
    return re.sub(r"[^A-Z0-9]", "", ed(t).upper())


def nokey(x):
    return re.sub(r"\s+", " ", ed(x)).strip().upper()


def pkey(x):
    return re.sub(r"\s+", " ", str(x or "")).strip().upper()


def day(x):
    try:
        return dt.date.fromisoformat(str(x))
    except ValueError:
        return None


def flash(slot, kind, txt):
    ss["msg_" + slot] = (kind, txt)


def show(slot):
    if "msg_" + slot in ss:
        k, t = ss.pop("msg_" + slot); getattr(st, k)(t)


def split_list(k):
    return [x.strip() for x in re.split(r"[,\n]", cfg(k)) if x.strip()]


# ==================== ડેટા ====================
def main_office():
    return (split_list("OFFICES") or [""])[0]


def sub_offices():
    return split_list("OFFICES")[1:]


def my_office():
    """આ login કઈ ઓફીસનો છે. ખાલી = મુખ્ય (સીટી), જેને બધું દેખાય."""
    o = ss.get("office") or ""
    return "" if o == main_office() else o


def all_lrs(fresh=False):
    """બધી ઓફીસની રસીદ (નંબર આપવા અને મેમો જોડવા માટે) - screen પર બતાવવા lrs() વાપરો."""
    return [pdfs.norm(r) for r in store.all_rows("L:", fresh)]


def lrs(fresh=False):
    """આ login ને દેખાય તે રસીદ: સીટી = બધી, નવાગામ = ફક્ત નવાગામની."""
    o = my_office()
    return [x for x in all_lrs(fresh) if not o or x.get("office") == o]


def memos(fresh=False):
    return [] if my_office() else store.all_rows("M:", fresh)


def all_bills(fresh=False):
    return store.all_rows("B:", fresh)


def bills(fresh=False):
    o = my_office()
    return [b for b in all_bills(fresh) if not o or b.get("office") == o]


def put_auto(save, no, auto, nxt):
    """save(no) કરો. નંબર આપોઆપ આવેલો હોય અને એ જ વખતે બીજા computer એ લઈ લીધો હોય તો પછીનો નંબર લઈને ફરી સેવ."""
    for _ in range(25):
        try:
            save(no); return no
        except Dup:
            if not auto:
                raise
            no = nxt()
    raise Dup()


def next_no(rows, field, start, prefix=""):
    best = 0
    for r in rows:
        m = re.search(r"(\d+)$", ed(r.get(field, "")))
        if m:
            best = max(best, int(m[1]))
    try:
        s0 = int(ed(cfg(start)) or 1)
    except ValueError:
        s0 = 1
    return f"{prefix}{max(best + 1, s0)}"


def parties():
    return store.kv("parties")


def uniq(vals):
    out = {}
    for v in vals:
        v = re.sub(r"\s+", " ", str(v or "")).strip()
        if v:
            out.setdefault(pkey(v), v)
    return list(out.values())


def party_names():
    return sorted(uniq([p.get("name") for p in parties().values()] + [r.get(k) for r in lrs() for k in ("consignor", "consignee")]))


def place_names():
    return uniq(split_list("PLACES") + sorted(uniq(r.get(k) for r in lrs() for k in ("frm", "to"))))


def goods_names():
    return uniq([i.get("descr") for r in lrs()[:400] for i in r.get("items") or []] + split_list("GOODS"))


def trucks():
    return uniq([m.get("truck") for m in memos()] + [r.get("truck") for r in lrs()])


def party_save(recs):
    """[{name, gstin, mob, addr, state, tax}] - ભરેલી વિગત જ બદલાય, ખાલી વિગતથી જૂની ભૂંસાય નહીં."""
    p = dict(parties()); ch = False
    for r in recs:
        if not str(r.get("name") or "").strip():
            continue
        old = p.get(pkey(r["name"]), {})
        new = {**old, **{k: v for k, v in r.items() if v not in (None, "")}}
        if new.get("gstin") and new["gstin"][:2] in STATES:
            new["state"] = new["gstin"][:2]
        if new != old:
            p[pkey(r["name"])] = new; ch = True
    if ch:
        store.kv_set("parties", p)


def load_date(r):
    """માલ ટ્રકમાં ક્યારે ચડ્યો: મેમોની તારીખ, નહીં તો રસીદની તારીખ."""
    return r.get("memo_date") or r.get("date") or ""


def link_docs(kind, field, no, doc, chosen, extra, is_new):
    """મેમો / બિલ સેવ + તેની રસીદોમાં નંબર જોડો. બીજા મેમો/બિલમાં ગયેલી રસીદ ન લેવાય."""
    fresh = {r["lr_no"]: r for r in all_lrs(True)}
    for n in chosen:
        if n not in fresh:
            raise ValueError(f"રસીદ {n} મળી નથી.")
        cur = str(fresh[n].get(field) or "")
        if cur and cur != no:
            raise ValueError(f"રસીદ {n} પહેલેથી નં. {cur} માં છે. સેવ થયું નથી.")
    put = {k: v for k, v in extra.items() if v}        # ટ્રક હજી ન લખી હોય તો રસીદમાં લખેલી ટ્રક ભૂંસાય નહીં
    ups = [(f"L:{n}", {**fresh[n], field: no, **put}) for n in chosen]
    clear = {k: "" for k in [field, *extra]}
    ups += [(f"L:{n}", {**r, **clear}) for n, r in fresh.items() if r.get(field) == no and n not in chosen]
    if is_new:
        store.put(f"{kind}:{no}", doc, new=True)
        store.put_many(ups)
    else:
        store.put_many([(f"{kind}:{no}", doc)] + ups)


# ==================== QR / લિંક ====================
@st.cache_resource
def _secret():
    if S.get("QR_SECRET"):
        return str(S["QR_SECRET"])
    v = store.get("K:qr_secret")
    if not v:
        try:
            store.put("K:qr_secret", {"v": _sec.token_hex(16)}, new=True)
        except Dup:
            pass
        v = store.get("K:qr_secret")
    return v["v"]


def sig(kind, id_):
    return hmac.new(_secret().encode(), f"{kind}|{id_}".encode(), hashlib.sha256).hexdigest()[:12]


def view_link(kind, id_):
    b = cfg("APP_URL").strip().rstrip("/")
    if not b:
        return ""
    return f"{b if b.startswith('http') else 'https://' + b}/?v={kind}&id={quote(str(id_), safe='')}&k={sig(kind, id_)}"


def lr_qr(d):
    rm = lambda x: guj.roman(x)[:24]
    return view_link("lr", d["lr_no"]) or "\n".join([f"LR {ed(d['lr_no'])}  {fmt_d(d.get('date'))} {pdfs.tm(d.get('time'))}".rstrip(), f"{rm(d.get('frm'))} - {rm(d.get('to'))}",
                                                     f"{rm(d.get('consignor'))} > {rm(d.get('consignee'))}", f"Nang {nangs(d):g}  Rs {num(d.get('total')):g}"])


def copy_list():
    return split_list("LR_COPIES") if cfg("LR_COPY_MODE") == "all" else [""]


@st.cache_data(max_entries=60, show_spinner=False)
def _lr_pdf(js, conf, qrs, copies, paper):
    c = json.loads(conf); ds = json.loads(js)
    return pdfs.make_lr(ds, lambda k, d="": c.get(k, d), (lambda d: qrs[[x["lr_no"] for x in ds].index(d["lr_no"])]), list(copies), paper)


def lr_pdf(ds):
    ds = ds if isinstance(ds, list) else [ds]
    conf = json.dumps({k: cfg(k) for k in DEFAULTS}, ensure_ascii=False) 
    stamp = [os.path.getmtime(p) if os.path.exists(p) else 0 for p in (pdfs.LOGO, pdfs.SIGN)]
    return _lr_pdf(json.dumps([{**d, "_s": stamp} for d in ds], ensure_ascii=False), conf, tuple(lr_qr(d) for d in ds), tuple(copy_list()), cfg("LR_PAPER"))


def memo_rows(m):
    by = {r["lr_no"]: r for r in lrs()}
    return [by[n] for n in m.get("lrs") or [] if n in by]


def memo_pdf(m, rows=None):
    return pdfs.make_memo(m, rows if rows is not None else memo_rows(m), cfg, view_link("memo", m["no"]) or None)


def bill_pdf(b):
    tot = sum(num(x.get("amount")) for x in b.get("lines") or [])
    q = view_link("bill", b["inv_no"]) or f"Bill {ed(b['inv_no'])}  {fmt_d(b.get('inv_date'))}\n{guj.roman(b.get('buyer'))[:30]}\nLR {', '.join(b.get('lrs') or [])[:60]}\nRs {tot:.2f}"
    return pdfs.make_bill(b, cfg, STATES, q)


def fname(*parts):
    t = " ".join(str(p) for p in parts if p)
    return re.sub(r"\s+", " ", re.sub(r"[^\w\s.\-\u0A80-\u0AFF]", " ", t)).strip()[:110]


def lr_name(d):
    return fname(d.get("consignor"), ed(d.get("lr_no")), fmt_d(d.get("date"))) + ".pdf"


def _auto_dl(data, fname, mime="application/pdf"):
    """Save ke baad PDF apne aap download (browser mein)."""
    import streamlit.components.v1 as components, time as _t
    b64 = base64.b64encode(data).decode()
    components.html(f"""<!-- {_t.time()} --><script>
(function(){{ const s = atob("{b64}"); const a = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) a[i] = s.charCodeAt(i);
let W = window; try {{ if (window.parent && window.parent.document) W = window.parent; }} catch (e) {{}}
const l = W.document.createElement("a"); l.href = W.URL.createObjectURL(new W.Blob([a], {{type: "{mime}"}})); l.download = {json.dumps(fname)};
l.style.display = "none"; W.document.body.appendChild(l); l.click(); setTimeout(() => l.remove(), 2000); }})();
</script>""", height=0)

def _defer_cb(key):
    """Button ka kaam agle run mein (taaza details ke saath) - taaki aakhri bhara box bhi save/PDF mein aaye."""
    st.session_state["_defer"] = key

def _run_defer(key, cb, args=(), dl=None):
    ss = st.session_state
    if dl is not None and ss.get("_autodl") == key:
        ss.pop("_autodl", None)
        _auto_dl(dl[0], dl[1])
        st.download_button("⬇️ PDF download na hui ho to yahan dabayein", dl[0], file_name=dl[1], mime="application/pdf",
                           use_container_width=True, key="again_" + key)
    if ss.get("_defer") != key:
        return
    ss.pop("_defer", None)
    for m in ("msg2", "bmsg"):
        ss.pop(m, None)
    _before = {k: ss[k] for k in list(ss.keys()) if str(k).startswith(("msg", "bmsg"))}
    g = globals()
    _ob = g.get("open_bill_cb")
    if _ob:   # bill page kholna agle run ki shuruaat mein (menu ban chuka hai)
        g["open_bill_cb"] = lambda no, *a, **k: ss.__setitem__("_open_bill_next", no)
    try:
        r = cb(*args)
    finally:
        if _ob:
            g["open_bill_cb"] = _ob
    ok = r is True or (r is None and any(str(k).startswith(("msg", "bmsg")) and isinstance(v, (tuple, list)) and v and v[0] == "success"
                                         and _before.get(k) is not v for k, v in ss.items()))
    if dl is not None and ok:
        ss["_autodl"] = key
    st.rerun()

def print_button(pdf, label, auto=False):
    """Print dialog સીધો ખુલે. મોબાઈલમાં PDF નવી ટેબમાં ખુલે, ત્યાંથી Share > Print."""
    import streamlit.components.v1 as components
    components.html(f"""<style>body{{margin:0;font-family:"Nirmala UI","Noto Sans Gujarati",sans-serif}}
button{{width:100%;height:40px;border-radius:8px;border:1px solid rgba(49,51,63,.25);background:#fff;font-size:15px;cursor:pointer;color:#31333F}}
button:hover{{border-color:#9E175C;color:#9E175C}}</style><button id="b">{label}</button><script>
const b64="{base64.b64encode(pdf).decode()}";const mob=/Android|iPhone|iPad|iPod|Mobile/i.test(navigator.userAgent);
function u(){{const s=atob(b64),a=new Uint8Array(s.length);for(let i=0;i<s.length;i++)a[i]=s.charCodeAt(i);return URL.createObjectURL(new Blob([a],{{type:"application/pdf"}}));}}
document.getElementById("b").onclick=function(){{const url=u();if(mob){{window.open(url,"_blank");return;}}
let f=document.getElementById("pf");if(f)f.remove();f=document.createElement("iframe");f.id="pf";f.style.cssText="position:fixed;width:1px;height:1px;border:0;opacity:0";f.src=url;
f.onload=function(){{setTimeout(function(){{try{{f.contentWindow.focus();f.contentWindow.print();}}catch(e){{window.open(url,"_blank");}}}},300);}};document.body.appendChild(f);}};
if({'true' if auto else 'false'}&&!mob)document.getElementById("b").click();</script>""", height=44)


def preview(pdf, label="👁️ પ્રિવ્યૂ જુઓ", expanded=False):
    with st.expander(label, expanded=expanded):
        try:
            st.image(pdfs.to_png(pdf, 120), width='stretch')
        except Exception as e:
            st.caption(f"પ્રિવ્યૂ ન બન્યો: {e}")


# ==================== WhatsApp ====================
def wa_no(raw):
    n = re.sub(r"\D", "", ed(raw))
    return "91" + n if len(n) == 10 else n


def wa_api():
    return bool(S.get("WA_TOKEN") and S.get("WA_PHONE_ID"))


def wa_send(pdf, name, to, caption):
    """Meta WhatsApp Cloud API થી PDF જાતે મોકલે (WHATSAPP_SETUP.txt)."""
    import requests
    base = f"https://graph.facebook.com/{S.get('WA_API_VERSION', 'v25.0')}/{S['WA_PHONE_ID']}"
    h = {"Authorization": "Bearer " + str(S["WA_TOKEN"])}
    r = requests.post(base + "/media", headers=h, timeout=60, data={"messaging_product": "whatsapp", "type": "application/pdf"}, files={"file": (name, pdf, "application/pdf")})
    if r.status_code >= 300:
        raise RuntimeError("PDF upload: " + r.text[:250])
    doc = {"id": r.json()["id"], "filename": name}
    if S.get("WA_TEMPLATE"):
        msg = {"type": "template", "template": {"name": S["WA_TEMPLATE"], "language": {"code": S.get("WA_LANG", "en")}, "components": [
            {"type": "header", "parameters": [{"type": "document", "document": doc}]}, {"type": "body", "parameters": [{"type": "text", "text": caption.replace("\n", " | ")[:200]}]}]}}
    else:
        msg = {"type": "document", "document": {**doc, "caption": caption}}
    r = requests.post(base + "/messages", headers=h, timeout=60, json={"messaging_product": "whatsapp", "to": wa_no(to), **msg})
    if r.status_code >= 300:
        raise RuntimeError(r.text[:300])


def wa_buttons(text, people=()):
    """API key વગર: WhatsApp ખુલે, મેસેજ તૈયાર. people: [(નામ, મોબાઈલ)]"""
    ps = [(n, wa_no(m)) for n, m in people if len(wa_no(m)) >= 10] or [("", "")]
    for col, (n, m) in zip(st.columns(len(ps)), ps):
        col.link_button(f"📲 WhatsApp {n}".strip(), f"https://wa.me/{m}?text={quote(text)}", width='stretch')


def lr_text(d):
    ls = [f"*{cfg('COMPANY_NAME')}*", f"રસીદ નં.: {ed(d['lr_no'])}   તા.: {fmt_d(d.get('date'))} {pdfs.tm(d.get('time'))}".rstrip(), f"બુકીંગ: {d['office']}" if d.get("office") else "", f"{d.get('frm')} થી {d.get('to')}", f"મોકલનાર: {d.get('consignor')}",
          f"લેનાર: {d.get('consignee')}", f"માલ: {goods(d)}   નંગ: {nangs(d):g}", f"રકમ: રૂા. {inr(num(d.get('total')))} ({FT.get(d.get('ftype'), '')})",
          f"ટ્રક: {truck_fmt(d.get('truck'))}" if d.get("truck") else ""]
    u = view_link("lr", d["lr_no"])
    return "\n".join([x for x in ls if x] + ([f"રસીદ જુઓ: {u}"] if u else []))


# ==================== QR / લિંકથી ખુલતું પાનું (પાસવર્ડ વગર, ફક્ત તે જ કાગળ) ====================
def truck_select(t, d1="", d2=""):
    rows = [r for r in lrs() if tnorm(r.get("truck")) == t and (not d1 or load_date(r) >= d1) and (not d2 or load_date(r) <= d2)]
    return sorted(({**r, "ld": load_date(r)} for r in rows), key=lambda r: (r["ld"], r.get("to") or "", r["lr_no"]))


def driver_of(rows):
    return next((" ".join(x for x in (r.get("driver"), r.get("driver_mob")) if x) for r in reversed(rows) if r.get("driver")), "")


if "v" in st.query_params:
    q = st.query_params; kind, id_ = q.get("v", ""), q.get("id", "")
    st.title("🚚 " + cfg("COMPANY_NAME"))
    try:
        if not hmac.compare_digest(sig(kind, id_), str(q.get("k", ""))):
            raise ValueError
        if kind == "lr":
            x = store.get("L:" + id_); pdf, nm = lr_pdf(x), lr_name(x)
        elif kind == "memo":
            x = store.get("M:" + id_); pdf, nm = memo_pdf(x), fname("Memo", id_) + ".pdf"
        elif kind == "bill":
            x = store.get("B:" + id_); pdf, nm = bill_pdf(x), fname("Bill", id_) + ".pdf"
        else:
            t, d1, d2, *of_ = id_.split("~"); rs = [x for x in truck_select(t, d1, d2) if not of_ or x.get("office") == of_[0]]
            pdf, nm = pdfs.make_truck(t, rs, fmt_d(d1) if d1 == d2 else f"{fmt_d(d1)} થી {fmt_d(d2)}", cfg, driver_of(rs)), f"Truck {t}.pdf"
        st.download_button("📄 PDF ડાઉનલોડ", pdf, file_name=nm, mime="application/pdf", width='stretch', type="primary")
        import pymupdf
        for i in range(min(pymupdf.open(stream=pdf, filetype="pdf").page_count, 6)):
            st.image(pdfs.to_png(pdf, 130, i), width='stretch')
    except Exception:
        st.error("આ લિંક સાચી નથી અથવા કાગળ મળ્યો નથી.")
    st.stop()


# ==================== પાસવર્ડ ====================
def pw_hash(pw, salt=None):
    salt = salt or _sec.token_hex(16)
    return f"{salt}${hashlib.pbkdf2_hmac('sha256', pw.encode(), bytes.fromhex(salt), 200_000).hex()}"


def pw_check(pw, stored):
    master = str(S.get("MASTER_PASSWORD", "")).strip()
    ok = bool(stored) and hmac.compare_digest(pw_hash(pw, stored.split("$")[0]), stored)
    return bool(pw) and (ok or (bool(master) and hmac.compare_digest(pw.encode(), master.encode())))


def pw_name(office):
    return "password" if office in ("", main_office()) else "pw_" + office


def pw_stored(office=""):
    return (store.get("K:" + pw_name(office)) or {}).get("h", "")


def _login_header(name, emoji="🚚", logo_file="logo.png"):
    """Login page par beech mein company ka logo aur naam (logo na ho to purana title)."""
    import base64, html as _h
    p = os.path.join(os.path.dirname(os.path.abspath(__file__)), logo_file)
    if os.path.exists(p):
        try:
            b64 = base64.b64encode(open(p, "rb").read()).decode()
            st.markdown(
                f'<div style="text-align:center;margin:6px 0 2px"><img src="data:image/png;base64,{b64}" '
                f'style="max-height:140px;max-width:85%;object-fit:contain"></div>'
                f'<h2 style="text-align:center;margin:4px 0 10px">{_h.escape(str(name))}</h2>', unsafe_allow_html=True)
            return
        except Exception:
            pass
    st.title(f"{emoji} {name}")


def login_ok(office):
    ss["auth"] = True; ss["office"] = office; st.query_params["office"] = office; st.rerun()


# ==================== SOFTWARE_ACCESS (Secrets): "on" / "off" - આખું software ચાલુ / બંધ ====================
def _live_secrets():
    """Secrets બદલાય તો reboot વગર તરત ખબર પડે (store.S શરૂઆતમાં એક જ વાર વંચાય છે)."""
    try:
        return dict(st.secrets)
    except Exception:
        return {}


def access_on():
    v = next((v for k, v in _live_secrets().items() if str(k).strip().upper() == "SOFTWARE_ACCESS"), "on")
    return str(v).strip().lower() not in ("off", "false", "no", "0", "band", "stop", "disabled")


if not access_on():
    ss["auth"] = False
    _login_header(cfg("COMPANY_NAME"), "🚚")
    st.error("🔒 સોફ્ટવેરનો access હાલ બંધ છે.")
    st.info(str(_live_secrets().get("ACCESS_MESSAGE") or "ફરી ચાલુ કરાવવા SSG Softech Solution નો સંપર્ક કરો: 9993199719"))
    st.caption("તમારો બધો ડેટા સુરક્ષિત છે.")
    st.stop()


if not ss.get("auth"):
    _login_header(cfg("COMPANY_NAME"), "🚚")
    _of = split_list("OFFICES") or [""]
    _q = st.query_params.get("office")
    _id = st.radio("👤 લોગીન ID", _of, index=_of.index(_q) if _q in _of else 0, horizontal=True, key="login_id") if len(_of) > 1 else _of[0]
    try:
        stored = pw_stored(_id)
    except Exception as e:
        st.error(f"ડેટાબેઝ ખુલ્યો નથી: {e}"); st.stop()
    if not stored and _id != _of[0]:
        st.info(f"'{_id}' નો પાસવર્ડ હજી બન્યો નથી. '{_of[0]}' થી લોગીન કરીને 🔐 પાસવર્ડ પેજમાં બનાવો."); st.stop()
    with st.form("login"):
        if stored:
            st.subheader(f"🔐 {_id} - પાસવર્ડ નાખો")
            p = st.text_input("પાસવર્ડ", type="password")
            if st.form_submit_button("🔓 ખોલો", type="primary", width='stretch'):
                if pw_check(p, stored):
                    login_ok(_id)
                st.error("પાસવર્ડ ખોટો છે.")
        else:
            st.subheader("🔐 નવો પાસવર્ડ બનાવો")
            st.caption("પહેલી વાર છે. હવે પછી સોફ્ટવેર આ જ પાસવર્ડથી ખુલશે.")
            p1 = st.text_input("નવો પાસવર્ડ", type="password"); p2 = st.text_input("ફરીથી પાસવર્ડ", type="password")
            if st.form_submit_button("✅ પાસવર્ડ સેટ કરો", type="primary", width='stretch'):
                if len(p1) < 4:
                    st.error("પાસવર્ડ ઓછામાં ઓછા 4 અક્ષરનો રાખો.")
                elif p1 != p2:
                    st.error("બંને પાસવર્ડ સરખા નથી.")
                else:
                    try:
                        store.put("K:password", {"h": pw_hash(p1)}, new=True); login_ok(_id)
                    except Dup:
                        st.error("પાસવર્ડ પહેલેથી બની ગયો છે. પેજ ફરી ખોલો.")
    st.stop()


@st.cache_resource
def _restore_images():
    """ઓનલાઈન restart પછી logo / સહી / સિક્કો ડેટાબેઝમાંથી પાછા લાવો."""
    for k, p in (("logo", pdfs.LOGO), ("sign", pdfs.SIGN), ("stamp", pdfs.STAMP)):
        v = store.kv("img_" + k).get("b")
        if v:
            with open(p, "wb") as f:
                f.write(base64.b64decode(v))
    return True


_restore_images()
for _k in list(ss.keys()):     # બીજા પેજ પર જઈને પાછા આવો તો પણ ભરેલું ફોર્મ રહે
    if str(_k).startswith(("f_", "m_", "b_")):
        ss[_k] = ss[_k]


# ==================== ફોર્મના સાધનો ====================
def gu_cb(key, then=None, args=()):
    """English માં લખ્યું હોય તો ગુજરાતી કરો; એ જ નામ યાદીમાં હોય તો યાદીવાળું જ લો."""
    v = ss.get(key)
    if v and ss.get("auto_gu", True) and re.search(r"[A-Za-z]", str(v)):
        k = guj.rkey(v); names = goods_names() if "descr" in key else place_names() if key in ("f_frm", "f_to", "m_to") else party_names() if key in ("f_consignor", "f_consignee", "b_buyer", "b_shipto") else []
        ss[key] = next((x for x in names if guj.rkey(x) == k), None) or guj.to_guj(v)
    if then:
        then(*args)


def combo(box, label, opts, key, ph="પસંદ કરો અથવા નવું લખો", then=None, args=(), g=True, fmt=None):
    """યાદીમાંથી પસંદ કરો અથવા નવું લખો - એક જ ખાનું. English અક્ષરથી પણ શોધાય."""
    cur = ss.get(key) or None
    ss[key] = cur
    opts = list(opts)
    if cur and cur not in opts:
        opts.insert(0, cur)
    box.selectbox(label, opts, index=None, key=key, accept_new_options=True, placeholder=ph, on_change=gu_cb if g else then,
                  args=(key, then, args) if g else args, format_func=fmt or (lambda x: f"{x}  ·  {guj.roman(x)}" if re.search(r"[\u0A80-\u0AFF]", str(x)) else str(x)))


def gtext(box, label, key, area=False, **kw):
    (box.text_area if area else box.text_input)(label, key=key, on_change=gu_cb, args=(key,), **kw)


def money_txt(x):
    return f"{round(x, 2):.2f}".rstrip("0").rstrip(".") if x else ""


# ==================== ૧. નવી રસીદ ====================
TXT = ["frm", "to", "consignor", "consignee", "truck", "driver", "driver_mob", "consignor_gst", "consignee_gst", "consignor_mob", "consignee_mob",
       "rasid", "hamali", "advance", "received", "invoice", "value", "po_no", "remark", "maker"]


def default_office():
    if my_office():
        return my_office()
    if any(store.kv(pw_name(o)).get("h") for o in sub_offices()):      # નવાગામનું અલગ login બની ગયું છે
        return main_office()
    q = st.query_params.get("office")
    return ss.get("last_office") or (q if q in sub_offices() else None)


def f_init(d=None):
    """ખાલી ફોર્મ, અથવા જૂની રસીદ edit માટે."""
    d = d or {}
    for k in TXT:
        ss["f_" + k] = str(d.get(k) or "")
    if not d:
        ss["f_frm"] = cfg("FROM_DEFAULT"); ss["f_rasid"] = cfg("RASID_CHARGE"); ss["f_maker"] = ss.get("last_maker", "")
    ss["f_lr_no"] = d.get("lr_no") or next_no(all_lrs(), "lr_no", "LR_START")
    ss["f_auto"] = "" if d else ss["f_lr_no"]        # આપોઆપ આવેલો નંબર (હાથે બદલે તો આપોઆપ બંધ)
    ss["f_date"] = day(d.get("date")) or today()
    ss["f_ftype"] = d.get("ftype") if d.get("ftype") in FT else "TOPAY"
    ss["f_sign"] = bool(d.get("sign", True))
    items = d.get("items") or []
    ss["f_n"] = max(1, min(len(items), MAXI))
    for i in range(MAXI):
        it = items[i] if i < len(items) else {}
        for k in ("descr", "nang", "kg", "rate", "amount"):
            ss[f"f_{k}_{i}"] = str(it.get(k) or "")
        ss[f"f_runit_{i}"] = it.get("runit") if it.get("runit") in RU else "KG"
    ss["f_time"] = d.get("time") or ""
    ss["f_office"] = d.get("office") or None if d else default_office()
    ss["edit_lr"] = d.get("lr_no")


def new_lr_cb():
    if ss.get("f_maker"):
        ss["last_maker"] = ss["f_maker"]
    f_init()
    ss["spoken"] = ""; ss["last_audio"] = None; ss["audio_gen"] = ss.get("audio_gen", 0) + 1


def office_cb():
    """એક વાર પસંદ કરો - આ computer પર પછી એ જ રહે (link bookmark કરો તો કાયમ)."""
    if ss.get("f_office") and not ss.get("edit_lr"):
        ss["last_office"] = ss["f_office"]


def edit_cb(d):
    ss.pop("last_saved", None); f_init(d); ss["page"] = "new"


def kg_of(t):
    """'500', '2 ટન', '1.5 MT', '10 મણ' -> કિ.ગ્રા."""
    t = ed(t).lower(); m = re.search(r"\d[\d,]*\.?\d*|\.\d+", t)
    if not m:
        return 0.0
    f = 1000 if re.search(r"mt\b|ton|tn\b|ટન", t) else 20 if re.search(r"મણ|man\b|mun", t) else 100 if re.search(r"ક્વિ|qtl|quintal", t) else 1
    return num(m[0]) * f


def amt_cb(i):
    """રકમ = વજન / નંગ x ભાવ."""
    r = num(ss.get(f"f_rate_{i}"))
    kg = kg_of(ss.get(f"f_kg_{i}"))
    if ss.get(f"f_kg_{i}"):
        ss[f"f_kg_{i}"] = f"{kg:g}" if kg else ""
    if r:
        q = {"KG": kg, "MT": kg / 1000, "NANG": num(ss.get(f"f_nang_{i}")), "FIX": 1}[ss.get(f"f_runit_{i}", "KG")]
        ss[f"f_amount_{i}"] = money_txt(q * r)


def party_cb(who):
    p = parties().get(pkey(ss.get("f_" + who)), {})
    ss[f"f_{who}_gst"] = p.get("gstin", ""); ss[f"f_{who}_mob"] = p.get("mob", "")


def truck_cb(key):
    if ss.get(key):
        ss[key] = tnorm(ss[key])
        pre = key.split("_")[0]
        last = next((x for x in memos() + lrs() if tnorm(x.get("truck")) == ss[key] and x.get("driver")), None)
        if last and not ss.get(pre + "_driver"):
            ss[pre + "_driver"], ss[pre + "_driver_mob"] = last.get("driver", ""), last.get("driver_mob", "")


def upper_cb(k):
    ss[k] = re.sub(r"\s+", "", ed(ss.get(k, ""))).upper()


def item_cb(delta):
    if delta < 0:
        for k in ("descr", "nang", "kg", "rate", "amount"):
            ss[f"f_{k}_{ss['f_n'] - 1}"] = ""
    ss["f_n"] = max(1, min(MAXI, ss["f_n"] + delta))


def voice_apply(d):
    done = []
    names = party_names(); low = {pkey(x): x for x in names}
    for k, lab in (("consignor", "મોકલનાર"), ("consignee", "લેનાર"), ("frm", "ક્યાંથી"), ("to", "ગામ"), ("truck", "ટ્રક નં."), ("driver", "ડ્રાઈવર"), ("driver_mob", ""), ("consignor_mob", ""),
                   ("consignee_mob", ""), ("hamali", "હમાલી"), ("rasid", "રસીદ ચાર્જ"), ("advance", "એડવાન્સ"), ("received", "મળેલ રકમ"), ("invoice", "ઇન્વોઇસ"), ("value", "કિંમત"), ("remark", "રીમાર્ક")):
        v = str(d.get(k) or "").strip()
        if not v:
            continue
        if k in ("consignor", "consignee"):
            m = difflib.get_close_matches(pkey(v), list(low), n=1, cutoff=0.82)
            v = low[m[0]] if m else v
        if k in ("frm", "to"):
            m = difflib.get_close_matches(v, place_names(), n=1, cutoff=0.8)
            v = m[0] if m else v
        if k == "truck":
            v = tnorm(v)
        ss["f_" + k] = ed(v) if k in ("driver_mob", "consignor_mob", "consignee_mob", "hamali", "rasid", "advance", "received") else v
        if k in ("consignor", "consignee"):
            mob = d.get(k + "_mob"); party_cb(k)
            if mob:
                ss[f"f_{k}_mob"] = ed(mob)
        if lab:
            done.append(lab)
    if ss.get("f_truck") and d.get("truck"):
        truck_cb("f_truck")
    items = [x for x in (d.get("items") if isinstance(d.get("items"), list) else []) if isinstance(x, dict) and any(x.get(k) for k in ("descr", "nang", "kg"))][:MAXI]
    if items:
        ss["f_n"] = len(items); done.append(f"માલ ({len(items)})")
        for i in range(MAXI):
            it = items[i] if i < len(items) else {}
            for k in ("descr", "nang", "kg", "rate"):
                ss[f"f_{k}_{i}"] = str(it.get(k) or "") if k == "descr" else ed(it.get(k) or "")
            ss[f"f_amount_{i}"] = ""; ss[f"f_runit_{i}"] = it.get("runit") if it.get("runit") in RU else "KG"
            amt_cb(i)
    if d.get("ftype") in FT:
        ss["f_ftype"] = d["ftype"]; done.append("ભાડું પ્રકાર")
    if day(d.get("date")):
        ss["f_date"] = day(d["date"])
    return done


def voice_cb():
    g = ss.get("audio_gen", 0); up, mic = ss.get(f"upl_{g}"), ss.get(f"mic_{g}"); src = up or mic
    text = str(ss.get("spoken") or "").strip()
    try:
        if not ai.ready():
            flash("ai", "error", "API key મળી નથી. secrets.toml માં GEMINI_API_KEY નાખો. ત્યાં સુધી ફોર્મ હાથે ભરી શકાય છે."); return
        if src is not None:
            data = src.getvalue(); h = hashlib.md5(data).hexdigest()
            if ss.get("last_audio") != h or not text:
                ext = src.name.rsplit(".", 1)[-1].lower() if up else "wav"
                ss["spoken"] = text = ai.transcribe(data, ai.MIME.get(ext, "audio/wav"), "voice." + ("ogg" if ext in ("opus", "oga") else ext)); ss["last_audio"] = h
        if not text:
            flash("ai", "warning", "પહેલાં બોલો, ઓડિયો ફાઈલ આપો અથવા લખો."); return
        done = voice_apply(ai.extract(text))
        flash("ai", "success", "ભરાયું: " + ", ".join(done) + ". તપાસીને સેવ કરો.") if done else flash("ai", "warning", "કોઈ વિગત મળી નહીં. ફરી બોલો અથવા હાથે ભરો.")
    except Exception as e:
        flash("ai", "error", f"ભૂલ: {e}")


def form_lr():
    d = {k: re.sub(r"\s+", " ", str(ss.get("f_" + k) or "")).strip() for k in TXT}
    d["truck"] = tnorm(d["truck"])
    for k in ("rasid", "hamali", "advance", "received", "driver_mob", "consignor_mob", "consignee_mob"):
        d[k] = ed(d[k])
    d.update(lr_no=nokey(ss["f_lr_no"]), date=str(ss["f_date"]), ftype=ss["f_ftype"], sign=bool(ss["f_sign"]), items=[], office=ss.get("f_office") or "", time=ss.get("f_time") or ("" if ss.get("edit_lr") else now_t()))
    for i in range(ss["f_n"]):
        it = {k: str(ss.get(f"f_{k}_{i}") or "").strip() for k in ("descr", "nang", "kg", "rate", "amount")}
        for k in ("nang", "rate", "amount"):
            it[k] = ed(it[k])
        it["kg"] = f"{kg_of(it['kg']):g}" if kg_of(it["kg"]) else ""
        if any(it.values()):
            d["items"].append({**it, "runit": ss.get(f"f_runit_{i}", "KG")})
    d["advance" if d["ftype"] == "PAID" else "received"] = ""     # PAID માં મળેલ રકમ, બાકીમાં એડવાન્સ
    d["total"] = round(sum(num(i["amount"]) for i in d["items"]) + num(d["rasid"]) + num(d["hamali"]), 2)
    return pdfs.norm(d)


def save_lr(d, then=None):
    """સેવ / અપડેટ. then: 'pdf' | 'print' | ('wa', નંબર). સફળ થાય તો ફોર્મ નવી રસીદ માટે ખાલી થાય."""
    no = d["lr_no"]; editing = ss.get("edit_lr") == no
    try:
        if editing:     # મેમો / બિલની કડી જળવાય; મેમોમાં હોય તો ટ્રક મેમોની જ રહે
            old = store.get("L:" + no) or {}
            keep = {k: old.get(k, "") for k in ("memo_no", "memo_date", "bill_no")}
            if old.get("memo_no"):
                keep.update({k: old.get(k, "") for k in ("truck", "driver", "driver_mob")})
            store.put("L:" + no, {**d, **keep})
        else:
            if my_office():
                d["office"] = my_office()
            d["time"] = now_t()
            got = put_auto(lambda n: store.put("L:" + n, {**d, "lr_no": n, "memo_no": "", "memo_date": "", "bill_no": ""}, new=True),
                           no, ss.get("f_auto") == ss.get("f_lr_no"), lambda: next_no(all_lrs(True), "lr_no", "LR_START"))
            d["lr_no"] = no = got
    except Dup:
        flash("lr", "error", f"રસીદ નં. {no} પહેલેથી બની ગઈ છે - આ રસીદ સેવ થઈ નથી. બીજો નંબર નાખો.")
        return False
    except Exception as e:
        flash("lr", "error", f"રસીદ સેવ થઈ નથી: {e}")
        return False
    msg = ("success", f"રસીદ નં. {no} {'અપડેટ' if editing else 'સેવ'} થઈ ગઈ. નીચે નવી રસીદ માટે ફોર્મ તૈયાર છે.")
    try:
        party_save([{"name": d[w], "gstin": d[w + "_gst"], "mob": d[w + "_mob"]} for w in ("consignor", "consignee")])
        if isinstance(then, tuple):
            wa_send(lr_pdf(d), lr_name(d), then[1], lr_text(d)); msg = ("success", f"રસીદ {no} સેવ થઈ અને WhatsApp પર {wa_no(then[1])} ને મોકલી.")
    except Exception as e:
        msg = ("warning", f"રસીદ {no} સેવ થઈ, પણ આ કામ બાકી રહ્યું: {e}")
    ss["last_saved"] = no; ss["last_msg"] = msg; ss["last_do"] = then if isinstance(then, str) else ""; ss["_top"] = True
    new_lr_cb()
    return True


def save_lr_now(then=None):
    """બટન દબાવતી વખતની તાજી વિગત (છેલ્લું ભરેલું ખાનું પણ) સાથે સેવ."""
    save_lr(form_lr(), then)


def bill_button(box, r, key=None):
    if BILL_ON:
        other = bool(r.get("bill_no")) and not any(b["inv_no"] == r["bill_no"] for b in bills())
        box.button("🧾 બિલ જુઓ" if r.get("bill_no") else "🧾 બિલ બનાવો", width='stretch', on_click=open_bill_cb, args=(r["lr_no"],), key=key, disabled=other,
                   help="આ બિલ સીટી ઓફીસે બનાવેલું છે." if other else None)


def scroll_top():
    import streamlit.components.v1 as components
    components.html("""<script>try{const m=window.parent.document.querySelector('[data-testid="stMain"]');if(m)m.scrollTo({top:0});}catch(e){}</script>""", height=0)


def saved_panel():
    """હમણાં સેવ થયેલી રસીદ: PDF / પ્રિન્ટ / WhatsApp. નીચેનું ફોર્મ નવી રસીદનું જ છે."""
    r = next((x for x in lrs() if x["lr_no"] == ss.get("last_saved")), None)
    if not r:
        return
    do = ss.pop("last_do", ""); pdf = lr_pdf(r); k, t = ss.get("last_msg") or ("success", "")
    with st.container(border=True):
        getattr(st, k)(t)
        st.caption(lr_label(r))
        a, b = st.columns(2)
        a.download_button("📄 PDF ડાઉનલોડ", pdf, file_name=lr_name(r), mime="application/pdf", width='stretch', key="ls_pdf")
        with b:
            print_button(pdf, f"🖨️ રસીદ {r['lr_no']} પ્રિન્ટ", auto=do == "print")
        wa_buttons(lr_text(r), [("લેનારને", r.get("consignee_mob")), ("મોકલનારને", r.get("consignor_mob"))])
        a, b, c = st.columns(3)
        a.button("✏️ સુધારો", width='stretch', on_click=edit_cb, args=(r,), key="ls_edit")
        bill_button(b, r, "ls_bill")
        try:
            c.download_button("🔳 QR", pdfs.qr_png(lr_qr(r)), file_name=f"{ed(r['lr_no'])}_QR.png", mime="image/png", width='stretch', key="ls_qr")
        except Exception:
            pass
        if do == "pdf":
            _auto_dl(pdf, lr_name(r))


def page_new():
    if "f_lr_no" not in ss:
        f_init()
    if ss.pop("_top", None):
        scroll_top()
    ed_no = ss.get("edit_lr")
    if ed_no:
        st.warning(f"✏️ જૂની રસીદ {ed_no} સુધારો છો.")
        st.button("➕ આ છોડીને નવી રસીદ બનાવો", width='stretch', on_click=new_lr_cb, key="new_top")
    else:
        saved_panel()
        if ss.get("f_auto") and ss["f_lr_no"] == ss["f_auto"]:      # બીજા computer એ નંબર લીધો હોય તો અહીં પણ આગળ વધે
            ss["f_lr_no"] = ss["f_auto"] = next_no(all_lrs(), "lr_no", "LR_START")
        st.markdown(f"### ➕ નવી રસીદ  {D(ss['f_lr_no'])}")
    with st.expander("🎤 બોલીને ભરો", expanded=not ed_no and ai.ready()):
        g = ss.get("audio_gen", 0)
        st.audio_input("માઈક દબાવી બોલો, પછી રોકો", key=f"mic_{g}")
        st.file_uploader("અથવા અવાજની ફાઈલ (WhatsApp voice note, mp3, m4a, wav, ogg)", type=list(ai.MIME), key=f"upl_{g}")
        st.text_area("અથવા અહીં આખી વિગત લખો", key="spoken", height=70, placeholder="મોકલનાર મદનલાલ, લેનાર જસાણી પ્રોવિઝન, ગારીયાધાર, કરીયાણું 2 દાગીના, 100 કિલો, ભાવ 2 રૂપિયા")
        st.button("🤖 ફોર્મ ભરો", type="primary", width='stretch', on_click=voice_cb)
    show("ai")
    st.toggle("English માં લખો તો આપોઆપ ગુજરાતી થાય  (Ramesh → રમેશ)", key="auto_gu", value=ss.get("auto_gu", True))
    ofs = split_list("OFFICES")
    if ss.get("f_office") and ss["f_office"] not in ofs:
        ofs.append(ss["f_office"])
    st.radio("📍 માલ ક્યાંથી બુક થયો?", ofs, index=None, key="f_office", horizontal=True, on_change=office_cb, disabled=bool(my_office()))
    c1, c2, c3 = st.columns([1.2, 1.2, 1])
    c1.text_input("રસીદ નં. (LR No.)", key="f_lr_no", disabled=bool(ed_no), help="આપોઆપ આવે છે. બે computer પર સાથે રસીદ બને તો સેવ વખતે પછીનો ખાલી નંબર જાતે લાગી જાય.")
    c2.date_input("તારીખ", key="f_date", format="DD-MM-YYYY")
    c3.text_input("સમય (આપોઆપ)", value=pdfs.tm(ss.get("f_time") or ("" if ed_no else now_t())), disabled=True, help="રસીદ સેવ થાય તે સમય system માંથી આવે છે. પછી સુધારો તો પણ મૂળ સમય જ રહે.")
    pl = place_names(); c1, c2 = st.columns(2)      # દરેક હાર અલગ - મોબાઈલમાં ક્રમ સાચો રહે
    combo(c1, "ક્યાંથી (From)", pl, "f_frm"); combo(c2, "ગામનું નામ (To)", pl, "f_to")
    pn = party_names(); c1, c2 = st.columns(2)
    combo(c1, "મોકલનાર (Consignor)", pn, "f_consignor", then=party_cb, args=("consignor",))
    combo(c2, "લેનાર (Consignee)", pn, "f_consignee", then=party_cb, args=("consignee",))
    st.markdown("**માલની વિગત**")
    gl = goods_names()
    for i in range(ss["f_n"]):
        with st.container(border=True):
            a, b, c = st.columns([2.6, 1, 1.3])
            combo(a, f"માલ {D(i + 1)}", gl, f"f_descr_{i}", ph="કરીયાણું, કાપડ...")
            b.text_input("દાગીના (નંગ)", key=f"f_nang_{i}", on_change=amt_cb, args=(i,))
            c.text_input("વજન (કિ.ગ્રા.)", key=f"f_kg_{i}", on_change=amt_cb, args=(i,), placeholder="500 / 2 ટન")
            a, b, c = st.columns(3)
            a.text_input("ભાવ રૂા.", key=f"f_rate_{i}", on_change=amt_cb, args=(i,))
            b.selectbox("ભાવ શેના પર", list(RU), key=f"f_runit_{i}", format_func=RU.get, on_change=amt_cb, args=(i,))
            c.text_input("રકમ રૂા.", key=f"f_amount_{i}", help="ભાવ નાખતાં આપોઆપ આવે. હાથે પણ બદલી શકાય.")
    a, b = st.columns(2)
    a.button("➕ બીજો માલ ઉમેરો", width='stretch', on_click=item_cb, args=(1,), disabled=ss["f_n"] >= MAXI)
    b.button("➖ છેલ્લો માલ કાઢો", width='stretch', on_click=item_cb, args=(-1,), disabled=ss["f_n"] <= 1)
    a, b, c, e = st.columns(4)
    a.text_input("રસીદ ચાર્જ રૂા.", key="f_rasid"); b.text_input("હમાલી રૂા.", key="f_hamali")
    c.selectbox("ભાડું", list(FT), key="f_ftype", format_func=FT.get);
    if ss["f_ftype"] == "PAID":
        e.text_input("મળેલ રકમ રૂા.", key="f_received", placeholder="ખાલી = પૂરો ટોટલ", help="PAID રસીદમાં કુલ કેટલા રૂપિયા મળ્યા (રસીદ ચાર્જ સાથે). ઉપર ભાડું ન લખ્યું હોય તો આ જ રકમ રસીદનો ટોટલ બનશે. ખાલી રાખો તો પૂરો ટોટલ મળ્યો ગણાશે. મેમોના રીમાર્કમાં આ રકમ આવશે.")
    else:
        e.text_input("એડવાન્સ રૂા.", key="f_advance")
    in_memo = next((r.get("memo_no") for r in lrs() if r["lr_no"] == ed_no and r.get("memo_no")), "") if ed_no else ""
    a, b, c = st.columns(3)
    if in_memo:
        a.text_input("ટ્રક નં.", value=truck_fmt(ss.get("f_truck")), disabled=True, help=f"આ રસીદ મેમો {in_memo} માં છે. ટ્રક મેમોમાંથી બદલો.")
        b.text_input("ડ્રાઈવર", value=ss.get("f_driver") or "", disabled=True); c.text_input("મેમો નં.", value=in_memo, disabled=True)
    else:
        combo(a, "ટ્રક નં. (પછી પણ ભરી શકાય)", trucks(), "f_truck", ph="GJ03AB1234", then=truck_cb, args=("f_truck",), g=False, fmt=truck_fmt)
        gtext(b, "ડ્રાઈવરનું નામ", "f_driver"); c.text_input("ડ્રાઈવર મોબાઈલ", key="f_driver_mob")
    with st.expander("વધારાની વિગત: મોબાઈલ, GSTIN, ઇન્વોઇસ, રીમાર્ક, સહી"):
        a, b = st.columns(2)
        for col, w, lab in ((a, "consignor", "મોકલનાર"), (b, "consignee", "લેનાર")):
            col.text_input(f"{lab} મોબાઈલ", key=f"f_{w}_mob")
            col.text_input(f"{lab} GSTIN", key=f"f_{w}_gst", on_change=upper_cb, args=(f"f_{w}_gst",), placeholder="એક વાર નાખો, યાદ રહેશે")
            if ss.get(f"f_{w}_gst") and not GSTIN_RE.match(ss[f"f_{w}_gst"]):
                col.caption("⚠️ GSTIN બરાબર લાગતો નથી (15 અક્ષર)")
        a.text_input("ઇન્વોઇસ નં.", key="f_invoice"); b.text_input("માલની કિંમત", key="f_value")
        a.text_input("PO નં.", key="f_po_no"); gtext(b, "રસીદ બનાવનાર", "f_maker")
        gtext(st, "રીમાર્ક", "f_remark")
        st.checkbox("✍️ ડિજીટલ સહી લગાવો (કંપની વિગતમાં સહી અપલોડ કરી હોય તો)", key="f_sign")
    d = form_lr()
    st.markdown(f"#### ટોટલ: રૂા. {D(inr(d['total']))}" + (f"  |  મળેલ: રૂા. {D(inr(pdfs.received(d)))}" if pdfs.received(d) else "") +
                (f"  |  બાકી: રૂા. {D(inr(pdfs.balance(d)))}" if num(d["advance"]) or (d["ftype"] == "PAID" and pdfs.balance(d)) else ""))
    copy_choice("new")
    bad = ""
    if not d["lr_no"]:
        bad = "રસીદ નં. નાખો."
    elif not ed_no and ss["f_lr_no"] != ss.get("f_auto") and any(r["lr_no"] == d["lr_no"] for r in all_lrs()):
        bad = f"રસીદ નં. {d['lr_no']} પહેલેથી બની ગઈ છે. બીજો નંબર નાખો."
    elif not d["office"] and not ed_no:
        bad = "માલ ક્યાંથી બુક થયો તે ઉપર પસંદ કરો."
    elif not (d["consignor"] and d["consignee"] and d["to"]):
        bad = "મોકલનાર, લેનાર અને ગામનું નામ જરૂરી છે."
    elif not d["items"]:
        bad = "માલની વિગત ભરો."
    if bad:
        st.warning("⚠️ " + bad)
    pdf = lr_pdf(d); w = "અપડેટ" if ed_no else "સેવ"
    a, b = st.columns(2)
    a.button(f"💾 {w} + 📄 PDF", type="primary", width='stretch', on_click=save_lr_now, args=("pdf",), disabled=bool(bad))
    b.button(f"💾 {w} + 🖨️ પ્રિન્ટ", width='stretch', on_click=save_lr_now, args=("print",), disabled=bool(bad))
    if wa_api():
        to = d["consignee_mob"] or d["consignor_mob"] or cfg("WA_TO")
        if len(wa_no(to)) >= 10:
            st.button(f"💾 {w} + 📲 PDF WhatsApp પર મોકલો ({wa_no(to)})", width='stretch', on_click=save_lr_now, args=(("wa", to),), disabled=bool(bad))
    show("lr")
    if ed_no:
        wa_buttons(lr_text(d), [("લેનારને", d["consignee_mob"]), ("મોકલનારને", d["consignor_mob"])])
        bill_button(st, next((x for x in lrs() if x["lr_no"] == ed_no), d))
    st.button("➕ નવી રસીદ (ફોર્મ સાફ)", width='stretch', on_click=new_lr_cb)
    preview(pdf, "👁️ રસીદનો પ્રિવ્યૂ", expanded=bool(ed_no))


def _set_cfg(k, wk):
    s = dict(store.kv("settings")); s[k] = ss[wk]; store.kv_set("settings", s)


def copy_choice(tag):
    n = split_list("LR_COPIES")
    a, b = st.columns(2)
    k1, k2 = f"cp_{tag}", f"pp_{tag}"
    ss[k1], ss[k2] = ("all" if cfg("LR_COPY_MODE") == "all" else "1"), ("A4" if cfg("LR_PAPER") == "A4" else "A5")
    a.radio("કેટલી કોપી?", ["1", "all"], key=k1, horizontal=True, format_func=lambda v: "1 કોપી" if v == "1" else f"{len(n)} કોપી", on_change=_set_cfg, args=("LR_COPY_MODE", k1), help=", ".join(n))
    b.radio("કાગળ", ["A5", "A4"], key=k2, horizontal=True, format_func=lambda v: "A5 (એક રસીદ)" if v == "A5" else "A4 (બે રસીદ)", on_change=_set_cfg, args=("LR_PAPER", k2))


# ==================== ૨. સેવ કરેલી રસીદ ====================
def lr_label(r):
    return f"{r['lr_no']} | {fmt_d(r.get('date'))} | {r.get('consignor')} → {r.get('consignee')} | {r.get('to')} | {nangs(r):g} નંગ"


def lr_table(rows, extra=()):
    return pd.DataFrame([{"રસીદ નં.": r["lr_no"], "તારીખ": fmt_d(r.get("date")), "સમય": pdfs.tm(r.get("time")), "બુકીંગ": r.get("office") or "", "મોકલનાર": r.get("consignor"), "લેનાર": r.get("consignee"), "ગામ": r.get("to"), "માલ": goods(r),
                          "નંગ": f"{nangs(r):g}", "વજન": f"{kgs(r):g}" if kgs(r) else "", "ટોટલ": inr(num(r.get("total"))), "ભાડું": pdfs.FT_SHORT.get(r.get("ftype"), ""),
                          "વસુલી": pdfs.due_text(r), "ટ્રક": truck_fmt(r.get("truck")), "મેમો": r.get("memo_no") or "", **({"બિલ": r.get("bill_no") or ""} if BILL_ON else {})} for r in rows])


def hay(r):
    return " ".join(str(r.get(k) or "") for k in ("lr_no", "consignor", "consignee", "frm", "to", "truck", "invoice", "memo_no", "bill_no", "office")).lower()


def match(q, text):
    q = ed(q).strip().lower()
    return not q or q in ed(text).lower() or q in guj.roman(text).lower() or guj.to_guj(q) in text or (len(tnorm(q)) > 3 and tnorm(q) in tnorm(text))


def page_saved():
    st.caption("ડેટા: " + ("ઓનલાઈન (Supabase) - સુરક્ષિત" if store.online() else "આ કોમ્પ્યુટરની ફાઈલ (lr.db)"))
    rows = lrs()
    if not rows:
        st.info("હજી કોઈ રસીદ સેવ થઈ નથી."); return
    a, b, c = st.columns([2, 1, 1])
    ofc = c.selectbox("બુકીંગ", ["બધી"] + split_list("OFFICES"), key="sv_o")
    q = a.text_input("🔎 શોધો (નંબર, નામ, ગામ, ટ્રક...)", key="sv_q")
    fl = b.selectbox("બતાવો", ["બધી", "ટ્રકમાં બાકી", "ટ્રકમાં ચડેલી"], key="sv_f")
    sh = [r for r in rows if match(q, hay(r)) and ofc in ("બધી", r.get("office")) and (fl == "બધી" or bool(r.get("truck") or r.get("memo_no")) == (fl == "ટ્રકમાં ચડેલી"))]
    st.write(f"**{D(len(sh))} રસીદ**")
    df = lr_table(sh)
    st.caption("👇 યાદીમાં કોઈ પણ રસીદની લાઈન પર ક્લિક કરો, નીચે તેના ખોલો / સુધારો, PDF, પ્રિન્ટ બટન આવશે.")
    sel = act_table(df, map(A_lr, sh), "sv", pick=True)
    if sel and sel != ss.get("_sv_l"):
        ss["sv_jump"] = ""      # નવી લાઈન પર ક્લિક = ઉપર લખેલો જૂનો નંબર કાઢો
    ss["_sv_l"] = sel
    if not sh:
        return
    jn = st.text_input("અથવા રસીદ નંબર લખો", key="sv_jump").strip().upper()
    if jn:
        hit = [i for i, x in enumerate(sh) if str(x.get("lr_no", "")).strip().upper() == jn]
        if not hit:
            st.caption("આ નંબરની રસીદ યાદીમાં નથી.")
            return
        pi = hit[0]
    elif sel and sel[0] < len(sh):
        pi = sel[0]
    else:
        st.info("ઉપર યાદીમાં રસીદની લાઈન પર ક્લિક કરો (અથવા રસીદ નંબર લખો).")
        st.download_button("⬇️ આ યાદી CSV", df.to_csv(index=False).encode("utf-8-sig"), "LR_list.csv", "text/csv")
        return
    r = sh[pi]
    st.markdown(f"**પસંદ કરેલી રસીદ: {lr_label(r)}**")
    a, b = st.columns(2)
    a.button("✏️ ખોલો / સુધારો", type="primary", width='stretch', on_click=edit_cb, args=(r,))
    pdf = lr_pdf(r)
    b.download_button("📄 PDF ડાઉનલોડ", pdf, file_name=lr_name(r), mime="application/pdf", width='stretch')
    copy_choice("saved")
    a, b = st.columns(2)
    with a:
        print_button(pdf, f"🖨️ રસીદ {r['lr_no']} પ્રિન્ટ")
    bill_button(b, r)
    wa_buttons(lr_text(r), [("લેનારને", r.get("consignee_mob")), ("મોકલનારને", r.get("consignor_mob"))])
    st.download_button("⬇️ આ યાદી CSV", df.to_csv(index=False).encode("utf-8-sig"), "LR_list.csv", "text/csv")
    preview(pdf)


# ==================== ૩. મેમો (ટ્રીપ સ્લીપ) ====================
def m_load(no=None):
    m = next((x for x in memos() if x["no"] == no), None) if no else None
    m = m or {}
    ss["m_no"] = m.get("no") or next_no(memos(), "no", "MEMO_START")
    ss["m_auto"] = "" if m else ss["m_no"]
    ss["m_date"] = day(m.get("date")) or today()
    for k in ("truck", "driver", "driver_mob", "to", "remark"):
        ss["m_" + k] = m.get(k) or ""
    ss["m_lrs"] = list(m.get("lrs") or [])
    ss["m_edit"] = m.get("no")
    ss["m_centre"] = m.get("to") or None


def m_free():
    """જે રસીદ કોઈ મેમોમાં નથી (અથવા આ જ મેમોમાં છે)."""
    return [r for r in lrs() if not r.get("memo_no") or r.get("memo_no") == ss.get("m_edit")]


def m_add_cb(nos):
    ss["m_lrs"] = list(dict.fromkeys(ss.get("m_lrs", []) + nos))


def m_range_cb():
    free = {r["lr_no"] for r in m_free()}; want, miss = [], []
    for part in re.split(r"[,\s]+", ed(ss.get("mr_txt", "")).strip().upper()):
        m = re.match(r"^(\d+)-(\d+)$", part)
        nos = [str(n) for n in range(int(m[1]), min(int(m[2]), int(m[1]) + 300) + 1)] if m else [part] if part else []
        for n in nos:
            (want if n in free else miss).append(n)
    m_add_cb(want); ss["mr_txt"] = ""
    flash("memo", "warning" if miss else "success", f"{len(want)} રસીદ ઉમેરાઈ." + (f" આ મળી નહીં અથવા બીજા મેમોમાં છે: {', '.join(miss[:15])}" if miss else ""))


def m_save(m, then=None):
    new = ss.get("m_edit") != m["no"]
    try:
        m["no"] = put_auto(lambda n: link_docs("M", "memo_no", n, {**m, "no": n}, m["lrs"], {"truck": m["truck"], "driver": m["driver"], "driver_mob": m["driver_mob"], "memo_date": m["date"]}, new),
                           m["no"], new and ss.get("m_auto") == m["no"], lambda: next_no(memos(True), "no", "MEMO_START"))
        ss["m_edit"] = m["no"]; ss["m_goto"] = m["no"]; ss["_m_no"] = m["no"]
        flash("memo", "success", f"મેમો {m['no']} સેવ થયો: {len(m['lrs'])} રસીદ" + (f" ટ્રક {truck_fmt(m['truck'])} માં ચડી." if m["truck"] else ". ટ્રક નંબર નીચે ભરીને અપડેટ કરી શકો."))
        if then:
            ss["do_print"] = "memo"
    except Dup:
        flash("memo", "error", f"મેમો નં. {m['no']} પહેલેથી છે - સેવ થયો નથી. બીજો નંબર નાખો.")
    except Exception as e:
        flash("memo", "error", f"મેમો સેવ થયો નથી: {e}")


def memo_text(m, rows):
    ls = [f"*{cfg('COMPANY_NAME')}*", f"મેમો નં.: {m['no']}   તા.: {fmt_d(m['date'])}", f"ટ્રક: {truck_fmt(m['truck'])}   ડ્રાઈવર: {m['driver']}", f"ગામ: {m['to']}", ""]
    ls += [f"{r['lr_no']}: {r.get('consignee')} ({r.get('to')}) - {goods(r)} {nangs(r):g} નંગ" + (f", વસુલી રૂા. {inr(recover(r))}" if recover(r) else f", {pdfs.due_text(r)}" if r.get("ftype") == "PAID" else "") for r in rows[:40]]
    ls += ["", f"કુલ {len(rows)} રસીદ, {sum(map(nangs, rows)):g} નંગ, વસુલી રૂા. {inr(sum(map(recover, rows)))}"]
    u = view_link("memo", m["no"])
    return "\n".join(ls + ([f"મેમો જુઓ: {u}"] if u else []))


def m_tick_cb(no):
    cur = [n for n in ss.get("m_lrs", []) if n != no]
    ss["m_lrs"] = cur + [no] if ss.get("mk_" + no) else cur


def m_drop_cb(nos):
    ss["m_lrs"] = [n for n in ss.get("m_lrs", []) if n not in nos]


def m_centre_cb():
    if ss.get("m_centre") not in (None, "*") and not ss.get("m_lrs"):
        ss["m_to"] = ss["m_centre"]


def m_next_cb():
    """એ જ સેન્ટરની બાકી રસીદ માટે બીજી ટ્રકનો મેમો."""
    c = ss.get("m_centre"); m_load(); ss["m_centre"] = c; ss["m_goto"] = "__new__"; m_centre_cb()


def lr_sort(rows):
    return sorted(rows, key=lambda r: (len(ed(r["lr_no"])), ed(r["lr_no"])))


def m_line(r):
    q = [f"**{r['lr_no']}**", f"{fmt_d(r.get('date'))[:5]} {pdfs.tm(r.get('time'))}".strip(), f"{r.get('consignor')} → {r.get('consignee')}", f"{goods(r)} **{nangs(r):g} નંગ**"]
    if recover(r):
        q.append(f"વસુલી રૂા. {inr(recover(r), False)}")
    elif r.get("ftype") == "PAID":
        q.append(pdfs.due_text(r))
    if r.get("office"):
        q.append(("🏙️ " if pdfs.is_main(r["office"], cfg) else "🟠 ") + r["office"])
    if r.get("truck") and not r.get("memo_no"):
        q.append(f"(રસીદમાં ટ્રક {truck_fmt(r['truck'])})")
    return "  |  ".join(q)


def m_tick(r):
    k = "mk_" + r["lr_no"]; ss[k] = r["lr_no"] in ss["m_lrs"]
    st.checkbox(m_line(r), key=k, on_change=m_tick_cb, args=(r["lr_no"],))


def m_new_cb():
    m_load(); ss["m_goto"] = "__new__"


def m_quick_cb(office):
    """એક ક્લિક: આ ઓફીસથી બુક થયેલ, હજી કોઈ મેમોમાં ન હોય તેવી બધી રસીદનો અલગ મેમો."""
    rows = lr_sort([x for x in lrs(True) if x.get("office") == office and not x.get("memo_no")])
    if not rows:
        flash("memo", "warning", f"{office} ની કોઈ રસીદ મેમો માટે બાકી નથી."); return
    m_load()
    vs = uniq(x.get("to") for x in rows); ts = {tnorm(x.get("truck")) for x in rows}
    t = tnorm(ss.get("mq_truck")) or (ts.pop() if len(ts) == 1 else "")
    m = {"no": ss["m_no"], "date": str(today()), "truck": t, "driver": str(ss.get("mq_driver") or "") if ss.get("mq_truck") else "", "driver_mob": str(ss.get("mq_driver_mob") or "") if ss.get("mq_truck") else "",
         "to": vs[0] if len(vs) == 1 else "", "remark": f"{office} બુકીંગ", "lrs": [x["lr_no"] for x in rows]}
    m_save(m)
    if ss.get("m_edit") == m["no"]:
        m_load(m["no"]); ss["m_centre"] = "*"; ss["_autodl"] = "dfr1028"; ss["_top"] = True
        for k in ("mq_truck", "mq_driver", "mq_driver_mob"):
            ss.pop(k, None)


def quick_memo():
    for o in sub_offices():
        rows = [x for x in lrs() if x.get("office") == o and not x.get("memo_no")]
        with st.container(border=True):
            st.markdown(f"**🟠 {o} થી બુક થયેલ માલનો અલગ મેમો**  -  {D(len(rows))} રસીદ, {D(f'{sum(map(nangs, rows)):g}')} નંગ બાકી")
            a, b = st.columns([1, 1.5], vertical_alignment="bottom")
            combo(a, "ટ્રક નં. (ખબર હોય તો)", trucks(), "mq_truck", ph="GJ03AB1234", then=truck_cb, args=("mq_truck",), g=False, fmt=truck_fmt)
            b.button(f"⚡ {o} નો મેમો બનાવો ({D(len(rows))} રસીદ)", type="primary", width='stretch', on_click=m_quick_cb, args=(o,), disabled=not rows, key="mq_" + o)
        break      # એક જ પેટા ઓફીસ માટે ઝડપી બટન; બાકી માટે નીચે 'ક્યાંથી બુક થયેલ?' વાપરો


def page_memo():
    if "m_no" not in ss:
        m_load()
    if ss.pop("_top", None):
        scroll_top()
    if "_m_no" in ss:
        ss["m_no"] = ss.pop("_m_no")
    if not ss.get("m_edit") and ss.get("m_auto") and ss["m_no"] == ss["m_auto"]:
        ss["m_no"] = ss["m_auto"] = next_no(memos(), "no", "MEMO_START")
    if not ss.get("m_edit"):
        quick_memo()
    ms = sorted(memos(), key=lambda m: (m.get("date", ""), len(m["no"]), m["no"]), reverse=True)
    opts = ["__new__"] + [m["no"] for m in ms]; by = {m["no"]: m for m in ms}
    if "m_goto" in ss:
        ss["mp_pick"] = ss.pop("m_goto")
    if ss.get("mp_pick") not in opts:
        ss["mp_pick"] = "__new__"
    st.selectbox("નવો મેમો બનાવો અથવા જૂનો ખોલો", opts, key="mp_pick", on_change=lambda: m_load(None if ss["mp_pick"] == "__new__" else ss["mp_pick"]),
                 format_func=lambda n: "➕ નવો મેમો" if n == "__new__" else f"{n} | {fmt_d(by[n]['date'])} | {truck_fmt(by[n]['truck'])} | {by[n].get('to')} | {len(by[n].get('lrs') or [])} રસીદ")
    if "msg_memo" in ss:
        getattr(st, ss["msg_memo"][0])(ss["msg_memo"][1])
    if ss.get("m_edit"):
        a, b = st.columns([1.6, 1])
        a.button("➕ આ જ સેન્ટરની બાકી રસીદ બીજી ટ્રકમાં ચડાવો (નવો મેમો)", width='stretch', on_click=m_next_cb)
        b.button("➕ નવો ખાલી મેમો", width='stretch', on_click=m_new_cb)

    # ---- ૧. સેન્ટર ----
    st.markdown("#### ૧. સેન્ટર પસંદ કરો")
    fr = lr_sort(m_free()); fby = {r["lr_no"]: r for r in fr}
    ss["m_lrs"] = [n for n in ss.get("m_lrs", []) if n in fby]
    names = {guj.rkey(x): x for x in reversed(place_names())}; cnt = {}
    for r in fr:
        if not r.get("memo_no"):
            k = names.get(guj.rkey(r.get("to")), r.get("to") or "-"); cnt[k] = cnt.get(k, 0) + 1
    cs = ["*"] + sorted(cnt, key=lambda k: -cnt[k]) + [x for x in place_names() if x not in cnt]
    if ss.get("m_centre") and ss["m_centre"] not in cs:
        cs.append(ss["m_centre"])
    ss.setdefault("m_centre", None)
    a, b = st.columns([1.5, 1])
    a.selectbox("સેન્ટર (ગામ)", cs, index=None, key="m_centre", on_change=m_centre_cb, placeholder="જેમ કે બોટાદ",
                format_func=lambda x: f"બધાં સેન્ટર ({sum(cnt.values())} બાકી)" if x == "*" else f"{x}  ·  {guj.roman(x)}   ({cnt.get(x, 0)} બાકી)")
    ofs = ["બધી"] + split_list("OFFICES")
    of = b.radio("ક્યાંથી બુક થયેલ?", ofs, key="mr_of", horizontal=True)
    cen = ss["m_centre"]; ck = guj.rkey(cen) if cen else ""
    in_c = lambda r: cen == "*" or guj.rkey(r.get("to")) == ck

    # ---- ૨. રસીદ ----
    st.markdown("#### ૨. ટ્રકમાં ચડાવવાની રસીદ પર ✓ કરો")
    if not cen:
        st.info("ઉપર સેન્ટર પસંદ કરો એટલે તેની બાકી બધી રસીદ અહીં આવશે.")
    else:
        q = st.text_input("🔎 આ યાદીમાં શોધો", key="mr_q", placeholder="નંબર / નામ / માલ") if len(fr) > 15 else ""
        vis = [r for r in fr if in_c(r) and (of == "બધી" or r.get("office") == of) and match(q, hay(r) + " " + goods(r))]
        nos = [r["lr_no"] for r in vis]
        if vis:
            a, b = st.columns(2)
            a.button(f"☑️ બધી પસંદ કરો ({D(len(nos))})", width='stretch', on_click=m_add_cb, args=(nos,))
            b.button("⬜ બધી કાઢો", width='stretch', on_click=m_drop_cb, args=(nos,))
            with st.container(height=min(430, 60 + 44 * len(vis)), border=True):
                for r in vis[:200]:
                    m_tick(r)
            if len(vis) > 200:
                st.caption(f"પહેલી 200 દેખાય છે (કુલ {len(vis)}). બાકીની માટે ઉપર શોધો.")
        else:
            st.info("આ સેન્ટરની કોઈ રસીદ ચડાવવાની બાકી નથી.")
    oth = [fby[n] for n in ss["m_lrs"] if not (cen and in_c(fby[n]) and of in ("બધી", fby[n].get("office")))]
    if oth:
        st.caption("આ મેમોમાં બીજી પસંદ કરેલી રસીદ:")
        with st.container(border=True):
            for r in oth:
                if not cen or r not in vis:
                    m_tick(r)
    with st.expander("નંબર લખીને ઉમેરો"):
        a, b = st.columns([3, 1], vertical_alignment="bottom")
        a.text_input("રસીદ નંબર", key="mr_txt", placeholder="10799-10815, 10820")
        b.button("ઉમેરો", width='stretch', on_click=m_range_cb)
    rows = [fby[n] for n in ss["m_lrs"]]
    a, b, c, e = st.columns(4)
    a.metric("રસીદ", D(len(rows))); b.metric("નંગ", D(f"{sum(map(nangs, rows)):g}")); c.metric("વજન કિ.", D(f"{sum(map(kgs, rows)):g}")); e.metric("વસુલી રૂા.", D(inr(sum(map(recover, rows)), False)))

    # ---- ૩. ટ્રક ----
    st.markdown("#### ૩. કઈ ટ્રકમાં?")
    a, b = st.columns(2)
    combo(a, "ટ્રક નં.", trucks(), "m_truck", ph="GJ03AB1234", then=truck_cb, args=("m_truck",), g=False, fmt=truck_fmt)
    combo(b, "ગામ (મેમો પર છપાશે)", place_names(), "m_to")
    a, b = st.columns(2)
    gtext(a, "ડ્રાઈવરનું નામ", "m_driver"); b.text_input("ડ્રાઈવર મોબાઈલ", key="m_driver_mob")
    a, b = st.columns(2)
    a.text_input("મેમો નં.", key="m_no", disabled=bool(ss.get("m_edit"))); b.date_input("તારીખ", key="m_date", format="DD-MM-YYYY")
    gtext(st, "નોંધ (મેમો પર છપાશે)", "m_remark")
    m = {"no": nokey(ss["m_no"]), "date": str(ss["m_date"]), "truck": tnorm(ss.get("m_truck")), "driver": str(ss.get("m_driver") or "").strip(), "driver_mob": ed(ss.get("m_driver_mob")).strip(),
         "to": str(ss.get("m_to") or "").strip(), "remark": str(ss.get("m_remark") or "").strip(), "lrs": list(ss["m_lrs"])}
    bad = "ઓછામાં ઓછી એક રસીદ પસંદ કરો." if not rows else "ટ્રક નં. નાખો." if not m["truck"] else "મેમો નં. નાખો." if not m["no"] else \
        f"મેમો નં. {m['no']} પહેલેથી છે." if not ss.get("m_edit") and m["no"] in by else ""
    if bad:
        st.warning("⚠️ " + bad)
    pdf = memo_pdf(m, rows); w = "અપડેટ" if ss.get("m_edit") else "સેવ"
    a, b = st.columns(2)
    a.button(f"💾 {w} + 📄 મેમો PDF", type="primary", width='stretch', disabled=bool(bad), key='dfr1028', on_click=_defer_cb, args=('dfr1028',))
    _run_defer('dfr1028', m_save, (m,), dl=(pdf, fname("Memo", m["no"], m["truck"], fmt_d(m["date"])) + ".pdf"))
    b.button(f"💾 {w} + 🖨️ પ્રિન્ટ", width='stretch', disabled=bool(bad), key='dfr1030', on_click=_defer_cb, args=('dfr1030',))
    _run_defer('dfr1030', m_save, (m, True))
    show("memo")
    if ss.pop("do_print", None) == "memo":
        print_button(pdf, "🖨️ મેમો પ્રિન્ટ કરો", auto=True)
    if ss.get("m_edit"):
        wa_buttons(memo_text(m, rows), [("ડ્રાઈવરને", m["driver_mob"])])
        a, b = st.columns(2)
        if rows:
            a.download_button("📄 આ મેમોની બધી રસીદ એક PDF માં", lr_pdf(rows), file_name=f"LR_Memo_{ed(m['no'])}.pdf", mime="application/pdf", width='stretch')
        b.button("🗑️ મેમો કાઢો", width='stretch', on_click=del_cb, args=("memo", ss["m_edit"]), help="રસીદો રહેશે અને ફરી 'ટ્રકમાં બાકી' થશે.")
    # ---- કઈ રસીદ કઈ ટ્રકમાં ----
    if cen:
        g = {}
        for r in lr_sort(lrs()):
            if r.get("memo_no") and in_c(r):
                g.setdefault((load_date(r), r["memo_no"], r.get("truck")), []).append(r)
        if g:
            st.markdown(f"#### 🚛 {'બધાં સેન્ટર' if cen == '*' else cen}: કઈ રસીદ કઈ ટ્રકમાં ચડી")
            gs = sorted(g.items(), key=lambda x: (x[0][0], len(x[0][1]), x[0][1]), reverse=True)[:30]
            act_table(pd.DataFrame([{"ટ્રક નં.": truck_fmt(k[2]), "તારીખ": fmt_d(k[0]), "મેમો": k[1], "રસીદ": len(v), "નંગ": f"{sum(map(nangs, v)):g}", "રસીદ નંબર": ", ".join(r["lr_no"] for r in v)}
                                       for k, v in gs]), [{"e": (open_memo, (k[1],)), "d": ("memo", k[1])} for k, _ in gs], "mg")
    preview(pdf, "👁️ મેમોનો પ્રિવ્યૂ", expanded=bool(ss.get("m_edit")))


# ==================== ૪. ટ્રક રિપોર્ટ ====================
def page_truck():
    rows = [r for r in lrs() if r.get("truck")]
    st.caption("ટ્રક નંબર પસંદ કરો - તેમાં જેટલી રસીદનો માલ ચડ્યો છે તે બધું દેખાશે.")
    if not rows:
        st.info("હજી કોઈ રસીદમાં ટ્રક નંબર નથી. મેમો બનાવો એટલે ટ્રક આપોઆપ જોડાઈ જશે."); return
    cnt = {}
    for r in rows:
        t = tnorm(r["truck"]); c = cnt.setdefault(t, [0, 0, 0, 0, ""]); c[0] += 1; c[1] += nangs(r); c[2] += kgs(r); c[3] += recover(r); c[4] = max(c[4], load_date(r))
    order = sorted(cnt, key=lambda t: cnt[t][4], reverse=True)
    t = st.selectbox("🚛 ટ્રક નં.", order, index=None, key="tr_no", placeholder="ટ્રક નંબર લખો અથવા પસંદ કરો", format_func=lambda x: f"{truck_fmt(x)}   ({cnt[x][0]} રસીદ, છેલ્લે {fmt_d(cnt[x][4])})   {x}")
    if not t:
        st.markdown("**બધી ટ્રક**")
        st.dataframe(pd.DataFrame([{"ટ્રક નં.": truck_fmt(x), "રસીદ": cnt[x][0], "નંગ": f"{cnt[x][1]:g}", "વજન (કિ.)": f"{cnt[x][2]:g}", "વસુલી રૂા.": inr(cnt[x][3]), "છેલ્લું લોડીંગ": fmt_d(cnt[x][4])} for x in order]),
                     hide_index=True, width='stretch')
        return
    allr = truck_select(t)
    mode = st.radio("શું જોવું છે?", ["last", "trip", "date", "all"], horizontal=True, key="tr_mode",
                    format_func={"last": "છેલ્લી ટ્રીપ", "trip": "ટ્રીપ / મેમો પસંદ કરો", "date": "તારીખ પ્રમાણે", "all": "બધું"}.get)
    trips = sorted({(r["ld"], str(r.get("memo_no") or "")) for r in allr}, reverse=True)
    if mode == "last":
        sel = [r for r in allr if (r["ld"], str(r.get("memo_no") or "")) == trips[0]]
    elif mode == "trip":
        tp = st.selectbox("ટ્રીપ", trips, format_func=lambda x: f"{fmt_d(x[0])}" + (f" | મેમો {x[1]}" if x[1] else " | મેમો વગર"), key=f"tr_trip_{t}")
        sel = [r for r in allr if (r["ld"], str(r.get("memo_no") or "")) == tp]
    elif mode == "date":
        a, b = st.columns(2)
        d1 = a.date_input("ક્યારથી", value=today().replace(day=1), format="DD-MM-YYYY", key="tr_d1"); d2 = b.date_input("ક્યાં સુધી", value=today(), format="DD-MM-YYYY", key="tr_d2")
        sel = [r for r in allr if str(d1) <= r["ld"] <= str(d2)]
    else:
        sel = allr
    vs = uniq(r.get("to") for r in sel)
    if len(vs) > 1:
        v = st.selectbox("ગામ", ["બધાં ગામ"] + vs, key="tr_v")
        sel = [r for r in sel if v == "બધાં ગામ" or pkey(r.get("to")) == pkey(v)]
    if not sel:
        st.info("આ સમયમાં આ ટ્રકમાં કોઈ માલ ચડ્યો નથી."); return
    a, b, c, e = st.columns(4)
    a.metric("રસીદ", D(len(sel))); b.metric("નંગ", D(f"{sum(map(nangs, sel)):g}")); c.metric("વજન કિ.", D(f"{sum(map(kgs, sel)):g}")); e.metric("વસુલી રૂા.", D(inr(sum(map(recover, sel)), False)))
    drv = driver_of(sel)
    if drv:
        st.write("ડ્રાઈવર: **" + drv + "**")
    act_table(pd.DataFrame([{"રસીદ નં.": r["lr_no"], "લોડ તારીખ": fmt_d(r["ld"]), "મેમો": r.get("memo_no") or "", "બુકીંગ": r.get("office") or "", "મોકલનાર": r.get("consignor"), "લેનાર": r.get("consignee"), "ગામ": r.get("to"),
                                "માલ": goods(r), "નંગ": f"{nangs(r):g}", "વજન": f"{kgs(r):g}" if kgs(r) else "", "વસુલી": pdfs.due_text(r)} for r in sel]), map(A_lr, sel), "tr")
    d1, d2 = min(r["ld"] for r in sel), max(r["ld"] for r in sel); per = fmt_d(d1) if d1 == d2 else f"{fmt_d(d1)} થી {fmt_d(d2)}"
    pdf = pdfs.make_truck(t, sorted(sel, key=lambda r: (r.get("to") or "", r["ld"], r["lr_no"])), per, cfg, drv)
    x = excel.book(cfg, [("ટ્રક રિપોર્ટ", f"ટ્રક નં. {truck_fmt(t)} - લોડ થયેલ માલ ({per})" + (f"   ડ્રાઈવર: {drv}" if drv else ""),
                          [("ક્રમ", 7, "c"), ("રસીદ નં.", 11, "c"), ("લોડ તારીખ", 13, "d"), ("મેમો નં.", 10, "c"), ("બુકીંગ", 13, "c"), ("મોકલનાર", 28, "l"), ("લેનાર", 28, "l"), ("ગામ", 16, "l"), ("માલની વિગત", 26, "l"), ("નંગ", 9, "n"),
                           ("વજન (કિ.ગ્રા.)", 13, "n"), ("ટોટલ રૂા.", 13, "m"), ("ભાડું", 10, "c"), ("PAID મળેલ રૂા.", 13, "m"), ("વસુલી રૂા.", 13, "m")],
                          [[i + 1, r["lr_no"], day(r["ld"]) or r["ld"], r.get("memo_no") or "", r.get("office") or "", r.get("consignor"), r.get("consignee"), r.get("to"), goods(r), nangs(r), kgs(r), num(r.get("total")),
                            pdfs.FT_SHORT.get(r.get("ftype"), ""), pdfs.received(r), recover(r)] for i, r in enumerate(sel)], True)])
    a, b, c = st.columns(3)
    fn = f"Truck_{t}_{fmt_d(d2)}"
    a.download_button("📄 PDF રિપોર્ટ", pdf, file_name=fn + ".pdf", mime="application/pdf", type="primary", width='stretch')
    b.download_button("📥 Excel રિપોર્ટ", x, file_name=fn + ".xlsx", mime=XLSX, width='stretch')
    with c:
        print_button(pdf, "🖨️ પ્રિન્ટ")
    u = view_link("truck", f"{t}~{d1}~{d2}" + (f"~{my_office()}" if my_office() else ""))
    wa_buttons("\n".join([f"*{cfg('COMPANY_NAME')}*", f"ટ્રક {truck_fmt(t)} - {per}"] + [f"{r['lr_no']}: {r.get('consignee')} ({r.get('to')}) - {goods(r)} {nangs(r):g} નંગ" for r in sel[:40]] +
                         [f"કુલ {len(sel)} રસીદ, {sum(map(nangs, sel)):g} નંગ, વસુલી રૂા. {inr(sum(map(recover, sel)))}"] + ([f"રિપોર્ટ જુઓ: {u}"] if u and mode != "trip" else [])))
    preview(pdf)


# ==================== ૫. બિલ ====================
def bill_line(r):
    its = r.get("items") or []
    one = its[0] if len(its) == 1 and num(its[0].get("rate")) else {}
    q = {"KG": f"{num(one.get('kg')):g} કિ.", "MT": f"{num(one.get('kg')):g} કિ.", "NANG": f"{num(one.get('nang')):g} નંગ"}.get(one.get("runit")) if one else None
    return {"lr_no": r["lr_no"], "date": r.get("date"), "descr": f"{r.get('frm')} થી {r.get('to')} - {r.get('consignee')} - {goods(r)}",
            "qty": q or f"{nangs(r):g} નંગ", "rate": f"{one['rate']}/{RU[one['runit']]}".replace("/૧ ", "/").replace("/ફિક્સ", " ફિક્સ") if one else "", "amount": money_txt(num(r.get("total")))}


BK = ["inv_no", "buyer", "buyer_addr", "buyer_gstin", "shipto", "ship_addr", "ship_gstin", "vehicle", "dest", "order", "ref", "hsn", "remarks"]


def b_load(b=None, lr=None):
    b = b or {}
    for k in BK:
        ss["b_" + k] = str(b.get(k) or "")
    ss["b_inv_no"] = b.get("inv_no") or next_no(all_bills(), "inv_no", "BILL_START", cfg("BILL_PREFIX"))
    ss["b_auto"] = "" if b else ss["b_inv_no"]; ss["b_office"] = (b.get("office") or main_office()) if b else (my_office() or main_office())
    ss["b_inv_date"] = day(b.get("inv_date")) or today()
    ss["b_hsn"] = b.get("hsn") or "996791"; ss["b_tax"] = b.get("tax") if b.get("tax") in TAX else "NONE"
    ss["b_state"] = b.get("buyer_state") if b.get("buyer_state") in STATES else "24"
    ss["b_same"] = bool(b.get("ship_same", True)); ss["b_sign"] = bool(b.get("sign", True)); ss["b_who"] = b.get("who") or "consignor"
    ss["b_edit"] = b.get("inv_no"); ss["b_lrs"] = list(b.get("lrs") or ([lr] if lr else []))
    for x in b.get("lines") or []:
        b_line_state(x)
    if lr:
        r = next((x for x in lrs() if x["lr_no"] == lr), None)
        if r:
            ss["b_who"] = "consignee" if r.get("ftype") == "TOPAY" else "consignor"
            b_line_state(bill_line(r)); b_who_cb(); b_lrs_cb()


def b_line_state(x):
    for k in ("descr", "qty", "rate", "amount"):
        ss[f"b_l{k}_{x['lr_no']}"] = str(x.get(k) or "")


def b_lrs_cb():
    by = {r["lr_no"]: r for r in lrs()}; rs = [by[n] for n in ss.get("b_lrs", []) if n in by]
    for r in rs:
        if f"b_ldescr_{r['lr_no']}" not in ss:
            b_line_state(bill_line(r))
    ss["b_vehicle"] = ", ".join(uniq(truck_fmt(r.get("truck")) for r in rs)); ss["b_dest"] = ", ".join(uniq(r.get("to") for r in rs))
    if rs and not ss.get("b_buyer"):
        b_who_cb()


def b_party_cb(pre="buyer"):
    p = parties().get(pkey(ss.get("b_buyer" if pre == "buyer" else "b_shipto")))
    if p:
        ss[f"b_{pre}_addr"] = p.get("addr", ""); ss[f"b_{pre}_gstin"] = p.get("gstin", "")
        if pre == "buyer":
            ss["b_tax"] = p.get("tax") if p.get("tax") in TAX else ss["b_tax"]
            ss["b_state"] = p.get("state") if p.get("state") in STATES else ss["b_state"]


def b_who_cb():
    r = next((x for x in lrs() if x["lr_no"] in ss.get("b_lrs", [])[:1]), None)
    if r and ss["b_who"] != "other":
        ss["b_buyer"] = r.get(ss["b_who"], ""); ss["b_buyer_addr"] = ""; ss["b_buyer_gstin"] = r.get(ss["b_who"] + "_gst", ""); b_party_cb(); b_gst_cb()


def b_gst_cb():
    upper_cb("b_buyer_gstin")
    if ss["b_buyer_gstin"][:2] in STATES:
        ss["b_state"] = ss["b_buyer_gstin"][:2]


def open_bill_cb(lr_no):
    r = next((x for x in lrs() if x["lr_no"] == lr_no), {})
    b = next((x for x in bills() if x["inv_no"] == r.get("bill_no")), None)
    b_load(b) if b else b_load(lr=lr_no)
    ss["page"] = "bill"


def b_save(b, then=None):
    new = ss.get("b_edit") != b["inv_no"]
    try:
        b["inv_no"] = put_auto(lambda n: link_docs("B", "bill_no", n, {**b, "inv_no": n}, b["lrs"], {}, new), b["inv_no"], new and nokey(ss.get("b_auto")) == b["inv_no"],
                               lambda: nokey(next_no(all_bills(True), "inv_no", "BILL_START", cfg("BILL_PREFIX"))))
        ss["b_edit"] = b["inv_no"]; ss["_b_no"] = b["inv_no"]
        party_save([{"name": b["buyer"], "gstin": b["buyer_gstin"], "addr": b["buyer_addr"], "state": b["buyer_state"], "tax": b["tax"]}] +
                   ([] if b["ship_same"] else [{"name": b["shipto"], "gstin": b["ship_gstin"], "addr": b["ship_addr"]}]))
        flash("bill", "success", f"બિલ {b['inv_no']} સેવ થયું.")
        if then:
            ss["do_print"] = "bill"
    except Dup:
        flash("bill", "error", f"બિલ નં. {b['inv_no']} પહેલેથી છે - સેવ થયું નથી.")
    except Exception as e:
        flash("bill", "error", f"બિલ સેવ થયું નથી: {e}")


def page_bill():
    if "b_inv_no" not in ss:
        b_load()
    if "_b_no" in ss:
        ss["b_inv_no"] = ss.pop("_b_no")
    if not ss.get("b_edit") and ss.get("b_auto") and ss["b_inv_no"] == ss["b_auto"]:
        ss["b_inv_no"] = ss["b_auto"] = next_no(all_bills(), "inv_no", "BILL_START", cfg("BILL_PREFIX"))
    if ss.get("b_edit"):
        st.info(f"✏️ બિલ {ss['b_edit']} ખુલ્લું છે."); st.button("➕ નવું બિલ", on_click=b_load)
    fr = {r["lr_no"]: r for r in lrs() if not r.get("bill_no") or r.get("bill_no") == ss.get("b_edit")}
    if not fr:
        st.info("બિલ બાકી હોય એવી કોઈ રસીદ નથી."); return
    ss["b_lrs"] = [n for n in ss.get("b_lrs", []) if n in fr]
    st.multiselect("કઈ રસીદનું બિલ? (એક કે વધુ)", list(fr), key="b_lrs", on_change=b_lrs_cb, format_func=lambda n: lr_label(fr[n]) + f" | રૂા. {inr(num(fr[n].get('total')))}", placeholder="રસીદ પસંદ કરો")
    sel = ss["b_lrs"]
    a, b = st.columns(2)
    a.text_input("બિલ નં.", key="b_inv_no", disabled=bool(ss.get("b_edit"))); b.date_input("બિલ તારીખ", key="b_inv_date", format="DD-MM-YYYY")
    st.radio("બિલ કોના નામે?", ["consignor", "consignee", "other"], key="b_who", horizontal=True, on_change=b_who_cb, format_func={"consignor": "મોકલનાર", "consignee": "લેનાર", "other": "બીજી પાર્ટી"}.get)
    combo(st, "પાર્ટીનું નામ", party_names(), "b_buyer", then=b_party_cb)
    gtext(st, "સરનામું", "b_buyer_addr", area=True, height=70)
    a, b = st.columns(2)
    a.text_input("GSTIN", key="b_buyer_gstin", on_change=b_gst_cb); b.selectbox("રાજ્ય", list(STATES), key="b_state", format_func=lambda k: f"{STATES[k]} ({k})")
    st.radio("GST", list(TAX), key="b_tax", format_func=TAX.get, horizontal=True, help="RCM 5%: ટેક્ષની વિગત છપાશે પણ કુલ રકમમાં ઉમેરાશે નહીં.")
    if sel:
        st.markdown("**બિલની લીટીઓ** (રકમ બદલી શકાય)")
    for n in sel:
        if f"b_ldescr_{n}" not in ss:
            b_line_state(bill_line(fr[n]))
        with st.container(border=True):
            st.text_input(f"રસીદ {n} - વિગત", key=f"b_ldescr_{n}")
            a, b, c = st.columns(3)
            a.text_input("જથ્થો", key=f"b_lqty_{n}"); b.text_input("ભાવ", key=f"b_lrate_{n}"); c.text_input("રકમ રૂા.", key=f"b_lamount_{n}")
    with st.expander("વધારાની વિગત: માલનું સ્થળ, ઓર્ડર નં., HSN, નોંધ"):
        st.checkbox("માલ પણ આ જ પાર્ટીને મોકલવાનો છે", key="b_same")
        if not ss["b_same"]:
            combo(st, "માલ મોકલવાની પાર્ટી", party_names(), "b_shipto", then=b_party_cb, args=("ship",)); gtext(st, "તેનું સરનામું", "b_ship_addr"); st.text_input("તેનો GSTIN", key="b_ship_gstin")
        a, b = st.columns(2)
        a.text_input("ટ્રક નં.", key="b_vehicle"); b.text_input("ગામ", key="b_dest"); a.text_input("ઓર્ડર નં.", key="b_order"); b.text_input("સંદર્ભ (Reference)", key="b_ref")
        a.text_input("HSN/SAC", key="b_hsn"); gtext(b, "નોંધ", "b_remarks"); st.checkbox("✍️ ડિજીટલ સહી", key="b_sign")
    bl = {k: str(ss.get("b_" + k) or "").strip() for k in BK}
    bl.update(inv_no=nokey(bl["inv_no"]), inv_date=str(ss["b_inv_date"]), tax=ss["b_tax"], buyer_state=ss["b_state"], ship_same=ss["b_same"], sign=ss["b_sign"], who=ss["b_who"], office=ss.get("b_office") or main_office(), lrs=list(sel),
              lines=[{"lr_no": n, "date": fr[n].get("date"), **{k: str(ss.get(f"b_l{k}_{n}") or "").strip() for k in ("descr", "qty", "rate", "amount")}} for n in sel])
    rate, igst, amt, tax = pdfs.bill_calc(bl, cfg)
    st.markdown(f"#### બિલ કુલ: રૂા. {D(inr(amt))}" + (f"   ({'IGST' if igst else 'CGST+SGST'} 5% RCM: રૂા. {D(inr(tax))} - કુલમાં નથી)" if rate else ""))
    bad = "રસીદ પસંદ કરો." if not sel else "બિલ નં. નાખો." if not bl["inv_no"] else "પાર્ટીનું નામ નાખો." if not bl["buyer"] else \
        f"બિલ નં. {bl['inv_no']} પહેલેથી છે." if not ss.get("b_edit") and any(x["inv_no"] == bl["inv_no"] for x in all_bills()) else ""
    if bad:
        st.warning("⚠️ " + bad)
    else:
        pdf = bill_pdf(bl); w = "અપડેટ" if ss.get("b_edit") else "સેવ"
        a, b = st.columns(2)
        a.button(f"💾 {w} + 📄 બિલ PDF", type="primary", width='stretch', key='dfr1256', on_click=_defer_cb, args=('dfr1256',))
        _run_defer('dfr1256', b_save, (bl,), dl=(pdf, fname("Bill", bl["inv_no"].replace("/", "-"), bl["buyer"]) + ".pdf"))
        b.button(f"💾 {w} + 🖨️ પ્રિન્ટ", width='stretch', key='dfr1257', on_click=_defer_cb, args=('dfr1257',))
        _run_defer('dfr1257', b_save, (bl, True))
        if ss.pop("do_print", None) == "bill":
            print_button(pdf, "🖨️ બિલ પ્રિન્ટ કરો", auto=True)
        if ss.get("b_edit"):
            wa_buttons(bill_text(bl), [("પાર્ટીને", parties().get(pkey(bl["buyer"]), {}).get("mob"))])
        preview(pdf, "👁️ બિલનો પ્રિવ્યૂ")
    show("bill")


def bill_text(b):
    u = view_link("bill", b["inv_no"])
    return "\n".join([f"*{cfg('COMPANY_NAME')}*", f"બિલ નં.: {b['inv_no']}   તા.: {fmt_d(b['inv_date'])}", f"પાર્ટી: {b['buyer']}", f"રસીદ: {', '.join(b['lrs'])}",
                      f"કુલ: રૂા. {inr(sum(num(x['amount']) for x in b['lines']))}"] + ([f"બિલ જુઓ: {u}"] if u else []))


def period_pick(tag, dates, default_all=True):
    ds = [x for x in map(day, dates) if x]
    a, b = st.columns(2)
    d1 = a.date_input("ક્યારથી", value=min(ds + [today()]) if default_all else today().replace(day=1), format="DD-MM-YYYY", key=tag + "_1")
    d2 = b.date_input("ક્યાં સુધી", value=max(ds + [today()]), format="DD-MM-YYYY", key=tag + "_2")
    return str(d1), str(d2)


def page_bills():
    rows = bills()
    if not rows:
        st.info("હજી કોઈ બિલ સેવ થયું નથી."); return
    q = st.text_input("🔎 શોધો (બિલ નં., પાર્ટી, GSTIN, રસીદ, ટ્રક)", key="sb_q"); d1, d2 = period_pick("sb", [r.get("inv_date") for r in rows])
    sh = [b for b in rows if d1 <= b.get("inv_date", "") <= d2 and match(q, " ".join([b["inv_no"], b["buyer"], b.get("buyer_gstin", ""), " ".join(b.get("lrs") or []), b.get("vehicle", "")]))]
    tot = [pdfs.bill_calc(b, cfg) for b in sh]
    st.write(f"**{D(len(sh))} બિલ  |  કુલ રૂા. {D(inr(sum(t[2] for t in tot)))}**")
    if not sh:
        return
    _bdf = pd.DataFrame([{"બિલ નં.": b["inv_no"], "તારીખ": fmt_d(b["inv_date"]), "પાર્ટી": b["buyer"], "GSTIN": b.get("buyer_gstin"), "રસીદ": ", ".join(b.get("lrs") or []), "રકમ": inr(t[2]), "RCM ટેક્ષ": inr(t[3]) if t[3] else ""}
                               for b, t in zip(sh, tot)])
    st.caption("👇 યાદીમાં કોઈ પણ બિલની લાઈન પર ક્લિક કરો, નીચે તેના ખોલો / સુધારો, PDF, પ્રિન્ટ બટન આવશે.")
    sel = act_table(_bdf, [{"e": (open_bill_edit, (b,)), "d": ("bill", b["inv_no"])} for b in sh], "sb", pick=True)
    if sel and sel != ss.get("_sb_l"):
        ss["sb_jump"] = ""
    ss["_sb_l"] = sel
    jn = st.text_input("અથવા બિલ નંબર લખો", key="sb_jump").strip().upper()
    if jn:
        hit = [i for i, x in enumerate(sh) if str(x.get("inv_no", "")).strip().upper() == jn]
        if not hit:
            st.caption("આ નંબરનું બિલ યાદીમાં નથી."); return
        pi = hit[0]
    elif sel and sel[0] < len(sh):
        pi = sel[0]
    else:
        st.info("ઉપર યાદીમાં બિલની લાઈન પર ક્લિક કરો (અથવા બિલ નંબર લખો)."); return
    b = sh[pi]
    st.markdown(f"**પસંદ કરેલું બિલ: {b['inv_no']} | {b['buyer']} | રૂા. {inr(tot[pi][2])}**")
    pdf = bill_pdf(b); x, y, z = st.columns(3)
    x.button("✏️ ખોલો / સુધારો", type="primary", width='stretch', on_click=lambda: (b_load(b), ss.update(page="bill")))
    y.download_button("📄 PDF", pdf, file_name=fname("Bill", b["inv_no"].replace("/", "-"), b["buyer"]) + ".pdf", mime="application/pdf", width='stretch')
    with z:
        print_button(pdf, "🖨️ પ્રિન્ટ")
    wa_buttons(bill_text(b), [("પાર્ટીને", parties().get(pkey(b["buyer"]), {}).get("mob"))])
    preview(pdf)


# ==================== ૭. પાર્ટી ====================
def pt_load():
    p = parties().get(ss.get("pt_pick"), {})
    for k in ("name", "mob", "gstin", "addr"):
        ss["pt_" + k] = p.get(k, "")
    ss["pt_tax"] = p.get("tax") if p.get("tax") in TAX else "NONE"


def pt_save():
    nm = re.sub(r"\s+", " ", ss["pt_name"]).strip(); nm = guj.to_guj(nm) if ss.get("auto_gu", True) else nm
    g = re.sub(r"\s+", "", ed(ss["pt_gstin"])).upper()
    if not nm:
        flash("pt", "error", "પાર્ટીનું નામ જરૂરી છે."); return
    if g and not GSTIN_RE.match(g):
        flash("pt", "error", f"GSTIN {g} બરાબર નથી (15 અક્ષર)."); return
    p = dict(parties()); old = p.pop(ss.get("pt_pick"), {}) if ss.get("pt_pick") != "__new__" else {}
    p[pkey(nm)] = {**old, "name": nm, "mob": ed(ss["pt_mob"]).strip(), "gstin": g, "addr": ss["pt_addr"].strip(), "tax": ss["pt_tax"], "state": g[:2] if g[:2] in STATES else old.get("state", "")}
    store.kv_set("parties", p); ss["pt_pick"] = pkey(nm); flash("pt", "success", f"'{nm}' સેવ થઈ. હવે રસીદ અને બિલમાં વિગત આપોઆપ આવશે.")


def page_party():
    st.caption("નામ, મોબાઈલ, GSTIN, સરનામું એક વાર નાખો. રસીદ કે બિલ સેવ કરતાં પણ પાર્ટી આપોઆપ ઉમેરાય છે.")
    p = parties(); q = st.text_input("🔎 પાર્ટી શોધો", key="ptq"); keys = sorted(k for k in p if match(q, p[k].get("name", "") + " " + p[k].get("gstin", "") + " " + p[k].get("mob", "")))
    if keys:
        act_table(pd.DataFrame([{"પાર્ટી": p[k].get("name"), "મોબાઈલ": p[k].get("mob") or "", "GSTIN": p[k].get("gstin") or "", "સરનામું": p[k].get("addr") or "", "બિલ GST": TAX.get(p[k].get("tax"), "")} for k in keys]), [{"e": (pt_edit, (k,)), "d": ("party", k)} for k in keys], "pt")
    opts = ["__new__"] + sorted(p)
    if ss.get("pt_pick") not in opts:
        ss["pt_pick"] = "__new__"
    if "pt_name" not in ss:
        pt_load()
    st.selectbox("નવી ઉમેરો અથવા જૂની સુધારો", opts, key="pt_pick", on_change=pt_load, format_func=lambda k: "➕ નવી પાર્ટી" if k == "__new__" else f"✏️ {p[k].get('name')}")
    with st.form("pt"):
        a, b = st.columns(2)
        a.text_input("પાર્ટીનું નામ", key="pt_name"); b.text_input("મોબાઈલ", key="pt_mob"); a.text_input("GSTIN", key="pt_gstin"); b.radio("બિલમાં GST", list(TAX), key="pt_tax", format_func=TAX.get, horizontal=True)
        st.text_area("સરનામું", key="pt_addr", height=70)
        st.form_submit_button("💾 પાર્ટી સેવ કરો", type="primary", width='stretch', on_click=pt_save)
    if ss["pt_pick"] != "__new__":
        st.button("🗑️ આ પાર્ટી કાઢો", on_click=del_cb, args=("party", ss["pt_pick"]))
    show("pt")


# ==================== ૮. રજીસ્ટર ====================
def rg_add():
    no = nokey(ss["rg_no"]); man = list(store.kv("register") or [])
    if not no or not (ss["rg_cnor"].strip() or ss["rg_cnee"].strip()):
        flash("rg", "error", "રસીદ નં. અને મોકલનાર કે લેનારનું નામ જરૂરી છે."); return
    old = next((r for r in man if r["lr_no"] == ss.get("rg_edit")), None) if ss.get("rg_edit") else None
    if any(r["lr_no"] == no for r in all_lrs()) or any(r["lr_no"] == no and r is not old for r in man):
        flash("rg", "error", f"રસીદ {no} રજીસ્ટરમાં પહેલેથી છે."); return
    g = guj.to_guj if ss.get("auto_gu", True) else str
    new = {"date": str(ss["rg_date"]), "lr_no": no, "consignor": g(ss["rg_cnor"].strip()), "consignee": g(ss["rg_cnee"].strip()), "frm": g(ss["rg_frm"].strip()), "to": g(ss["rg_to"].strip()), "truck": tnorm(ss["rg_truck"]), "office": my_office() or main_office()}
    if old:
        man[man.index(old)] = {**new, "office": old.get("office")}
    else:
        man.append(new)
    store.kv_set("register", man); flash("rg", "success", f"રસીદ {no} " + ("સુધરી ગઈ." if old else "રજીસ્ટરમાં ઉમેરાઈ.")); ss["rg_edit"] = None
    for k in ("no", "cnor", "cnee", "frm", "to", "truck"):
        ss["rg_" + k] = ""


def page_register():
    st.caption("સોફ્ટવેરમાં બનેલી રસીદ અહીં આપોઆપ આવે છે. હાથે લખેલી રસીદ નીચેના ફોર્મથી ઉમેરો.")
    with st.expander("✏️ રસીદ સુધારો" if ss.get("rg_edit") else "➕ હાથે બનેલી રસીદ ઉમેરો", expanded=bool(ss.get("rg_edit"))), st.form("rg"):
        a, b = st.columns(2)
        ss.setdefault("rg_date", today()); a.date_input("તારીખ", key="rg_date", format="DD-MM-YYYY"); b.text_input("રસીદ નં.", key="rg_no")
        a.text_input("મોકલનાર", key="rg_cnor"); b.text_input("લેનાર", key="rg_cnee"); a.text_input("ક્યાંથી", key="rg_frm"); b.text_input("ગામ", key="rg_to"); a.text_input("ટ્રક નં.", key="rg_truck")
        st.form_submit_button("💾 સુધારો સેવ કરો" if ss.get("rg_edit") else "રજીસ્ટરમાં ઉમેરો", type="primary", width='stretch', on_click=rg_add)
    show("rg")
    have = {x["lr_no"] for x in all_lrs()}
    man = [r for r in store.kv("register") or [] if r["lr_no"] not in have and (not my_office() or r.get("office") == my_office())]
    rows = lrs() + [dict(r, _m=1) for r in man]
    d1, d2 = period_pick("rg", [r.get("date") for r in rows])
    rows = sorted([r for r in rows if d1 <= str(r.get("date")) <= d2], key=lambda r: (r.get("date", ""), r["lr_no"]))
    st.write(f"**{D(len(rows))} રસીદ**")
    act_table(pd.DataFrame([{"ક્રમ": i + 1, "તારીખ": fmt_d(r["date"]), "સમય": pdfs.tm(r.get("time")), "રસીદ નં.": r["lr_no"], "બુકીંગ": r.get("office") or "", "મોકલનાર": r.get("consignor"), "લેનાર": r.get("consignee"), "ક્યાંથી": r.get("frm"), "ગામ": r.get("to"), "ટ્રક નં.": truck_fmt(r.get("truck")),
                                "": "હાથે" if r.get("_m") else ""} for i, r in enumerate(rows)]), [{"e": (rg_open, (r,)), "d": ("reg", r["lr_no"])} if r.get("_m") else A_lr(r) for r in rows], "rg")
    sh = [("રજીસ્ટર", f"રસીદ રજીસ્ટર ({fmt_d(d1)} થી {fmt_d(d2)})", [("ક્રમ", 7, "c"), ("તારીખ", 13, "d"), ("સમય", 11, "c"), ("રસીદ નં.", 12, "c"), ("બુકીંગ", 13, "c"), ("મોકલનાર", 32, "l"), ("લેનાર", 32, "l"),
                       ("ક્યાંથી", 16, "l"), ("ગામ", 16, "l"), ("ટ્રક નં.", 17, "c")], [[i + 1, day(r["date"]) or r["date"], pdfs.tm(r.get("time")), r["lr_no"], r.get("office") or "", r.get("consignor"), r.get("consignee"), r.get("frm"), r.get("to"), truck_fmt(r.get("truck"))] for i, r in enumerate(rows)], False)]
    rp_buttons("રસીદ રજીસ્ટર", f"{fmt_d(d1)} થી {fmt_d(d2)}", sh, (), f"LR_Register_{fmt_d(d1)}_to_{fmt_d(d2)}", "rgx")


# ==================== ૯. રિપોર્ટ ====================
MN = "જાન્યુઆરી ફેબ્રુઆરી માર્ચ એપ્રિલ મે જૂન જુલાઈ ઓગસ્ટ સપ્ટેમ્બર ઓક્ટોબર નવેમ્બર ડિસેમ્બર".split()
DN = "સોમવાર મંગળવાર બુધવાર ગુરુવાર શુક્રવાર શનિવાર રવિવાર".split()


def mname(d):
    return f"{MN[d.month - 1]} {d.year}"


def rp_buttons(title, sub, sheets, metrics, fn, key):
    """એક જ માહિતીની PDF અને Excel."""
    a, b = st.columns(2)
    a.download_button("📄 PDF ડાઉનલોડ", rep.pdf(cfg, title, sub, sheets, metrics), file_name=fn + ".pdf", mime="application/pdf", type="primary", width='stretch', key=key + "_pdf")
    b.download_button("📥 Excel ડાઉનલોડ", excel.book(cfg, sheets), file_name=fn + ".xlsx", mime=XLSX, width='stretch', key=key + "_xl")


def rp_show(title, sub, sheets, metrics, fn, key):
    for c, (n, v) in zip(st.columns(len(metrics)), metrics):
        c.metric(n, v if isinstance(v, str) else "રૂા. " + inr(v))
    rp_buttons(title, sub, sheets, metrics, fn, key)
    for i, (nm, _t, cols, rows, tot) in enumerate(sheets):
        if len(sheets) > 1:
            st.markdown(f"**{nm}**")
        if not rows:
            st.info("આ સમયમાં કોઈ એન્ટ્રી નથી."); continue
        ks = [k for _h, _w, k in cols]; al = rows + ([rep._rk_total({"heads": [(h, w, {"m": "r"}.get(k, k)) for h, w, k in cols], "rows": rows})] if tot else [])
        st.dataframe(pd.DataFrame([[rep._rk_txt(v, {"m": "r"}.get(k, k)) for v, k in zip(r, ks)] for r in al], columns=[c[0] for c in cols]), hide_index=True, width='stretch', key=f"{key}_{i}")


def rp_period(tag):
    t = today(); fy0 = t.year if t.month >= 4 else t.year - 1
    mode = st.radio("કયા સમયનો રિપોર્ટ?", ["આ મહિનો", "મહિનો પસંદ કરો", "નાણાકીય વર્ષ", "મારી તારીખ"], horizontal=True, key=tag + "m")
    if mode == "આ મહિનો":
        d1, d2 = t.replace(day=1), t
    elif mode == "મહિનો પસંદ કરો":
        ms = [dt.date(t.year - (k > t.month - 1) - (max(0, k - t.month) // 12), (t.month - 1 - k) % 12 + 1, 1) for k in range(24)]
        d1 = st.selectbox("મહિનો", ms, format_func=mname, key=tag + "mm"); d2 = dt.date(d1.year + (d1.month == 12), d1.month % 12 + 1, 1) - dt.timedelta(days=1)
    elif mode == "નાણાકીય વર્ષ":
        y = st.selectbox("વર્ષ", [fy0 - k for k in range(5)], format_func=lambda y: f"{y}-{str(y + 1)[2:]}", key=tag + "y"); d1, d2 = dt.date(y, 4, 1), min(dt.date(y + 1, 3, 31), t)
    else:
        a, b = map(day, period_pick(tag, [], False)); d1, d2 = min(a, b), max(a, b)
    return d1, d2


def rp_book():
    """દરેક એન્ટ્રી: (પાર્ટી, તારીખ, રસીદ/બિલ, વિગત, રકમ, મળ્યા). બિલ બન્યું હોય તો બિલવાળી પાર્ટી, નહીં તો TO PAY = લેનાર, બાકી = મોકલનાર."""
    rows = lrs(); mine = {r["lr_no"]: r for r in rows}; ent, by = [], {}
    for b in all_bills():
        ls = [x for x in b.get("lines") or [] if x.get("lr_no") in mine]; amt = round(sum(num(x.get("amount")) for x in ls), 2)
        by.update({x["lr_no"]: (b["buyer"], num(x.get("amount"))) for x in ls})
        if ls:
            ent.append((b["buyer"], day(b.get("inv_date")) or today(), f"બિલ {b['inv_no']}", "રસીદ " + ", ".join(x["lr_no"] for x in ls), amt, 0.0))
    for r in rows:
        n, d = r["lr_no"], day(r.get("date")) or today(); who, due = by.get(n, (rp_payer(r), num(r.get("total")) if pdfs.charged(r) or pdfs.received(r) or num(r.get("advance")) else 0.0))
        if n not in by and due:
            ent.append((who, d, f"રસીદ {n}", " | ".join(x for x in (f"{r.get('frm') or ''} થી {r.get('to') or ''}", goods(r), truck_fmt(r.get("truck")) if r.get("truck") else "") if x), due, 0.0))
        got = pdfs.received(r) if r.get("ftype") == "PAID" else num(r.get("advance"))
        if got:
            ent.append((who, d, f"રસીદ {n}", "PAID મળેલ" if r.get("ftype") == "PAID" else "એડવાન્સ મળેલ", 0.0, got))
    return rows, ent, by


def rp_payer(r):
    return str(r.get("consignee" if r.get("ftype", "TOPAY") == "TOPAY" else "consignor") or r.get("consignor") or r.get("consignee") or "").strip()


RP_NOTE = "બિલ બન્યું હોય તો બિલવાળી પાર્ટી અને બિલની રકમ, નહીં તો TO PAY રસીદ લેનારની અને બાકીની મોકલનારની. મળ્યા = રસીદમાં લખેલ એડવાન્સ / PAID રકમ (પછીથી આવેલું પેમેન્ટ આ સોફ્ટવેરમાં લખાતું નથી)."


def rp_bills():
    d1, d2 = rp_period("rb"); per = f"{fmt_d(d1)} થી {fmt_d(d2)}"
    bs = sorted([b for b in bills() if str(d1) <= str(b.get("inv_date")) <= str(d2)], key=lambda b: (b["inv_date"], b["inv_no"]))
    ps = {pkey(b["buyer"]): b["buyer"] for b in bs}; w = st.selectbox("પાર્ટી", ["*"] + sorted(ps), key="rb_p", format_func=lambda k: "બધી પાર્ટી" if k == "*" else ps.get(k, k))
    bs = [b for b in bs if w in ("*", pkey(b["buyer"]))]; T, gp, gm = [], {}, {}
    for b in bs:
        rate, _i, amt, tax = pdfs.bill_calc(b, cfg); T.append([b["inv_no"], day(b["inv_date"]), b["buyer"], b.get("buyer_gstin") or "", ", ".join(b.get("lrs") or []), amt, tax if rate else None])
        for g, k in ((gp, pkey(b["buyer"])), (gm, day(b["inv_date"]).replace(day=1))):
            x = g.setdefault(k, [0, 0.0]); x[0] += 1; x[1] += amt
    H = [("બિલ", 10, "n"), ("રકમ રૂા.", 18, "m")]
    rp_show("બિલ રિપોર્ટ" + ("" if w == "*" else f" - {ps[w]}"), per, [("બિલ યાદી", f"બિલ રિપોર્ટ ({per})", [("બિલ નં.", 13, "c"), ("તારીખ", 13, "d"), ("પાર્ટી", 32, "l"), ("GSTIN", 19, "c"), ("રસીદ નં.", 24, "l"), ("રકમ રૂા.", 15, "m"), ("RCM ટેક્ષ રૂા.", 14, "m")], T, True),
            ("પાર્ટી પ્રમાણે", f"પાર્ટી પ્રમાણે બિલ ({per})", [("પાર્ટી", 40, "l")] + H, [[ps[k], v[0], round(v[1], 2)] for k, v in sorted(gp.items(), key=lambda x: -x[1][1])], True),
            ("મહિના પ્રમાણે", f"મહિના પ્રમાણે બિલ ({per})", [("મહિનો", 40, "l")] + H, [[mname(k), v[0], round(v[1], 2)] for k, v in sorted(gm.items())], True)], (("કુલ બિલ", str(len(T))), ("કુલ રકમ", round(sum(x[5] for x in T), 2))), f"Bill_Report_{fmt_d(d1)}_to_{fmt_d(d2)}", "rbx")
    if any(x[6] for x in T):
        st.caption("RCM ટેક્ષ પાર્ટી પોતે ભરે છે, એટલે બિલની રકમમાં ઉમેર્યો નથી.")


def rp_trucks():
    d1, d2 = rp_period("rt"); per = f"{fmt_d(d1)} થી {fmt_d(d2)}"; g = {}
    for r in lrs():
        if str(d1) <= str(r.get("date")) <= str(d2):
            g.setdefault(tnorm(r.get("truck")), []).append(r)
    T = [[truck_fmt(k) if k else "(ટ્રક નથી લખી)", len(v), sum(map(nangs, v)), sum(map(kgs, v)), ", ".join(uniq(r.get("to") for r in v)), round(sum(num(r.get("total")) for r in v), 2), round(sum(map(pdfs.received, v)), 2), round(sum(map(recover, v)), 2)] for k, v in sorted(g.items(), key=lambda x: (not x[0], x[0]))]
    rp_show("ટ્રક પ્રમાણે રિપોર્ટ", per, [("ટ્રક પ્રમાણે", f"ટ્રક પ્રમાણે રિપોર્ટ ({per})", [("ટ્રક નં.", 18, "c"), ("રસીદ", 9, "n"), ("નંગ", 9, "n"), ("વજન કિ.", 12, "n"), ("ગામ", 34, "l"), ("ટોટલ રૂા.", 15, "m"), ("PAID મળેલ રૂા.", 15, "m"), ("વસુલી રૂા.", 15, "m")], T, True)],
            (("ટ્રક", str(len([k for k in g if k]))), ("રસીદ", str(sum(x[1] for x in T))), ("વસુલી", round(sum(x[7] for x in T), 2))), f"Truck_wise_{fmt_d(d1)}_to_{fmt_d(d2)}", "rtx")
    st.caption("એક ટ્રકનો પૂરો રિપોર્ટ 'ટ્રક રિપોર્ટ' મેનુમાં PDF + Excel સાથે છે.")


def rp_ledger():
    role = st.radio("કોનું લેજર?", ["મોકલનાર", "લેનાર", "બધી પાર્ટી"], horizontal=True, key="rl_r"); rows, ent, by = rp_book(); ns = {}
    for r in rows:
        for x in ([r.get("consignor")] if role != "લેનાર" else []) + ([r.get("consignee")] if role != "મોકલનાર" else []) + ([by[r["lr_no"]][0]] if role == "બધી પાર્ટી" and r["lr_no"] in by else []):
            if str(x or "").strip():
                ns.setdefault(pkey(x), str(x).strip())
    if not ns:
        st.info("હજી કોઈ રસીદમાં પાર્ટી નથી."); return
    if ss.get("rl_p") not in ns:
        ss["rl_p"] = None
    pk = st.selectbox("પાર્ટી પસંદ કરો", sorted(ns, key=lambda k: ns[k]), index=None, key="rl_p", format_func=lambda k: ns.get(k, ""), placeholder="નામ લખીને શોધો"); d1, d2 = rp_period("rl")
    if not pk:
        return
    L = [e[1:] for e in ent if pkey(e[0]) == pk]
    for r in rows:      # જે રસીદનું ભાડું બીજી પાર્ટી આપશે: ફક્ત માહિતી
        who = by[r["lr_no"]][0] if r["lr_no"] in by else rp_payer(r)
        if pkey(who) != pk and pk in (pkey(r.get("consignor")), pkey(r.get("consignee"))):
            L.append((day(r.get("date")) or today(), f"રસીદ {r['lr_no']}", f"{r.get('frm') or ''} થી {r.get('to') or ''} | ભાડું {who} આપશે", 0.0, 0.0))
    L.sort(key=lambda e: (e[0], e[4] > 0, e[1])); bal = op = round(sum(e[3] - e[4] for e in L if e[0] < d1), 2); T = [["", "", "ઓપનીંગ બાકી", None, None, op]]
    for e in L:
        if d1 <= e[0] <= d2:
            bal = round(bal + e[3] - e[4], 2); T.append([e[0], e[1], e[2], e[3] or None, e[4] or None, bal])
    dr, cr = (round(sum(x[i] or 0 for x in T), 2) for i in (3, 4)); per = f"{fmt_d(d1)} થી {fmt_d(d2)}"
    T.append(["", "", "કુલ", dr, cr, bal])
    rp_show(f"લેજર - {ns[pk]}", per, [("લેજર", f"લેજર: {ns[pk]} ({per})", [("તારીખ", 13, "d"), ("રસીદ / બિલ", 15, "l"), ("વિગત", 48, "l"), ("રકમ રૂા.", 15, "m"), ("મળ્યા રૂા.", 15, "m"), ("બાકી રૂા.", 15, "m")], T, False)],
            (("ઓપનીંગ", op), ("રકમ", dr), ("મળ્યા", cr), ("બાકી", bal)), fname("Ledger", ns[pk], fmt_d(d2)), "rlx")
    st.caption(RP_NOTE)


def rp_due():
    _r, ent, _b = rp_book(); g = {}
    for e in ent:
        x = g.setdefault(pkey(e[0]), [e[0] or "(નામ નથી)", 0.0, 0.0]); x[1] += e[4]; x[2] += e[5]
    only = st.checkbox("ફક્ત જેની પાસે બાકી છે", value=True, key="rd_o"); T = sorted([[x[0], round(x[1], 2), round(x[2], 2), round(x[1] - x[2], 2)] for x in g.values() if not only or x[1] - x[2] > .5], key=lambda x: -x[3]); per = f"{fmt_d(today())} સુધી"
    rp_show("પાર્ટી બાકી", per, [("પાર્ટી બાકી", f"પાર્ટી પ્રમાણે બાકી ({per})", [("પાર્ટી", 42, "l"), ("કુલ રકમ રૂા.", 18, "m"), ("મળ્યા રૂા.", 18, "m"), ("બાકી રૂા.", 18, "m")], T, True)], (("પાર્ટી", str(len(T))), ("કુલ બાકી", round(sum(x[3] for x in T), 2))), f"Party_Baki_{fmt_d(today())}", "rdx")
    st.caption(RP_NOTE)


def page_report():
    R = {"📄 રસીદ રિપોર્ટ (દિવસ / મહિનો / ગામ / ઓફીસ)": rp_lr, "🧾 બિલ રિપોર્ટ": rp_bills, "🚛 ટ્રક પ્રમાણે": rp_trucks, "📗 મોકલનાર / લેનાર લેજર": rp_ledger, "👥 પાર્ટી પ્રમાણે બાકી": rp_due}
    if not BILL_ON:
        R.pop("🧾 બિલ રિપોર્ટ")
    R[st.selectbox("📑 કયો રિપોર્ટ જોઈએ?", list(R), key="rp_which")]()


def rp_lr():
    d1, d2 = rp_period("rp")
    rows = sorted([r for r in lrs() if str(d1) <= str(r.get("date")) <= str(d2)], key=lambda r: (r["date"], r["lr_no"]))
    tot = lambda rs: [len(rs), sum(map(nangs, rs)), sum(num(r.get("total")) for r in rs), sum(num(r.get("advance")) for r in rs), sum(map(pdfs.received, rs)), sum(map(pdfs.balance, rs)), sum(map(recover, rs))]
    T = tot(rows); st.caption(f"{fmt_d(d1)} થી {fmt_d(d2)}")
    for col, lab, v in zip(st.columns(4), ("કુલ રસીદ", "કુલ નંગ", "ટોટલ રૂા.", "વસુલી રૂા."), (T[0], f"{T[1]:g}", inr(T[2], False), inr(T[6], False))):
        col.metric(lab, D(v))
    if not rows:
        st.info("આ સમયમાં કોઈ રસીદ નથી."); return

    def group(kf):
        g = {}
        for r in rows:
            g.setdefault(kf(r), []).append(r)
        return g
    days = sorted(group(lambda r: day(r["date"])).items()); mons = sorted(group(lambda r: day(r["date"]).replace(day=1)).items()); vil = sorted(group(lambda r: r.get("to") or "-").items(), key=lambda x: -len(x[1])); ofg = sorted(group(lambda r: r.get("office") or "-").items())
    H = ["રસીદ", "નંગ", "ટોટલ રૂા.", "એડવાન્સ", "PAID મળેલ", "બાકી રૂા.", "વસુલી રૂા."]
    line = lambda rs: dict(zip(H, [(f"{v:g}" if i < 2 else inr(v)) for i, v in enumerate(tot(rs))]))
    for tab, data in zip(st.tabs(["📅 દિવસ પ્રમાણે", "🗓️ મહિના પ્રમાણે", "📍 ગામ પ્રમાણે", "🏢 ઓફીસ પ્રમાણે", "📄 રસીદ યાદી"]),
                         ([{"તારીખ": fmt_d(k), "વાર": DN[k.weekday()], **line(v)} for k, v in days], [{"મહિનો": mname(k), **line(v)} for k, v in mons], [{"ગામ": k, **line(v)} for k, v in vil], [{"બુકીંગ ઓફીસ": k, **line(v)} for k, v in ofg], None)):
        if data is not None:
            tab.dataframe(pd.DataFrame(data), hide_index=True, width='stretch')
        else:
            act_table(lr_table(rows), map(A_lr, rows), "rp", tab)
    per = f"({fmt_d(d1)} થી {fmt_d(d2)})"; hc = [("રસીદ", 9, "n"), ("નંગ", 9, "n"), ("ટોટલ રૂા.", 15, "m"), ("એડવાન્સ રૂા.", 15, "m"), ("PAID મળેલ રૂા.", 15, "m"), ("બાકી રૂા.", 15, "m"), ("વસુલી રૂા.", 15, "m")]
    sh = [("દિવસ પ્રમાણે", "દિવસ પ્રમાણે રિપોર્ટ " + per, [("તારીખ", 13, "d"), ("વાર", 13, "l")] + hc, [[k, DN[k.weekday()]] + tot(v) for k, v in days], True),
                         ("મહિના પ્રમાણે", "મહિના પ્રમાણે રિપોર્ટ " + per, [("મહિનો", 20, "l")] + hc, [[mname(k)] + tot(v) for k, v in mons], True),
                         ("ગામ પ્રમાણે", "ગામ પ્રમાણે રિપોર્ટ " + per, [("ગામ", 20, "l")] + hc, [[k] + tot(v) for k, v in vil], True),
                         ("ઓફીસ પ્રમાણે", "બુકીંગ ઓફીસ પ્રમાણે રિપોર્ટ " + per, [("બુકીંગ ઓફીસ", 20, "l")] + hc, [[k] + tot(v) for k, v in ofg], True),
                         ("રસીદ યાદી", "રસીદ વિગત " + per, [("રસીદ નં.", 11, "c"), ("તારીખ", 13, "d"), ("સમય", 11, "c"), ("બુકીંગ", 13, "c"), ("મોકલનાર", 28, "l"), ("લેનાર", 28, "l"), ("ક્યાંથી", 14, "l"), ("ગામ", 15, "l"), ("ટ્રક નં.", 16, "c"), ("માલ", 24, "l"), ("નંગ", 8, "n"),
                          ("વજન કિ.", 10, "n"), ("ભાડું", 9, "c"), ("ટોટલ રૂા.", 13, "m"), ("એડવાન્સ રૂા.", 13, "m"), ("PAID મળેલ રૂા.", 13, "m"), ("બાકી રૂા.", 13, "m"), ("વસુલી રૂા.", 13, "m")],
                          [[r["lr_no"], day(r["date"]), pdfs.tm(r.get("time")), r.get("office") or "", r.get("consignor"), r.get("consignee"), r.get("frm"), r.get("to"), truck_fmt(r.get("truck")), goods(r), nangs(r), kgs(r), pdfs.FT_SHORT.get(r.get("ftype"), "")] + tot([r])[2:] for r in rows], True)]
    rp_buttons("રસીદ રિપોર્ટ", f"{fmt_d(d1)} થી {fmt_d(d2)}", sh, (("કુલ રસીદ", str(T[0])), ("કુલ નંગ", f"{T[1]:g}"), ("ટોટલ", round(T[2], 2)), ("વસુલી", round(T[6], 2))), f"LR_Report_{fmt_d(d1)}_to_{fmt_d(d2)}", "rpx")


# ==================== ૧૦. કંપની વિગત ====================
def prep_png(data, ink=None, max_w=700):
    """સહી / સિક્કા / લોગોના ફોટાનું સફેદ background કાઢીને transparent PNG."""
    from PIL import Image, ImageFilter, ImageOps
    import numpy as np
    im = ImageOps.exif_transpose(Image.open(io.BytesIO(data))); im.thumbnail((1100, 1100))
    if im.mode in ("RGBA", "LA", "P") and im.convert("RGBA").getchannel("A").getextrema()[0] < 250:
        out = im.convert("RGBA")
    else:
        a = np.asarray(im.convert("RGB")).astype(np.float32); g = a.mean(axis=2)
        bg = np.asarray(Image.fromarray(g.astype(np.uint8)).filter(ImageFilter.MaxFilter(23)).filter(ImageFilter.GaussianBlur(18))).astype(np.float32)
        al = np.clip((np.clip(bg - g, 0, 255) - 30) / 50, 0, 1) ** 0.7; s = al > 0.8
        col = tuple(ink) if ink else tuple(int(v) for v in (np.median(a[s], axis=0) if s.sum() > 50 else (0, 0, 0)))
        out = Image.new("RGBA", im.size, col + (0,)); out.putalpha(Image.fromarray((al * 255).astype(np.uint8)))
    bx = out.getchannel("A").point(lambda v: 255 if v > 20 else 0).getbbox()
    out = out.crop(bx) if bx else out; out.thumbnail((max_w, max_w)); b = io.BytesIO(); out.save(b, "PNG")
    return b.getvalue()


def page_company():
    st.caption("આ વિગત રસીદ, મેમો અને બિલ પર છપાય છે. બદલીને 'સેવ' દબાવો.")
    G = [("રસીદ (LR)", [("COMPANY_NAME", "કંપનીનું નામ", 0), ("TOP_LINE", "નામની ઉપરની લીટી", 0), ("LR_ADDRESS", "સરનામું (H.O.)", 0), ("LR_PHONE", "ફોન", 0), ("JURIS", "Jurisdiction લીટી", 0),
                         ("SIDE", "ડાબી પટ્ટી: દરેક લીટીમાં ગામ : ફોન નંબર", 1), ("LR_NOTE", "માલની વિગત નીચેની લીટી", 0), ("OFFICES", "બુકીંગ ઓફીસ (અલ્પવિરામથી, પહેલી = મુખ્ય)", 0), ("RASID_CHARGE", "રસીદ ચાર્જ રૂા.", 0),
                         ("LR_START", "પહેલો રસીદ નંબર", 0), ("LR_COPIES", "કોપીનાં નામ (અલ્પવિરામથી)", 0)]),
         ("મેમો", [("MEMO_TITLE", "મેમોનું શીર્ષક", 0), ("MEMO_ADDRESS", "મેમોનું સરનામું", 0), ("MEMO_BAND", "પટ્ટીનું લખાણ", 0), ("MEMO_LEFT", "ડાબી બાજુ બ્રાન્ચ (ગામ : નંબર)", 1), ("MEMO_RIGHT", "જમણી બાજુ બ્રાન્ચ (ગામ : નંબર)", 1), ("MEMO_START", "પહેલો મેમો નંબર", 0)]),
         ("યાદીઓ", [("FROM_DEFAULT", "ક્યાંથી (કાયમી)", 0), ("PLACES", "ગામની યાદી (અલ્પવિરામથી)", 1), ("GOODS", "માલની યાદી (અલ્પવિરામથી)", 1)]),
         ("બિલ અને બેંક", [("GSTIN", "GSTIN", 0), ("BILL_PREFIX", "બિલ નંબર આગળ (જેમ કે JH/)", 0), ("BILL_START", "પહેલો બિલ નંબર", 0), ("BILL_COPIES", "બિલની કોપી (અલ્પવિરામથી, ખાલી = 1)", 0), ("BANK_HOLDER", "ખાતાધારક", 0), ("BANK_NAME", "બેંક", 0),
                         ("BANK_AC", "ખાતા નં.", 0), ("BANK_BRANCH", "શાખા", 0), ("BANK_IFSC", "IFSC", 0)]),
         ("ઓનલાઈન / WhatsApp", [("APP_URL", "App ની ઓનલાઈન લિંક (QR સ્કેનથી રસીદ ખોલવા), જેમ કે https://xxxx.streamlit.app", 0), ("WA_TO", "WhatsApp નંબર (API થી જાતે મોકલવા)", 0)])]
    if not BILL_ON:
        G = [g for g in G if g[0] != "બિલ અને બેંક"]
    with st.form("company"):
        vals = {}
        for tab, (_, fs) in zip(st.tabs([g[0] for g in G]), G):
            for k, lab, area in fs:
                vals[k] = tab.text_area(lab, value=cfg(k), key="cfg_" + k, height=150) if area else tab.text_input(lab, value=cfg(k), key="cfg_" + k)
        dg = st.radio("છાપવાના આંકડા", ["gu", "en"], index=0 if cfg("DIGITS") != "en" else 1, horizontal=True, format_func={"gu": "ગુજરાતી (૧૨૩)", "en": "English (123)"}.get)
        lc = st.radio("રસીદ અને બિલનો રંગ", ["black", "pink"], index=1 if cfg("LR_COLOR") == "pink" else 0, horizontal=True, format_func={"black": "કાળો (નવું ફોર્મેટ)", "pink": "ગુલાબી"}.get)
        a, b, c = st.columns(3)
        ups = {"logo": (a.file_uploader("લોગો", type=["png", "jpg", "jpeg"]), pdfs.LOGO, (20, 20, 20)), "sign": (b.file_uploader("ડિજીટલ સહી", type=["png", "jpg", "jpeg"]), pdfs.SIGN, (20, 50, 200)),
               "stamp": (c.file_uploader("સિક્કો (બિલ પર)", type=["png", "jpg", "jpeg"]), pdfs.STAMP, (88, 60, 185))}
        if st.form_submit_button("💾 સેવ કરો", type="primary", width='stretch'):
            try:
                store.kv_set("settings", {**store.kv("settings"), **{k: v.strip() for k, v in vals.items()}, "DIGITS": dg, "LR_COLOR": lc})
                for k, (f, path, ink) in ups.items():
                    if f is not None:
                        png = prep_png(f.getvalue(), ink); store.kv_set("img_" + k, {"b": base64.b64encode(png).decode()})
                        with open(path, "wb") as h:
                            h.write(png)
                st.success("સેવ થઈ ગયું. હવેથી PDF માં આ વિગત આવશે.")
            except Exception as e:
                st.error(f"સેવ થયું નથી: {e}")
    for col, (nm, p) in zip(st.columns(3), (("લોગો", pdfs.LOGO), ("સહી", pdfs.SIGN), ("સિક્કો", pdfs.STAMP))):
        if os.path.exists(p):
            col.image(p, width=100, caption=nm)


def page_password():
    me = my_office() or main_office()
    st.markdown(f"#### {me} નો પાસવર્ડ બદલો")
    with st.form("pw", clear_on_submit=True):
        o = st.text_input("જૂનો પાસવર્ડ", type="password"); a = st.text_input("નવો પાસવર્ડ", type="password"); b = st.text_input("નવો પાસવર્ડ ફરીથી", type="password")
        if st.form_submit_button("💾 પાસવર્ડ બદલો", type="primary", width='stretch'):
            if not pw_check(o, pw_stored(me)):
                st.error("જૂનો પાસવર્ડ ખોટો છે.")
            elif len(a) < 4 or a != b:
                st.error("નવો પાસવર્ડ ઓછામાં ઓછા 4 અક્ષરનો અને બંને વાર સરખો હોવો જોઈએ.")
            else:
                store.put("K:" + pw_name(me), {"h": pw_hash(a)}); st.success("પાસવર્ડ બદલાઈ ગયો.")
    if not my_office():
        for of in sub_offices():
            has = bool(pw_stored(of))
            st.markdown(f"#### {of} નું લોગીન " + ("✅ ચાલુ છે" if has else "- હજી બન્યું નથી"))
            st.caption(f"{of} વાળા લોગીન વખતે '{of}' પસંદ કરીને આ પાસવર્ડ નાખે. તેમને ફક્ત {of} થી બુક થયેલ રસીદ દેખાશે; {me} ને બધું દેખાશે.")
            with st.form("pw_" + of, clear_on_submit=True):
                a = st.text_input(f"{of} નો {'નવો ' if has else ''}પાસવર્ડ", type="password"); b = st.text_input("ફરીથી", type="password")
                if st.form_submit_button("💾 પાસવર્ડ " + ("બદલો" if has else "બનાવો"), width='stretch'):
                    if len(a) < 4 or a != b:
                        st.error("પાસવર્ડ ઓછામાં ઓછા 4 અક્ષરનો અને બંને વાર સરખો હોવો જોઈએ.")
                    elif pw_check(a, pw_stored()):
                        st.error(f"{me} ના પાસવર્ડથી અલગ પાસવર્ડ રાખો, નહીં તો {of} વાળા {me} થી પણ ખોલી શકશે.")
                    else:
                        store.put("K:" + pw_name(of), {"h": pw_hash(a)}); st.success(f"{of} નો પાસવર્ડ સેવ થયો.")
    if st.button("🚪 Logout", width='stretch'):
        for k in list(ss.keys()):
            del ss[k]
        st.rerun()


# ==================== મેનુ ====================
def _bk_rows():
    """store ni badhi rows (password sivay): [(key, data_json, updated)]."""
    if store._sb():
        out, off = [], 0
        while True:
            j = store._req("GET", {"select": "lr_no,data,updated", "order": "lr_no.asc", "limit": 1000, "offset": off}).json()
            out += [(x["lr_no"], x["data"], x.get("updated") or "") for x in j]
            if len(j) < 1000:
                break
            off += 1000
    else:
        c = store._db(); out = c.execute("select lr_no,data,updated from store").fetchall(); c.close()
    return [r for r in out if r[0] != "K:password"]


def page_backup():
    st.subheader("💾 ડેટા બેકઅપ / રિસ્ટોર")
    st.caption("અઠવાડિયામાં ઓછામાં ઓછું એક વાર બેકઅપ ડાઉનલોડ કરીને મોબાઇલ / કમ્પ્યુટર / Google Drive માં રાખો. 🔒 પાસવર્ડ બેકઅપ ફાઈલમાં જતો નથી.")
    st.markdown("#### 1️⃣ બેકઅપ ડાઉનલોડ")
    if st.button("📦 બેકઅપ તૈયાર કરો", type="primary", key="bk_make"):
        try:
            with st.spinner("બધો ડેટા ભેગો થાય છે..."):
                rows = _bk_rows()
                made = dt.datetime.now().isoformat(timespec="seconds")
                bk = {"app": "VoiceLR-JH", "made": made, "version": 1, "rows": [{"lr_no": k, "data": d, "updated": u} for k, d, u in rows]}
                st.session_state["_bk"] = (json.dumps(bk, ensure_ascii=False).encode("utf-8"), made,
                                           sum(1 for k, _, _ in rows if k.startswith("L:")), sum(1 for k, _, _ in rows if k.startswith("B:")))
        except Exception as e:
            st.error(f"બેકઅપ બન્યો નહીં: {e}")
    if st.session_state.get("_bk"):
        js, made, nl, nb = st.session_state["_bk"]
        st.success(f"બેકઅપ તૈયાર ({made[:16].replace('T', ' ')}): {nl} રસીદ, {nb} બિલ.")
        st.download_button("⬇️ પૂરો બેકઅપ (.json)", js, f"JH_Backup_{made[:16].replace(':', '-').replace('T', '_')}.json", "application/json",
                           use_container_width=True, key="bk_dl_json")
    st.divider()
    st.markdown("#### 2️⃣ બેકઅપમાંથી ડેટા પાછો લાવો (રિસ્ટોર)")
    st.caption("પહેલાં લીધેલી .json બેકઅપ ફાઈલ પસંદ કરો. ફાઈલની રસીદ / બિલ પાછા આવશે. અત્યારે જે ડેટા છે અને ફાઈલમાં નથી તે ભૂંસાશે નહીં.")
    up = st.file_uploader("બેકઅપ ફાઈલ (.json)", type=["json"], key="bk_up")
    if up is not None:
        try:
            bk = json.loads(up.getvalue().decode("utf-8"))
            assert isinstance(bk, dict) and isinstance(bk.get("rows"), list)
        except Exception:
            st.error("આ સાચી બેકઅપ ફાઈલ નથી.")
            return
        rows = [x for x in bk["rows"] if x.get("lr_no") and x["lr_no"] != "K:password"]
        st.info(f"ફાઈલ: {str(bk.get('made', ''))[:16].replace('T', ' ')} – {sum(1 for x in rows if x['lr_no'].startswith('L:'))} રસીદ, {sum(1 for x in rows if x['lr_no'].startswith('B:'))} બિલ.")
        ok = st.checkbox("હા, આ બેકઅપનો ડેટા સોફ્ટવેરમાં પાછો નાખવો છે", key="bk_ok")
        if st.button("♻️ રિસ્ટોર કરો", type="primary", disabled=not ok, key="bk_restore"):
            try:
                items = []
                for x in rows:
                    try:
                        items.append((x["lr_no"], json.loads(x["data"])))
                    except Exception:
                        pass
                for i in range(0, len(items), 500):
                    store.put_many(items[i:i + 500])
                st.cache_data.clear()
                st.success(f"✅ {len(items)} વસ્તુ પાછી આવી ગઈ. 'સેવ રસીદ' / 'સેવ બિલ' માં જુઓ.")
            except Exception as e:
                st.error(f"રિસ્ટોર થયો નહીં: {e}")


# ==================== તરત કાઢો + પાછું લાવો + દરેક લાઈનમાં સુધારો / કાઢો ====================
HAS_BTN = hasattr(st.column_config, "ButtonColumn")
CLICK = "👉 દરેક લાઈનના છેડે ✏️ સુધારો અને 🗑️ કાઢો છે (મોબાઈલમાં યાદી બાજુમાં ખસેડો)." if HAS_BTN else "👆 લાઈન પર ક્લિક કરો, નીચે સુધારો અને કાઢો આવશે."


def _d_keep(ops, key):
    x = store.raw(key)
    if x is None:
        raise ValueError("આ એન્ટ્રી હવે યાદીમાં નથી")
    ops.append((key, x)); return json.loads(x[0])


def _d_edit(ops, key, **ch):
    d = _d_keep(ops, key); d.update(ch); store.put(key, d)


def _d_doc(ops, kind, no):
    """આખો મેમો (M) / બિલ (B) કાઢો; તેની રસીદ રહે છે."""
    f = {"M": ("memo_no", "memo_date", "truck", "driver", "driver_mob"), "B": ("bill_no",)}[kind]; n = 0
    for x in all_lrs(True):
        if x.get(f[0]) == no:
            _d_edit(ops, "L:" + x["lr_no"], **dict.fromkeys(f, "")); n += 1
    _d_keep(ops, f"{kind}:{no}"); store.delete(f"{kind}:{no}")
    return n


def _d_lr(ops, no):
    x = next((x for x in lrs(True) if x["lr_no"] == no), None)
    if not x:
        raise ValueError("આ રસીદ હવે યાદીમાં નથી")
    ms = [m for m in store.all_rows("M:", True) if no in (m.get("lrs") or [])]; bs = [b for b in all_bills(True) if no in (b.get("lrs") or [])]
    if my_office() and (ms or any(b.get("office") != my_office() for b in bs)):
        raise ValueError(f"આ રસીદ {main_office()}ના મેમો / બિલમાં છે, એટલે ત્યાંથી જ નીકળશે")
    _d_keep(ops, "L:" + no); more = ""; by = {r["lr_no"]: r for r in all_lrs()}
    for m in ms:
        left = [n for n in m["lrs"] if n != no]
        if left:
            _d_edit(ops, "M:" + m["no"], lrs=left); more += f" મેમો {m['no']} માંથી પણ નીકળી."
        else:
            _d_doc(ops, "M", m["no"]); more += f" તેનો મેમો {m['no']} પણ નીકળ્યો."
        if ss.get("m_edit") == m["no"]:
            m_load(); ss["m_goto"] = "__new__"
    for b in bs:
        left = [n for n in b["lrs"] if n != no]
        if left:
            was, now = ([by[n] for n in q if n in by] for q in (b["lrs"], left)); ch = {"lrs": left, "lines": [y for y in b.get("lines") or [] if y.get("lr_no") != no]}
            for k, f in (("vehicle", lambda q: ", ".join(uniq(truck_fmt(r.get("truck")) for r in q))), ("dest", lambda q: ", ".join(uniq(r.get("to") for r in q)))):
                if str(b.get(k) or "") == f(was):      # હાથે બદલેલું ન અડો
                    ch[k] = f(now)
            _d_edit(ops, "B:" + b["inv_no"], **ch); more += f" બિલ {b['inv_no']} હવે બાકીની રસીદનું છે."
        else:
            _d_doc(ops, "B", b["inv_no"]); more += f" તેનું બિલ {b['inv_no']} પણ નીકળ્યું."
        if ss.get("b_edit") == b["inv_no"]:
            b_load()
    store.delete("L:" + no)
    if ss.get("edit_lr") == no:
        new_lr_cb()
    return f"રસીદ {no} નીકળી ગઈ." + more


def _d_undo(ops):
    for o in reversed(ops):
        o() if callable(o) else store.put_raw(*o)


def del_cb(kind, no):
    """એક ક્લિક = તરત કાઢો. એ જ પેજ પર 'પાછું લાવો' મળે છે."""
    ops = []
    try:
        if kind == "lr":
            msg = _d_lr(ops, no)
        elif kind == "bill":
            if no not in [b["inv_no"] for b in bills(True)]:
                raise ValueError("આ બિલ હવે યાદીમાં નથી")
            _d_doc(ops, "B", no); msg = f"બિલ {no} નીકળી ગયું. તેની રસીદ સેવ છે."
            if ss.get("b_edit") == no:
                b_load()
        elif kind == "memo":
            if my_office():
                raise ValueError("મેમો ફક્ત મુખ્ય ઓફીસ કાઢી શકે")
            n = _d_doc(ops, "M", no); msg = f"મેમો {no} નીકળી ગયો. તેની {n} રસીદ ફરી ટ્રકમાં બાકી છે."
            m_load(); ss["m_goto"] = "__new__"
        elif kind == "party":
            store.kv.clear(); p = dict(parties()); rec = p.pop(no); store.kv_set("parties", p); msg = f"પાર્ટી '{rec.get('name')}' નીકળી ગઈ."
            def back():
                store.kv.clear(); store.kv_set("parties", {no: rec, **parties()})
            ops.append(back)
            if ss.get("pt_pick") == no:
                ss["pt_pick"] = "__new__"; pt_load()
        else:
            store.kv.clear(); m = list(store.kv("register") or []); i = next((i for i, x in enumerate(m) if x["lr_no"] == no and (not my_office() or x.get("office") == my_office())), -1)
            if i < 0:
                raise ValueError("આ એન્ટ્રી હવે રજીસ્ટરમાં નથી")
            rec = m.pop(i); store.kv_set("register", m); ss["rg_edit"] = None; msg = f"રસીદ {no} રજીસ્ટરમાંથી નીકળી."
            def back():
                store.kv.clear(); q = list(store.kv("register") or []); q.insert(i, rec); store.kv_set("register", q)
            ops.append(back)
    except Exception as e:
        try:
            _d_undo(ops)
        except Exception:
            pass
        flash("del", "error", f"નીકળ્યું નથી: {e}."); return
    ss["undo"] = {"ops": ops, "msg": msg, "page": ss.get("page"), "lr": no if kind == "lr" else ""}; ss["_tg"] = ss.get("_tg", 0) + 1; ss["sv_jump"] = ss["sb_jump"] = ""


def undo_cb():
    u = ss.pop("undo", None)
    if not u:
        return
    try:
        if u["lr"] and store.raw("L:" + u["lr"]):
            raise ValueError(f"રસીદ નં. {u['lr']} ફરી બની ગઈ છે")
        _d_undo(u["ops"]); flash("del", "success", "પાછું આવી ગયું.")
    except Exception as e:
        ss["undo"] = u; flash("del", "error", f"પાછું આવ્યું નથી: {e}.")
    ss["_tg"] = ss.get("_tg", 0) + 1


def del_msg():
    show("del"); u = ss.get("undo")
    if u and u["page"] != ss.get("page"):
        ss.pop("undo"); u = None
    if u:
        a, b = st.columns([3, 1]); a.success("🗑️ " + u["msg"]); b.button("↩️ પાછું લાવો", key="undo_btn", width='stretch', on_click=undo_cb)


def _t_cb(ck, acts, w):
    c = ss.get(ck); x = acts[c["row"]].get(w) if c and c["row"] < len(acts) else None
    if x:
        x[0](*x[1]) if w == "e" else del_cb(*x)


def act_table(df, acts, key, box=None, pick=False):
    """યાદી + દરેક લાઈનના છેડે સુધારો / કાઢો. acts[i] = {"e": (function, args), "d": (kind, no)}. pick=True: ક્લિક કરેલી લાઈન પરત આપે."""
    box = box or st; acts = [a or {} for a in acts]; key = f"{key}_{hashlib.md5(df.to_csv(index=False).encode()).hexdigest()[:12]}_{ss.get('_tg', 0)}"; cc = {}
    if HAS_BTN:
        df = df.copy()
        for w, h, lab in (("e", "સુધારો", "✏️ સુધારો"), ("d", "કાઢો", "🗑️ કાઢો")):
            if any(a.get(w) for a in acts):
                df[h] = [lab if a.get(w) else None for a in acts]
                cc[h] = st.column_config.ButtonColumn(h, width=100, type="secondary", key=f"{w}_{key}", on_click=_t_cb, args=(f"{w}_{key}", acts, w))
        if not pick:
            box.dataframe(df, hide_index=True, width='stretch', column_config=cc, key=key); box.caption(CLICK); return []
    try:
        ev = box.dataframe(df, hide_index=True, width='stretch', on_select="rerun", selection_mode="single-row", key=key, column_config=cc); sel = list(ev.selection.rows) if ev is not None else []
    except TypeError:
        box.dataframe(df, hide_index=True, width='stretch'); sel = []
    box.caption(CLICK)
    if not HAS_BTN and sel and sel[0] < len(acts):
        a, b = box.columns(2); x = acts[sel[0]]
        if x.get("e"):
            a.button("✏️ સુધારો", key="re_" + key, on_click=x["e"][0], args=x["e"][1])
        if x.get("d"):
            b.button("🗑️ કાઢો", key="rd_" + key, on_click=del_cb, args=x["d"])
    return sel


def A_lr(r):
    return {"e": (edit_cb, (r,)), "d": ("lr", r["lr_no"])}


def open_bill_edit(b):
    b_load(b); ss["page"] = "bill"


def open_memo(no):
    ss["page"] = "memo"; m_load(no); ss["m_goto"] = no


def pt_edit(k):
    ss["pt_pick"] = k; pt_load(); flash("del", "info", f"✏️ '{ss['pt_name']}' નીચે ફોર્મમાં ખુલી છે. સુધારીને સેવ કરો.")


def rg_open(r):
    ss["rg_edit"] = r["lr_no"]; ss["rg_date"] = day(r.get("date")) or today()
    for k, f in (("no", "lr_no"), ("cnor", "consignor"), ("cnee", "consignee"), ("frm", "frm"), ("to", "to"), ("truck", "truck")):
        ss["rg_" + k] = str(r.get(f) or "")


PAGES = {"new": ("📝 નવી રસીદ", page_new), "saved": ("📂 સેવ રસીદ", page_saved), "memo": ("🚛 મેમો", page_memo), "truck": ("🔎 ટ્રક રિપોર્ટ", page_truck), "bill": ("🧾 બિલ", page_bill), "bills": ("🗂️ સેવ બિલ", page_bills),
         "party": ("🏢 પાર્ટી", page_party), "register": ("📒 રજીસ્ટર", page_register), "report": ("📊 રિપોર્ટ", page_report), "company": ("⚙️ કંપની વિગત", page_company), "backup": ("💾 બેકઅપ", page_backup), "password": ("🔐 પાસવર્ડ", page_password)}
if not BILL_ON:
    PAGES.pop("bill"); PAGES.pop("bills")
if my_office():      # મેમો, કંપની વિગત અને બેકઅપ ફક્ત સીટી ઓફીસ
    PAGES.pop("memo"); PAGES.pop("company"); PAGES.pop("backup")
if ss.get("page") not in PAGES:
    ss["page"] = "new"


def menu_cb():
    """મેનુમાંથી પેજ ખોલો એટલે હંમેશાં નવું ફોર્મ (જૂની રસીદ / મેમો / બિલ ખુલ્લું ન રહે)."""
    p = ss.get("page")
    if p == "new":
        ss.pop("last_saved", None)
        if ss.get("edit_lr"):
            new_lr_cb()
    elif p == "memo" and ss.get("m_edit"):
        m_new_cb()
    elif p == "bill" and ss.get("b_edit"):
        b_load()


st.markdown(f"<h2 style='color:#9E175C;margin:0;padding:0'>🚚 {cfg('COMPANY_NAME')}</h2>", unsafe_allow_html=True)
if sub_offices():
    st.caption(f"👤 {my_office() or main_office()}")
st.title("🎤 बोलकर या फॉर्म भरकर LR बनाएं")
with st.expander("📲 Mobile par icon banayein – baar baar WhatsApp mein link na dhoondhein"):
    st.markdown(
        "Ek baar ye kar lein, phir mobile ki screen par software ka **icon** ban jayega. Us par tap karte hi software seedha khulega.\n\n"
        "**Android (Chrome):**\n"
        "1. Ye software **Chrome** mein kholein (WhatsApp ke andar khula ho to upar ⋮ dabakar **Open in Chrome** chunein).\n"
        "2. Chrome mein upar daayein **⋮ (teen dot)** dabayein.\n"
        "3. **Add to Home screen** (ya *Home screen par jodein*) dabayein, naam rakhein, phir **Add**.\n\n"
        "**iPhone (Safari):**\n"
        "1. Ye software **Safari** mein kholein.\n"
        "2. Neeche **Share ⬆️** button dabayein.\n"
        "3. **Add to Home Screen** chunkar **Add** dabayein.\n\n"
        "💡 Computer par: Chrome mein upar address bar ke paas ⭐ dabakar bookmark kar lein, ya ⋮ → *Cast, save and share* → **Install page as app**."
    )
page = st.radio("મેનુ", list(PAGES), key="page", on_change=menu_cb, horizontal=True, label_visibility="collapsed", format_func=lambda k: PAGES[k][0])
if page not in ("new", "bill", "company", "backup", "password", "memo"):      # યાદીવાળા પેજ પહોળા
    st.markdown("<style>[data-testid='stMainBlockContainer'], .block-container {max-width: 1500px !important;}</style>", unsafe_allow_html=True)
if page != "register":
    ss["rg_edit"] = None
del_msg()
try:
    PAGES[page][1]()
except Exception as e:
    if type(e).__name__ in ("StopException", "RerunException"):
        raise
    st.error(f"ભૂલ આવી: {e}. ઇન્ટરનેટ તપાસીને પેજ ફરી ખોલો.")
    if S.get("DEBUG"):
        st.exception(e)

st.session_state.pop("_defer", None)   # na chala ho to agli baar mat chalao
