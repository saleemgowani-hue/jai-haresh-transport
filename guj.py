"""ગુજરાતી લખાણ: PDF માં સાચા જોડાક્ષર, ગુજરાતી આંકડા, English -> ગુજરાતી, રકમ શબ્દોમાં.

ReportLab સીધું ગુજરાતી લખે તો માત્રા/જોડાક્ષર તૂટી જાય છે, એટલે HarfBuzz થી shape કરીને
અક્ષરોના આકાર (vector) દોરીએ છીએ - કોઈ પણ computer / printer પર એકસરખું છપાય.
"""
import os, re, functools
import uharfbuzz as hb

FDIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fonts")


@functools.lru_cache(maxsize=None)
def _font(name):
    here = os.path.dirname(FDIR)
    path = next((p for p in (os.path.join(FDIR, name + ".ttf"), os.path.join(here, name + ".ttf")) if os.path.exists(p)), None)
    if not path:      # fonts folder GitHub પર ન ચડ્યું હોય તો
        raise FileNotFoundError(f"{name}.ttf મળી નથી - GitHub પર app.py ની બાજુમાં GujBold.ttf, GujHead.ttf, GujText.ttf અપલોડ કરો")
    face = hb.Face(hb.Blob.from_file_path(path))
    return hb.Font(face), face.upem


@functools.lru_cache(maxsize=4096)
def _glyph(name, gid):
    f, _ = _font(name)
    out = []
    df = hb.DrawFuncs()
    df.set_move_to_func(lambda x, y, d: d.append(("M", x, y)))
    df.set_line_to_func(lambda x, y, d: d.append(("L", x, y)))
    df.set_cubic_to_func(lambda a, b, c, e, x, y, d: d.append(("C", a, b, c, e, x, y)))
    df.set_quadratic_to_func(lambda a, b, x, y, d: d.append(("Q", a, b, x, y)))
    df.set_close_path_func(lambda d: d.append(("Z",)))
    f.draw_glyph(gid, df, out)
    return out


@functools.lru_cache(maxsize=8192)
def shape(text, name):
    """-> ([(gid, x, y)], કુલ પહોળાઈ) - font unit માં."""
    f, _ = _font(name)
    b = hb.Buffer()
    b.add_str(text)
    b.guess_segment_properties()
    if re.search(r"[\u0A80-\u0AFF]", text):   # મિશ્ર લખાણમાં પણ ગુજરાતી નિયમ લાગે
        b.script, b.language, b.direction = "Gujr", "gu", "ltr"
    hb.shape(f, b, {"kern": True, "liga": True})
    out, x = [], 0
    for i, p in zip(b.glyph_infos, b.glyph_positions):
        out.append((i.codepoint, x + p.x_offset, p.y_offset))
        x += p.x_advance
    return out, x


def width(text, name, size, hs=1.0):
    text = str(text or "")
    return shape(text, name)[1] * size / _font(name)[1] * hs if text else 0.0


def _form(c, name, gid):
    """દરેક અક્ષરનો આકાર PDF માં એક જ વાર (form) - ફાઈલ નાની રહે. ખાલી glyph હોય તો None."""
    seen = c.__dict__.setdefault("_guj_forms", {})
    key = (name, gid)
    if key in seen:
        return seen[key]
    ops = _glyph(name, gid)
    if not ops:
        seen[key] = None
        return None
    fn = f"{name}{gid}"
    c.beginForm(fn, -2000, -2000, 5000, 4000)
    p = c.beginPath()
    px = py = 0
    for op in ops:
        t = op[0]
        if t == "M":
            p.moveTo(*op[1:])
        elif t == "L":
            p.lineTo(*op[1:])
        elif t == "C":
            p.curveTo(*op[1:])
        elif t == "Q":
            a, b, ex, ey = op[1:]
            p.curveTo(round(px + 2 / 3 * (a - px), 1), round(py + 2 / 3 * (b - py), 1), round(ex + 2 / 3 * (a - ex), 1), round(ey + 2 / 3 * (b - ey), 1), ex, ey)
        else:
            p.close(); continue
        px, py = op[-2], op[-1]
    c.drawPath(p, stroke=0, fill=1, fillMode=1)
    c.endForm()
    seen[key] = fn
    return fn


def draw(c, x, y, text, name, size, hs=1.0, al="l", maxw=None):
    """ReportLab canvas પર લખાણ (રંગ = canvas નો fill color). maxw થી મોટું હોય તો પહેલા size, પછી પહોળાઈ ઘટે. -> છપાયેલી પહોળાઈ"""
    text = str(text or "")
    if not text:
        return 0.0
    w = width(text, name, size, hs)
    if maxw and w > maxw:
        size *= max(maxw / w, 0.55)
        w = width(text, name, size, hs)
        if w > maxw:
            hs *= maxw / w; w = maxw
    if al == "c":
        x -= w / 2
    elif al == "r":
        x -= w
    k = size / _font(name)[1]
    glyphs = [(_form(c, name, g), gx, gy) for g, gx, gy in shape(text, name)[0]]
    for fn, gx, gy in glyphs:
        if fn:
            c.saveState()
            c.transform(round(k * hs, 6), 0, 0, round(k, 6), round(x + gx * k * hs, 2), round(y + gy * k, 2))
            c.doForm(fn)
            c.restoreState()
    return w


def wrap(text, name, size, w, maxlines=None, hs=1.0):
    """શબ્દ પ્રમાણે લીટી તોડે."""
    out = []
    for part in str(text or "").split("\n"):
        cur = ""
        for wd in part.split():
            t = (cur + " " + wd).strip()
            if cur and width(t, name, size, hs) > w:
                out.append(cur); cur = wd
            else:
                cur = t
        out.append(cur)
    if maxlines and len(out) > maxlines:
        out = out[:maxlines - 1] + [" ".join(out[maxlines - 1:])]
    return out or [""]


# ---------- આંકડા ----------
_G = str.maketrans("0123456789", "૦૧૨૩૪૫૬૭૮૯")
_E = str.maketrans("૦૧૨૩૪૫૬૭૮૯०१२३४५६७८९", "01234567890123456789")


def gd(x):
    return str("" if x is None else x).translate(_G)


def ed(x):
    return str("" if x is None else x).translate(_E)


def inr(x, dec=True):
    """ભારતીય રીત: 1,23,456.00"""
    v = round(float(x or 0) + 1e-9, 2)
    neg, v = v < 0, abs(v)
    whole, d = f"{v:.2f}".split(".")
    if len(whole) > 3:
        h, t = whole[:-3], whole[-3:]
        whole = ",".join([h[max(0, i - 2):i] for i in range(len(h), 0, -2)][::-1]) + "," + t
    return ("-" if neg else "") + whole + (("." + d) if dec or d != "00" else "")


_W = ("શૂન્ય એક બે ત્રણ ચાર પાંચ છ સાત આઠ નવ દસ અગિયાર બાર તેર ચૌદ પંદર સોળ સત્તર અઢાર ઓગણીસ "
      "વીસ એકવીસ બાવીસ ત્રેવીસ ચોવીસ પચ્ચીસ છવ્વીસ સત્તાવીસ અઠ્ઠાવીસ ઓગણત્રીસ "
      "ત્રીસ એકત્રીસ બત્રીસ તેત્રીસ ચોત્રીસ પાંત્રીસ છત્રીસ સાડત્રીસ આડત્રીસ ઓગણચાલીસ "
      "ચાલીસ એકતાલીસ બેતાલીસ ત્રેતાલીસ ચુમ્માલીસ પિસ્તાલીસ છેતાલીસ સુડતાલીસ અડતાલીસ ઓગણપચાસ "
      "પચાસ એકાવન બાવન ત્રેપન ચોપન પંચાવન છપ્પન સત્તાવન અઠ્ઠાવન ઓગણસાઠ "
      "સાઠ એકસઠ બાસઠ ત્રેસઠ ચોસઠ પાંસઠ છાસઠ સડસઠ અડસઠ અગણોસિત્તેર "
      "સિત્તેર એકોતેર બોતેર તોતેર ચુમોતેર પંચોતેર છોતેર સિત્યોતેર ઇઠ્યોતેર ઓગણાએંસી "
      "એંસી એક્યાસી બ્યાસી ત્યાસી ચોર્યાસી પંચાસી છ્યાસી સત્યાસી અઠ્યાસી નેવ્યાસી "
      "નેવું એકાણું બાણું ત્રાણું ચોરાણું પંચાણું છન્નું સત્તાણું અઠ્ઠાણું નવ્વાણું").split()
assert len(_W) == 100


def _words(n):
    out = []
    for div, nm in ((10 ** 7, "કરોડ"), (10 ** 5, "લાખ"), (1000, "હજાર")):
        q, n = divmod(n, div)
        if q:
            out.append((_words(q) if q > 99 else _W[q]) + " " + nm)
    h, r = divmod(n, 100)
    if h:
        out.append(("બસો" if h == 2 else _W[h] + "સો"))
    if r:
        out.append(_W[r])
    return " ".join(out)


def amount_words(x):
    v = round(float(x or 0) + 1e-9, 2)
    r, p = int(v), int(round((v - int(v)) * 100))
    return (_words(r) or "શૂન્ય") + " રૂપિયા" + (f" અને {_words(p)} પૈસા" if p else "") + " પૂરા"


# ---------- English અક્ષરે લખેલું -> ગુજરાતી (internet વગર) ----------
_LET = dict(zip("abcdefghijklmnopqrstuvwxyz",
                "એ બી સી ડી ઈ એફ જી એચ આઈ જે કે એલ એમ એન ઓ પી ક્યુ આર એસ ટી યુ વી ડબલ્યુ એક્સ વાય ઝેડ".split()))
_DICT = {k: v for k, v in (ln.split("=") for ln in """
bhai=ભાઈ|ben=બેન|lal=લાલ|kumar=કુમાર|das=દાસ|chand=ચંદ|patel=પટેલ|shah=શાહ|mehta=મહેતા|sharma=શર્મા|joshi=જોષી|gupta=ગુપ્તા
gowani=ગોવાણી|jasani=જસાણી|lakhani=લાખાણી|vora=વોરા|soni=સોની|thakkar=ઠક્કર|parmar=પરમાર|solanki=સોલંકી|chauhan=ચૌહાણ|rathod=રાઠોડ|makwana=મકવાણા
vaghela=વાઘેલા|gohil=ગોહિલ|jadeja=જાડેજા|zala=ઝાલા|desai=દેસાઈ|trivedi=ત્રિવેદી|pandya=પંડ્યા|dave=દવે|vyas=વ્યાસ|bhatt=ભટ્ટ|modi=મોદી|kothari=કોઠારી|savani=સવાણી|dobariya=ડોબરીયા
raj=રાજ|rajesh=રાજેશ|ramesh=રમેશ|suresh=સુરેશ|mahesh=મહેશ|haresh=હરેશ|dinesh=દિનેશ|naresh=નરેશ|jayesh=જયેશ|nilesh=નિલેશ|hitesh=હિતેશ|mukesh=મુકેશ|kamlesh=કમલેશ|bhavesh=ભાવેશ
bharat=ભરત|kishor=કિશોર|madan=મદન|mohan=મોહન|ram=રામ|jala=જલા|jalaram=જલારામ|jay=જય|jai=જય|shree=શ્રી|shri=શ્રી|sri=શ્રી|om=ઓમ|sai=સાંઈ|krishna=કૃષ્ણ|krushna=કૃષ્ણા|ganesh=ગણેશ
khodiyar=ખોડીયાર|umiya=ઉમિયા|ambika=અંબિકા|bajrang=બજરંગ|hanuman=હનુમાન|laxmi=લક્ષ્મી|lakshmi=લક્ષ્મી|mahadev=મહાદેવ|shiv=શિવ|shakti=શક્તિ|gayatri=ગાયત્રી|swaminarayan=સ્વામિનારાયણ|patidar=પાટીદાર
ashok=અશોક|vijay=વિજય|sanjay=સંજય|ajay=અજય|manoj=મનોજ|vinod=વિનોદ|pravin=પ્રવિણ|arvind=અરવિંદ|govind=ગોવિંદ|gopal=ગોપાલ|kanti=કાંતિ|shanti=શાંતિ|chhagan=છગન|magan=મગન|jayanti=જયંતિ|ratilal=રતિલાલ
pro=પ્રો.|provision=પ્રોવિઝન|provisions=પ્રોવિઝન|store=સ્ટોર|stores=સ્ટોર્સ|traders=ટ્રેડર્સ|trader=ટ્રેડર|trading=ટ્રેડીંગ|enterprise=એન્ટરપ્રાઇઝ|enterprises=એન્ટરપ્રાઇઝ|company=કંપની|co=કાં.|agency=એજન્સી|agencies=એજન્સી
sales=સેલ્સ|brothers=બ્રધર્સ|bros=બ્રધર્સ|sons=સન્સ|and=એન્ડ|kirana=કિરાણા|general=જનરલ|medical=મેડીકલ|hardware=હાર્ડવેર|electric=ઇલેક્ટ્રીક|electricals=ઇલેક્ટ્રીકલ્સ|electronics=ઇલેક્ટ્રોનીક્સ|industries=ઇન્ડસ્ટ્રીઝ
transport=ટ્રાન્સપોર્ટ|textile=ટેક્ષટાઇલ|textiles=ટેક્ષટાઇલ્સ|cloth=કાપડ|kapad=કાપડ|kariyanu=કરીયાણું|kariyana=કરીયાણા|bhandar=ભંડાર|mart=માર્ટ|auto=ઓટો|parts=પાર્ટસ|motors=મોટર્સ|tiles=ટાઇલ્સ|steel=સ્ટીલ|plastic=પ્લાસ્ટીક
box=બોક્સ|bori=બોરી|bag=બેગ|bags=બેગ|gunny=ગુણી|guni=ગુણી|carton=કાર્ટુન|parcel=પાર્સલ|bundle=બંડલ|drum=ડ્રમ|tin=ટીન|packet=પેકેટ|dava=દવા|tel=તેલ|sing=સીંગ|khand=ખાંડ|chokha=ચોખા|ghau=ઘઉં|lot=લોટ|cha=ચા|biyaran=બિયારણ|khatar=ખાતર
machine=મશીન|machinery=મશીનરી|cement=સીમેન્ટ|paint=પેઇન્ટ|rang=રંગ|pipe=પાઇપ|wire=વાયર|cable=કેબલ|furniture=ફર્નિચર|saman=સામાન|mal=માલ
rajkot=રાજકોટ|navagam=નવાગામ|vinchhiya=વિંછીયા|vinchiya=વિંછીયા|paliyad=પાળીયાદ|botad=બોટાદ|barwala=બરવાળા|barvala=બરવાળા|dhandhuka=ધંધુકા|gadhada=ગઢડા|gadhda=ગઢડા|ranpur=રાણપુર|dhasa=ઢસા|damnagar=દામનગર
gariyadhar=ગારીયાધાર|palitana=પાલીતાણા|dhola=ધોળા|bhavnagar=ભાવનગર|ahmedabad=અમદાવાદ|amdavad=અમદાવાદ|surat=સુરત|vadodara=વડોદરા|baroda=વડોદરા|jamnagar=જામનગર|junagadh=જુનાગઢ|amreli=અમરેલી|morbi=મોરબી|gondal=ગોંડલ|jetpur=જેતપુર|jasdan=જસદણ|sihor=સિહોર|mahuva=મહુવા|talaja=તળાજા|limbdi=લીંબડી|surendranagar=સુરેન્દ્રનગર|wankaner=વાંકાનેર|chotila=ચોટીલા
no=નં.|road=રોડ|bazar=બજાર|chowk=ચોક|ahmed=અહેમદ|mohammad=મહંમદ|mohmad=મહંમદ|hussain=હુસેન|ali=અલી|khan=ખાન|salim=સલીમ|saleem=સલીમ|abdul=અબ્દુલ|yusuf=યુસુફ|iqbal=ઇકબાલ
""".replace("\n", "|").split("|") if "=" in ln)}
_CON = [("ksh", "ક્ષ"), ("chh", "છ"), ("shr", "શ્ર"), ("gn", "જ્ઞ"), ("kh", "ખ"), ("gh", "ઘ"), ("ch", "ચ"), ("jh", "ઝ"), ("th", "થ"), ("dh", "ધ"),
        ("ph", "ફ"), ("bh", "ભ"), ("sh", "શ"), ("k", "ક"), ("g", "ગ"), ("c", "ક"), ("j", "જ"), ("z", "ઝ"), ("t", "ત"), ("d", "દ"),
        ("n", "ન"), ("p", "પ"), ("f", "ફ"), ("b", "બ"), ("m", "મ"), ("y", "ય"), ("r", "ર"), ("l", "લ"), ("v", "વ"), ("w", "વ"),
        ("s", "સ"), ("h", "હ"), ("q", "ક"), ("x", "ક્ષ")]
_VOW = [("aa", "ા", "આ"), ("ee", "ી", "ઈ"), ("ii", "ી", "ઈ"), ("oo", "ૂ", "ઊ"), ("uu", "ૂ", "ઊ"), ("ai", "ૈ", "ઐ"), ("au", "ૌ", "ઔ"),
        ("a", "", "અ"), ("i", "િ", "ઇ"), ("u", "ુ", "ઉ"), ("e", "ે", "એ"), ("o", "ો", "ઓ")]


def _phon(w):
    out, i, prev = "", 0, ""   # prev: 'c' = વ્યંજન પછી સ્વર બાકી, 'v' = સ્વર
    n = len(w)
    while i < n:
        v = next((x for x in _VOW if w.startswith(x[0], i)), None)
        if v:
            end = i + len(v[0]) >= n
            if prev == "c":
                m = v[1]
                if v[0] == "a" and end and n > 2:
                    m = "ા"
                elif v[0] == "i" and end:
                    m = "ી"
                elif v[0] == "ai" and end:
                    m = "ાઈ"
                out += m
            else:
                out += {"a": "આ", "i": "ઈ"}.get(v[0], v[2]) if end and prev == "v" else v[2]
            prev = "v"; i += len(v[0]); continue
        c = next((x for x in _CON if w.startswith(x[0], i)), None)
        if not c:
            out += w[i]; prev = ""; i += 1; continue
        nx = w[i + len(c[0]):i + len(c[0]) + 1]
        if c[0] == "n" and prev == "v" and nx and nx in "tdkgcjp":   # shanti -> શાંતિ
            out += "ં"; i += 1; prev = "v"; continue
        if prev == "c" and (c[0] in ("r", "y") or w[i - 1] == w[i] or (w[i - 1] == "s" and c[0] in ("t", "k", "p", "th", "v", "w")) or
                            (len(out) == 1 and c[0] in ("l", "v", "w"))):
            out += "્"
        out += c[1]; prev = "c"; i += len(c[0])
    return out


def to_guj(text):
    """'Ramesh bhai Patel' -> 'રમેશ ભાઈ પટેલ'. પહેલેથી ગુજરાતી હોય તે જેમનું તેમ રહે."""
    def one(m):
        w = m.group(0); lo = w.lower()
        if len(w) == 1:
            return _LET[lo]
        if lo in _DICT:
            return _DICT[lo]
        for suf in ("bhai", "ben", "lal", "das", "kumar", "chand", "pur", "nagar", "gadh", "wala", "vala", "ram"):
            if lo.endswith(suf) and len(lo) > len(suf) + 1:
                head = lo[:-len(suf)]
                tail = {"pur": "પુર", "nagar": "નગર", "gadh": "ગઢ", "wala": "વાલા", "vala": "વાલા"}.get(suf) or _DICT[suf]
                return (_DICT.get(head) or _phon(head)) + tail
        return _phon(lo)
    return re.sub(r"[A-Za-z]+", one, str(text or ""))


_RV = {"ા": "a", "િ": "i", "ી": "i", "ુ": "u", "ૂ": "u", "ે": "e", "ૈ": "ai", "ો": "o", "ૌ": "au", "ૃ": "ru", "ૅ": "e", "ૉ": "o"}
_RI = {"અ": "a", "આ": "a", "ઇ": "i", "ઈ": "i", "ઉ": "u", "ઊ": "u", "એ": "e", "ઐ": "ai", "ઓ": "o", "ઔ": "au", "ઋ": "ru", "ઍ": "e", "ઑ": "o"}
_RC = dict(zip("કખગઘચછજઝટઠડઢણતથદધનપફબભમયરલવશષસહળ",
               "k kh g gh ch chh j z t th d dh n t th d dh n p f b bh m y r l v sh sh s h l".split()))


def roman(text):
    """ગુજરાતી -> English અક્ષર (dropdown માં English keyboard થી શોધવા માટે)."""
    words = []
    for w in str(text or "").split():
        o = ""
        for i, ch in enumerate(w):
            nx = w[i + 1] if i + 1 < len(w) else ""
            if ch in _RC:
                o += _RC[ch] + ("a" if nx == "ં" else "~" if nx in _RC and nx else "")
            elif ch in _RV or ch in _RI:
                o += _RV.get(ch) or _RI[ch]
            elif ch == "ં":
                o += "" if i == len(w) - 1 else "n"
            elif ch != "્":
                o += ch
        o = re.sub(r"(?<=[aeiou~])([b-df-hj-np-tv-z]{1,3})~(?=[b-df-hj-np-tv-z]{1,3}[aeiou])", r"\1", o)   # રાજકોટ -> rajkot
        words.append(o.replace("~", "a"))
    return ed(" ".join(words))


def rkey(x):
    """સરખામણી માટે: 'Raajkot' = 'rajkot' = 'રાજકોટ'"""
    x = re.sub(r"[^a-z0-9]", "", roman(x).lower())
    for a, b in (("aa", "a"), ("ee", "i"), ("oo", "u"), ("w", "v"), ("ph", "f")):
        x = x.replace(a, b)
    return x
