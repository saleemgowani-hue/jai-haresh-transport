"""ડેટા સ્ટોરેજ. લેપટોપ: lr.db ફાઈલ | ઓનલાઈન: Supabase (secrets માં SUPABASE_URL + SUPABASE_KEY).
એક જ table: lr_no (key), data (JSON), updated.   L:રસીદ   M:મેમો   B:બિલ   K:સેટિંગ/પાર્ટી વગેરે."""
import json, os, sqlite3, datetime as dt
import streamlit as st

try:
    S = dict(st.secrets)
except Exception:
    S = {}
HERE = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(HERE, "lr.db")
TABLE = str(S.get("LR_TABLE", "lr_jaiharesh")).strip()


class Dup(Exception):
    """આ નંબર પહેલેથી છે."""


def _sb():
    u, k = str(S.get("SUPABASE_URL", "")).strip().rstrip("/"), str(S.get("SUPABASE_KEY", "")).strip()
    if not (u and k):
        return None
    h = {"apikey": k, "Content-Type": "application/json"}
    if not k.startswith("sb_"):
        h["Authorization"] = "Bearer " + k
    return f"{u}/rest/v1/{TABLE}", h


def online():
    return _sb() is not None


def _req(method, params=None, **kw):
    import requests
    u, h = _sb()
    h = {**h, **kw.pop("headers", {})}
    r = requests.request(method, u, params=params, headers=h, timeout=25, **kw)
    if r.status_code == 409:
        raise Dup()
    if r.status_code >= 400:
        raise RuntimeError(f"Supabase {r.status_code}: {r.text[:250]}")
    return r


def _db():
    c = sqlite3.connect(DB, timeout=15)
    c.execute("create table if not exists store(lr_no text primary key, data text not null, updated text)")
    return c


def _now():
    return dt.datetime.now(dt.timezone.utc).isoformat(timespec="milliseconds")


@st.cache_data(ttl=20, show_spinner=False)
def _all(prefix):
    if _sb():
        out, off = [], 0
        while True:   # Supabase એક વારમાં 1000 જ આપે છે
            j = _req("GET", {"select": "lr_no,data,updated", "lr_no": f"like.{prefix}*", "order": "lr_no.asc", "limit": 1000, "offset": off}).json()
            out += [(x["lr_no"], x["data"], x.get("updated") or "") for x in j]
            if len(j) < 1000:
                break
            off += 1000
    else:
        c = _db()
        out = c.execute("select lr_no,data,updated from store where lr_no >= ? and lr_no < ?", (prefix, prefix[:-1] + chr(ord(prefix[-1]) + 1))).fetchall()
        c.close()
    rows = [dict(json.loads(d), _u=u) for _, d, u in out]
    rows.sort(key=lambda r: r["_u"], reverse=True)
    return rows


def all_rows(prefix, fresh=False):
    if fresh:
        _all.clear()
    return _all(prefix)


def get(key):
    """તાજી એક row (cache વગર), ન હોય તો None."""
    if _sb():
        j = _req("GET", {"select": "data", "lr_no": f"eq.{key}"}).json()
        return json.loads(j[0]["data"]) if j else None
    c = _db(); r = c.execute("select data from store where lr_no=?", (key,)).fetchone(); c.close()
    return json.loads(r[0]) if r else None


def put_many(items, new=False):
    """items: [(key, dict)]. new=True: key પહેલેથી હોય તો Dup (જૂનું કદી ભૂંસાતું નથી)."""
    if not items:
        return
    now = _now()
    rows = [(k, json.dumps({a: b for a, b in v.items() if a != "_u"} if isinstance(v, dict) else v, ensure_ascii=False), now) for k, v in items]
    if _sb():
        _req("POST", None if new else {"on_conflict": "lr_no"}, headers={} if new else {"Prefer": "resolution=merge-duplicates"},
             data=json.dumps([{"lr_no": k, "data": d, "updated": u} for k, d, u in rows]))
    else:
        c = _db()
        try:
            with c:
                c.executemany("insert into store values(?,?,?)" if new else "insert or replace into store values(?,?,?)", rows)
        except sqlite3.IntegrityError:
            raise Dup()
        finally:
            c.close()
    _all.clear(); kv.clear()


def put(key, v, new=False):
    put_many([(key, v)], new)


def raw(key):
    """આખી row જેવી છે તેવી (data, updated) - 'પાછું લાવો' માટે. ન હોય તો None."""
    if _sb():
        j = _req("GET", {"select": "data,updated", "lr_no": f"eq.{key}"}).json()
        return (j[0]["data"], j[0].get("updated")) if j else None
    c = _db(); r = c.execute("select data, updated from store where lr_no=?", (key,)).fetchone(); c.close()
    return tuple(r) if r else None


def put_raw(key, row):
    if _sb():
        _req("POST", {"on_conflict": "lr_no"}, headers={"Prefer": "resolution=merge-duplicates"}, data=json.dumps([{"lr_no": key, "data": row[0], "updated": row[1]}]))
    else:
        c = _db()
        with c:
            c.execute("insert or replace into store values(?,?,?)", (key, *row))
        c.close()
    _all.clear(); kv.clear()


def delete(key):
    if _sb():
        _req("DELETE", {"lr_no": f"eq.{key}"})
    else:
        c = _db()
        with c:
            c.execute("delete from store where lr_no=?", (key,))
        c.close()
    _all.clear(); kv.clear()


@st.cache_data(ttl=60, show_spinner=False)
def kv(name):
    v = get("K:" + name)
    return {} if v is None else v


def kv_set(name, v):
    put("K:" + name, v)
