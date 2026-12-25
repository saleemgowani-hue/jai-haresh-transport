"""અવાજ -> લખાણ -> રસીદના ખાના (Gemini; અથવા OpenAI + Claude)."""
import json, re
import streamlit as st
from store import S

MODELS = [m for m in [S.get("GEMINI_MODEL"), "gemini-3.5-flash-lite", "gemini-flash-latest"] if m]
MIME = {"wav": "audio/wav", "mp3": "audio/mp3", "m4a": "audio/aac", "aac": "audio/aac", "ogg": "audio/ogg", "opus": "audio/ogg", "oga": "audio/ogg", "flac": "audio/flac"}


def ready():
    return bool(S.get("GEMINI_API_KEY") or S.get("ANTHROPIC_API_KEY"))


@st.cache_resource
def _gem():
    from google import genai
    return genai.Client(api_key=S["GEMINI_API_KEY"])


def _gen(**kw):
    last = None
    for m in MODELS:
        try:
            return _gem().models.generate_content(model=m, **kw)
        except Exception as e:
            last = e
            if "404" in str(e) or "NOT_FOUND" in str(e):
                continue
            raise
    raise last


def transcribe(data, mime, name):
    if S.get("GEMINI_API_KEY"):
        from google.genai import types
        r = _gen(contents=["Transcribe this Gujarati/Hindi/Hinglish transport receipt dictation exactly, in Gujarati script. "
                           "Write all numbers as digits 0-9 and vehicle numbers in English letters. Return only the text.",
                           types.Part.from_bytes(data=data, mime_type=mime)])
        return (r.text or "").strip()
    from openai import OpenAI
    r = OpenAI(api_key=S["OPENAI_API_KEY"]).audio.transcriptions.create(
        model="whisper-1", file=(name, data), prompt="ટ્રાન્સપોર્ટ રસીદ: મોકલનાર, લેનાર, ગામ, કરીયાણું, દાગીના, કિલો, ભાવ, હમાલી, ટ્રક નંબર")
    return r.text


PROMPT = """Extract transport receipt (LR / bilty) fields from the spoken text (Gujarati/Hindi/Hinglish/English).
Return ONLY a JSON object with these keys; use "" if not said, never guess:
date (YYYY-MM-DD or ""), consignor (મોકલનાર, sender), consignee (લેનાર, receiver), frm (from place), to (destination village/city),
items (LIST, one entry per different goods; each: descr (goods name), nang (number of packages/દાગીના/નંગ/બોરી/બોક્સ, number), kg (weight in KILOGRAMS as a number; convert ton x1000, મણ x20, ક્વિન્ટલ x100), rate (number), runit ("KG" if rate is per kg, "MT" per ton, "NANG" per package, "FIX" if a fixed amount)),
hamali (rupees number), rasid (receipt charge, rupees number), ftype ("TOPAY" if receiver pays / વસુલી / to pay, "PAID" if already paid / ભરેલ, "TBB" if on account / ખાતે / to be billed, or ""),
advance (rupees number), received (rupees already received, only if ftype is PAID), truck (uppercase English, no spaces, e.g. GJ03AB1234), driver, driver_mob, consignor_mob, consignee_mob, invoice (invoice number text), value (goods value), remark.
Write every name, place, goods and remark in GUJARATI SCRIPT. Write numbers with digits 0-9.
Keep packing words with the goods name if said, e.g. "2 બોરી કરીયાણું" -> descr "કરીયાણું બોરી", nang 2. Text: """


def extract(text):
    if S.get("GEMINI_API_KEY"):
        from google.genai import types
        raw = _gen(contents=PROMPT + text, config=types.GenerateContentConfig(response_mime_type="application/json")).text
    else:
        import anthropic
        raw = anthropic.Anthropic(api_key=S["ANTHROPIC_API_KEY"]).messages.create(
            model=S.get("CLAUDE_MODEL", "claude-haiku-5-5"), max_tokens=900, messages=[{"role": "user", "content": PROMPT + text}]).content[0].text
    raw = re.sub(r"^```(?:json)?|```$", "", raw.strip(), flags=re.M).strip()
    d = json.loads(raw)
    return d[0] if isinstance(d, list) and d else d
