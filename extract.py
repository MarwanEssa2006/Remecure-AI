"""PDF reading -> compact prompt -> Gemini -> editable tables (+ evidence found by Python)."""
import difflib
import hashlib
import io
import json
import os
import random
import re
import time
import unicodedata
from collections import Counter

import pandas as pd

from common import _FUNCTION_RE, clean, norm, document_name, english_from_tds, english_half, fmt_num, looks_spanish, to_float

try:  # .env is optional
    from dotenv import load_dotenv

    load_dotenv()
except ImportError:
    pass

APP_DIR = os.path.dirname(os.path.abspath(__file__))


def _env_number(name, default, cast, lo, hi):
    """Numeric setting from the environment; a typo or out-of-range value falls back to the default instead of stopping
    the whole app at import time."""
    try:
        v = cast(float(os.getenv(name, default)))
    except (TypeError, ValueError):
        return cast(default)
    return v if lo <= v <= hi else cast(default)


MODEL = os.getenv("GEMINI_MODEL", "gemini-3.8-flash")
# Tried in order when MODEL stays busy / unavailable. Use stable (non-preview) model names from Google AI Studio.
FALLBACK_MODELS = [m.strip() for m in os.getenv("GEMINI_FALLBACK_MODELS", "gemini-2.5-flash").split(",") if m.strip()]
MAX_TRIES = _env_number("GEMINI_MAX_TRIES", 3, int, 1, 10)  # attempts per model
TIMEOUT_MS = int(_env_number("GEMINI_TIMEOUT_SEC", 90, float, 10, 600) * 1000)
BACKOFF = [3, 8, 15]  # seconds to wait before attempt 2, 3, 4
def _loaded_version():
    """Short fingerprint of THIS file as it was when the module was loaded (shown under Technical details, so a
    stale module on the server can be seen)."""
    import hashlib
    try:
        with open(__file__, "rb") as f:
            return hashlib.sha1(f.read().replace(b"\r\n", b"\n")).hexdigest()[:7]
    except OSError:
        return "?"


LOADED_VERSION = _loaded_version()


PROMPT_VERSION = "11"  # 11: conflicts = different values only (not rounding / column-header wording). 10: "iu" (International Units per unit, only when printed in an IU column)
# Relative paths are anchored to the app folder, so the app behaves the same whatever folder it is started from.
CACHE_DIR = os.path.join(APP_DIR, os.getenv("COC_CACHE_DIR", ".cache"))


def get_api_key():
    key = (os.getenv("GEMINI_API_KEY") or "").strip().strip('"').strip("'")
    if key:
        return key
    try:  # Google Colab Secrets
        from google.colab import userdata

        return userdata.get("GEMINI_API_KEY")
    except Exception:
        return None


_KEY_RE = re.compile(r"AIza[0-9A-Za-z_\-]{20,}|AQ\.[0-9A-Za-z_\-]{20,}")


def redact(text):
    """Error text shown in the UI / logs with any API key (the configured one, or anything shaped like a Google key)
    replaced by '***'."""
    s = str(text)
    key = (os.getenv("GEMINI_API_KEY") or "").strip().strip('"').strip("'")
    if len(key) >= 8:
        s = s.replace(key, "***")
    return _KEY_RE.sub("***", s)


# ----------------------------------------------------------------------------
# 1. PDF -> pages
# ----------------------------------------------------------------------------


def read_pdf(pdf_bytes):
    """PDF -> [{"page", "text", "tables"}]. A damaged, encrypted or non-PDF file raises ValueError with a clear message
    (instead of a raw pdfminer traceback in the app)."""
    import pdfplumber

    pages = []
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for i, pg in enumerate(pdf.pages, start=1):
                tables = []
                for t in pg.extract_tables() or []:
                    tables.append([[clean(c).replace("\n", " ") for c in row] for row in t])
                pages.append({"page": i, "text": pg.extract_text() or "", "tables": tables})
    except Exception as e:
        raise ValueError(f"This file could not be read as a PDF (damaged, password-protected or not a PDF): "
                         f"{type(e).__name__}") from e
    return pages


def norm_text(s):
    return re.sub(r"[^0-9a-z]+", "", unicodedata.normalize("NFKD", clean(s).lower()))


# Pages without any of these words are regulatory boilerplate (certifications, disclaimers...).
MARKERS = ["units per package", "uds. por envase", "net weight", "formula's version", "mg/ut", "mg act", "mg/sachet", "mg/caps",
           "mg/tab", "microbiological", "physical-chemical", "organoleptic", "daily dose", "storage & shipping", "heavy metal"]


def select_pages(pages, send_all=False):
    if send_all or len(pages) <= 2:
        return pages
    keep = []
    for p in pages:
        blob = (p["text"] + " " + " ".join(" ".join(r) for t in p["tables"] for r in t)).lower()
        if p["page"] == 1 or any(m in blob for m in MARKERS):
            keep.append(p)
    return keep


def pages_to_prompt(pages, all_pages):
    """Compact text: repeated headers/footers removed, and text already present in a table is not repeated."""
    cnt = Counter()
    for p in all_pages:
        cnt.update({ln.strip() for ln in p["text"].splitlines() if ln.strip()})
    n = len(all_pages)
    repeated = {ln for ln, k in cnt.items() if n >= 3 and k >= 0.6 * n}
    out = []
    for p in pages:
        blob = norm_text(" ".join(c for t in p["tables"] for r in t for c in r))
        lines = [ln.strip() for ln in p["text"].splitlines()
                 if ln.strip() and ln.strip() not in repeated and not (len(norm_text(ln)) > 6 and norm_text(ln) in blob)]
        out.append(f"=== PAGE {p['page']} ===")
        out.extend(lines)
        for k, t in enumerate(p["tables"], start=1):
            out.append(f"[TABLE {k}]")
            out.extend(" | ".join(c for c in r if c) for r in t if any(r))
    return "\n".join(out)


# ----------------------------------------------------------------------------
# 2. Gemini
# ----------------------------------------------------------------------------

SYSTEM_PROMPT = """You extract data from a supplement Technical Data Sheet (TDS) to build a Certificate of Composition (COC) and a Finished Product Specification (FPS).
The TDS layout differs between products (capsules, sachets, tablets...): find fields by MEANING, not by position.
Answer with ONE compact JSON object only (no markdown, no comments).

ABSOLUTE RULES
- Never invent. If a value is not stated in the TDS use null. Never fill from general knowledge.
- Keep ingredient names spelled EXACTLY as printed in the TDS (do not correct spelling).
- Write all text values in English (TDS lines are bilingual "ES // EN": use the English half).
- "function" only when the TDS itself states it (e.g. "(sweetener)", "(anti-caking agent)", "(bulking agent)"). Otherwise null.
- "nrv" only if printed in the TDS. Never calculate it.
- "iu": International Units per SINGLE unit, only when the TDS prints them in an IU column of that ingredient's formula row (e.g. "IU / drop", "UI / caps"). Report it on that row's top-level ingredient (like "nrv"). Never calculate IU from mg or µg, and never take it from the ingredient name (e.g. "1.0 MIO UI/G" is a concentration, not IU per unit). Not printed -> null.
- Numbers are JSON numbers. Convert European formats: "1.530,61" -> 1530.61 ; "7,5" -> 7.5.
- All ingredient amounts are PER SINGLE UNIT (one capsule / sachet / tablet). If a value is per daily dose or per package, still report it with basis "per_daily_dose" / "per_package". Use "unknown" if unclear.
- Standardized / active compounds (e.g. withanolides, fulvic acids, or the "Active" column next to a raw material) are "subs" of their parent ingredient. NEVER list them again as top-level ingredients.
- One formula row can have SEVERAL entries in its "Active" column (e.g. Cordyceps powder -> polysaccharides, adenosine, mannitol). ALL of them are "subs" of that row's ingredient - never separate actives and never excipients. A later summary table ("Composition", with min/max columns) repeats the same ingredients and subs: it adds min/max, not new ingredients. The top-level amounts (actives + excipients) must add up to the unit weight / TOTAL.
- Top-level "amount" = the ingredient as formulated per unit (raw material / extract amount in the formula table). "subs" carry the declared active amount or standardization ("std", e.g. "2.5%"). If the actives column repeats the ingredient itself with another amount, still report it as a sub.
- Active = nutrients, botanicals, functional substances. Excipient = fillers, carriers, flavours, sweeteners, anti-caking agents, capsule shell, etc. Never include packaging. If classification is not clearly supported, put the reason in "review".
- "min"/"max": only the minimum/maximum amounts printed in the TDS composition table for that same line (active, or sub). Otherwise null. NEVER calculate them (no ±20%, no tolerance or percentage applied to the amount).
- "page": the PAGE number where the ingredient's formula row appears.
- "nrv_basis": read the footnote / column header that says what the %NRV column is calculated for. "for the daily dose" -> "per_daily_dose"; "per capsule / per sachet / per unit" -> "per_unit"; nothing stated -> "unknown". "nrv_note": that phrase, short and verbatim. Report each "nrv" exactly as printed (do NOT convert it).
- "daily_dose_units": the number of DOSE units per day from the TDS daily dose row (e.g. "Capsulas por día 2" -> 2, "2 gotas // 2 drops" -> 2).
- "dosage_form" = the DOSE unit the composition table is expressed per (Capsule, Tablet, Sachet, Drop, mL...): read it from the column header ("mg/caps", "mg/drop", "mg/sachet"...). "package_unit" = what "quantity_per_package" counts (Capsule, Sachet, Bottle, Vial...). They are the same for capsules/tablets/sachets, but for a liquid in a bottle the dose unit is e.g. "Drop" and the package unit is "Bottle" with quantity_per_package = number of bottles.
- "unit_weight_value" = weight of ONE dose unit (the composition TOTAL per dose unit). "weight_tolerance_percent" ONLY if the TDS prints a ± tolerance for that same weight. A tolerance printed for a different weight (e.g. the fill weight of a whole bottle "8745,00 ± 7,5%" while the dose unit is a drop) does NOT apply -> null.
- "name": the product name only. Ignore stray cells next to it (such as a lone "0").
- Report contradictions between pages in "conflicts": two different VALUES for the same thing (name, amount, quantity, weight, dose). Do NOT report the same number printed with more or fewer decimals (673.36 vs 673.3614), or the wording of a column header (e.g. "mg/sachet" in a capsule TDS) - those are not contradictions.
- "micro": microbiological specification lines. Write limits in English like "Not more than 10^6 cfu/g" (use the superscript digit, e.g. 10⁶) or "Should be absent in 25 g". Unit "ufc" means cfu.
- "qc": quality-control / physical-chemical parameters with their SPECIFICATION exactly as printed (e.g. disintegration time "Capsules (G, G-B, HPMC) < 30 min", capsule size "00 caps- 23,04 ± 0,5 mm", uniformity of mass), and the method code if printed. These are specification limits, NEVER analytical results. Do not repeat the organoleptic or microbiological lines here.
- "heavy_metals": only if the TDS prints numeric limits (e.g. "Not more than 3 ppm"); otherwise null. A general statement such as "complies with Regulation 2023/915" is NOT a limit -> null. Never use legal or typical default limits.
- Product fields (storage, shelf life, packaging, organoleptic...): copy the TDS wording (English half); do not add conditions the TDS does not state.
- "storage": only how the PRODUCT is to be stored (e.g. "Store in a cool and dry place."). Never include transport, freight, pallet, warehouse or shipping handling instructions.
- "shelf_life": only the duration, e.g. "3 years" (not the whole sentence).
- "qc" text in English only: translate Spanish words (e.g. "peso medio" -> "average weight").

JSON SHAPE (use null for anything missing)
{"product":{"name":str,"quantity_per_package":number,"package_unit":str(singular, e.g. "Capsule","Bottle"),"dosage_form":str(singular dose unit, e.g. "Capsule","Sachet","Drop"),"format":str(e.g. "Capsule 00","Powder"),
 "denomination":str(e.g. "Food supplement"),"unit_weight_value":number,"unit_weight_unit":str,"weight_tolerance_percent":number,
 "nrv_basis":"per_daily_dose"|"per_unit"|"unknown","nrv_note":str,"net_content":str(e.g. "19.5 g"),"net_content_labeling":str(e.g. "18 g"),"shelf_life":str(e.g. "3 years"),"storage":str,"daily_dose_units":number,
 "primary":{"type":str,"material":str,"color":str,"dimensions":str,"closure_type":str,"closure_material":str,"closure_color":str,"protective_filling":str},
 "secondary":{"label_material":str,"label_dimensions":str,"carton_material":str,"carton_dimensions":str,"carton_design":str,"leaflet":str(description if given, else "Yes" if a leaflet is included)},
 "organoleptic":{"description":str,"size":str,"color":str,"odour":str,"taste":str},
 "heavy_metals":{"lead":str,"cadmium":str,"mercury":str}},
"actives":[{"name":str,"function":str,"amount":number,"unit":str,"basis":"per_unit"|"per_daily_dose"|"per_package"|"unknown","nrv":number,"iu":number,"min":number,"max":number,"page":int,
  "subs":[{"name":str,"amount":number,"unit":str,"std":str,"min":number,"max":number}],"review":str}],
"excipients":[{"name":str,"function":str,"amount":number,"unit":str,"basis":str,"page":int,"review":str}],
"micro":[{"name":str,"limit":str}],
"qc":[{"parameter":str,"specification":str,"method":str}],
"conflicts":[{"field":str,"note":str}]}"""


def _gemini_stream(client, model, config, prompt, progress):
    chunks, size = [], 0
    for ch in client.models.generate_content_stream(model=model, contents=prompt, config=config):
        if ch.text:
            chunks.append(ch.text)
            size += len(ch.text)
            if progress:
                progress(size)
    return "".join(chunks)


def _generate(client, types, model, prompt, progress):
    """One request to one model. Tries thinking OFF first (fastest), falls back if the model rejects that setting."""
    base = dict(system_instruction=SYSTEM_PROMPT, response_mime_type="application/json", max_output_tokens=16000, temperature=0)
    last = None
    for think in (types.ThinkingConfig(thinking_budget=0), types.ThinkingConfig(thinking_level="low"), None):
        try:
            cfg = types.GenerateContentConfig(**base, **({"thinking_config": think} if think else {}))
            raw = _gemini_stream(client, model, cfg, prompt, progress)
            if not raw.strip():
                raise RuntimeError("Gemini temporarily returned an empty response (unavailable)")
            return raw
        except Exception as ex:
            last = ex
            if "think" not in str(ex).lower():
                raise
    raise last


def _err_code(ex):
    c = getattr(ex, "code", None)
    if isinstance(c, int):
        return c
    m = re.search(r"\b([45]\d\d)\b", str(ex))
    return int(m.group(1)) if m else None


def _is_auth_error(ex):
    return _err_code(ex) in (401, 403) or "api key" in str(ex).lower()


def _is_missing_model(ex):
    s = str(ex).lower()
    return _err_code(ex) == 404 or ("model" in s and "not found" in s)


def _is_retryable(ex):
    s = str(ex).lower()
    return _err_code(ex) in (408, 429, 500, 502, 503, 504) or any(
        w in s for w in ("high demand", "overloaded", "unavailable", "resource_exhausted", "timed out", "timeout", "deadline",
                         "connection", "temporarily"))


def call_llm(prompt_text, progress=None, notify=None):
    """Retries with waiting when the model is busy (503 'high demand' / 429 / timeouts), then tries fallback models.
    notify(msg) is called for every retry / switch so the UI can show what is happening.
    Returns (data, raw_text, model_that_answered)."""
    key = get_api_key()
    if not key:
        raise RuntimeError("GEMINI_API_KEY not found. Add it to .env or Colab Secrets.")
    from google import genai
    from google.genai import types

    say = notify or (lambda m: None)
    client = genai.Client(api_key=key, http_options=types.HttpOptions(timeout=TIMEOUT_MS, api_version="v1beta"))
    prompt = "TDS CONTENT:\n" + prompt_text
    models = [MODEL] + [m for m in FALLBACK_MODELS if m != MODEL]
    last = None
    for model in models:
        bad_json = 0
        for attempt in range(1, MAX_TRIES + 1):
            try:
                raw = _generate(client, types, model, prompt, progress)
            except Exception as ex:
                last = ex
                if _is_auth_error(ex):
                    raise RuntimeError(f"Gemini rejected the API key ({redact(ex)}). Check GEMINI_API_KEY.") from ex
                if _is_missing_model(ex):
                    say(f"Model '{model}' was not found - trying the next one.")
                    break
                if not _is_retryable(ex):
                    raise
                if attempt == MAX_TRIES:
                    say(f"'{model}' is still busy after {MAX_TRIES} attempts.")
                    break
                wait = BACKOFF[min(attempt - 1, len(BACKOFF) - 1)] + random.random()
                say(f"'{model}' is busy ({_err_code(ex) or 'temporary error'}). Retrying in {wait:.0f}s "
                    f"(attempt {attempt + 1} of {MAX_TRIES})...")
                time.sleep(wait)
                continue
            try:
                return parse_json(raw), raw, model
            except ValueError as ex:  # a broken / cut-off answer: ask again once, then the next model
                last, bad_json = ex, bad_json + 1
                if bad_json >= 2:
                    say(f"'{model}' answered with broken JSON twice - trying the next model.")
                    break
                say(f"'{model}' answered with broken JSON - asking again...")
    if isinstance(last, ValueError):
        raise last
    raise RuntimeError(f"All Gemini models are busy or unavailable right now. Last error: {redact(last)}")


def parse_json(raw):
    """The model answer -> dict. Anything that is not ONE JSON object (a list, a cut-off answer, prose) is rejected with
    a clear message instead of being half-used."""
    text = (raw or "").strip()
    if text.startswith("```"):  # tolerate a markdown fence around the JSON
        text = re.sub(r"^```[a-zA-Z]*\s*|\s*```$", "", text)
    try:  # the whole answer is JSON (the normal case with response_mime_type=application/json)
        data = json.loads(text)
        if isinstance(data, dict):
            return data
        raise ValueError("The model's answer is JSON but not a JSON object (e.g. a list) - try again.")
    except json.JSONDecodeError:
        pass
    a, b = text.find("{"), text.rfind("}")
    if a == -1 or b == -1:
        raise ValueError("The model did not answer with a JSON object (the answer may have been cut off). Try again.")
    try:  # JSON wrapped in some text
        data = json.loads(text[a : b + 1])
    except json.JSONDecodeError as e:
        raise ValueError(f"The model's answer is not valid JSON ({e.msg} at character {e.pos}); it may have been cut "
                         "off. Try again.") from None
    if not isinstance(data, dict):
        raise ValueError("The model's answer is not a JSON object.")
    return data


def cached_extract(prompt_text, use_cache=True, progress=None, notify=None):
    """Same TDS text + same model + same prompt -> reuse the previous answer (instant).
    Returns (data, raw, from_cache, model_used)."""
    key = hashlib.sha256(f"{MODEL}|{PROMPT_VERSION}|{prompt_text}".encode()).hexdigest()[:32]
    path = os.path.join(CACHE_DIR, key + ".json")
    if use_cache and os.path.exists(path):
        try:
            with open(path, encoding="utf-8") as f:
                d = json.load(f)
            if isinstance(d, dict) and isinstance(d.get("data"), dict) and d.get("model", MODEL) == MODEL:
                # older caches may hold a fallback answer under the primary model's key: those are ignored
                return d["data"], d.get("raw", ""), True, d.get("model", MODEL)
        except (OSError, ValueError):  # damaged / half-written cache file: ignore it and ask the model again
            pass
    data, raw, used = call_llm(prompt_text, progress, notify)
    # Only the primary model's answer is cached: a fallback answer (used while the primary is busy) must not become
    # the permanent answer for this TDS - live QA showed the fallback inventing assay limits.
    if used == MODEL:
        try:  # the cache is a convenience: failing to write it must not throw away an answer already paid for
            os.makedirs(CACHE_DIR, exist_ok=True)
            tmp = path + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump({"data": data, "raw": raw, "model": used}, f, ensure_ascii=False)
            os.replace(tmp, path)  # never leaves a half-written cache file behind
        except OSError:
            pass
    return data, raw, False, used


# ----------------------------------------------------------------------------
# 3. Evidence: found by Python, never trusted from the LLM
# ----------------------------------------------------------------------------


def _tokens(s):
    s = unicodedata.normalize("NFKD", clean(s).lower())
    s = "".join(c for c in s if not unicodedata.combining(c))
    # vitamin letters with their number (b1, b6, b12, d3, k2) are kept, so 'Vitamin B1' never matches a 'Vitamin B12' row
    toks = set(re.findall(r"[a-z0-9]{3,}|\b[a-z]\d{1,2}\b", s))
    toks |= {"vit" + m for m in re.findall(r"\bvitamin[ae]?\s+([a-z]\d{0,2})\b", s)}  # 'Vitamin C' != 'Vitamin B12'
    return toks


def build_rows(pages):
    rows = []
    for p in pages:
        for ln in p["text"].splitlines():
            if ln.strip():
                rows.append((p["page"], ln.strip(), False))
        for t in p["tables"]:
            for r in t:
                txt = " | ".join(c for c in r if c)
                if txt:
                    rows.append((p["page"], txt, True))
    return rows


def _overlap(target, toks):
    hits = len(target & toks)
    if hits < len(target):  # tolerate small spelling differences (e.g. withanolides / whitanolides)
        for t in target - toks:
            if difflib.get_close_matches(t, toks, n=1, cutoff=0.85):
                hits += 1
    return hits / len(target)


def find_evidence(name, hint_page, rows, row_tokens):
    """Best matching PDF row for an ingredient name -> (page, text) or (None, None)."""
    target = _tokens(name)
    if not target:
        return None, None
    best, best_score = None, 0.0
    for i, (pg, _, is_tbl) in enumerate(rows):
        if not (target & row_tokens[i]) and not any(t[:2] == r[:2] for t in target for r in row_tokens[i]):
            continue
        score = _overlap(target, row_tokens[i])
        if score <= 0:
            continue
        score += (0.05 if hint_page and pg == hint_page else 0) + (0.02 if is_tbl else 0)
        if score > best_score:
            best, best_score = i, score
    if best is None or best_score < 0.6:
        return None, None
    return rows[best][0], rows[best][1][:700]


# ----------------------------------------------------------------------------
# 4. LLM JSON -> editable tables
# ----------------------------------------------------------------------------

ACT_COLS = ["row_id", "name", "doc_name", "function", "amount", "unit", "amount_basis", "nrv_percent", "iu", "min_amount", "max_amount",
            "page", "source_text", "needs_review", "review_reason"]
SUB_COLS = ["row_id", "parent", "name", "doc_name", "amount", "unit", "standardization", "min_amount", "max_amount", "page", "source_text"]
EXC_COLS = ["row_id", "name", "doc_name", "function", "amount", "unit", "amount_basis", "page", "source_text", "needs_review", "review_reason"]
MICRO_COLS = ["row_id", "name", "limit", "page", "source_text"]
QC_COLS = ["row_id", "parameter", "specification", "method", "page", "source_text"]
READONLY = ["row_id", "page", "source_text", "needs_review", "review_reason"]

PRODUCT_GROUPS = {
    "Core (COC + FPS)": [("name", "Product name (as in TDS)"), ("display_name", "Name used in documents"),
                         ("quantity", "Quantity per package"), ("package_unit", "Package unit (what the quantity counts, e.g. Bottle)"),
                         ("dosage_form", "Dose unit / dosage form (singular, e.g. Capsule, Drop)"),
                         ("unit_weight_value", "Dosage form weight"), ("unit_weight_unit", "Weight unit"),
                         ("tolerance", "Weight tolerance (%)")],
    "NRV (COC)": [("nrv_basis", "NRV basis: per_daily_dose or per_unit"), ("nrv_note", "NRV note found in the TDS")],
    "FPS - general": [("denomination", "Denomination"), ("format", "Format"), ("net_content", "Net content"),
                      ("net_content_labeling", "Net content for labeling"), ("shelf_life", "Shelf life (e.g. 3 years)"),
                      ("storage", "Storage information"), ("daily_dose", "Daily dose (number of units)")],
    "FPS - primary packaging": [("pkg_type", "Container type"), ("pkg_material", "Container material"),
                                ("pkg_color", "Container color"), ("pkg_dimensions", "Dimensions / capacity"),
                                ("closure_type", "Closure type"), ("closure_material", "Closure material"),
                                ("closure_color", "Closure color"), ("protective_filling", "Protective filling")],
    "FPS - secondary packaging": [("label_material", "Label material"), ("label_dimensions", "Label dimensions"),
                                  ("carton_material", "Carton material"), ("carton_dimensions", "Carton dimensions"),
                                  ("carton_design", "Carton design"), ("leaflet", "Leaflet (description or 'Yes')")],
    "FPS - organoleptic": [("org_description", "Product description"), ("org_size", "Product size"),
                           ("org_color", "Final product color"), ("org_odour", "Odour"), ("org_taste", "Taste")],
    "FPS - heavy metals (only if printed in TDS)": [("lead", "Lead"), ("cadmium", "Cadmium"), ("mercury", "Mercury")],
    "COA": [("coa_packaging", "Packaging description (COA) - built from the primary packaging fields")],
}
PRODUCT_KEYS = [k for g in PRODUCT_GROUPS.values() for k, _ in g]
NUMERIC_TEXT = {"quantity", "unit_weight_value", "tolerance", "daily_dose", "nrv_basis", "name"}  # not translated


_FORM_WORDS = r"(sachets?|capsules?|caps|tablets?|softgels?|droppers?|drops|bottles?|vials?|micro-?pellets?)"


def clean_product_name(raw, strip_formula=True):
    """'CANNON FORMULA 0' -> 'CANNON'; 'NOVARIUS_sachets' -> 'NOVARIUS'; 'MICROPELLET_HEMOCURE' -> 'HEMOCURE'
    (stray '0' cells and packaging / format words removed at either end)."""
    s = clean(raw).replace("_", " ")
    for _ in range(4):
        before = s
        s = " ".join(t for t in s.split() if not re.fullmatch(r"0+", t))  # a lone 0 is never part of a name
        s = re.sub(rf"\s+{_FORM_WORDS}$", "", s, flags=re.I)
        s = re.sub(rf"^{_FORM_WORDS}\s+(?=\S)", "", s, flags=re.I)
        if strip_formula:
            s = re.sub(r"\s+formula$", "", s, flags=re.I)
        s = s.strip()
        if s == before:
            break
    return s


SOLID_FORMS = re.compile(r"capsule|caps|tablet|softgel|sachet|stick|gumm|lozenge|caplet|pill|chewable|vegicap", re.I)
CONTAINERS = re.compile(r"^(bottles?|jars?|box(es)?|blisters?|cases?|pots?|tubes?|packs?|cartons?|bags?|containers?|"
                        r"pill ?boxes|pildoreros?)$", re.I)


def fix_package_unit(product):
    """For capsules / tablets / sachets the quantity per package counts the units ('Caps per package 60'), not the
    container: 60 Capsules, never 60 Bottles. Liquids keep their container (1 Bottle of drops)."""
    form, unit = clean(product.get("dosage_form")), clean(product.get("package_unit"))
    if form and SOLID_FORMS.search(form) and (not unit or CONTAINERS.match(unit)):
        product["package_unit"] = form
    return product


_LIMIT_NMT = re.compile(r"^(?:≤|<=|<|nmt|not more than|max\.?|máx\.?)\s*(10\S*?)\s*(?:ufc|cfu)\s*/?\s*(g|ml)\b\.?$", re.I)
_LIMIT_ABSENT = re.compile(r"^(?:ausencia|absence|absent|should be absent)\s+(?:en|in)\s+(\d+(?:[.,]\d+)?)\s*(g|ml)\b\.?$", re.I)


def micro_limit_text(limit):
    """Microbiology limits in English, one style for every TDS: '≤ 10⁶ufc / g' -> 'Not more than 10⁶ cfu/g';
    'Ausencia en 25 g // Absence en 25 g' -> 'Should be absent in 25 g'. Anything else is kept as printed."""
    s = english_half(limit)
    m = _LIMIT_NMT.match(s)
    if m:
        return f"Not more than {m.group(1)} cfu/{m.group(2).lower()}"
    m = _LIMIT_ABSENT.match(s)
    if m:
        return f"Should be absent in {m.group(1)} {m.group(2).lower()}"
    return s.replace("ufc", "cfu")


def english_text(value, pages):
    """A printed text value in English: the English half of 'ES // EN', else the English printed next to it in the TDS."""
    v = english_half(value)
    return english_from_tds(v, pages) if looks_spanish(v) else v


def _close_parens(s):
    """Drop a trailing '(' fragment cut off by the TDS cell ('... capsule ((Hydroxypropyl Methylcellulose and')."""
    while s.count("(") > s.count(")") and "(" in s:
        s = s[:s.rfind("(")].rstrip(" ,;")
    return s


def english_function(function, name, pages):
    """'agente de carga' copied from the Spanish name -> 'bulking agent' from the English half of the same TDS line."""
    f = re.sub(r"(?<=[A-Za-z])- (?=[a-z])", "-", clean(function).strip("() "))  # '(sweetener)', 'anti- caking agent'
    if not f or f.lower() not in clean(name).lower() or not looks_spanish(clean(name)):
        return f
    n = clean(name)
    eng = english_half(n) if english_half(n) != n else english_from_tds(n, pages)
    m = _FUNCTION_RE.search(eng or "") or re.search(r"\)\s*\((cover)\)|\)\s*(cover)\)", eng or "", re.I)
    if not m:
        return f
    return (m.group(0) if m.re is _FUNCTION_RE else next(g for g in m.groups() if g)).strip(" ()")


def _same(a, b):
    a, b = to_float(a), to_float(b)
    return a is not None and b is not None and abs(a - b) <= 1e-9 * max(1.0, abs(a))


def repair_parent_amounts(acts, subs, pages):
    """The model sometimes gives an ingredient the amount (and limits) of its active compound
    ('L-Carnitine tartrate 1500 mg' instead of 1530.61 mg). If the ingredient's own TDS formula row prints a
    different first amount (mg/ut) and the copied amount further along the same row, the TDS amount is used."""
    rows = [r for p in pages or [] for t in p.get("tables", []) for r in t if r and r[0]]
    for a in acts:
        kids = [s for s in subs if s["parent"] == a["name"] and _same(s["amount"], a["amount"])]
        key = norm(a["name"])[:25]
        if not kids or len(key) < 6:
            continue
        for r in rows:
            if not norm(r[0]).startswith(key):
                continue
            nums = [to_float(c) for c in r[1:] if to_float(c) is not None]
            if len(nums) >= 2 and not _same(nums[0], a["amount"]) and any(_same(n, a["amount"]) for n in nums[1:]):
                if _same(a["min_amount"], kids[0]["min_amount"]) and _same(a["max_amount"], kids[0]["max_amount"]):
                    a["min_amount"] = a["max_amount"] = None
                a["amount"] = nums[0]
            break
    # limits the model put on the ingredient that the TDS prints on its active compound's own line
    # (OceanGlow: 'Zinc gluconate 77.64 mg, 8 - 14.5' while the TDS row is 'Zinc // Zinc 10,00 8,00 14,50')
    for a in acts:
        lo, hi = a.get("min_amount"), a.get("max_amount")
        if to_float(lo) is None or to_float(hi) is None:
            continue
        for k in [s for s in subs if s["parent"] == a["name"] and to_float(s.get("min_amount")) is None]:
            key = norm(k["name"])[:20]
            hit = next((r for r in rows if len(key) >= 3 and norm(r[0]).startswith(key)
                        and [n for n in (to_float(c) for c in r[1:]) if n is not None][:3] and
                        all(any(_same(v, n) for n in (to_float(c) for c in r[1:]) if n is not None)
                            for v in (k["amount"], lo, hi))), None)
            if hit:
                k["min_amount"], k["max_amount"] = lo, hi
                a["min_amount"] = a["max_amount"] = None
                break


def ingredient_doc_name(name, pages):
    """Name printed in the documents: the English half of the TDS line, also when the model returned only the
    Spanish half ('Maca Extracto Seco 4:1 (...)' -> 'Dry extract Maca ratio 4:1 (root of Lepidium Meyenii)')."""
    n = clean(name)
    if looks_spanish(english_half(n)):
        e = english_from_tds(n, pages)
        if e != n:
            n = _close_parens(e)
    n = re.sub(r"\(\((.*?)\)\s*cover\)", r"(\1)", n, flags=re.I)  # 'capsule ((HPMC and ...)cover)' -> 'capsule (HPMC and ...)'
    return document_name(n)


def _g(d, key):
    return d.get(key) if isinstance(d, dict) else None


def _objects(value, label, problems):
    """List of JSON objects from the model; anything else is dropped AND reported (never silently ignored)."""
    if value is None:
        return []
    if not isinstance(value, list):
        problems.append(f"'{label}' is not a list in the model answer and was ignored")
        return []
    bad = [v for v in value if not isinstance(v, dict)]
    if bad:
        problems.append(f"{len(bad)} entr{'y' if len(bad) == 1 else 'ies'} of '{label}' could not be read "
                        f"(e.g. {str(bad[0])[:60]!r}) and were ignored - check the TDS for missing rows")
    return [v for v in value if isinstance(v, dict)]


def to_frames(data, all_pages, strip_formula=True):
    """Model answer -> (product fields, editable tables, conflicts). An answer with an unexpected shape never crashes:
    unreadable parts are dropped and reported as conflicts, which block generation until the reviewer resolves them."""
    problems = []
    if not isinstance(data, dict):
        raise ValueError("The model's answer is not a JSON object.")
    p = data.get("product") if isinstance(data.get("product"), dict) else {}
    if data.get("product") is not None and not isinstance(data.get("product"), dict):
        problems.append("'product' is not an object in the model answer and was ignored")
    pr, sec, org, hm = p.get("primary"), p.get("secondary"), p.get("organoleptic"), p.get("heavy_metals")
    for label, part in (("primary", pr), ("secondary", sec), ("organoleptic", org), ("heavy_metals", hm)):
        if part is not None and not isinstance(part, dict):
            problems.append(f"'product.{label}' is not an object in the model answer and was ignored")
    product = {
        "name": p.get("name"), "display_name": clean_product_name(p.get("name"), strip_formula),
        "quantity": p.get("quantity_per_package"), "dosage_form": p.get("dosage_form"),
        "package_unit": p.get("package_unit") or p.get("dosage_form"),  # older answers have no package unit
        "unit_weight_value": p.get("unit_weight_value"), "unit_weight_unit": p.get("unit_weight_unit"),
        "tolerance": p.get("weight_tolerance_percent"),
        "denomination": p.get("denomination"), "format": p.get("format"), "net_content": p.get("net_content"),
        "net_content_labeling": p.get("net_content_labeling"), "shelf_life": p.get("shelf_life"),
        "storage": p.get("storage"), "daily_dose": p.get("daily_dose_units"),
        "nrv_basis": p.get("nrv_basis"), "nrv_note": p.get("nrv_note"),
        "pkg_type": _g(pr, "type"), "pkg_material": _g(pr, "material"), "pkg_color": _g(pr, "color"),
        "pkg_dimensions": _g(pr, "dimensions"), "closure_type": _g(pr, "closure_type"),
        "closure_material": _g(pr, "closure_material"), "closure_color": _g(pr, "closure_color"),
        "protective_filling": _g(pr, "protective_filling"),
        "label_material": _g(sec, "label_material"), "label_dimensions": _g(sec, "label_dimensions"),
        "carton_material": _g(sec, "carton_material"), "carton_dimensions": _g(sec, "carton_dimensions"),
        "carton_design": _g(sec, "carton_design"), "leaflet": _g(sec, "leaflet"),
        "org_description": _g(org, "description"), "org_size": _g(org, "size"), "org_color": _g(org, "color"),
        "org_odour": _g(org, "odour"), "org_taste": _g(org, "taste"),
        "lead": _g(hm, "lead"), "cadmium": _g(hm, "cadmium"), "mercury": _g(hm, "mercury"),
    }
    product["coa_packaging"] = ", ".join(clean(x) for x in (_g(pr, "type"), _g(pr, "material"), _g(pr, "color"),
                                                             _g(pr, "dimensions")) if clean(x))
    product = {k: clean(product.get(k)) for k in PRODUCT_KEYS}
    for k in PRODUCT_KEYS:  # every printed text in English, taken from the TDS's own English half
        if k not in NUMERIC_TEXT and product[k]:
            product[k] = english_text(product[k], all_pages)
    fix_package_unit(product)
    for k in ("net_content", "net_content_labeling"):  # English decimal point: '46,2 gr' -> '46.2 gr' (same number)
        product[k] = re.sub(r"\d[\d.]*,\d+", lambda m: fmt_num(to_float(m.group(0))), product[k] or "")
    product["coa_packaging"] = ", ".join(clean(product.get(x)) for x in ("pkg_type", "pkg_material", "pkg_color",
                                                                         "pkg_dimensions") if clean(product.get(x)))

    rows = build_rows(all_pages)
    row_tokens = [_tokens(r[1]) for r in rows]

    def ev(name, hint):
        return find_evidence(name, hint, rows, row_tokens)

    acts, subs, excs, micro, qc = [], [], [], [], []
    for i, a in enumerate(_objects(data.get("actives"), "actives", problems), start=1):
        pg, txt = ev(a.get("name"), a.get("page"))
        acts.append({"row_id": f"A{i}", "name": a.get("name"), "doc_name": ingredient_doc_name(a.get("name"), all_pages), "function": english_function(a.get("function"), a.get("name"), all_pages), "amount": a.get("amount"),
                     "unit": a.get("unit"), "amount_basis": a.get("basis") or "unknown", "nrv_percent": a.get("nrv"), "iu": a.get("iu"),
                     "min_amount": a.get("min"), "max_amount": a.get("max"), "page": pg, "source_text": txt,
                     "needs_review": bool(a.get("review")), "review_reason": a.get("review")})
        for j, s in enumerate(_objects(a.get("subs"), f"subs of {clean(a.get('name')) or i}", problems), start=1):
            spg, stxt = ev(s.get("name"), pg or a.get("page"))
            subs.append({"row_id": f"S{i}.{j}", "parent": a.get("name"), "name": s.get("name"),
                         "doc_name": ingredient_doc_name(s.get("name"), all_pages), "amount": s.get("amount"),
                         "unit": s.get("unit"), "standardization": s.get("std"), "min_amount": s.get("min"),
                         "max_amount": s.get("max"), "page": spg, "source_text": stxt})
    for i, e in enumerate(_objects(data.get("excipients"), "excipients", problems), start=1):
        pg, txt = ev(e.get("name"), e.get("page"))
        excs.append({"row_id": f"E{i}", "name": e.get("name"), "doc_name": ingredient_doc_name(e.get("name"), all_pages), "function": english_function(e.get("function"), e.get("name"), all_pages), "amount": e.get("amount"),
                     "unit": e.get("unit"), "amount_basis": e.get("basis") or "unknown", "page": pg, "source_text": txt,
                     "needs_review": bool(e.get("review")), "review_reason": e.get("review")})
    repair_parent_amounts(acts, subs, all_pages)
    parent_doc = {a["name"]: a["doc_name"] for a in acts}
    subs = [s for s in subs if not (norm(s["doc_name"]) == norm(parent_doc.get(s["parent"])) and  # a copy of its own parent
                                    _same(s["amount"], next((a["amount"] for a in acts if a["name"] == s["parent"]), None)))]
    for i, m in enumerate(_objects(data.get("micro"), "micro", problems), start=1):
        pg, txt = ev(m.get("name"), None)
        name = english_text(m.get("name"), all_pages)
        name = re.sub(r"(?i)^enterobacterias$", "Enterobacteria", clean(name))
        micro.append({"row_id": f"M{i}", "name": name, "limit": micro_limit_text(m.get("limit")), "page": pg, "source_text": txt})
    for i, q in enumerate(_objects(data.get("qc"), "qc", problems), start=1):  # COA quality-control parameters (specifications only)
        pg, txt = ev(q.get("parameter"), None)
        qc.append({"row_id": f"Q{i}", "parameter": english_text(q.get("parameter"), all_pages),
                   "specification": english_text(q.get("specification"), all_pages),
                   "method": q.get("method"), "page": pg, "source_text": txt})

    frames = {"actives": pd.DataFrame(acts, columns=ACT_COLS), "subs": pd.DataFrame(subs, columns=SUB_COLS),
              "excipients": pd.DataFrame(excs, columns=EXC_COLS), "micro": pd.DataFrame(micro, columns=MICRO_COLS),
              "qc": pd.DataFrame(qc, columns=QC_COLS)}
    conflicts = [conflict(c.get("field"), c.get("note"), "model") for c in _objects(data.get("conflicts"), "conflicts", problems)
                 if not only_rounding(c.get("note"))]
    conflicts += [conflict("Model answer", msg, "model") for msg in problems]
    return product, frames, conflicts


def only_rounding(note):
    """A 'conflict' between two printings of the same number ('673.36 mg' vs '673.3614 mg') is not a conflict."""
    vals = re.findall(r"(?<![\w.,])(\d+[.,]\d+|\d+)\s*(?:mg|g|mcg|µg|ug|kg|ml|iu|ui|%|cfu|ufc)\b", clean(note), re.I)
    if len(vals) != 2 or not all(re.search(r"[.,]", v) for v in vals):  # both printed with decimals ('673.36' / '673.3614')
        return False
    a, b = sorted(vals, key=lambda v: len(re.split(r"[.,]", v)[-1]) if re.search(r"[.,]", v) else 0)
    dec = len(re.split(r"[.,]", a)[-1]) if re.search(r"[.,]", a) else 0
    fa, fb = to_float(a), to_float(b)
    return fa is not None and fb is not None and fa != fb and abs(fa - fb) < 0.5 * 10 ** -dec


def conflict(field, description, origin):
    """A contradiction that must be resolved by the reviewer before anything can be generated.
    The id depends on the content, so a changed conflict needs a new resolution."""
    key = f"{origin}|{clean(field)}|{clean(description)}"
    return {"id": hashlib.sha1(key.encode()).hexdigest()[:10], "field": clean(field), "description": clean(description),
            "origin": origin}


# ----------------------------------------------------------------------------
# 5. Evidence for product-level fields (found by Python in the PDF, recomputed on the reviewed values)
# ----------------------------------------------------------------------------

# Derived / internal fields: not expected to be printed verbatim in the TDS.
NO_EVIDENCE_KEYS = {"display_name", "nrv_basis", "coa_packaging"}  # coa_packaging is built from evidenced fields
NUMERIC_KEYS = {"quantity", "unit_weight_value", "tolerance", "daily_dose"}


def tds_tokens(pages):
    """Every word token of the TDS (text + tables), for 'is this wording in the TDS?' checks."""
    toks = set()
    for _, txt, _ in build_rows(pages):
        toks |= _tokens(txt)
    return toks


def wording_in_tds(value, corpus_tokens):
    """Share (0..1) of the value's words that appear in the TDS (small spelling differences tolerated)."""
    target = _tokens(value)
    return 1.0 if not target else _overlap(target, corpus_tokens)


def product_evidence(product, pages):
    """{field: {"value", "page", "source_text", "status"}} for every filled product field.
    status: 'found' (row located), 'number found' (numeric value appears in the TDS), 'not found' (verify manually)."""
    from common import in_numbers, numbers_in, to_float

    rows = build_rows(pages)
    row_tokens = [_tokens(r[1]) for r in rows]
    nums = set()
    for _, txt, _ in rows:
        nums |= numbers_in(txt)
    out = {}
    for key in PRODUCT_KEYS:
        val = clean(product.get(key))
        if not val or key in NO_EVIDENCE_KEYS:
            continue
        if key in NUMERIC_KEYS or not _tokens(val):  # numbers, or values without words such as "19.5 g"
            vals = [to_float(val)] if key in NUMERIC_KEYS else list(numbers_in(val))
            if vals:
                ok = all(v is not None and in_numbers(v, nums) for v in vals)
            else:  # a bare unit such as 'mg' / 'g': look for it as a whole word in the TDS text
                ok = any(re.search(rf"(?<![A-Za-z]){re.escape(val)}(?![A-Za-z])", txt, re.I) for _, txt, _ in rows)
            out[key] = {"value": val, "page": None, "source_text": None, "status": "number found" if ok else "not found"}
            continue
        pg, txt = find_evidence(val, None, rows, row_tokens)
        out[key] = {"value": val, "page": pg, "source_text": txt, "status": "found" if pg else "not found"}
    return out


def find_reg_footnote(pages):
    """The '**Regulation (EU) 1169/2011 ... Minerals 80-145%).' sentence, copied verbatim from the TDS (English part)."""
    full = " ".join(" ".join(p["text"].split()) for p in pages)
    m = re.search(r"\*\*\s*Regulation \(EU\) 1169/2011.*?Minerals\s*80-145%\)\.?", full)
    return m.group(0).strip() if m else None
