"""Small helpers shared by every module."""
import difflib
import math
import re

import pandas as pd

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


UNIT_TO_MG = {"mg": 1.0, "g": 1000.0, "kg": 1e6, "mcg": 0.001, "µg": 0.001, "μg": 0.001, "ug": 0.001}


def clean(v):
    """Any value -> stripped string ('' for None/NaN)."""
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    return str(v).strip()


def to_float(v):
    """'1.530,61' / '7,5' / 12.0 -> float, or None if not a number."""
    s = clean(v).replace(" ", "")
    if not s:
        return None
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def fmt_num(x):
    if abs(x) >= 1e6:  # CFU counts as the TDS prints them: 3000000000 -> '3.00E+09'
        return f"{x:.2E}"
    return f"{x:.4f}".rstrip("0").rstrip(".")


def fmt_amount(amount, unit):
    a = to_float(amount)
    return "" if a is None else f"{fmt_num(a)} {clean(unit)}".strip()


def norm(s):
    return re.sub(r"[^0-9a-z\u00c0-\u024f]+", "", clean(s).lower())


def same(a, b):
    fa, fb = to_float(a), to_float(b)
    if fa is not None and fb is not None:
        return math.isclose(fa, fb, rel_tol=1e-9, abs_tol=1e-12)
    return clean(a) == clean(b)






def unit_word(form, n, title=True):
    """Unit name agreeing with a count: (Capsule, 30) -> 'Capsules'; (Bottle, 1) -> 'Bottle'; (drop, 2) -> 'drops'."""
    f = clean(form)
    if not f:
        return ""
    w = f if to_float(n) == 1 else (f if f.lower().endswith("s") else f + "s")
    return (w[0].upper() + w[1:]) if title else w.lower()


def package_unit(product):
    """What 'quantity per package' counts (Capsule, Bottle, Sachet...). For solid forms it is the dosage form itself;
    for liquids it differs from the dose unit (1 Bottle vs. 'per drop'). Older extractions have no such field."""
    return clean(product.get("package_unit")) or clean(product.get("dosage_form"))


def units_per_package_text(product):
    """'30 Capsules' / '1 Bottle'"""
    q = to_float(product.get("quantity"))
    return f"{fmt_num(q)} {unit_word(package_unit(product), q)}".strip() if q is not None else ""


def heading_text(product):
    """'CANNON 30 Capsules' / 'CURAGEN 1 Bottle'"""
    parts = [clean(product.get("display_name")) or clean(product.get("name")), units_per_package_text(product)]
    return " ".join(p for p in parts if p)


def weight_range(product):
    """(value, min, max) in the TDS unit, computed ONLY from the TDS weight and tolerance."""
    v, t = to_float(product.get("unit_weight_value")), to_float(product.get("tolerance"))
    if v is None or t is None:
        return v, None, None
    return v, v * (1 - t / 100), v * (1 + t / 100)


def weight_sentence(product, spaced_percent=False):
    """'650 mg ± 7.5% (Between 601.25 mg and 698.75 mg)'"""
    v, lo, hi = weight_range(product)
    if v is None:
        return ""
    u, t = clean(product.get("unit_weight_unit")), to_float(product.get("tolerance"))
    pct = f" ± {fmt_num(t)}{' ' if spaced_percent else ''}%" if t is not None else ""
    rng = f" (Between {fmt_num(lo)} {u} and {fmt_num(hi)} {u})" if lo is not None else ""
    return f"{fmt_num(v)} {u}{pct}{rng}".strip()


def numbers_in(text):
    """All numbers in a text, trying both '1.500' = 1500 and 1.5 readings."""
    out = set()
    for m in re.findall(r"\d+(?:[.,]\d+)?\s*[Ee]\s*[+\-]?\s*\d+", text):  # '3,00E+09 CFU'
        try:
            out.add(float(re.sub(r"\s", "", m).replace(",", ".")))
        except ValueError:
            pass
    for tok in re.findall(r"\d[\d.,]*\d|\d", text):
        variants = []
        if "," in tok and "." in tok:
            variants.append(tok.replace(".", "").replace(",", ".") if tok.rfind(",") > tok.rfind(".") else tok.replace(",", ""))
        elif "," in tok:
            variants += [tok.replace(",", "."), tok.replace(",", "")]
        elif "." in tok:
            variants.append(tok)
            parts = tok.split(".")
            if all(len(x) == 3 for x in parts[1:]):
                variants.append(tok.replace(".", ""))
        else:
            variants.append(tok)
        for v in variants:
            try:
                out.add(float(v))
            except ValueError:
                pass
    return out


def in_numbers(value, nums):
    return any(math.isclose(value, n, rel_tol=1e-6, abs_tol=1e-9) for n in nums)


# ----------------------------------------------------------------------------
# Ingredient names printed in the documents (deterministic, never adds words: only removes / re-cases)
# ----------------------------------------------------------------------------

# Supplier internal codes: '(2-CORDYCEPS.7)', '(6-AC.CELULOSA.102)r', '(6-AG.ESTEARATO.MG)', '(Red46/Red46)'.
# Deliberately narrow so '(2.5%)', '(E-172)', '(5-MTHF)', '(Cel 102)' are never touched.
# PDF text extraction sometimes inserts a space after the hyphen: '(6- AG.DIOXIDOSILICIO)'.
_CODE_RE = re.compile(r"\s*\((?:\d+(?:\.\d+)?-\s?[A-Z0-9][A-Z0-9]*(?:[.\-][A-Z0-9.,%]+)+|\d+(?:\.\d+)?-\s?[A-Z]{6,}|[A-Za-z]+\d+/[A-Za-z]+\d+)\)[a-z]?(?!\w)")
_FUNCTION_RE = re.compile(r"\s*\((?:[a-z\- ]*agent|sweeteners?|flavou?rings?|preservatives?|colou?rs?|emulsifiers?|"
                          r"antioxidants?|thickeners?|stabili[sz]ers?|acidity regulators?|humectants?)\)", re.I)
_MARK_RE = re.compile(r"\s*\(\*+\)")
STOPWORDS = {"IN", "OF", "AND", "THE", "FOR", "WITH", "OR", "ON", "TO", "AS", "BY", "FROM"}
# Kept in capitals when a name is re-cased (words of up to 3 letters are kept anyway).
ACRONYMS = {"HPMC", "MSM", "DHA", "EPA", "MCT", "GABA", "NAC", "DNA", "RNA", "ALA", "PQQ", "HMB", "BCAA", "EGCG", "NADH", "ATP",
            "FOS", "GOS", "CBD", "SAMe", "CMC", "HPC", "PVP", "PEG", "MCC", "USP", "EFSA"}


def _sentence_case(s):
    """'PRIMAVIE (SHILAJIT) 50% FULVIC ACIDS' -> 'Primavie (Shilajit) 50% fulvic acids'. Only when most words are in
    capitals; words with digits (E460) and short acronyms in mixed names are left alone."""
    words = re.findall(r"[A-Za-z]{3,}", s)
    caps = [w for w in words if w.isupper() and w not in ACRONYMS]
    if len(caps) < 2 or len(caps) * 2 <= len(words):  # only names written mostly in capitals
        return s

    def recase(m):
        w = m.group(0)
        if w in STOPWORDS:  # 'IN', 'OF', 'AND' ... are ordinary words
            return w.lower()
        if w in ACRONYMS:
            return w
        if len(w) <= 3:  # short words: abbreviations stay (MTC, TG, '1.0 MIO', 'UI/G'), ordinary words do not (OIL, DRY)
            before, after = s[max(0, m.start() - 2):m.start()], s[m.end():m.end() + 1]
            if not re.search(r"[AEIOU]", w) or re.search(r"[\d/]", before) or after == "/":
                return w
        return w.lower()

    out = re.sub(r"\b[A-Z]{2,}\b", recase, s)
    out = re.sub(r"(^|\(\s*)([a-z])", lambda m: m.group(1) + m.group(2).upper(), out)  # first letter, and after '('
    return out


# ---------------------------------------------------------------------------- English halves of bilingual TDS text
# Words that show a text is (still) the Spanish half of an 'ES // EN' TDS line.
SPANISH_WORDS = re.compile(
    r"\b(ra[ií]z|extracto|seco|[áa]cidos?|celulosa|di[oó]xido|estearato|c[áa]psulas?|vegetal|agente|polisac[áa]ridos|"
    r"adenosina|manitol|whitan[óo]lidos|estuche|gramos|envase|tapa|tap[oó]n|etiqueta|caja|cartón|prospecto|frasco|"
    r"vidrio|blanco|[áa]mbar|aportado|cliente|papel|colores|l[ií]quido|polvo|sobres?|conservar|lugar|fresco|"
    r"a[ñn]os|fecha|fabricaci[oó]n|dise[ñn]o|s[oó]lido|tama[ñn]o|algod[oó]n|bolsa|transparente|rosca|sello|"
    r"inducci[oó]n|polipropileno|cuatricromia|acabado|brillo|ausencia|bacterias|mes[oó]filas|mohos|levaduras|"
    r"bisglicinato|gluconato|clorhidrato|piridoxina|parte|a[ée]rea|antiaglomerante|"
    r"carga|recubrimiento|verde|semitransparente|ufc|valer[ée]nicos|flavonoides|melatonina|vitamina|magnesio|hierro|"
    r"cinc|curcuminoides|pildoreros?|complemento|alimenticio|hidroxipropil\w*|formato|apariencia|olor|sabor|"
    r"caracter[ií]stico|cumple|tipo|relleno|conforme|contenido|m[aá]ximo|al[ée]rgenos|anexo|metales|pesados|"
    r"tratamiento|irradiaci[oó]n|libre|pesticidas|plaguicidas|nanomateriales|acondicionamiento|primario|producto|"
    r"fabricado|cumplimiento|requisitos|legislaci[oó]n|seguridad|alimentaria|hidrocarburos|arom[aá]ticos|"
    r"polic[ií]clicos|ogm|del?(?=\s+[a-záéíóúñ]))\b", re.I)  # 'de' only as a word: 'de silicio', not 'de-ionised' 
_PAIR = re.compile(r"\s*//\s*")


def looks_spanish(text):
    """Supplier codes such as '(5-BISGLICINATO.MG20)' are ignored: they are not words of the printed name."""
    return bool(SPANISH_WORDS.search(_CODE_RE.sub("", clean(text))))


def english_half(text):
    """English half of a bilingual 'ES // EN' TDS value, taken from the value itself (never translated):
    'Blanco // White' -> 'White'; 'Algodón // Cotton Bolsa silica-gel // Silica-gel bag' -> 'Cotton, Silica-gel bag';
    'Bisglicinato de Magnesio 20% CD / Magnesium bisglicinate 20% DC' -> 'Magnesium bisglicinate 20% DC'.
    Anything it cannot split safely is returned unchanged (and the checks flag it if it still looks Spanish)."""
    s = clean(text)
    parts = [p.strip() for p in _PAIR.split(s)]
    if len(parts) >= 2 and not looks_spanish(parts[0]):
        # 'PVDC // Aluminium' is two materials, not a translation: only a Spanish left side is dropped.
        # 'Curcuminoids // Curcuminoids' (both halves the same) is printed once.
        return parts[0] if len(parts) == 2 and norm(parts[0]) == norm(parts[1]) else s
    if len(parts) == 2:
        return parts[1] if parts[1] and not looks_spanish(parts[1]) else s
    if len(parts) > 2:  # several pairs in one value: each middle part is '<English of pair k> <Spanish of pair k+1>'
        out = []
        for mid in parts[1:-1]:
            words = mid.split()
            cut = next((i for i in range(1, len(words)) if looks_spanish(words[i])), None)
            if cut is None:
                return s
            out.append(" ".join(words[:cut]))
        out.append(parts[-1])
        return s if any(looks_spanish(o) or not o for o in out) else ", ".join(out)
    m = re.match(r"^(.+?)\s+/\s+(.+)$", s)  # single slash, only when the left side is clearly Spanish
    if m and looks_spanish(m.group(1)) and not looks_spanish(m.group(2)):
        return m.group(2).strip()
    return s


_LABEL_STOP = re.compile(r"\s+(?:\(Dise|Tama[ñn]o\b|Dise[ñn]o\b|Dimensiones\b|Material:|Otros\b|Material\b\s*//|"
                         r"[A-ZÁÉÍÓÚ][\wáéíóúñ ]{0,30}?\s*//)")


def english_from_tds(value, pages):
    """A value that is still Spanish -> the English text that follows it after '//' (or '/') in the TDS itself
    ('Blanco' -> 'White' from 'Color // Colour Blanco // White'). Table cells first, then text lines. If no English
    half is printed next to it, the value is returned unchanged (and stays flagged for the reviewer)."""
    v = clean(value)
    if not v or not looks_spanish(v):
        return v
    pat = re.compile(r"(?<!\w)" + r"\s+".join(map(re.escape, v.split())) + r"\s*/{1,2}\s*(.+)", re.I)
    blobs = [c for p in pages or [] for t in p.get("tables", []) for r in t for c in r if c] + \
            [ln for p in pages or [] for ln in p.get("text", "").splitlines()]
    for b in blobs:
        m = pat.search(clean(b))
        if not m:
            continue
        tail = re.sub(r"(\w-)\s+(?:Material:|Tama[ñn]o|Color)\s+", r"\1", m.group(1))  # 'Four- Material: colour'
        eng = _LABEL_STOP.split(" " + tail)[0].strip(" .;,")
        if eng and not looks_spanish(eng) and not eng.endswith("-"):
            return eng
    return v


def _word_match(a, b):
    """Word-by-word likeness, any order ('Hialuronato sódico' ~ 'Sodium hyaluronate')."""
    wa, wb = re.findall(r"[a-záéíóúñ]{3,}", a.lower()), re.findall(r"[a-záéíóúñ]{3,}", b.lower())
    if not wa or not wb:
        return 0.0
    return sum(max(difflib.SequenceMatcher(None, x, y).ratio() for y in wb) for x in wa) / len(wa)


def bilingual_english(text):
    """Ingredient line 'ES // EN' or 'ES / EN' -> EN. The TDS always prints Spanish first; the split is taken where the
    two halves are most alike (cognates: 'L-Taurina // L-Taurine', 'Cromo // Chromium'), so slashes inside a name
    ('>50%/ (700 UI) polvo/ NATURAL VITAMIN E ...') do not cut it. A single '/' is split only when the halves are alike."""
    s = _CODE_RE.sub("", clean(text))  # supplier codes are not part of either half
    letters = lambda t: re.sub(r"[^a-z]", "", t.lower())
    best = None
    for m in re.finditer(r"\s*(//?)\s*", s):
        left, right = s[:m.start()].strip(), s[m.end():].strip()
        if not re.search(r"[A-Za-z]{3}", left) or not re.search(r"[A-Za-z]{3}", right):
            continue
        la, lb = len(letters(left)), len(letters(right))
        if min(la, lb) < 0.5 * max(la, lb):  # 'Zinc citrate / Zinc', '... polvo/ ... / 700 IU POWDER': not a translation
            continue
        r = max(difflib.SequenceMatcher(None, letters(left), letters(right)).ratio(), _word_match(left, right))
        need = 0.2 if m.group(1) == "//" else 0.65
        score = r * min(la, lb) / max(la, lb)  # prefer the split with halves of similar length
        if r >= need and (best is None or score > best[0]):
            best = (score, right)
    return best[1] if best else s


def document_name(name):
    """TDS ingredient name -> name printed in the COC / FPS: supplier codes, '(bulking agent)'-style function
    repeats (the function has its own column) and '(*)' markers removed; ALL-CAPS names put in sentence case."""
    s = bilingual_english(clean(name))  # 'L-Taurina // L-Taurine' -> 'L-Taurine' (split where the halves are alike)
    s = english_half(s)  # 'Gluconato de Zinc // Zinc gluconate (5-GLUCONATO.ZN)' -> 'Zinc gluconate (...)'
    s = re.sub(r"\s*\(\d+(?:\.\d+)?-\s?[A-Z][A-Z0-9.\-,%]*$", "", s)  # code cut off by the TDS cell: '(5-BISGLICINATO.ZN28'
    s = re.sub(r"^\d+(?:\.\d+)?-(?=[A-ZÁÉÍÓÚ]{5})", "", s)  # leading supplier code: '4-VITAMINA A ...', '6-MALTODEXTRINA ...'
    s = re.sub(r"(?<=[A-Za-z])- (?=[a-z])|(?<=\b[LD])- (?=[A-Za-z])", "-", s)  # 'L- Carnitine', 'anti- caking'
    s = _CODE_RE.sub("", s)
    s = _FUNCTION_RE.sub("", s)
    s = _MARK_RE.sub("", s)
    s = re.sub(r"\(\s*\)", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return _sentence_case(s)


def printed_name(row):
    """Name used in the documents: the reviewed 'doc_name' column, falling back to the TDS name."""
    return clean(row.get("doc_name")) or clean(row.get("name"))


def sub_label(sub_row, parent_name):
    """Sub-component label; the standardization is added only if the parent name does not already state it
    ('Fulvic acids' under 'Primavie (Shilajit) 50% fulvic acids', not 'Fulvic acids (50%)')."""
    label, std = printed_name(sub_row), clean(sub_row.get("standardization"))
    squash = lambda t: re.sub(r"\s+", "", t).replace(",", ".").lower()
    if std and squash(std) not in squash(parent_name):
        label += f" ({std})"
    return label


def shelf_life_text(value):
    """Shelf life as printed in the documents: '<duration> from manufacturing date'.
    The model sometimes returns the whole TDS sentence ('3 years from manufacturing date, keeping it closed in its
    original packaging...'); the templates already carry the 'keep it closed' wording, so only the duration is used."""
    s = clean(value)
    if not s:
        return ""
    m = re.match(r"\s*(\d+(?:[.,]\d+)?\s*(?:years?|months?))\b", s, re.I)
    if m:
        return f"{m.group(1)} from manufacturing date"
    return s if re.search(r"manufactur", s, re.I) else f"{s} from manufacturing date"


def iu_text(row):
    """'200 IU' when the row has International Units per unit (read from the TDS 'IU / drop' column), else ''.
    Printed as is: IU per unit is never converted (unlike %NRV, which the TDS may give per daily dose)."""
    v = to_float(row.get("iu"))
    return f"{fmt_num(v)} IU" if v is not None and v > 0 else ""  # 0 / negative / text: never printed (validation blocks it)


def nrv_per_unit(nrv, basis, daily_dose):
    """%NRV printed in the TDS -> %NRV for ONE unit (capsule / sachet).
    The TDS value is usually for the whole daily dose: 3 capsules a day -> divide by 3; 1 a day -> unchanged.
    Returns None when it cannot be converted safely (unknown basis, or daily dose missing)."""
    v = to_float(nrv)
    if v is None:
        return None
    b = clean(basis).lower()
    if b == "per_unit":
        return v
    if b == "per_daily_dose":
        d = to_float(daily_dose)
        return round(v / d, 2) if d and d > 0 else None
    return None
