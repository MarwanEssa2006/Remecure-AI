"""
Registration Declaration + Hormones-Steroids Free Certificate (one-page company declarations).

Data from the TDS (same values as the COC/COA):
  heading  "[Product Name] [Quantity] [Dosage Form]"  -> heading_text(product), e.g. "CANNON 30 Capsules" / "CURAGEN 1 Bottle"
  sentence "[Product Name]" / "[Dosage Form]"         -> product name used in documents + plural dose unit ("capsules")
  "Date:"                                             -> issue date (today), never the TDS date
Not in the TDS: the registration countries. They come from the reviewer (pre-filled with the template's list).
The hormones/steroids certificate is a claim: hormone_free_checks() looks for ingredients in the TDS that contradict it
(hormones, steroids, ethanol, porcine material, cannabinoids...) and for gelatin of unstated origin.
The templates are clean Word files: only the text is replaced, layout, logo, watermark and signature stay as designed.
"""
import datetime
import io
import re

from docx import Document

from common import clean, heading_text, unit_word
from doc_config import SIGNATORY_NAME, SIGNATORY_TITLE, TEMPLATE_SIGNATORY_MARKER
from docx_utils import PLACEHOLDER_RE, apply_signatory, par_text, set_text, xp

COUNTRY_INTRO = "following countries:"
COUNTRY_PLACEHOLDER = "[Country N]"


# ---------------------------------------------------------------- shared
def _paragraph(doc, marker, kind):
    p = next((p for p in doc.paragraphs if marker in par_text(p)), None)
    if p is None:
        raise RuntimeError(f"The {kind} template has no paragraph containing '{marker}'. Check that the right template is loaded.")
    return p


def _names(product):
    name = clean(product.get("display_name")) or clean(product.get("name"))
    form = clean(product.get("dosage_form"))
    return name, (unit_word(form, 2, title=False) if form else "")


def _fill_common(doc, product, kind):
    name, form = _names(product)
    if not name:
        raise RuntimeError("Product name is empty - fill it in the review table first.")
    if not form:
        raise RuntimeError("Dosage form is empty - fill it in the review table first.")
    set_text(_paragraph(doc, "[Product Name] [Quantity]", kind), heading_text(product))
    date_p = _paragraph(doc, "Date:", kind)
    set_text(date_p, "Date: " + datetime.date.today().strftime("%d/%m/%Y"))  # issue date, not the TDS date
    return name, form


def _finish(doc, kind, required):
    notes = apply_signatory(doc, TEMPLATE_SIGNATORY_MARKER, SIGNATORY_NAME, SIGNATORY_TITLE)
    out = io.BytesIO()
    doc.save(out)
    data = out.getvalue()
    check = Document(io.BytesIO(data))
    full = " ".join("".join(xp(p, ".//w:t/text()")) for p in xp(check.element.body, ".//w:p"))
    left = sorted(set(PLACEHOLDER_RE.findall(full)))
    if left:
        notes.append(f"Output check: template placeholders left in the {kind}: " + ", ".join(left))
    notes += [f"Output check: expected text not found: '{t}'" for t in required if t and t not in full]
    return data, notes


def _join_countries(countries):
    c = [x for x in countries if x]
    return c[0] if len(c) == 1 else ", ".join(c[:-1]) + " and " + c[-1]


# ---------------------------------------------------------------- Registration Declaration
def registration_countries(template_bytes):
    """Countries already written in the template sentence (before '[Country N]'), e.g. ['Denmark', 'Spain', 'Portugal']."""
    doc = Document(io.BytesIO(template_bytes))
    p = next((p for p in doc.paragraphs if COUNTRY_INTRO in par_text(p)), None)
    if p is None:
        return []
    tail = par_text(p).split(COUNTRY_INTRO, 1)[1].split(COUNTRY_PLACEHOLDER)[0]
    tail = re.sub(r"\band\s*$", "", tail.strip()).strip(" .,")
    return [c.strip() for c in re.split(r",|\band\b", tail) if c.strip()]


def parse_countries(text):
    """'Denmark, Spain and Portugal' / one per line -> ['Denmark', 'Spain', 'Portugal'] (order kept, duplicates removed)."""
    out = []
    for c in re.split(r"[,\n;]|\band\b", text or ""):
        c = c.strip(" .")
        if c and c.lower() not in {x.lower() for x in out}:
            out.append(c)
    return out


def build_registration(template_bytes, product, countries):
    """Returns (docx_bytes, notes). countries = list typed/confirmed by the reviewer (not TDS data)."""
    countries = [c for c in (countries or []) if clean(c)]
    if not countries:
        raise RuntimeError("No registration country given.")
    doc = Document(io.BytesIO(template_bytes))
    name, form = _fill_common(doc, product, "Registration Declaration")
    p = _paragraph(doc, COUNTRY_INTRO, "Registration Declaration")
    head = par_text(p).split(COUNTRY_INTRO, 1)[0].replace("[Product Name]", name).replace("[Dosage Form]", form)
    set_text(p, f"{head}{COUNTRY_INTRO} {_join_countries(countries)}.")
    notes = ["Registration countries are not in the TDS - they were entered in the app. Confirm them before issuing."]
    data, more = _finish(doc, "Registration Declaration", [heading_text(product), _join_countries(countries)])
    return data, notes + more


# ---------------------------------------------------------------- Hormones-Steroids Free Certificate
# (pattern, severity, reason). Matched as whole words in ingredient names (actives, sub-components, excipients).
_INGREDIENT_RULES = [
    (r"melatonin|dhea|dehydroepiandrosterone|pregnenolone|testosterone|o?estrogens?|o?estradiol|progesterone|"
     r"somatotropin|growth hormone|hgh|thyroxine|thyroid|insulin|oxytocin", "CRITICAL", "hormone"),
    (r"cortisol|hydrocortisone|cortisone|prednisolone|prednisone|dexamethasone|betamethasone|nandrolone|"
     r"anabolic|steroids?|androstenedione", "CRITICAL", "steroid"),
    (r"ethanol|ethyl alcohol", "CRITICAL", "alcohol (ethanol)"),
    (r"porcine|pork|pig|swine|lard", "CRITICAL", "pork-derived"),
    (r"cannabidiol|cbd|thc|tetrahydrocannabinol|kratom|kava|ephedrine|ephedra|yohimbine|synephrine|dmaa|phenibut",
     "CRITICAL", "psychotropic / stimulant drug"),
    (r"alcohol", "WARNING", "contains an 'alcohol' (check that it is not ethanol, e.g. polyvinyl or fatty alcohols are not)"),
    (r"isoflavones?|phytoestrogens?|tribulus|ecdysterone|beta-ecdysone", "WARNING",
     "plant compound sometimes regarded as hormone-like - confirm the declaration with Regulatory"),
]
_GELATIN = re.compile(r"\bgelatine?\b", re.I)
_GELATIN_SAFE = re.compile(r"\b(bovine|beef|fish|marine|halal|cattle)\b", re.I)
_PORK_TEXT = re.compile(r"\b(porcine|pork|swine|pig)\b", re.I)


def hormone_free_checks(product, actives, subs, excs, pages):
    """Flags {severity, where, issue} for the Hormones-Steroids Free Certificate only. CRITICAL blocks that certificate."""
    flags = []
    rows = [("Active", r) for _, r in actives.iterrows()] + [("Sub-component", r) for _, r in subs.iterrows()] + \
           [("Excipient", r) for _, r in excs.iterrows()]
    page_texts = [(pg["page"], pg["text"]) for pg in (pages or [])]  # read_pdf() pages
    text = "\n".join(t for _, t in page_texts)
    for where, r in rows:
        name = " ".join(clean(r.get(k)) for k in ("name", "doc_name", "function") if clean(r.get(k)))
        if not name:
            continue
        for pat, sev, why in _INGREDIENT_RULES:
            if why.startswith("contains an 'alcohol'") and re.search(r"ethanol|ethyl alcohol", name, re.I):
                continue
            # Spanish / Latin spellings count too: 'Melatonina', 'testosterona', 'progesterona' (MyoCure TDS, live QA)
            if re.search(rf"\b({pat})(?:a|e|o|as|es|os)?\b", name, re.I):
                flags.append({"severity": sev, "where": f"{where}: {clean(r.get('name'))}",
                              "issue": f"Ingredient looks {why}: contradicts 'free from hormones, steroids, psychotropic "
                                       "drugs, alcohol & pork derivatives'." if sev == "CRITICAL" else f"Ingredient {why}."})
                break
        if _GELATIN.search(name) and not _GELATIN_SAFE.search(name) and not _GELATIN_SAFE.search(text):
            flags.append({"severity": "WARNING", "where": f"{where}: {clean(r.get('name'))}",
                          "issue": "Gelatin of unstated origin (could be porcine). Confirm the source before declaring "
                                   "'free from pork derivatives'."})
    for i, page in page_texts:
        m = _PORK_TEXT.search(page)
        if m:
            s = max(0, m.start() - 60)
            flags.append({"severity": "CRITICAL", "where": f"TDS page {i}",
                          "issue": f"The TDS mentions '{m.group(0)}': ...{page[s:m.end() + 60].strip()}... "
                                   "The pork-free declaration cannot be issued until this is clarified."})
            break
    return flags


def build_hormone_free(template_bytes, product):
    """Returns (docx_bytes, notes). Call only when hormone_free_checks() has no CRITICAL flag."""
    doc = Document(io.BytesIO(template_bytes))
    name, form = _fill_common(doc, product, "Hormones-Steroids Free Certificate")
    p = _paragraph(doc, "Hereby we declare", "Hormones-Steroids Free Certificate")
    set_text(p, par_text(p).replace("[Product Name]", name).replace("[Dosage Form]", form))
    return _finish(doc, "Hormones-Steroids Free Certificate", [heading_text(product), f"{name} {form}"])
