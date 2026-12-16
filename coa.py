"""Certificate of Analysis: fills the official COA template.

A TDS gives SPECIFICATIONS, never batch results. So:
- the 'Specification' column is filled from the reviewed TDS data (same rules as the FPS: TDS values only, nothing derived);
- the 'Result' column is filled ONLY with results the reviewer typed in, each with a lab-report reference
  (checked by validate.validate_coa). Nothing is calculated, and a specification is never copied into a result."""
import copy
import datetime
import io
import re

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from common import (clean, fmt_amount, iu_text, fmt_num, heading_text, norm, printed_name, shelf_life_text, sub_label, to_float, unit_word,
                    units_per_package_text, weight_sentence)
from doc_config import SIGNATORY_NAME, SIGNATORY_TITLE, TEMPLATE_SIGNATORY_MARKER
from docx_utils import (apply_signatory, check_output, clear_cell_border, compact_layout, drop_row_height, fix_signature,
                        keep_last_row_with_next, no_split_rows, normalize_typography, relocate_watermark, set_text, shrink_tall_rows)

ROW_GAP_TWIPS = "100"  # 5 pt above each ingredient line of the assay (same on all columns so the row stays level)
HEAVY_METALS = [(1, "Lead", "lead"), (2, "Cadmium", "cadmium"), (3, "Mercury", "mercury")]
ORGANOLEPTIC = [(1, "Product description", "org_description"), (2, "Product size", "org_size"),
                (3, "Final product weight", None), (4, "Final product color", "org_color"), (5, "Odour", "org_odour"),
                (6, "Taste", "org_taste")]


def _assay_spec(lo, hi, unit):
    """Assay limits exactly as printed in the TDS. Nothing is ever derived (no automatic ±20%)."""
    lo_f, hi_f = to_float(lo), to_float(hi)
    if lo_f is None or hi_f is None:
        return ""
    return f"Between {fmt_num(lo_f)} and {fmt_num(hi_f)} {clean(unit)}".strip()


def _subs_of(subs, active):
    return subs[subs["parent"].map(norm) == norm(active["name"])]


def coa_tests(product, actives, subs, micro, qc):
    """Every COA line that has a Result cell, in document order: [{"key", "section", "test", "specification"}].
    The key only depends on the test itself, so results typed by the reviewer stay attached to the right line."""
    tests = []

    def add(section, test, spec, key_extra=""):
        tests.append({"key": f"{section}|{norm(key_extra)}|{norm(test)}", "section": section, "test": test,
                      "specification": clean(spec)})

    for _, a in actives.iterrows():
        pname = printed_name(a)
        add("Assay", f"{pname} {fmt_amount(a['amount'], a['unit'])}".strip(), _assay_spec(a["min_amount"], a["max_amount"], a["unit"]))
        for _, s in _subs_of(subs, a).iterrows():
            add("Assay", f"{sub_label(s, pname)} {fmt_amount(s['amount'], s['unit'])}".strip(),
                _assay_spec(s["min_amount"], s["max_amount"], s["unit"]), key_extra=pname)
    for _, label, key in HEAVY_METALS:
        add("Heavy metals", label, product.get(key))
    for _, m in micro.iterrows():
        if clean(m["name"]):
            add("Microbiology", clean(m["name"]), m["limit"])
    for _, label, key in ORGANOLEPTIC:
        add("Organoleptic", label, product.get(key) if key else weight_sentence(product, spaced_percent=True))
    for _, q in qc.iterrows():
        if clean(q["parameter"]):
            add("Quality control", _qc_label(q), q["specification"])
    return tests


# ----------------------------------------------------------------------------
# Compliance statements: printed only when supported by evidence
# ----------------------------------------------------------------------------

MICRO_COMPLIANCE_RE = re.compile(r"complies with the microbiological criteria", re.I)
_SUP = {"⁰": "0", "¹": "1", "²": "2", "³": "3", "⁴": "4", "⁵": "5", "⁶": "6", "⁷": "7", "⁸": "8", "⁹": "9"}
_EXP = r"([⁰¹²³⁴⁵⁶⁷⁸⁹]+|\^\s*\d+|\d+)"
_NEGATIVE_RE = re.compile(r"absen|not detected|\bn\.?d\.?\b|negative", re.I)
_POSITIVE_RE = re.compile(r"\bpresen|(?<!not )\bdetected\b|positive", re.I)
_LIMIT_RE = re.compile(r"not more than|\bnmt\b|≤|<|\bmax|less than|up to", re.I)


def _exp(tok):
    return int("".join(_SUP.get(c, c) for c in tok.replace("^", "").strip()))


def _count(text):
    """Microbial count in a spec or result: '10⁶ cfu/g', '1 x 10^3', '1.5×10³', '<10 cfu/g', '100' -> float, else None."""
    t = clean(text).replace(",", ".")
    m = re.search(r"(\d+(?:\.\d+)?)\s*[x×*]\s*10\s*" + _EXP, t)
    if m:
        return float(m.group(1)) * 10 ** _exp(m.group(2))
    m = re.search(r"\b10\s*([⁰¹²³⁴⁵⁶⁷⁸⁹]+|\^\s*\d+)", t)
    if m:
        return float(10 ** _exp(m.group(1)))
    m = re.search(r"(\d+(?:\.\d+)?)\s*[eE]\s*([+-]?\d+)", t)
    if m:
        return float(m.group(1)) * 10 ** int(m.group(2))
    m = re.search(r"\d+(?:\.\d+)?", t)
    return float(m.group(0)) if m else None


def micro_verdict(result, spec):
    """'pass' / 'fail' / 'unknown': does a typed microbiology RESULT meet the TDS acceptance criterion?
    Deliberately strict: anything that cannot be read with certainty is 'unknown'."""
    r, s = clean(result), clean(spec)
    if not r or not s:
        return "unknown"
    if re.search(r"absen|not detected", s, re.I):  # 'Should be absent in 25 g'
        if _POSITIVE_RE.search(r):
            return "fail"
        return "pass" if _NEGATIVE_RE.search(r) else "unknown"
    if _LIMIT_RE.search(s):  # 'Not more than 10⁶ cfu/g', '≤ 10² cfu/g'
        if _POSITIVE_RE.search(r):
            return "unknown"
        if _NEGATIVE_RE.search(r):
            return "pass"
        limit, value = _count(s), _count(r)
        if limit is None or value is None:
            return "unknown"
        return "pass" if value <= limit else "fail"
    return "unknown"


def micro_compliance(tests, results):
    """(include_statement, reasons). The microbiological compliance sentence is printed ONLY when every microbiology
    line has a result with a lab reference and every result is verified against its acceptance criterion."""
    micro = [t for t in tests if t["section"] == "Microbiology"]
    if not micro:
        return False, ["no microbiological specification"]
    reasons = []
    for t in micro:
        r = results.get(t["key"]) or {}
        res, ref = clean(r.get("result")), clean(r.get("reference"))
        if not res:
            reasons.append(f"{t['test']}: no result")
            continue
        if not ref:
            reasons.append(f"{t['test']}: result without lab report reference")
        verdict = micro_verdict(res, t["specification"])
        if verdict == "fail":
            reasons.append(f"{t['test']}: result '{res}' does not meet '{t['specification']}'")
        elif verdict == "unknown":
            reasons.append(f"{t['test']}: result '{res}' cannot be verified against '{clean(t['specification']) or '(no criterion)'}'")
    return not reasons, reasons


_REG_RE = re.compile(r"(?<!\d)\d{2,4}/\d{1,4}(?!\d)")  # regulation numbers: 1169/2011, 1999/2, 2009/32, 10/2011


def statement_supported(text, pages):
    """A fixed declaration of the COA is kept only if the source TDS states it: one TDS page must contain every
    regulation number of the statement and most of its words (all of them when it cites no regulation)."""
    from extract import _overlap, _tokens

    words, ids = _tokens(text), set(_REG_RE.findall(text))
    if not words:
        return False
    for p in pages or []:
        blob = p["text"] + "\n" + "\n".join(" ".join(r) for t in p["tables"] for r in t)
        if all(re.search(rf"(?<!\d){re.escape(i)}(?!\d)", blob) for i in ids):
            if _overlap(words, _tokens(blob)) >= (0.7 if ids else 0.9):
                return True
    return False


def tds_declarations(pages):
    """The declarations the TDS itself prints in its 'Additional information' table, in English (the English half of
    each 'ES // EN' row, plus its status such as 'COMPLIES'). Footnotes about the manufacturer are skipped."""
    from common import english_half, looks_spanish

    out = []
    for p in pages or []:
        for t in p.get("tables", []):
            if not t or not re.search(r"additional information", " ".join(t[0]), re.I):
                continue
            for r in t[1:]:
                cells = [clean(c) for c in r if clean(c)]
                if not cells or re.match(r"^\d+\s", cells[0]) or re.search(r"rioja nature pharma", cells[0], re.I):
                    continue
                text = english_half(cells[0])
                status = english_half(cells[1]) if len(cells) > 1 else ""
                if "//" in text or looks_spanish(text) or (status and looks_spanish(status)):
                    continue  # no clean English half: never printed half-translated
                text = re.sub(r"\s+", " ", f"{text} {status}").strip()
                if text not in out:
                    out.append(text)
    return out


def _covered(declaration, kept):
    """A TDS declaration is already printed when a kept template declaration says the same thing."""
    from extract import _overlap, _tokens

    a = _tokens(declaration)
    return any(a and (_overlap(a, _tokens(k)) >= 0.6 or _overlap(_tokens(k), a) >= 0.8) for k in kept)


def _write_declaration(tc, text):
    """'Allergens (Reg. EU 1169/2011 - Annex II) COMPLIES' -> subject and status bold, the reference in normal weight
    (the template's own style)."""
    p = Paragraph(tc.findall(qn("w:p"))[0], None)
    for extra in tc.findall(qn("w:p"))[1:]:
        tc.remove(extra)
    m = re.match(r"^(.*?)(\s*\(.*\))(.*)$", text)
    parts = [(m.group(1), True), (m.group(2), False), (m.group(3), True)] if m else [(text, True)]
    runs = p.runs
    proto = copy.deepcopy(runs[0]._r) if runs else None
    for r in runs:
        r._r.getparent().remove(r._r)
    for chunk, bold in parts:
        if not chunk:
            continue
        r_el = copy.deepcopy(proto) if proto is not None else OxmlElement("w:r")
        p._p.append(r_el)
        run = Run(r_el, p)
        run.text = chunk
        run.bold = bold


def coa_statements(template_bytes):
    """The fixed declarations of the template's 'Additional information' table (header and placeholder excluded)."""
    doc = Document(io.BytesIO(template_bytes))
    t_add = doc.tables[5]
    return [clean(r.cells[0].text) for r in list(t_add.rows)[1:]
            if clean(r.cells[0].text) and "[Additional information" not in r.cells[0].text]


def _qc_label(q):
    """Parameter + method code, without repeating a method the parameter text already contains."""
    param, method = clean(q["parameter"]), clean(q.get("method"))
    if method and re.sub(r"\W", "", method).lower() not in re.sub(r"\W", "", param).lower():
        return f"{param} ({method})"
    return param


def _set_before(p, twips):
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        p.insert(0, ppr)
    sp = ppr.find(qn("w:spacing"))
    if sp is None:
        sp = OxmlElement("w:spacing")
        ppr.append(sp)
    sp.set(qn("w:before"), twips)


def _rebuild_assay(table, unit_lower, actives, subs, result):
    """Template: a fixed block of 6 rows with placeholder lines. Rebuilt as one row per ingredient / sub-component
    (same paragraph formats, the template's borderless inside of the block), so every Result and Specification
    stays level with its own line, whatever the number of ingredients."""
    rows = list(table.rows)
    r1, r2 = rows[1]._tr, rows[2]._tr
    first_left = r1.findall(qn("w:tc"))[0].findall(qn("w:p"))
    p_assay, p_each = copy.deepcopy(first_left[0]), copy.deepcopy(first_left[1])
    tcs2 = r2.findall(qn("w:tc"))
    p_ing, p_sub = (copy.deepcopy(p) for p in tcs2[0].findall(qn("w:p"))[:2])  # p_sub carries the template's dash bullet
    p_res = copy.deepcopy(tcs2[1].findall(qn("w:p"))[-1])  # centred
    p_spec = copy.deepcopy(tcs2[2].findall(qn("w:p"))[-1])
    proto_first, proto = copy.deepcopy(r1), copy.deepcopy(r2)
    for r in rows[1:7]:
        table._tbl.remove(r._tr)

    def make_row(proto_tr, left, res_text, spec_text, before=None):
        tr = copy.deepcopy(proto_tr)
        tcs = tr.findall(qn("w:tc"))
        for tc in tcs:
            for p in tc.findall(qn("w:p")):
                tc.remove(p)
        cells = [(tcs[0], left), (tcs[1], [(p_res, res_text)]), (tcs[2], [(p_spec, spec_text)])]
        for tc, items in cells:
            for src, txt in items:
                p = copy.deepcopy(src)
                tc.append(p)
                set_text(Paragraph(p, None), txt)
                if before is not None:
                    _set_before(p, before)
        drop_row_height(tr)
        return tr

    new_rows = [make_row(proto_first, [(p_assay, "Assay:"), (p_each, f"** Each 1 {unit_lower} contains:")], "", "")]
    for _, a in actives.iterrows():
        pname = printed_name(a)
        test = f"{pname} {fmt_amount(a['amount'], a['unit'])}".strip()  # same text as the coa_tests key
        iu = iu_text(a)
        line = f"{test} ({iu})" if iu else test  # IU is display only: it never changes which lab result belongs here
        new_rows.append(make_row(proto, [(p_ing, line)], result("Assay", test),
                                 _assay_spec(a["min_amount"], a["max_amount"], a["unit"]), before=ROW_GAP_TWIPS))
        for _, s in _subs_of(subs, a).iterrows():
            line_s = f"{sub_label(s, pname)} {fmt_amount(s['amount'], s['unit'])}".strip()
            new_rows.append(make_row(proto, [(p_sub, line_s)], result("Assay", line_s, pname),
                                     _assay_spec(s["min_amount"], s["max_amount"], s["unit"]), before="0"))
    for tc in new_rows[-1].findall(qn("w:tc")):  # the block closes with the table's normal bottom line
        clear_cell_border(tc, "bottom")
    prev = table.rows[0]._tr
    for tr in new_rows:
        prev.addnext(tr)
        prev = tr


def _first_par(tc_or_cell):
    ps = tc_or_cell.findall(qn("w:p")) if hasattr(tc_or_cell, "findall") else [p._p for p in tc_or_cell.paragraphs]
    return Paragraph(ps[0], None)


def build_coa(template_bytes, product, actives, subs, micro, qc, results=None, pages=None):
    """Returns (docx_bytes, notes). results = {test key: {"result", "reference"}} typed by the reviewer (see coa_tests).
    pages = the TDS pages (read_pdf): fixed declarations of the template are kept only if the TDS states them."""
    results = results or {}
    doc = Document(io.BytesIO(template_bytes))
    if len(doc.tables) < 6:
        raise RuntimeError("The COA template does not have the expected 6 tables. Check that the right template is loaded.")
    notes = []
    if not relocate_watermark(doc):  # first: before any text is written into paragraphs that host the watermark
        notes.append("No watermark picture was found in the COA template.")
    normalize_typography(doc)
    form = clean(product["dosage_form"])
    unit_lower = form.lower()
    t_gen, t_assay, t_hm, t_org, t_qc, t_add = doc.tables[:6]

    def paragraph(marker):
        p = next((p for p in doc.paragraphs if marker in p.text), None)
        if p is None:
            raise RuntimeError(f"The COA template has no paragraph containing '{marker}'. Check that the right template is loaded.")
        return p

    def result(section, test, key_extra=""):
        return clean((results.get(f"{section}|{norm(key_extra)}|{norm(test)}") or {}).get("result"))

    set_text(paragraph("[Product Name]"), heading_text(product))
    set_text(paragraph("Date:"), "Date: " + datetime.date.today().strftime("%d/%m/%Y"))  # issue date, not the TDS date

    # --- general information (specification data from the TDS)
    cell = lambda r: t_gen.rows[r].cells[1]
    set_text(cell(0).paragraphs[0], clean(product["format"]))
    set_text(cell(1).paragraphs[0], shelf_life_text(product["shelf_life"]))
    set_text(cell(2).paragraphs[0], clean(product.get("coa_packaging")))
    set_text(cell(3).paragraphs[0], units_per_package_text(product))  # package unit: 30 Capsules / 1 Bottle
    dd = to_float(product["daily_dose"])
    set_text(cell(4).paragraphs[0], f"{fmt_num(dd)} {unit_word(form, dd, title=False)} per day" if dd is not None else "")
    set_text(cell(5).paragraphs[0], weight_sentence(product, spaced_percent=True))

    # --- assay
    _rebuild_assay(t_assay, unit_lower, actives, subs, result)

    # --- heavy metals: TDS limits only (no company defaults -> blank) ; microbiology rows rebuilt from the TDS
    for r, label, key in HEAVY_METALS:
        cells = t_hm.rows[r].cells
        # PDF-conversion artefact: a 1.5" right indent squeezed 'Cadmium' into one line only with condensed letters
        for p in cells[0].paragraphs:
            p.paragraph_format.right_indent = 0
        set_text(cells[1].paragraphs[0], result("Heavy metals", label))
        set_text(cells[2].paragraphs[0], clean(product.get(key)))
    for row in list(t_hm.rows)[:5]:  # header + 3 metals + 'Microbial testing' move to a new page together, never split
        for c in row.cells:
            for p in c.paragraphs:
                p.paragraph_format.keep_with_next = True
    if not any(clean(product.get(k)) for _, _, k in HEAVY_METALS):
        notes.append("Heavy-metal specifications left blank (no approved specification in the TDS).")
    hm_rows = list(t_hm.rows)
    micro_head, micro_proto = hm_rows[4]._tr, copy.deepcopy(hm_rows[5]._tr)
    for r in hm_rows[5:11]:  # template example lines; the closing 'complies with...' row stays
        t_hm._tbl.remove(r._tr)
    prev = micro_head
    for _, m in micro.iterrows():
        if not clean(m["name"]):
            continue
        tr = copy.deepcopy(micro_proto)
        tcs = tr.findall(qn("w:tc"))
        for tc, txt in zip(tcs, (clean(m["name"]), result("Microbiology", clean(m["name"])), clean(m["limit"]))):
            set_text(_first_par(tc), txt)
        prev.addnext(tr)
        prev = tr
    # The fixed 'complies with the microbiological criteria' sentence is a claim about results: kept only when every
    # microbiology line has a referenced result verified against its criterion. Never replaced by another sentence.
    include, reasons = micro_compliance(coa_tests(product, actives, subs, micro, qc), results)
    if not include:
        for row in list(t_hm.rows):
            if MICRO_COMPLIANCE_RE.search(row._tr.xpath("string(.)")):
                t_hm._tbl.remove(row._tr)
                notes.append("Microbiological compliance statement omitted (" + "; ".join(reasons) + ").")

    # --- organoleptic
    for r, label, key in ORGANOLEPTIC:
        cells = t_org.rows[r].cells
        spec = clean(product.get(key)) if key else weight_sentence(product, spaced_percent=True)
        set_text(cells[1].paragraphs[0], result("Organoleptic", label))
        set_text(cells[2].paragraphs[0], spec)

    # --- quality control parameters (TDS physical-chemical specifications)
    qc_rows = [q for _, q in qc.iterrows() if clean(q["parameter"])]
    if qc_rows:
        rows = list(t_qc.rows)
        proto = copy.deepcopy(rows[1]._tr)
        for r in rows[1:]:
            t_qc._tbl.remove(r._tr)
        for q in qc_rows:
            tr = copy.deepcopy(proto)
            label = _qc_label(q)
            for tc, txt in zip(tr.findall(qn("w:tc")), (label, result("Quality control", label), clean(q["specification"]))):
                set_text(_first_par(tc), txt)
            t_qc._tbl.append(tr)
        no_split_rows(t_qc)
    else:
        t_qc._tbl.getparent().remove(t_qc._tbl)
        notes.append("No quality-control parameters in the TDS: the 'Product's Quality Control' table was left out.")

    # --- additional information: the placeholder row is removed; each fixed declaration (a compliance claim) stays
    # only if the source TDS states it - unsupported claims are removed, never reworded
    last = t_add.rows[-1]
    if "[Additional information" in last.cells[0].text:
        t_add._tbl.remove(last._tr)
    dropped, kept = [], []
    proto_row = copy.deepcopy(t_add.rows[1]._tr) if len(t_add.rows) > 1 else None
    for row in list(t_add.rows)[1:]:
        text = clean(row.cells[0].text)
        if text and not statement_supported(text, pages):
            t_add._tbl.remove(row._tr)
            dropped.append(text[:70] + ("..." if len(text) > 70 else ""))
        elif text:
            kept.append(text)
    if dropped:
        notes.append(f"{len(dropped)} template declaration(s) not stated in the TDS were left out: " + " | ".join(dropped))
    # the TDS's own declarations that no kept template line already says, printed in the TDS's English wording
    added = [d for d in tds_declarations(pages) if not _covered(d, kept)]
    for d in added if proto_row is not None else []:
        tr = copy.deepcopy(proto_row)
        _write_declaration(tr.findall(qn("w:tc"))[0], d)
        t_add._tbl.append(tr)
    if added:
        notes.append(f"{len(added)} declaration(s) copied from the TDS: " + " | ".join(a[:60] for a in added))
    if len(t_add.rows) <= 1:  # only the 'Additional information:' heading is left
        t_add._tbl.getparent().remove(t_add._tbl)
        t_add = None

    n_results = sum(1 for v in results.values() if clean((v or {}).get("result")))
    if not n_results:
        notes.append("Result column left blank: analytical results were not provided in the source TDS. The COA shows "
                     "specifications only and does not show that any laboratory test was performed.")

    no_split_rows(t_assay)
    no_split_rows(t_hm)
    for t in (t_gen, t_org, t_add):
        if t is not None:
            shrink_tall_rows(t)
    fix_signature(doc, TEMPLATE_SIGNATORY_MARKER)
    notes += apply_signatory(doc, TEMPLATE_SIGNATORY_MARKER, SIGNATORY_NAME, SIGNATORY_TITLE)
    compact_layout(doc)
    if t_add is not None:
        no_split_rows(t_add)  # a declaration is never cut across two pages
        keep_last_row_with_next(t_add)
    out = io.BytesIO()
    doc.save(out)
    data = out.getvalue()
    expected = [heading_text(product)] + [printed_name(r) for _, r in actives.iterrows()] + [clean(m) for m in micro["name"]]
    notes += [f"Output check: {p}" for p in check_output(data, expected)]
    return data, notes
