"""Validation rules, conflict detection + comparison between the original extraction and manual corrections.

Severity:  CRITICAL -> blocks generation (missing core data, unsupported values, UNRESOLVED CONFLICTS)
           WARNING  -> must be reviewed (reviewer ticks 'I reviewed all warnings')
           INFO     -> for information only"""
import math
import re

from common import english_from_tds, UNIT_TO_MG, clean, fmt_num, in_numbers, looks_spanish, norm, numbers_in, package_unit, same, to_float
from extract import (CONTAINERS, PRODUCT_GROUPS, READONLY, SOLID_FORMS, _overlap, _tokens, build_rows, conflict, tds_tokens,
                     wording_in_tds)

# FPS fields: if the TDS does not give them they are simply left blank (never a blocker).
FPS_OPTIONAL = [k for g, items in PRODUCT_GROUPS.items() if g.startswith("FPS") for k, _ in items]
FIELD_LABELS = {k: label for items in PRODUCT_GROUPS.values() for k, label in items}
HEAVY_METALS = ("lead", "cadmium", "mercury")


SPANISH_RE = re.compile(r"\b(ra[ií]z|extracto|seco|[áa]cidos?|celulosa|di[oó]xido|estearato|c[áa]psula|vegetal|agente|"
                        r"polisac[áa]ridos|adenosina|manitol|whitan[óo]lidos)\b", re.I)
# Spanish words seen in TDS product / packaging fields (live QA Curagen: carton material 'Estuche folding 300 gramos').
SPANISH_FIELD_RE = re.compile(r"\b(estuche|gramos|envase|tapa|tap[oó]n|etiqueta|caja|cartón|prospecto|frasco|vidrio|blanco|"
                              r"[áa]mbar|aportado|cliente|papel|colores|l[ií]quido|polvo|c[áa]psulas?|sobres?|conservar|"
                              r"lugar|fresco|seco|a[ñn]os|fecha|fabricaci[oó]n|dise[ñn]o|s[oó]lido|tama[ñn]o)\b", re.I)
OWN_DOCUMENT_RE = re.compile(r"certificate\s+of\s+(composition|analysis)|finished\s+product\s+specification")
TDS_TITLE_RE = re.compile(r"technical\s*data\s*sheet|ficha\s+t[eé]cnica|\btds\b|product\s+data\s+sheet|specification\s+sheet")


def page_corpus(p):
    rows = [" ".join(r) for t in p["tables"] for r in t]
    return p["text"] + "\n" + "\n".join(rows)


def _mg(amount, unit):
    a, f = to_float(amount), UNIT_TO_MG.get(clean(unit).lower())
    return None if a is None or f is None else a * f


def _mass_mg(text):
    """'19,50 g' / '19.5 g' -> 19500.0 (mg); None if no '<number> <mass unit>' in the text."""
    m = re.search(r"(\d[\d.,]*)\s*(mg|gr|g|kg|mcg|µg|μg|ug)(?![a-z])", clean(text), flags=re.I)
    if not m:
        return None
    unit = m.group(2).lower()
    return _mg(m.group(1), "g" if unit == "gr" else unit)  # '8,75 gr/ut' (TDS spelling of grams)


def detect_conflicts(product, actives, subs, excs):
    """Contradictions inside the reviewed data, found by fixed rules (not by the model). Every one must be resolved
    (fix the data so it disappears, or record a resolution note) before generation."""
    out = []

    def add(field, desc):
        out.append(conflict(field, desc, "rule"))

    # 1. components vs. dosage-form weight
    w_mg = _mg(product.get("unit_weight_value"), product.get("unit_weight_unit"))
    if w_mg:
        total, skipped = 0.0, 0
        for df in (actives, excs):
            for _, r in df.iterrows():
                v = _mg(r["amount"], r["unit"])
                if v is None:
                    skipped += 1
                else:
                    total += v
        if skipped == 0 and abs(total - w_mg) > max(0.005 * w_mg, 1.0):  # formula components must add up (rounding only)
            add("Composition", f"Listed ingredients sum to {fmt_num(total)} mg but the dosage form weight is {fmt_num(w_mg)} mg")

    # 2. net content vs. units per package x unit weight - only when the package counts dose units (30 capsules); a
    #    bottle of drops cannot be checked this way (its net content is not 1 x the weight of one drop)
    q, net = to_float(product.get("quantity")), _mass_mg(product.get("net_content"))
    same_unit = norm(package_unit(product)) == norm(product.get("dosage_form"))
    if same_unit and w_mg and q and net and abs(q * w_mg - net) > 0.02 * net:
        add("Net content", f"{fmt_num(q)} units x {fmt_num(w_mg)} mg = {fmt_num(q * w_mg / 1000)} g, but net content is "
                           f"'{clean(product.get('net_content'))}'")

    # 3. min / max consistency (actives and sub-components)
    for label, df in (("Active", actives), ("Sub-component", subs)):
        for _, r in df.iterrows():
            name = clean(r["name"]) or clean(r["row_id"])
            lo, hi, amt = to_float(r["min_amount"]), to_float(r["max_amount"]), to_float(r["amount"])
            if lo is not None and hi is not None and lo > hi:
                add(f"{label}: {name}", f"min {fmt_num(lo)} is greater than max {fmt_num(hi)}")
            if amt is not None and ((lo is not None and amt < lo) or (hi is not None and amt > hi)):
                add(f"{label}: {name}", f"amount {fmt_num(amt)} is outside its own limits "
                                        f"({fmt_num(lo) if lo is not None else '-'} to {fmt_num(hi) if hi is not None else '-'})")

    # 4. a sub-component cannot weigh more than its parent ingredient
    parents = {norm(r["name"]): r for _, r in actives.iterrows()}
    for _, s in subs.iterrows():
        p = parents.get(norm(s["parent"]))
        if p is None:
            continue
        s_mg, p_mg = _mg(s["amount"], s["unit"]), _mg(p["amount"], p["unit"])
        if s_mg is not None and p_mg is not None and s_mg > p_mg * 1.0001:
            add(f"Sub-component: {clean(s['name'])}", f"{fmt_num(s_mg)} mg is more than its parent "
                                                      f"'{clean(p['name'])}' ({fmt_num(p_mg)} mg)")

    # 5. the same ingredient listed twice with different amounts
    seen = {}
    for label, df in (("Active", actives), ("Excipient", excs)):
        for _, r in df.iterrows():
            k = norm(r["name"])
            if not k:
                continue
            if k in seen and not same(seen[k], r["amount"]):
                add(f"{label}: {clean(r['name'])}", f"listed twice with different amounts ({clean(seen[k])} and {clean(r['amount'])})")
            seen.setdefault(k, r["amount"])
    return out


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


def validate(product, actives, subs, excs, pages, conflicts, micro=None, resolutions=None, evidence=None):
    """conflicts: model + rule conflicts ({"id","field","description","origin"}); resolutions: {id: note} for the ones the
    reviewer resolved. evidence: product_evidence() of the reviewed product fields."""
    flags = []
    resolutions = resolutions or {}

    def add(sev, where, issue):
        flags.append({"severity": sev, "where": where, "issue": issue})

    # --- the source must be the supplier TDS, not a document generated from it (no circular / untraceable sources)
    first = (pages[0]["text"] if pages else "").lower()
    every = " ".join(page_corpus(p) for p in pages).lower()
    # Our own documents: COC/FPS/COA title at the TOP of page 1, or anywhere on page 1 together with the Remecure footer.
    # (A supplier TDS that merely mentions 'certificate of analysis' further down page 1 is not one of them.)
    own_doc = OWN_DOCUMENT_RE.search(first[:400]) or (OWN_DOCUMENT_RE.search(first) and "remecure.com" in first)
    if own_doc and not TDS_TITLE_RE.search(first):
        add("CRITICAL", "Source document", "The uploaded PDF is a Certificate of Composition / Analysis or a Finished Product "
                                           "Specification, not a supplier TDS - documents must be generated from the TDS")
    elif not TDS_TITLE_RE.search(every):
        add("WARNING", "Source document", "The uploaded PDF does not call itself a Technical Data Sheet - check that it is "
                                          "the supplier TDS")

    nums = set()
    for p in pages:
        nums |= numbers_in(page_corpus(p))
    corpus = tds_tokens(pages)
    tds_rows = [(numbers_in(txt), _tokens(txt)) for _, txt, _ in build_rows(pages)]
    all_names = [(clean(n), _tokens(n)) for df in (actives, subs, excs) for n in df["name"] if clean(n)]

    def names_on(row_tokens, min_share=0.6):
        return [n for n, t in all_names if t and _overlap(t, row_tokens) >= min_share]

    def check_amount(where, value, label="Amount", severity="WARNING"):
        if value is not None and not in_numbers(value, nums):
            add(severity, where, f"{label} {fmt_num(value)} does not appear anywhere in the TDS - verify")

    def check_source(where, source_text, amount):
        """The name must be found in the PDF, and (for table rows) the amount must be on that same row."""
        if not clean(source_text):
            add("WARNING", where, "Name could not be located in the PDF text - verify manually")
        elif " | " in source_text and amount is not None and not in_numbers(amount, numbers_in(source_text)):
            add("WARNING", where, f"Amount {fmt_num(amount)} is not on the same PDF row as the name - possible column mix-up")

    def check_function(where, function):
        """Functions are taken from the TDS only (company decision): wording not in the TDS blocks generation."""
        f = clean(function)
        if f and wording_in_tds(f, corpus) < 1.0:
            add("CRITICAL", where, f"Function '{f}' is not stated in the TDS - functions must come from the TDS only "
                                   "(clear it or correct it to the TDS wording)")

    def check_tolerance_owner():
        """Live QA (liquid): the TDS printed '8745,00 ± 7,5%' for the bottle fill weight and the model attached ±7.5% to the
        34.98 mg drop - the documents then showed an invented range for one drop. A tolerance is accepted only if some TDS
        line with that '± tolerance' does not name a clearly different weight."""
        w, t = to_float(product.get("unit_weight_value")), to_float(product.get("tolerance"))
        if not w or t is None:
            return
        has_tol = lambda ln: ("±" in ln or "+/-" in ln) and in_numbers(t, numbers_in(ln))
        # Table rows keep the tolerance together with the weight it belongs to; loose text lines such as
        # '18/20 ---- peso medio ± 7,5%' do not say which weight they belong to, so tables are used when they have it.
        tol_lines = [" ".join(r) for p in pages for tb in p["tables"] for r in tb if has_tol(" ".join(r))] or \
                    [ln for p in pages for ln in p["text"].splitlines() if has_tol(ln)]
        if not tol_lines:
            return  # the plain 'tolerance not in the TDS' check covers this case
        for ln in tol_lines:
            stripped = re.sub(r"\d+\s*/\s*\d+", " ", ln)  # '18/20 ---- peso medio ± 7,5%' is a sampling rule, not a weight
            weights = [n for n in numbers_in(stripped) if n >= 1 and not math.isclose(n, t, rel_tol=1e-6)
                       and not math.isclose(n, t * 10, rel_tol=1e-6)]  # '7,5' is also read as 75
            if not weights or any(0.5 * w <= n <= 1.5 * w for n in weights):
                return  # a line where the tolerance stands alone or next to this unit weight
        where_txt = re.sub(r"\s+", " ", tol_lines[0]).strip()
        add("CRITICAL", "Product", f"The ±{fmt_num(t)}% tolerance belongs to another weight in the TDS ('…{where_txt[-60:]}'), "
                                   f"not to the unit weight {fmt_num(w)} {clean(product.get('unit_weight_unit'))} - clear the "
                                   "tolerance (the weight is then printed without a range) or correct the unit weight")

    def check_doc_name(where, r):
        """The printed name may only shorten / re-case the TDS name, never add words (also catches a stale name after
        the TDS name was corrected)."""
        d = clean(r.get("doc_name"))
        n = clean(r.get("name"))
        allowed = _tokens(n) | _tokens(english_from_tds(n, pages))  # also the English half printed next to it in the TDS
        if d and wording_in_tds(d, allowed) < 1.0:
            add("WARNING", where, f"Name printed in the documents ('{d}') has words that are not in the TDS name - check it")
        printed = d or clean(r.get("name"))
        if SPANISH_RE.search(printed) or looks_spanish(printed):  # live QA: the fallback model returned the Spanish half of 'ES // EN' lines
            add("WARNING", where, f"Name printed in the documents looks Spanish ('{printed[:60]}') - the TDS lines are "
                                  "'ES // EN': use the English half")

    def check_limits(where, r):
        """Assay limits must be the TDS values exactly - never derived (no automatic ±20%). They must be printed
        together on one TDS row; if that row names a DIFFERENT ingredient they were borrowed from it."""
        vals = []
        for col in ("min_amount", "max_amount"):
            if not clean(r[col]):
                continue
            v = to_float(r[col])
            if v is None:
                add("CRITICAL", where, f"{col} is not a number")
            else:
                vals.append(v)
        if not vals:
            return
        shown = " / ".join(fmt_num(v) for v in vals)
        together = [toks for ns, toks in tds_rows if all(in_numbers(v, ns) for v in vals)]
        if not together:
            add("CRITICAL", where, f"Limits {shown} are not printed in the TDS - assay limits must be the TDS values "
                                   "exactly (never calculated, e.g. ±20%)")
            return
        name, own = clean(r["name"]), _tokens(r["name"])
        for toks in together:  # own row = this name matches the row at least as well as any other ingredient name
            mine = _overlap(own, toks) if own else 0.0
            best = max((_overlap(t, toks) for n, t in all_names if t and n != name), default=0.0)
            if mine >= 0.6 and mine >= best:
                return
        others = {n for toks in together for n in names_on(toks) if n != name}
        if others:
            add("CRITICAL", where, f"Limits {shown} belong to another TDS line ({', '.join(sorted(others))}) - use this "
                                   "ingredient's own TDS limits, or leave them empty")
        else:
            add("WARNING", where, f"Limits {shown} are in the TDS but not on the same row as the name - verify they belong "
                                  "to this ingredient")

    # --- product (core fields block generation)
    core = [("name", "Product name"), ("display_name", "Name used in documents"), ("quantity", "Quantity per package"),
            ("dosage_form", "Dosage form"), ("unit_weight_value", "Dosage form weight"),
            ("unit_weight_unit", "Weight unit"), ("tolerance", "Weight tolerance")]
    for key, label in core:
        v = clean(product.get(key))
        if not v and key == "tolerance":  # a drop / a dose of liquid often has no tolerance of its own
            add("WARNING", "Product", "No weight tolerance for the unit weight - the weight is printed without a ± range")
        elif not v:
            add("CRITICAL", "Product", f"{label} is missing")
        elif key in ("quantity", "unit_weight_value", "tolerance"):
            f = to_float(v)
            if f is None or f <= 0:
                add("CRITICAL", "Product", f"{label} must be a positive number")
            else:
                check_amount("Product", f, label)

    check_tolerance_owner()

    # quantity per package of capsules / tablets counts the units, not the container ('60 Bottles' is never right)
    form, punit = clean(product.get("dosage_form")), clean(product.get("package_unit"))
    if form and SOLID_FORMS.search(form) and CONTAINERS.match(punit) and (to_float(product.get("quantity")) or 0) > 1:
        add("CRITICAL", "Product", f"Package unit '{punit}' with quantity {clean(product.get('quantity'))}: for "
                                   f"{form.lower()}s the quantity counts the {form.lower()}s, so the documents would say "
                                   f"'{clean(product.get('quantity'))} {punit}s' - set the package unit to '{form}'")
    # the daily dose must be printed as a daily dose (a %NRV header such as 'per 2 capsules' is not a daily dose)
    dd = to_float(product.get("daily_dose"))
    if dd is not None:
        dose_rows = [ln for p in pages for ln in p["text"].splitlines() + [" ".join(r) for t in p["tables"] for r in t]
                     if re.search(r"dosis diaria|daily dose|per day|por d[ií]a|al d[ií]a", ln, re.I)
                     and not re.search(r"nrv|calculated|whole daily dose", ln, re.I)]
        if not any(in_numbers(dd, numbers_in(ln)) for ln in dose_rows):
            add("WARNING", "Product", f"Daily dose {fmt_num(dd)} is not printed as a daily dose in the TDS (it may come "
                                      "from a %NRV header such as 'per 2 capsules') - confirm it or clear it")
    if re.search(r"(?<!\S)0+(?!\S)", clean(product.get("display_name"))):
        add("CRITICAL", "Product", "The name used in documents contains a stray '0' - remove it")

    # --- product-level evidence (fields without a row in the TDS must be checked by the reviewer)
    for key, ev in (evidence or {}).items():
        if ev["status"] == "not found":
            label = FIELD_LABELS.get(key, key)
            if key in HEAVY_METALS:
                add("WARNING", "Heavy metals", f"{label} '{ev['value']}' is not printed in the TDS. Keep it only if it is a "
                                               "company-approved specification; otherwise clear it")
            else:
                add("WARNING", "Product evidence", f"{label} '{ev['value']}' could not be located in the TDS - verify")
    if not any(clean(product.get(k)) for k in HEAVY_METALS):
        add("INFO", "Heavy metals", "No heavy-metal limits in the TDS: that FPS section stays blank")
    # --- product texts printed in the (English) documents must not be Spanish
    for key in FIELD_LABELS:
        val = clean(product.get(key))
        hits = sorted({m.group(0).lower() for m in SPANISH_FIELD_RE.finditer(val)}) or \
            (["spanish wording"] if key not in ("name",) and looks_spanish(val) else [])
        if hits:
            add("WARNING", "Product", f"{FIELD_LABELS.get(key, key)} '{val[:80]}' looks Spanish ({', '.join(hits)}) - the "
                                      "documents are in English: use the English wording of the TDS, or translate it")

    # --- actives
    if actives.empty:
        add("CRITICAL", "Actives", "No active ingredients")
    top = [norm(n) for n in actives["name"]]
    if len(set(top)) != len(top):
        add("WARNING", "Actives", "Duplicate ingredient names")
    for _, r in actives.iterrows():
        where = "Active: " + (clean(r["name"]) or clean(r["row_id"]) or "(new row)")
        if not clean(r["name"]):
            add("CRITICAL", where, "Name is missing")
        amt = to_float(r["amount"])
        if amt is None or amt <= 0:
            add("CRITICAL", where, "Amount is missing or not a positive number")
        else:
            check_amount(where, amt)
        if not clean(r["unit"]):
            add("CRITICAL", where, "Unit is missing")
        if clean(r["amount_basis"]) != "per_unit":
            add("CRITICAL", where, f"Amount basis is '{clean(r['amount_basis']) or 'unknown'}' - must be confirmed as per_unit")
        if not clean(r["function"]):
            add("WARNING", where, "Function not stated in the TDS (left blank in the COC)")
        check_function(where, r["function"])
        check_doc_name(where, r)
        if clean(r["nrv_percent"]):
            nrv = to_float(r["nrv_percent"])
            if nrv is None:
                add("CRITICAL", where, "%NRV is not a number")
            else:
                check_amount(where, nrv, "%NRV")
        if clean(r.get("iu")):  # International Units per unit: only as printed in the TDS (never calculated)
            iu = to_float(r.get("iu"))
            if iu is None or iu <= 0:
                add("CRITICAL", where, "IU is not a positive number")
            else:
                check_amount(where, iu, "IU")
        if clean(r["review_reason"]):
            add("WARNING", where, "Model asked for review: " + clean(r["review_reason"]))
        check_source(where, r["source_text"], amt)
        check_limits(where, r)

    # --- %NRV: the TDS value is usually for the whole daily dose, the COC needs it per ONE unit
    if any(clean(x) for x in actives["nrv_percent"]):
        basis, dd = clean(product.get("nrv_basis")).lower(), to_float(product.get("daily_dose"))
        if basis not in ("per_daily_dose", "per_unit"):
            add("CRITICAL", "NRV", "%NRV values exist but the TDS does not say what they are calculated for. Set 'NRV basis' to "
                                   "per_daily_dose or per_unit after checking the TDS")
        elif basis == "per_daily_dose" and (dd is None or dd <= 0):
            add("CRITICAL", "NRV", "%NRV is per daily dose but the daily dose (number of units per day) is missing")
        elif basis == "per_daily_dose":
            add("INFO", "NRV", f"%NRV in the TDS is for the daily dose: every value is divided by {fmt_num(dd)} to get "
                               "the per-unit %NRV written in the COC")

    # --- sub-components
    for _, r in subs.iterrows():
        where = f"Sub-component: {clean(r['name']) or clean(r['row_id'])}"
        parent = norm(r["parent"])
        if parent not in top:
            add("CRITICAL", where, f"Parent '{clean(r['parent'])}' does not match any active ingredient")
        if norm(r["name"]) in top and norm(r["name"]) != parent:
            add("CRITICAL", where, "Same name as a different top-level ingredient - possible double counting")
        amt = to_float(r["amount"])
        if amt is None and not clean(r["standardization"]):
            add("WARNING", where, "Neither amount nor standardization given")
        if amt is not None:
            check_amount(where, amt)
            if not clean(r["unit"]):
                add("CRITICAL", where, "Unit is missing")
        if clean(r["row_id"]):
            check_source(where, r["source_text"], amt)
        check_limits(where, r)
        check_doc_name(where, r)

    # --- excipients
    for _, r in excs.iterrows():
        where = "Excipient: " + (clean(r["name"]) or clean(r["row_id"]) or "(new row)")
        if not clean(r["name"]):
            add("CRITICAL", where, "Name is missing")
        amt = to_float(r["amount"])
        if amt is None or amt <= 0:
            add("CRITICAL", where, "Amount is missing or not a positive number")
        else:
            check_amount(where, amt)
        if not clean(r["unit"]):
            add("CRITICAL", where, "Unit is missing")
        if clean(r["amount_basis"]) != "per_unit":
            add("CRITICAL", where, f"Amount basis is '{clean(r['amount_basis']) or 'unknown'}' - must be confirmed as per_unit")
        if not clean(r["function"]):
            add("WARNING", where, "Function not stated in the TDS")
        check_function(where, r["function"])
        check_doc_name(where, r)
        if clean(r["review_reason"]):
            add("WARNING", where, "Model asked for review: " + clean(r["review_reason"]))
        check_source(where, r["source_text"], amt)

    # --- microbiology (FPS)
    if micro is not None:
        for _, r in micro.iterrows():
            where = "Micro: " + (clean(r["name"]) or clean(r["row_id"]) or "(new row)")
            if not clean(r["name"]):
                add("CRITICAL", where, "Parameter name is missing")
            if not clean(r["limit"]):
                add("WARNING", where, "Limit is empty")
            if clean(r.get("row_id")) and not clean(r.get("source_text")):
                add("WARNING", where, "Parameter could not be located in the PDF text - verify manually")

    # --- conflicts: unresolved ones block generation
    for c in conflicts:
        where = f"Conflict ({'model' if c.get('origin') == 'model' else 'rule'})"
        note = clean(resolutions.get(c.get("id")))
        if note:
            add("INFO", where, f"Resolved - {c.get('field')}: {c.get('description')} | Resolution: {note}")
        else:
            add("CRITICAL", where, f"Unresolved - {c.get('field')}: {c.get('description')}")

    # --- FPS fields that will stay blank (information only)
    blank = [k for k in FPS_OPTIONAL if not clean(product.get(k))]
    if blank:
        add("INFO", "FPS", "Left blank (not in the TDS): " + ", ".join(blank))
    return flags


# A specification that states a limit or range (a result may never just repeat it).
_LIMIT_WORDS = re.compile(r"between|not more than|not less than|\bnmt\b|\bnlt\b|\bmax|\bmin|less than|more than|[≤≥<>±]", re.I)


NO_RESULTS_WARNING = ("Analytical results were not provided in the source TDS. The COA 'Result' column will be left blank: "
                      "only specifications / acceptance criteria are printed, and the document does not show that any "
                      "laboratory test was performed.")


def validate_coa(product, tests, results, qc, pages=None, statements=None):
    """COA-only checks (the shared checks of validate() also apply to the COA).
    tests: coa.coa_tests(...); results: {key: {"result", "reference"}} typed by the reviewer;
    pages: TDS pages; statements: coa.coa_statements(template) - the template's fixed declarations."""
    from coa import micro_compliance, micro_verdict, statement_supported

    flags = []

    def add(sev, where, issue):
        flags.append({"severity": sev, "where": where, "issue": issue})

    entered, sections_with_results = 0, set()
    for t in tests:
        r = results.get(t["key"]) or {}
        res, ref, spec = clean(r.get("result")), clean(r.get("reference")), clean(t["specification"])
        where = f"COA result: {t['section']} - {t['test']}"
        if not res:
            if ref:
                add("WARNING", where, f"Lab reference '{ref}' given but no result")
            continue
        entered += 1
        sections_with_results.add(t["section"])
        if not ref:
            add("CRITICAL", where, "Result has no lab report reference - every result must be traceable to an analysis "
                                   "of the batch (a TDS gives specifications, not results)")
        if spec and _LIMIT_WORDS.search(spec) and norm(res) == norm(spec):
            add("CRITICAL", where, "Result is the specification limit itself - enter the measured value, never the limit")
        m = re.search(r"between\s+([\d.,]+)\s+and\s+([\d.,]+)", spec, re.I)
        val = to_float((re.search(r"\d[\d.,]*", res) or [None])[0]) if re.search(r"\d", res) else None
        if m and val is not None:
            lo, hi = to_float(m.group(1)), to_float(m.group(2))
            if lo is not None and hi is not None and not lo <= val <= hi:
                add("WARNING", where, f"Result {fmt_num(val)} is outside the specification ({spec}) - check before issuing")
        if t["section"] == "Microbiology" and micro_verdict(res, spec) == "fail":
            add("WARNING", where, f"Result '{res}' does not meet the acceptance criterion '{spec}' - check before issuing")
    # Blank results never block: the COA is issued with an empty Result column (specifications only).
    if not entered:
        add("WARNING", "COA results", NO_RESULTS_WARNING)
    # Compliance claims: the same functions decide what build_coa prints.
    include, reasons = micro_compliance(tests, results)
    if include:
        add("INFO", "COA compliance", "Microbiological compliance statement included: every microbiology result is "
                                      "referenced and meets its acceptance criterion")
    elif "Microbiology" in sections_with_results:  # results entered but incomplete / ambiguous / failing
        add("WARNING", "COA compliance", "Microbiological compliance statement will be omitted - " + "; ".join(reasons))
    else:
        add("INFO", "COA compliance", "Microbiological compliance statement will be omitted (no microbiology results); "
                                      "the microbiology specifications are still printed")
    unsupported = [s for s in (statements or []) if not statement_supported(s, pages)]
    if unsupported:
        add("WARNING", "COA compliance", f"{len(unsupported)} fixed declaration(s) of the template are not stated in the TDS "
                                         "and will be left out: " + " | ".join(s[:70] for s in unsupported))

    for _, q in qc.iterrows():
        where = "COA QC: " + (clean(q["parameter"]) or clean(q["row_id"]) or "(new row)")
        if not clean(q["parameter"]):
            add("CRITICAL", where, "Parameter name is missing")
            continue
        if not clean(q["specification"]):
            add("WARNING", where, "Specification is empty")
        if clean(q.get("row_id")) and not clean(q.get("source_text")):
            add("WARNING", where, "Parameter could not be located in the PDF text - verify manually")
    if not clean(product.get("coa_packaging")):
        add("INFO", "COA", "Packaging description is blank (no primary packaging data in the TDS)")
    return flags


def diff_frames(label, orig, edited):
    changes = []
    editable = [c for c in orig.columns if c not in READONLY and c != "row_id"]
    o = orig.set_index("row_id")
    seen = set()
    for _, r in edited.iterrows():
        rid = clean(r.get("row_id"))
        if not rid or rid not in o.index:
            changes.append(f"{label}: added row '{clean(r.get('name'))}'")
            continue
        seen.add(rid)
        for c in editable:
            if not same(o.loc[rid, c], r[c]):
                changes.append(f"{label} {rid} [{c}]: '{clean(o.loc[rid, c])}' -> '{clean(r[c])}'")
    for rid in o.index:
        if rid not in seen:
            changes.append(f"{label}: deleted row {rid} ('{clean(o.loc[rid].get('name'))}')")
    return changes


# ----------------------------------------------------------------------------
# Where to fix / what to do: every issue points at the exact place on the page and says what to write there
# ----------------------------------------------------------------------------

_CORE_LABELS = {"Product name": "name", "Name used in documents": "display_name", "Quantity per package": "quantity",
                "Dosage form": "dosage_form", "Dosage form weight": "unit_weight_value", "Weight unit": "unit_weight_unit",
                "Weight tolerance": "tolerance"}
_TABLES = {"Active": "Active ingredients", "Sub-component": "Standardized compounds / sub-components",
           "Excipient": "Excipients", "Micro": "Microbiological specification (FPS)",
           "COA QC": "Quality-control parameters (COA)"}
TABLE_KEYS = {"Active": "actives", "Sub-component": "subs", "Excipient": "excipients", "Micro": "micro", "COA QC": "qc"}
_LABEL_TO_KEY = {label: k for k, label in FIELD_LABELS.items()}


def field_location(key):
    """'3. Review > Core (COC + FPS) > Weight tolerance (%)' for a product field key."""
    group = next((g for g, items in PRODUCT_GROUPS.items() if any(k == key for k, _ in items)), "Product")
    return f"3. Review > section '{group}' > box '{FIELD_LABELS.get(key, key)}'"


def how_to_fix(flag):
    """{'location', 'action', 'field', 'table', 'row', 'columns'} for a validation flag.
    'field' = product field key when the fix is in a product box; 'table' / 'row' / 'columns' = the table cells to edit.
    The app puts an input for exactly that field / those cells under the message."""
    where, issue = clean(flag.get("where")), clean(flag.get("issue"))
    loc = lambda k: {"location": field_location(k), "field": k}

    def row(kind, name, column, action):
        table = _TABLES.get(kind, kind)
        return {"location": f"3. Review > table '{table}' > row '{name}' > column '{column}'", "action": action, "field": None,
                "table": TABLE_KEYS.get(kind), "row": name, "columns": [c.strip() for c in column.split("/")]}

    if where == "Source document":
        return {"location": "1. Upload the TDS (PDF)", "field": None,
                "action": "Upload the supplier's Technical Data Sheet, not a COC / FPS / COA made from it, then click Extract."}
    if where.startswith("Conflict"):
        return {"location": f"3. Review > box 'Conflicts' > '{issue.split(':')[0].replace('Unresolved - ', '')}'", "field": None,
                "action": "Correct the data so the conflict disappears, OR write in 'Resolution' what you checked in the TDS "
                          "and what you decided, then tick 'Resolved'."}
    if where == "Product":
        m = re.match(r"(.+?) (is missing|must be a positive number)$", issue)
        if m and m.group(1) in _CORE_LABELS:
            k = _CORE_LABELS[m.group(1)]
            what = "a number greater than 0, exactly as printed in the TDS" if "number" in m.group(2) or k in (
                "quantity", "unit_weight_value") else "the value exactly as printed in the TDS"
            return {**loc(k), "action": f"Type {what}."}
        if "tolerance belongs to another weight" in issue:
            return {**loc("tolerance"), "action": "Delete the tolerance (leave the box empty) - the weight is then printed "
                                                  "without a ± range. Or correct 'Dosage form weight' if it is wrong."}
        if "looks Spanish" in issue:
            label = issue.split(" '")[0]
            if label in _LABEL_TO_KEY:
                return {**loc(_LABEL_TO_KEY[label]), "action": "Write it in English."}
        if issue.startswith("Package unit"):
            return {**loc("package_unit"), "action": "Type the dose unit (the same as 'Dose unit / dosage form', e.g. Capsule) - "
                                                     "the quantity per package counts the units, not the bottle."}
        if issue.startswith("Daily dose"):
            return {**loc("daily_dose"), "action": "Keep it only if you know the daily dose."}
        if "stray '0'" in issue:
            return {**loc("display_name"), "action": "Remove the lone '0' from the name."}
    if where == "NRV":
        if "daily dose" in issue:
            return {**loc("daily_dose"), "action": "Type the number of units per day from the TDS daily-dose row (e.g. 2)."}
        return {**loc("nrv_basis"), "action": "Type per_daily_dose (if the TDS footnote says %NRV is for the daily dose) or "
                                              "per_unit (if it is per capsule / sachet / unit)."}
    if where in ("Product evidence", "Heavy metals") and "'" in issue:
        label = issue.split(" '")[0]
        if label in _LABEL_TO_KEY:
            k = _LABEL_TO_KEY[label]
            act = ("Check it against the TDS. If the TDS does not have it, clear the box."
                   if where == "Product evidence" else "Clear it, unless it is a company-approved limit.")
            return {**loc(k), "action": act}
    if where == "Product" and issue.startswith("No weight tolerance"):
        return {**loc("tolerance"), "action": "Type it if the TDS has one (e.g. 7.5). Otherwise leave it empty."}
    if where == "Actives" and "No active" in issue:
        return {"location": "3. Review > table 'Active ingredients'", "field": None,
                "action": "Add the active ingredients from the TDS formula table (+ button at the bottom of the table)."}
    m = re.match(r"(Active|Sub-component|Excipient|Micro|COA QC): (.*)", where)
    if m:
        kind, name = m.group(1), m.group(2)
        if issue == "Name is missing" or issue == "Parameter name is missing":
            col = "parameter" if kind == "COA QC" else "name"
            return row(kind, name, col, "Type the name as printed in the TDS, or delete the empty row (select it, Delete).")
        if issue.startswith("Amount is missing"):
            return row(kind, name, "amount", "Type the amount per unit as printed in the TDS formula table (number only).")
        if issue == "Unit is missing":
            return row(kind, name, "unit", "Type the unit printed in the TDS (mg, mcg, g...).")
        if issue.startswith("Amount basis"):
            return row(kind, name, "amount_basis", "Choose per_unit after checking that the TDS amount is for ONE unit. "
                                                   "If the TDS amount is per day / per package, convert it first.")
        if issue.startswith("Function"):
            return row(kind, name, "function", "Delete the function (leave empty) or type the function exactly as the TDS "
                                               "writes it, e.g. 'anti-caking agent'.")
        if issue == "IU is not a positive number" or (issue.startswith("IU ") and "does not appear" in issue):
            return row(kind, name, "iu", "Type the IU per unit exactly as printed in the TDS 'IU' column, or clear it. "
                                         "Never calculate it from mg.")
        if issue == "%NRV is not a number":
            return row(kind, name, "nrv_percent", "Type the %NRV as a number (e.g. 150), or leave it empty.")
        if "is not a number" in issue:
            col = issue.split()[0]
            return row(kind, name, col, "Type a number, or leave it empty.")
        if issue.startswith("Limits"):
            return row(kind, name, "min_amount / max_amount", "Type the min / max printed for THIS ingredient in the TDS "
                                                              "composition table, or leave both empty. Never calculate them.")
        if issue.startswith("Amount ") and ("same PDF row" in issue or "does not appear" in issue):
            return row(kind, name, "amount", "Check the amount against the TDS formula row and correct it.")
        if issue.startswith("%NRV ") and "does not appear" in issue:
            return row(kind, name, "nrv_percent", "Check the %NRV against the TDS and correct it (or clear it).")
        if "could not be located" in issue:
            col = "parameter" if kind == "COA QC" else "name"
            return row(kind, name, col, "Check the spelling against the TDS (copy it exactly as printed).")
        if issue.startswith("Name printed in the documents"):
            return row(kind, name, "doc_name", "Make it a shortened / re-cased version of the TDS name in English, "
                                               "without words that are not in the TDS.")
        if issue == "Limit is empty":
            return row(kind, name, "limit", "Type the limit printed in the TDS (e.g. 'Not more than 10⁴ cfu/g').")
        if issue == "Specification is empty":
            return row(kind, name, "specification", "Type the specification printed in the TDS, or delete the row.")
        if issue.startswith("Model asked for review"):
            return row(kind, name, "name / amount / unit", "The model was not sure about this row: check it against the TDS.")
        if issue.startswith("Neither amount"):
            return row(kind, name, "amount / standardization", "Type the amount or the standardization printed in the TDS.")
        if issue.startswith("Parent"):
            return row(kind, name, "parent", "Type the parent's name exactly as in the 'Active ingredients' table "
                                             "(copy it), or delete this row.")
        if issue.startswith("Same name"):
            return row(kind, name, "name", "This compound is also listed as an active ingredient: delete one of the two "
                                           "rows so it is not counted twice.")
    m = re.match(r"COA result: (.*?) - (.*)", where)
    if m:
        loc_coa = f"3. Review > 'COA analytical results' > row '{m.group(2)}'"
        coa = {"field": None, "coa_test": (m.group(1), m.group(2))}
        if "no lab report reference" in issue:
            return {**coa, "location": loc_coa + " > column 'lab_reference'", "coa_column": "reference",
                    "action": "Type the lab report number of the batch analysis, or clear the result."}
        if "specification limit itself" in issue:
            return {**coa, "location": loc_coa + " > column 'result'", "coa_column": "result",
                    "action": "Type the value measured on the batch (from the lab report), not the specification."}
    if where.startswith("TDS page"):
        return {"location": "The TDS itself", "field": None,
                "action": "Ask the supplier / Regulatory to confirm; this certificate cannot be issued while the TDS says this."}
    m = re.match(r"(Active|Sub-component|Excipient): (.*)", where)
    if m:  # Hormones-Steroids Free checks on an ingredient
        return row(m.group(1), m.group(2), "name", "This ingredient contradicts the certificate. If the name is wrong, "
                                                   "correct it to the TDS wording; otherwise the certificate cannot be issued.")
    return {"location": where or "3. Review", "field": None, "action": "Check this point against the TDS and correct it."}


# ----------------------------------------------------------------------------
# Plain wording + one-click choices for the review page (the checks above are unchanged)
# ----------------------------------------------------------------------------

def plain_issue(flag):
    """The issue in a short, plain sentence for the review page (the full text stays under 'Technical details')."""
    where, issue = clean(flag.get("where")), clean(flag.get("issue"))
    known = sorted((v for v in FIELD_LABELS.values() if issue.startswith(v + " ")), key=len)
    label = known[-1] if known else issue.split(" '")[0]
    label = re.sub(r"\s*\(.*?\)$", "", label)  # 'Leaflet (description or 'None')' -> 'Leaflet'
    rules = [
        (r" must be a positive number$", lambda m: f"{issue.split(' must')[0]} must be a number above 0."),
        (r"tolerance belongs to another weight", lambda m: "This ± tolerance is for another weight in the TDS, not for one unit."),
        (r"stray '0'", lambda m: "The name has a stray 0."),
        (r"^Package unit", lambda m: "The documents would count bottles instead of capsules."),
        (r"^Daily dose .* not printed as a daily dose", lambda m: "The TDS does not say how many to take per day."),
        (r"TDS does not say what they are calculated for", lambda m: "Is the %NRV in the TDS for the whole day or for one unit?"),
        (r"daily dose \(number of units per day\) is (missing|empty)", lambda m: "How many per day? The %NRV in the TDS is for the whole day."),
        (r"looks Spanish", lambda m: f"{label if where == 'Product' else 'The name'} is in Spanish."),
        (r"could not be located in the TDS - verify$", lambda m: f"{label} was not found in the TDS."),
        (r"is not printed in the TDS\. Keep it only", lambda m: f"{label} limit is not in the TDS."),
        (r"^No weight tolerance", lambda m: "The TDS gives no ± tolerance for one unit."),
        (r"^Name is missing|^Parameter name is missing", lambda m: "The name is empty."),
        (r"^Amount is missing", lambda m: "The amount is empty."),
        (r"^Unit is missing", lambda m: "The unit is empty."),
        (r"^Amount basis", lambda m: "Is this amount for one unit?"),
        (r"^Function .* is not stated in the TDS", lambda m: "This function is not written in the TDS."),
        (r"not printed in the TDS - assay limits", lambda m: "These limits are not in the TDS."),
        (r"belong to another TDS line", lambda m: "These limits belong to another ingredient."),
        (r"but not on the same row", lambda m: "These limits are in the TDS, but not on this ingredient's line."),
        (r"^Parent", lambda m: "Its main ingredient is not in the list."),
        (r"^Same name as a different", lambda m: "It is listed twice."),
        (r"^(\d+) fixed declaration\(s\) of the template are not stated",
         lambda m: f"{m.group(1)} template declaration(s) are not in the TDS - they will be left out."),
        (r"^Analytical results were not provided", lambda m: "No lab results yet - the Result column will be empty."),
        (r" is missing$", lambda m: f"{issue[:-len(' is missing')]} is empty."),
        (r"same PDF row", lambda m: "The amount is not on this ingredient's line in the TDS."),
        (r"does not appear anywhere in the TDS", lambda m: f"{issue.split(' does not')[0]} is not in the TDS."),
        (r"could not be located in the PDF", lambda m: "Not found in the TDS - check the spelling."),
        (r"words that are not in the TDS name", lambda m: "The printed name has words that are not in the TDS name."),
        (r"^Model asked for review", lambda m: "The reading was not sure about this line."),
        (r"^Limit is empty|^Specification is empty", lambda m: "The limit is empty."),
        (r"^IU is not a positive number", lambda m: "IU must be a number above 0."),
        (r"%NRV is not a number", lambda m: "%NRV must be a number."),
        (r"no lab report reference", lambda m: "Add the lab report number for this result."),
        (r"specification limit itself", lambda m: "This is the limit, not a measured result."),
        (r"Certificate of Composition / Analysis", lambda m: "This file is a COC / FPS / COA, not the supplier's TDS."),
        (r"^No active ingredients", lambda m: "There are no active ingredients."),
        (r"^Ingredient looks", lambda m: "This ingredient goes against the hormone-free certificate."),
        (r"^The TDS mentions", lambda m: "The TDS mentions pork."),
        (r"^Gelatin of unstated origin", lambda m: "Gelatin source is not given - it could be pork."),
    ]
    for pat, fn in rules:
        m = re.search(pat, issue)
        if m:
            return fn(m)
    return issue


def choices(flag, product):
    """One-click answers for issues whose answer is a fixed choice: [(button label, [change, ...])], where a change is
    ('field', key, value) for a product box or ('cell', column, value) for the table cell named by how_to_fix."""
    issue = clean(flag.get("issue"))
    form = clean(product.get("dosage_form")) or "Capsule"
    if "TDS does not say what they are calculated for" in issue:
        return [("For the whole day", [("field", "nrv_basis", "per_daily_dose")]),
                ("For one unit", [("field", "nrv_basis", "per_unit")])]
    if re.search(r"daily dose \(number of units per day\) is (missing|empty)", issue):
        return [("The %NRV is for one unit", [("field", "nrv_basis", "per_unit")])]
    if issue.startswith("Daily dose") and "not printed as a daily dose" in issue:
        return [("Clear it - the TDS has none", [("field", "daily_dose", "")])]
    if "tolerance belongs to another weight" in issue:
        return [("Remove the tolerance", [("field", "tolerance", "")])]
    if "stray '0'" in issue:
        name = re.sub(r"(?<!\S)0+(?!\S)", "", clean(product.get("display_name")))
        return [("Remove the 0", [("field", "display_name", re.sub(r"\s+", " ", name).strip())])]
    if issue.startswith("Package unit"):
        return [(f"Count {form.lower()}s", [("field", "package_unit", form)])]
    if issue.startswith("Amount basis"):
        return [("Yes, for one unit", [("cell", "amount_basis", "per_unit")])]
    if re.match(r"^Function .* is not stated in the TDS", issue):
        return [("Remove the function", [("cell", "function", "")])]
    if issue.startswith("Limits") and ("not printed in the TDS" in issue or "another TDS line" in issue):
        return [("Remove the limits", [("cell", "min_amount", ""), ("cell", "max_amount", "")])]
    if issue == "IU is not a positive number" or (issue.startswith("IU ") and "does not appear" in issue):
        return [("Remove the IU", [("cell", "iu", "")])]
    if issue.startswith("%NRV ") and "does not appear" in issue:
        return [("Remove the %NRV", [("cell", "nrv_percent", "")])]
    return []
