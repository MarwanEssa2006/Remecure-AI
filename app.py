"""
Remecure AI - COC + FPS + COA Generator (MVP)
=============================================
TDS PDF -> Gemini extraction -> validation -> human review -> COC, FPS and COA (.docx / .pdf) from the official templates.
COA: specifications come from the TDS; the Result column only holds results typed in from the batch lab report.

Files that must sit together:  app.py common.py extract.py validate.py docx_utils.py doc_config.py coc.py fps.py coa.py
  declarations.py (Registration Declaration + Hormones-Steroids Free Certificate)
  Shipping Document Editor (sidebar "Tool"): shipping_ui.py shipping_pdf.py assets/remecure_logo.jpg (needs PyMuPDF)
PDF download needs LibreOffice (Colab: !apt-get -qq install -y libreoffice-writer fonts-crosextra-carlito ;
  Windows: install LibreOffice, found automatically in Program Files)
Pending company settings (signatory, COC statements): doc_config.py
Templates (or upload them in the sidebar):  COC_Template.docx  FPS_Template.docx  COA_Template.docx (or "COA_Template 1.docx")
  Registration_Declaration_Template.docx  Hormones-Steroids_Free_Certificate_Template.docx
API key:  GEMINI_API_KEY in .env or in Colab Secrets
Run:      streamlit run app.py
"""
import datetime
import hashlib
import json
import os
import re
import time

import pandas as pd
import streamlit as st

import ui

from coa import build_coa, coa_statements, coa_tests
from coc import build_coc
from declarations import (build_hormone_free, build_registration, hormone_free_checks, parse_countries,
                          registration_countries)
from common import clean, fmt_num, nrv_per_unit, same, to_float
from docx_utils import docx_to_pdf
from extract import (APP_DIR, clean_product_name, FALLBACK_MODELS, MAX_TRIES, MODEL, PRODUCT_GROUPS, PRODUCT_KEYS, QC_COLS, READONLY, cached_extract,
                     conflict, find_reg_footnote, get_api_key, pages_to_prompt, product_evidence, read_pdf, redact, select_pages,
                     to_frames)
from validate import (NO_RESULTS_WARNING, FIELD_LABELS, choices, detect_conflicts, diff_frames, how_to_fix, plain_issue, validate,
                      validate_coa)
from fps import build_fps

BASIS_OPTIONS = ["per_unit", "per_daily_dose", "per_package", "unknown"]
TEMPLATES = {
    "coc": ("COC template (.docx)", ["COC_Template.docx", "coc_template.docx"]),
    "fps": ("FPS template (.docx)", ["FPS_Template.docx", "fps_template.docx"]),
    "coa": ("COA template (.docx)", ["COA_Template.docx", "COA_Template 1.docx", "coa_template.docx"]),
    "reg": ("Registration Declaration template (.docx)", ["Registration_Declaration_Template.docx"]),
    "hsf": ("Hormones-Steroids Free Certificate template (.docx)",
            ["Hormones-Steroids_Free_Certificate_Template.docx", "Hormones-Steroids_Free_Certificate_Template (1).docx"]),
}
KINDS = ("coc", "fps", "coa", "reg", "hsf")
LOGO_FILE = os.path.join(APP_DIR, "assets", "remecure_logo.jpg")
LABELS = {"coc": "COC", "fps": "FPS", "coa": "COA", "reg": "Registration Declaration", "hsf": "Hormones-Steroids Free Certificate"}
FILE_PREFIX = {"coc": "COC", "fps": "FPS", "coa": "COA", "reg": "Registration_Declaration", "hsf": "Hormones_Steroids_Free"}
TOOLS = ("TDS documents", "Shipping Document Editor")
DESCRIPTIONS = {"coc": "Certificate of Composition - ingredients per unit",
                "fps": "Finished Product Specification",
                "coa": "Certificate of Analysis - specifications and lab results",
                "reg": "Countries where the product is registered",
                "hsf": "Free from hormones, steroids, alcohol and pork derivatives"}
GROUP_TITLES = {"Core (COC + FPS)": "Basics", "NRV (COC)": "Nutrient reference values (%NRV)", "FPS - general": "General",
                "FPS - primary packaging": "Primary packaging", "FPS - secondary packaging": "Secondary packaging",
                "FPS - organoleptic": "Appearance, odour and taste",
                "FPS - heavy metals (only if printed in TDS)": "Heavy metals (only if the TDS prints limits)",
                "COA": "COA packaging line"}
TABS = {"Product": ["Core (COC + FPS)", "NRV (COC)", "FPS - general"],
        "Packaging": ["FPS - primary packaging", "FPS - secondary packaging", "COA"],
        "Sensory and limits": ["FPS - organoleptic", "FPS - heavy metals (only if printed in TDS)"]}
TECH_COLS = {"row_id": None, "page": None, "source_text": None, "needs_review": None, "review_reason": None}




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

def load_templates(sidebar):
    ss = st.session_state
    for key, (label, paths) in TEMPLATES.items():
        up = sidebar.file_uploader(label, type="docx", key=f"up_{key}")
        if up:
            ss[f"tpl_{key}"] = up.getvalue()
        elif f"tpl_{key}" not in ss:
            for name in paths:
                path = os.path.join(APP_DIR, name)  # next to app.py, whatever folder the app was started from
                if os.path.exists(path):
                    with open(path, "rb") as f:
                        ss[f"tpl_{key}"] = f.read()
                    break
        if f"tpl_{key}" in ss:
            sidebar.caption(f"{LABELS[key]} template loaded")
        else:
            sidebar.error(f"{LABELS[key]} template not found. Upload it here or save it next to app.py as '{paths[0]}'.")


def pdf_pages(pdf_bytes):
    import io

    import pdfplumber

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        return len(pdf.pages)


def pdf_preview(pdf_bytes, resolution=60):
    """Page images of the generated PDF (pdfplumber renders with pypdfium2, already installed with it)."""
    import io

    import pdfplumber

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        return [p.to_image(resolution=resolution).original for p in pdf.pages]


def reset_extraction(ss):
    """Forget the current extraction, everything reviewed for it and every generated document. Called when a new
    extraction starts, so a failed one never leaves the previous product on screen as if it belonged to the new file."""
    old = ss.pop("ex", None)
    if old:
        ss.pop(f"coa_res_{old['id']}", None)  # COA lab results typed for the previous product
    for kind in KINDS:
        for suffix in ("docx", "notes", "pdf", "pdf_err", "preview", "sig"):
            ss.pop(f"{kind}_{suffix}", None)


def run_extraction(pdf, send_all, use_cache, strip_formula):
    ss = st.session_state
    t0 = time.time()
    reset_extraction(ss)
    # ids never repeat in a session: widget keys and the COA results store of an older extraction are never reused
    ss["ex_counter"] = ss.get("ex_counter", 0) + 1
    log = []  # technical trace (model, pages, retries): shown only under 'Technical details'

    def notify(msg):
        log.append(redact(msg))
        busy.write("The reading service is busy - trying again. This can take a minute.")

    with st.status("Reading the TDS...", expanded=True) as status:
        st.write("Opening the PDF")
        try:
            pages = read_pdf(pdf.getvalue())
        except ValueError as e:
            status.update(label=str(e), state="error")
            return
        if not any(p["text"].strip() for p in pages):
            status.update(label="This PDF contains no text (it is probably a scan). Upload the supplier's original PDF.",
                          state="error")
            return
        chosen = select_pages(pages, send_all)
        prompt = pages_to_prompt(chosen, pages)
        log.append(f"Pages sent: {[p['page'] for p in chosen]} of {len(pages)} ({len(prompt):,} characters) - model {MODEL}")
        st.write("Extracting the product data - usually under a minute")
        busy = st.empty()
        try:
            data, raw, from_cache, used = cached_extract(prompt, use_cache, None, notify=notify)
            product, frames, conflicts = to_frames(data, pages, strip_formula)
        except Exception as e:  # show the real error (without any key), never fake success
            log.append(f"Failed: {redact(e)}")
            status.update(label=f"The TDS could not be read: {redact(e)}", state="error")
            return
        log.append(f"Answered by {used}" + (" (saved answer reused)" if from_cache else ""))
        ss["ex"] = {"id": ss["ex_counter"], "pages": pages, "sent": [p["page"] for p in chosen], "raw": raw,
                    "product": product, "frames": frames, "conflicts": conflicts, "file": pdf.name,
                    "file_sha": hashlib.sha1(pdf.getvalue()).hexdigest(), "footnote": find_reg_footnote(pages),
                    "log": log, "model_used": used}
        done = f"TDS read in {time.time() - t0:.0f} s"
        ss["ex"]["done_msg"] = done  # the review reruns once; the message stays visible under the review title
        status.update(label=done, state="complete")


def show_critical(flags, headline):
    """Each critical issue on its own: what is wrong, WHERE on this page to fix it and WHAT to write there."""
    st.error(f"{len(flags)} {headline} Each one below says where to fix it and what to write.")
    for i, f in enumerate(flags, 1):
        h = how_to_fix(f)
        st.markdown(f":red[**{i}. {md_safe(f['where'])}**] - {md_safe(f['issue'])}  \n"
                    f"&nbsp;&nbsp;&nbsp;&nbsp;**Where to fix:** {md_safe(h['location'])}  \n"
                    f"&nbsp;&nbsp;&nbsp;&nbsp;**What to do:** {md_safe(h['action'])}")


def with_fix_columns(flags):
    rows = []
    for f in flags:
        h = how_to_fix(f)
        rows.append({**f, "where to fix": h["location"], "what to do": h["action"]})
    return pd.DataFrame(rows)


NUMERIC_CELLS = {"amount", "nrv_percent", "iu", "min_amount", "max_amount"}


def _write_cell(table, row_id, column, widget_key):
    """An input of 'Needs your attention' changed: write the value into the extracted table itself, so the ingredient
    tables, the checks and the documents all use it (and it stays after the message disappears)."""
    ss = st.session_state
    frame = ss["ex"]["frames"][table]
    value = ss.get(widget_key)
    if column in NUMERIC_CELLS:
        value = to_float(value)
    else:
        frame[column] = frame[column].astype(object)
        value = clean(value) or None
    frame.loc[frame["row_id"] == row_id, column] = value


def cell_inputs(h, tables, xid, rendered):
    """Inputs for the table cells named by an issue (same value as in the ingredient tables)."""
    df = tables.get(h["table"])
    name_col = "parameter" if h["table"] == "qc" else "name"
    hits = [] if df is None else [i for i, r in df.iterrows() if h["row"] in (clean(r.get(name_col)), clean(r.get("row_id")))]
    rid = clean(df.loc[hits[0], "row_id"]) if hits else ""
    if not rid:
        st.caption(f"Where: {md_safe(h['location'])} - open 'Ingredient tables' below to edit this row.")
        return
    cols = [c for c in h["columns"] if c in df.columns]
    for col, slot in zip(cols, st.columns(max(len(cols), 1))):
        wkey_base = f"fx_{h['table']}_{rid}_{col}_{xid}"
        if wkey_base in rendered:
            slot.caption(f"'{col}': edit it in the box above.")
            continue
        rendered.add(wkey_base)
        current = df.loc[hits[0], col]
        shown = fmt_num(to_float(current)) if col in NUMERIC_CELLS and to_float(current) is not None else clean(current)
        wkey = f"{wkey_base}_{hashlib.sha1(shown.encode()).hexdigest()[:6]}"  # new box whenever the value changes elsewhere
        label = f"{col} - {h['row']}"
        if col == "amount_basis":
            opts = BASIS_OPTIONS if shown in BASIS_OPTIONS else [shown] + BASIS_OPTIONS
            slot.selectbox(label, opts, index=opts.index(shown), key=wkey, on_change=_write_cell,
                           args=(h["table"], rid, col, wkey))
        else:
            slot.text_input(label, value=shown, key=wkey, on_change=_write_cell, args=(h["table"], rid, col, wkey))


def _apply_choice(xid, changes, table=None, row_id=None):
    """A choice button: set product boxes and / or the table cell(s) named by the issue."""
    ss = st.session_state
    for kind, key, value in changes:
        if kind == "field":
            ss[f"p_{key}_{xid}"] = value
        elif table and row_id:
            frame = ss["ex"]["frames"][table]
            if key not in NUMERIC_CELLS:
                frame[key] = frame[key].astype(object)
            frame.loc[frame["row_id"] == row_id, key] = (to_float(value) if key in NUMERIC_CELLS else clean(value)) or None


def _confirm(xid, issue_id):
    """'This is correct' on an orange item: it leaves the list (it stays under Technical details)."""
    st.session_state.setdefault(f"ok_{xid}", set()).add(issue_id)


def _pick_conflict(xid, k, field, value):
    """A conflict between two values printed in the TDS: use the chosen one and record it as the resolution."""
    ss = st.session_state
    ss[f"cfn_{k}"] = f"Checked the TDS: use '{value}'"
    ss[f"cfo_{k}"] = True
    key = (field or "").lower().split(".")[-1].strip()
    key = {"product name": "name", "name": "name"}.get(key, key)
    if key == "name":
        ss[f"p_display_name_{xid}"] = clean_product_name(value)
    elif f"p_{key}_{xid}" in ss:
        ss[f"p_{key}_{xid}"] = value


def _row_id(h, tables):
    df = tables.get(h.get("table")) if h.get("table") else None
    if df is None:
        return None
    name_col = "parameter" if h["table"] == "qc" else "name"
    hits = [r for _, r in df.iterrows() if h["row"] in (clean(r.get(name_col)), clean(r.get("row_id")))]
    return clean(hits[0].get("row_id")) if hits else None


def issue_buttons(f, h, product, xid, tables, slot_key):
    """One-click answers (fixed choices) and, for orange items, 'This is correct'."""
    opts = choices(f, product)
    orange = f["severity"] != "CRITICAL"
    if not opts and not orange:
        return
    cols = st.columns(len(opts) + (1 if orange else 0) + 1)
    rid = _row_id(h, tables)
    for i, (label, changes) in enumerate(opts):
        if any(c[0] == "cell" for c in changes) and not rid:
            continue
        cols[i].button(label, key=f"ch_{slot_key}_{i}", on_click=_apply_choice, args=(xid, changes, h.get("table"), rid))
    if orange:
        cols[len(opts)].button("This is correct", key=f"ok_{slot_key}", on_click=_confirm, args=(xid, f"{f['where']}|{f['issue']}"))


def _write_coa(store, test_key, column, widget_key):
    store.setdefault(test_key, {"result": "", "reference": ""})[column] = clean(st.session_state.get(widget_key))


def coa_input(h, tests, store, xid, rendered):
    section, test = h["coa_test"]
    t = next((t for t in tests if t["section"] == section and t["test"] == test), None)
    if t is None:
        st.caption(f"Where: {md_safe(h['location'])}")
        return
    col = h["coa_column"]
    current = clean((store.get(t["key"]) or {}).get(col))
    wkey = f"fxcoa_{t['key']}_{col}_{xid}_{hashlib.sha1(current.encode()).hexdigest()[:6]}"
    if wkey in rendered:
        return
    rendered.add(wkey)
    st.text_input(f"{'lab report reference' if col == 'reference' else 'result'} - {test}", value=current, key=wkey,
                  on_change=_write_coa, args=(store, t["key"], col, wkey))


def md_safe(text):
    """User-supplied text (file names) shown in markdown widgets without being interpreted as markdown / links."""
    return re.sub(r"([\\`*_{}\[\]()#+\-.!|<>~])", r"\\\1", str(text))


def main():
    st.set_page_config(page_title="Remecure documents", page_icon=":material/description:", layout="wide")
    ui.inject_css()
    if os.path.exists(LOGO_FILE):
        st.logo(LOGO_FILE, size="large")
    if st.sidebar.radio("Workspace", TOOLS, key="tool") == TOOLS[1]:
        from shipping_ui import render_shipping_editor  # imported only here: the COC/FPS/COA flow never loads it
        render_shipping_editor()
        return
    ss = st.session_state

    with st.sidebar:
        key = get_api_key()
        if not key:  # the only setup problem a user must act on
            st.error("Reading TDS files is unavailable: the service key (GEMINI_API_KEY) is not configured. "
                     "Ask the administrator.")
        with st.expander("Settings"):
            st.caption("Document templates (the official ones are loaded automatically)")
            load_templates(st)
            st.caption("Reading options")
            send_all = st.checkbox("Read every page of the TDS (slower)", value=False)
            use_cache = st.checkbox("Reuse the saved result for a TDS read before", value=True)
            strip_formula = st.checkbox("Remove a trailing 'FORMULA' from the product name", value=True)
            st.caption(f"Reading service: {MODEL}; when busy, {MAX_TRIES} attempts, then "
                       f"{', '.join(FALLBACK_MODELS) or 'no backup'}.")

    ex = ss.get("ex")
    reviewed_now = bool(ex) and bool(ss.get(f"rev_{ex['id']}"))
    ui.header("Document generator", "Supplier TDS to COC, FPS, COA and declarations")
    ui.steps(3 if reviewed_now else 2 if ex else 1)

    ui.section("1", "Upload the TDS", "The supplier's Technical Data Sheet as a PDF.")
    pdf = st.file_uploader("Supplier TDS (PDF)", type="pdf", label_visibility="collapsed")
    if pdf and st.button("Read TDS", type="primary", disabled=not key):
        run_extraction(pdf, send_all, use_cache, strip_formula)
        ex = ss.get("ex")

    if not ex:
        st.caption("After reading, the product data appears here for you to check before any document is made.")
        return
    xid = ex["id"]
    if pdf is not None and ex.get("file_sha") and hashlib.sha1(pdf.getvalue()).hexdigest() != ex["file_sha"]:
        st.warning(f"'{md_safe(pdf.name)}' has not been read yet - everything below still belongs to "
                   f"'{md_safe(ex['file'])}'. Click 'Read TDS' to work on the new file.")

    ui.section("2", "Review the data", f"From {ex['file']}. Every value can be edited; the documents use what you see here.")
    if ex.get("done_msg"):
        st.success(ex["done_msg"])
    attention = st.container(border=True)  # filled at the end of the review, shown first
    att_head, att_fields, att_conf, att_cells, att_other = (attention.empty(), attention.container(), attention.container(),
                                                            attention.container(), attention.container())

    # ---- product values. The ones with a problem in the last check are shown in 'Needs your attention' instead.
    product, slots = {}, {}
    focus = ss.get(f"focus_fields_{xid}", [])
    for key in focus:
        item = att_fields.container()
        slots[key] = item.empty()
        product[key] = item.text_input(FIELD_LABELS.get(key, key), value=ex["product"].get(key) or "", key=f"p_{key}_{xid}")
    st.markdown("#### Product details")
    tab_names = list(TABS) + ["Ingredients", "Lab results (COA)"]
    tabs = dict(zip(tab_names, st.tabs(tab_names)))
    for tab, groups in TABS.items():
        with tabs[tab]:
            for group in groups:
                rest = [(k, label) for k, label in PRODUCT_GROUPS[group] if k not in focus]
                if not rest:
                    continue
                st.markdown(f"**{GROUP_TITLES.get(group, group)}**")
                cols = st.columns(3)
                for i, (key, label) in enumerate(rest):
                    product[key] = cols[i % 3].text_input(label, value=ex["product"].get(key) or "", key=f"p_{key}_{xid}")

    # ---- ingredient tables: one tab, technical columns (row id, page, source text) hidden
    with tabs["Ingredients"]:
        cfg_num = st.column_config.NumberColumn
        doc_name_col = st.column_config.TextColumn("name in documents", help="Printed in the COC/FPS. Proposed from the TDS "
                                                   "name (supplier codes and repeated functions removed); edit if needed.")
        st.caption("Amounts are per unit (one capsule, sachet, drop...). Add or delete rows with the table controls.")
        st.markdown("**Active ingredients**")
        actives = st.data_editor(
            ex["frames"]["actives"], num_rows="dynamic", width="stretch", key=f"act_{xid}", disabled=READONLY,
            column_config={**TECH_COLS, "name": "name in TDS", "doc_name": doc_name_col, "amount": cfg_num("amount"),
                           "nrv_percent": cfg_num("%NRV"), "iu": cfg_num("IU per unit"),
                           "min_amount": cfg_num("min"), "max_amount": cfg_num("max"),
                           "amount_basis": st.column_config.SelectboxColumn("amount basis", options=BASIS_OPTIONS)})
        st.markdown("**Active compounds** (part of an active ingredient - 'parent' is that ingredient's name)")
        subs = st.data_editor(
            ex["frames"]["subs"], num_rows="dynamic", width="stretch", key=f"sub_{xid}",
            disabled=["row_id", "page", "source_text"],
            column_config={**TECH_COLS, "doc_name": doc_name_col, "amount": cfg_num("amount"), "min_amount": cfg_num("min"),
                           "max_amount": cfg_num("max")})
        st.markdown("**Excipients**")
        excs = st.data_editor(
            ex["frames"]["excipients"], num_rows="dynamic", width="stretch", key=f"exc_{xid}", disabled=READONLY,
            column_config={**TECH_COLS, "name": "name in TDS", "doc_name": doc_name_col, "amount": cfg_num("amount"),
                           "amount_basis": st.column_config.SelectboxColumn("amount basis", options=BASIS_OPTIONS)})
        st.markdown("**Microbiology limits** (FPS)")
        micro = st.data_editor(ex["frames"]["micro"], num_rows="dynamic", width="stretch", key=f"mic_{xid}",
                               disabled=["row_id", "page", "source_text"], column_config=TECH_COLS)
        st.markdown("**Quality-control specifications** (COA) - limits printed in the TDS, never results")
        qc_orig = ex["frames"].get("qc", pd.DataFrame(columns=QC_COLS))  # extractions made before the COA existed have none
        qc = st.data_editor(qc_orig, num_rows="dynamic", width="stretch", key=f"qc_{xid}", disabled=["row_id", "page", "source_text"],
                            column_config=TECH_COLS)
    tables = {"actives": actives, "subs": subs, "excipients": excs, "micro": micro, "qc": qc}

    evidence = product_evidence(product, ex["pages"])  # located by Python in the PDF, recomputed on the reviewed values

    # ---- conflicts (model + consistency rules): unresolved ones block generation -> shown in 'Needs your attention'
    conflicts = [c if c.get("id") else conflict(c.get("field"), c.get("description"), "model") for c in ex["conflicts"]]
    conflicts += detect_conflicts(product, actives, subs, excs)
    resolutions = {}
    for c in conflicts:
        k = f"{xid}_{c['id']}"
        with att_conf.container(border=True):
            origin = "read in the TDS" if c["origin"] == "model" else "values do not add up"
            title = st.empty()
            two = list(dict.fromkeys(re.findall(r"'([^']{1,80})'", c["description"])))
            if len(two) == 2 and not ss.get(f"cfo_{k}"):  # the TDS gives two values: pick one with a click
                for col, v in zip(st.columns(3)[:2], two):
                    col.button(f"Use '{v[:40]}'", key=f"pick_{k}_{v}", on_click=_pick_conflict, args=(xid, k, c["field"], v))
            note = st.text_input("Resolution (what you checked in the TDS and decided)", key=f"cfn_{k}")
            done = st.checkbox("Resolved", key=f"cfo_{k}")
            if done and clean(note):
                resolutions[c["id"]] = clean(note)
                title.markdown(f":green[**Conflict resolved - {md_safe(c['field'] or 'General')}**] ({origin}): "
                               f"{md_safe(c['description'])}")
            else:
                title.markdown(f":red[**Conflict - {md_safe(c['field'] or 'General')}**]: {md_safe(c['description'])}  \n"
                               + ("**What to do:** pick the right one." if len(two) == 2 else
                                  "**What to do:** write what you checked in the TDS, then tick 'Resolved'."))
                if done:
                    st.warning("Write a resolution note to resolve this conflict.")

    # ---- COA analytical results: typed by the reviewer from the batch lab report (never extracted, never calculated)
    tests = coa_tests(product, actives, subs, micro, qc)
    store = ss.setdefault(f"coa_res_{xid}", {})
    n_entered = sum(1 for t in tests if clean((store.get(t["key"]) or {}).get("result")))
    with tabs["Lab results (COA)"]:
        st.caption(f"{n_entered} of {len(tests)} results entered. Type only results measured on this batch, each with its lab "
                   "report reference. Leave them empty to issue the COA with an empty Result column.")
        base = pd.DataFrame([{"key": t["key"], "section": t["section"], "test": t["test"], "specification": t["specification"],
                              "result": (store.get(t["key"]) or {}).get("result", ""),
                              "lab_reference": (store.get(t["key"]) or {}).get("reference", "")} for t in tests],
                            columns=["key", "section", "test", "specification", "result", "lab_reference"])
        sig = hashlib.sha1("|".join(t["key"] for t in tests).encode()).hexdigest()[:8]  # new editor when the test list changes
        edited = st.data_editor(base, key=f"coares_{xid}_{sig}", width="stretch", hide_index=True,
                                disabled=["key", "section", "test", "specification"], column_config={"key": None})
        for _, r in edited.iterrows():
            store[r["key"]] = {"result": clean(r["result"]), "reference": clean(r["lab_reference"])}
    coa_results = {t["key"]: store.get(t["key"]) or {} for t in tests}

    # ---- validation
    flags = validate(product, actives, subs, excs, ex["pages"], conflicts, micro, resolutions, evidence)
    crit = [f for f in flags if f["severity"] == "CRITICAL"]
    warn = [f for f in flags if f["severity"] == "WARNING"]
    info = [f for f in flags if f["severity"] == "INFO"]
    coa_statements_list = []
    if "tpl_coa" in ss:  # the template's fixed declarations (read once per template)
        tpl_hash = hashlib.sha1(ss["tpl_coa"]).hexdigest()
        if ss.get("coa_stmt_hash") != tpl_hash:
            try:
                ss["coa_stmt"], ss["coa_stmt_hash"] = coa_statements(ss["tpl_coa"]), tpl_hash
            except Exception:  # a wrong template is reported when generating
                ss["coa_stmt"], ss["coa_stmt_hash"] = [], tpl_hash
        coa_statements_list = ss["coa_stmt"]
    coa_flags = validate_coa(product, tests, coa_results, qc, ex["pages"], coa_statements_list)
    coa_crit = [f for f in coa_flags if f["severity"] == "CRITICAL"]
    hsf_flags = hormone_free_checks(product, actives, subs, excs, ex["pages"])
    hsf_crit = [f for f in hsf_flags if f["severity"] == "CRITICAL"]

    # ---- 'Needs your attention': every problem value with an input right under it
    confirmed = ss.get(f"ok_{xid}", set())  # orange items the user marked 'This is correct'
    shown_warn = [f for f in warn if not f["issue"].startswith("Function not stated")  # blank functions are normal
                  and f"{f['where']}|{f['issue']}" not in confirmed]
    issues = [(f, how_to_fix(f), "") for f in crit if not f["where"].startswith("Conflict")]
    issues += [(f, how_to_fix(f), " (blocks the COA only)") for f in coa_crit]
    issues += [(f, how_to_fix(f), " (blocks the Hormones-Steroids Free Certificate only)") for f in hsf_crit]
    issues += [(f, how_to_fix(f), "") for f in shown_warn]
    new_focus = list(dict.fromkeys(h["field"] for _, h, _ in issues if h.get("field")))
    if new_focus != focus:  # move the problem fields into the panel (one extra rerun; their values are kept)
        ss[f"focus_fields_{xid}"] = new_focus
        st.rerun()
    n_red = len(crit) + len(coa_crit) + len(hsf_crit)
    n_orange = len(shown_warn)
    if n_red or n_orange:
        parts = ([f":red[**{n_red} to fix**] - the documents wait for these"] if n_red else []) + \
                ([f":orange[**{n_orange} to check**] - please look at these"] if n_orange else [])
        att_head.markdown("### Needs your attention\n" + "  \n".join(parts))
    else:
        att_head.markdown("### Needs your attention\n:green[**Nothing to fix.**] The data below can still be edited.")

    def message(f, h, note):
        colour = "red" if f["severity"] == "CRITICAL" else "orange"
        where = f["where"]
        subject = "" if where in ("Product", "Product evidence", "Heavy metals", "NRV", "Source document") else \
            f"{md_safe(where.split(': ', 1)[-1])} - "
        what = "" if choices(f, product) else f"  \n{md_safe(h['action'])}"
        return f":{colour}[**{subject}{md_safe(plain_issue(f))}**]{note}{what}"

    by_field = {}
    for f, h, note in issues:
        if h.get("field"):
            by_field.setdefault(h["field"], []).append((f, h, note))
    for key, slot in slots.items():
        items = by_field.get(key)
        with slot.container():
            if not items:
                st.markdown(f":green[**{md_safe(FIELD_LABELS.get(key, key))}: done**]")
            for j, (f, h, note) in enumerate(items or []):
                st.markdown(message(f, h, note))
                issue_buttons(f, h, product, xid, tables, f"f_{key}_{j}")

    rendered = set()
    for f, h, note in issues:
        if h.get("field"):
            continue
        box = att_cells if (h.get("table") or h.get("coa_test")) else att_other
        with box.container(border=True):
            st.markdown(message(f, h, note))
            issue_buttons(f, h, product, xid, tables, hashlib.sha1(f"{f['where']}|{f['issue']}".encode()).hexdigest()[:10])
            if h.get("table"):
                cell_inputs(h, tables, xid, rendered)
            elif h.get("coa_test"):
                coa_input(h, tests, store, xid, rendered)
            else:
                st.caption(f"Where: {md_safe(h['location'])}")

    # ---- technical details (not needed for normal work; kept for support and audits)
    changes = [f"Product [{k}]: '{ex['product'].get(k, '')}' -> '{product[k]}'" for k in PRODUCT_KEYS if not same(ex["product"].get(k, ""), product[k])]
    changes += diff_frames("Active", ex["frames"]["actives"], actives)
    changes += diff_frames("Sub-component", ex["frames"]["subs"], subs)
    changes += diff_frames("Excipient", ex["frames"]["excipients"], excs)
    changes += diff_frames("Micro", ex["frames"]["micro"], micro)
    changes += diff_frames("QC", qc_orig, qc)
    report = {"original": {"product": ex["product"], **{k: v.to_dict("records") for k, v in ex["frames"].items()}},
              "corrected": {"product": product, "actives": actives.to_dict("records"), "subs": subs.to_dict("records"),
                            "excipients": excs.to_dict("records"), "micro": micro.to_dict("records"), "qc": qc.to_dict("records")},
              "manual_changes": changes, "conflicts": conflicts, "conflict_resolutions": resolutions,
              "product_evidence": evidence, "validation": flags,
              "coa_results_manual": [{"section": t["section"], "test": t["test"], **coa_results[t["key"]]} for t in tests
                                     if clean(coa_results[t["key"]].get("result")) or clean(coa_results[t["key"]].get("reference"))],
              "coa_validation": coa_flags}

    # ---- generate
    ui.section("3", "Generate documents", "Each document uses the reviewed data above. Generate, then download Word or PDF.")
    if crit:
        st.error(f"{len(crit)} critical issue(s) - nothing can be generated until they are fixed. "
                 "Fix the red items under 'Needs your attention'.")
    reviewed = st.checkbox("I have checked the values against the TDS", key=f"rev_{xid}")
    # Fingerprint of everything that goes into the documents: a document generated from other data is never offered.
    if "tpl_reg" in ss and ss.get("reg_tpl_hash") != hashlib.sha1(ss["tpl_reg"]).hexdigest():
        ss["reg_tpl_hash"] = hashlib.sha1(ss["tpl_reg"]).hexdigest()
        try:  # the countries already written in the template pre-fill the field
            ss["reg_default"] = ", ".join(registration_countries(ss["tpl_reg"]))
        except Exception:  # a wrong template is reported when generating
            ss["reg_default"] = ""
    rows = {}
    for kind in KINDS:  # one ruled row per document: name | status | actions
        ui.rule()
        rows[kind] = st.columns([2.3, 2.2, 2.5], vertical_alignment="top")
        ui.doc_title(rows[kind][0], LABELS[kind] if kind in ("reg", "hsf") else f"{LABELS[kind]}", DESCRIPTIONS[kind])
    ui.rule()
    countries = parse_countries(rows["reg"][1].text_input(
        "Registration countries", value=ss.get("reg_default", ""), key=f"reg_countries_{xid}",
        help="Not in the TDS - confirm them. Comma-separated, e.g. Denmark, Spain, Portugal, Oman"))
    data_sig = hashlib.sha1(json.dumps({"data": report["corrected"], "resolutions": resolutions, "coa": coa_results,
                                        "countries": countries}, sort_keys=True, default=str).encode()).hexdigest()
    safe = re.sub(r"[^A-Za-z0-9]+", "_", clean(product["display_name"]) or "product")
    stamp = f"{datetime.date.today():%Y%m%d}"
    docx_mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    for kind in KINDS:
        _, mid, col = rows[kind]
        label = LABELS[kind]
        tpl_ok = f"tpl_{kind}" in ss
        blocked = bool(crit) or (kind == "coa" and bool(coa_crit)) or (kind == "hsf" and bool(hsf_crit)) or \
            (kind == "reg" and not countries)
        status = mid.empty()  # filled after a click is handled, so it always shows the current state
        if kind == "coa" and any(f["issue"] == NO_RESULTS_WARNING for f in coa_flags):
            ui.doc_status(mid, "stale", "No lab results entered - the Result column will be empty")
        if col.button(f"Generate {label}", disabled=blocked or not reviewed or not tpl_ok, key=f"gen_{kind}",
                      type="primary" if f"{kind}_docx" not in ss else "secondary"):
            try:
                with st.spinner(f"Generating the {label}..."):
                    if kind == "coc":
                        data, notes = build_coc(ss["tpl_coc"], product, actives, subs, excs, ex["footnote"])
                    elif kind == "fps":
                        data, notes = build_fps(ss["tpl_fps"], product, actives, subs, micro)
                    elif kind == "coa":
                        data, notes = build_coa(ss["tpl_coa"], product, actives, subs, micro, qc, coa_results, ex["pages"])
                    elif kind == "reg":
                        data, notes = build_registration(ss["tpl_reg"], product, countries)
                    else:
                        data, notes = build_hormone_free(ss["tpl_hsf"], product)
                        notes = notes + [f"{f['where']}: {f['issue']}" for f in hsf_flags]  # warnings to confirm
                kind_sig = hashlib.sha1((data_sig + hashlib.sha1(ss[f"tpl_{kind}"]).hexdigest()).encode()).hexdigest()
                ss[f"{kind}_docx"], ss[f"{kind}_notes"], ss[f"{kind}_sig"] = data, notes, kind_sig
                for suffix in ("pdf", "pdf_err", "preview"):
                    ss.pop(f"{kind}_{suffix}", None)
                try:
                    with st.spinner("Making the PDF..."):
                        ss[f"{kind}_pdf"] = docx_to_pdf(data)
                except Exception as pdf_err:  # the DOCX is still delivered
                    ss[f"{kind}_pdf_err"] = redact(pdf_err)
                if f"{kind}_pdf" in ss:
                    try:
                        ss[f"{kind}_preview"] = pdf_preview(ss[f"{kind}_pdf"])
                    except Exception:  # the preview is a convenience; the files are still delivered
                        ss.pop(f"{kind}_preview", None)
            except Exception as e:
                col.error(f"Could not generate the {label}: {redact(e)}")
        # a document is offered only for exactly this data AND this template
        kind_sig = hashlib.sha1((data_sig + hashlib.sha1(ss.get(f"tpl_{kind}", b"")).hexdigest()).encode()).hexdigest()
        current = f"{kind}_docx" in ss and ss.get(f"{kind}_sig") == kind_sig and not blocked
        # one plain status per document: why it cannot be made yet, or that it is ready / done
        if not tpl_ok:
            ui.doc_status(status, "blocked", "Template missing - upload it under Settings")
        elif crit:
            ui.doc_status(status, "blocked", "Waiting for the red items to be fixed")
        elif kind == "coa" and coa_crit:
            ui.doc_status(status, "blocked", f"{len(coa_crit)} COA item(s) to fix - see 'Needs your attention'")
        elif kind == "hsf" and hsf_crit:
            ui.doc_status(status, "blocked", "An ingredient contradicts this certificate - see 'Needs your attention'")
        elif kind == "reg" and not countries:
            ui.doc_status(status, "blocked", "Enter at least one registration country")
        elif current:
            pages_txt = f" - {pdf_pages(ss[f'{kind}_pdf'])} page(s)" if f"{kind}_pdf" in ss else ""
            ui.doc_status(status, "ready", f"Generated{pages_txt}")
        elif f"{kind}_docx" in ss:
            pass  # out of date: the warning below explains it
        elif not reviewed:
            ui.doc_status(status, "wait", "Waiting for your check")
        else:
            ui.doc_status(status, "wait", "Not generated yet")
        if f"{kind}_docx" in ss and (ss.get(f"{kind}_sig") != kind_sig or blocked):
            mid.warning(f"The data changed after this {label} was generated (or its template was replaced), or it now has "
                        "critical issues. Generate it again.")
        elif f"{kind}_docx" in ss:
            col.download_button(f"Download {label} (.docx)", ss[f"{kind}_docx"], mime=docx_mime,
                                file_name=f"{FILE_PREFIX[kind]}_{safe}_{stamp}.docx", key=f"dl_{kind}")
            if f"{kind}_pdf" in ss:
                col.download_button(f"Download {label} (.pdf)", ss[f"{kind}_pdf"], mime="application/pdf",
                                    file_name=f"{FILE_PREFIX[kind]}_{safe}_{stamp}.pdf", key=f"dlpdf_{kind}")
            elif f"{kind}_pdf_err" in ss:
                mid.caption("PDF not available here (LibreOffice is not installed) - the Word file is ready."
                            if "LibreOffice is not installed" in ss[f"{kind}_pdf_err"] else
                            f"PDF not available: {ss[f'{kind}_pdf_err']}")
            for n in ss.get(f"{kind}_notes", []):
                (mid.warning if n.startswith("Output check") else mid.caption)(n)
            if ss.get(f"{kind}_preview"):
                with col.expander(f"Preview {label}"):
                    for img in ss[f"{kind}_preview"]:
                        st.image(img, width="stretch")

    with st.expander("Technical details (for support)"):
        import common as _c, extract as _e, validate as _v
        st.caption(f"Code version: app {LOADED_VERSION} - extract {_e.LOADED_VERSION} - common {_c.LOADED_VERSION} - "
                   f"validate {_v.LOADED_VERSION} - prompt v{_e.PROMPT_VERSION}")
        st.caption(f"File: {ex['file']} - pages sent to the reading service: {ex['sent']} of {len(ex['pages'])}"
                   + (f" - answered by {ex['model_used']}" if ex.get("model_used") else ""))
        for line in ex.get("log", []):
            st.caption(line)
        n_coa_warn = sum(1 for f in coa_flags if f["severity"] == "WARNING")
        st.markdown(f"**COA checks** ({len(coa_crit)} critical, {n_coa_warn} warning(s)) - apply to the COA only")
        if coa_crit:
            show_critical(coa_crit, "COA critical issue(s) - only the COA is blocked.")
        st.dataframe(with_fix_columns(coa_flags) if coa_flags else pd.DataFrame(), width="stretch", hide_index=True)
        st.markdown(f"**Hormones-Steroids Free checks** ({len(hsf_crit)} critical, {len(hsf_flags) - len(hsf_crit)} warning(s))")
        if hsf_crit:
            show_critical(hsf_crit, "critical issue(s) - only the Hormones-Steroids Free Certificate is blocked.")
        if hsf_flags:
            st.dataframe(with_fix_columns(hsf_flags), width="stretch", hide_index=True)
        else:
            st.caption("No ingredient in the TDS contradicts the declaration (hormones, steroids, psychotropic drugs, "
                       "alcohol, pork derivatives).")
        missing = sum(1 for e in evidence.values() if e["status"] == "not found")
        st.markdown(f"**Evidence for product fields** ({len(evidence)} filled, {missing} not located in the TDS)")
        st.dataframe(pd.DataFrame([{"field": FIELD_LABELS.get(k, k), **e} for k, e in evidence.items()]),
                     width="stretch", hide_index=True)
        if any(clean(x) for x in actives["nrv_percent"]):
            st.markdown("**%NRV: value in the TDS vs. value written in the COC (per 1 unit)**")
            prev = actives[["name", "nrv_percent"]].rename(columns={"nrv_percent": "NRV in TDS"}).copy()
            prev["NRV per 1 unit (COC)"] = [nrv_per_unit(v, product["nrv_basis"], product["daily_dose"]) for v in actives["nrv_percent"]]
            st.dataframe(prev[prev["NRV in TDS"].map(lambda v: clean(v) != "")], width="stretch", hide_index=True)
        st.markdown("**All checks**")
        st.dataframe(with_fix_columns(flags) if flags else pd.DataFrame(), width="stretch", hide_index=True)
        for f in info:
            st.caption(f"{f['where']}: {f['issue']}")
        st.markdown(f"**Manual corrections vs. original extraction ({len(changes)})**")
        st.write("\n".join(f"- {c}" for c in changes) if changes else "No manual changes.")
        st.markdown("**Model answer (JSON)**")
        st.code(ex["raw"], language="json")
        st.download_button("Download extraction report (JSON)", json.dumps(report, ensure_ascii=False, indent=2, default=str),
                           file_name="extraction_report.json", mime="application/json")


if __name__ == "__main__":
    main()
