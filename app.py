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

from coa import build_coa, coa_statements, coa_tests
from coc import build_coc
from declarations import (build_hormone_free, build_registration, hormone_free_checks, parse_countries,
                          registration_countries)
from common import clean, fmt_num, nrv_per_unit, same, to_float
from docx_utils import docx_to_pdf
from extract import (APP_DIR, FALLBACK_MODELS, MAX_TRIES, MODEL, PRODUCT_GROUPS, PRODUCT_KEYS, QC_COLS, READONLY, cached_extract,
                     conflict, find_reg_footnote, get_api_key, pages_to_prompt, product_evidence, read_pdf, redact, select_pages,
                     to_frames)
from validate import NO_RESULTS_WARNING, FIELD_LABELS, detect_conflicts, diff_frames, how_to_fix, validate, validate_coa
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
LABELS = {"coc": "COC", "fps": "FPS", "coa": "COA", "reg": "Registration Declaration", "hsf": "Hormones-Steroids Free Certificate"}
FILE_PREFIX = {"coc": "COC", "fps": "FPS", "coa": "COA", "reg": "Registration_Declaration", "hsf": "Hormones_Steroids_Free"}
TOOLS = ("COC / FPS / COA Generator", "Shipping Document Editor")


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
            sidebar.success(f"{LABELS[key]} template loaded")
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
    with st.status("Extracting...", expanded=True) as status:
        st.write("Reading the PDF...")
        try:
            pages = read_pdf(pdf.getvalue())
        except ValueError as e:
            status.update(label=str(e), state="error")
            return
        if not any(p["text"].strip() for p in pages):
            status.update(label="No text found in this PDF (scanned?). OCR is not supported.", state="error")
            return
        chosen = select_pages(pages, send_all)
        prompt = pages_to_prompt(chosen, pages)
        st.write(f"Sending pages {[p['page'] for p in chosen]} of {len(pages)} ({len(prompt):,} characters) to {MODEL}")
        box = st.empty()
        try:
            data, raw, from_cache, used = cached_extract(prompt, use_cache, lambda n: box.write(f"Receiving answer... {n:,} characters"),
                                                         notify=lambda msg: st.write(msg))
            product, frames, conflicts = to_frames(data, pages, strip_formula)
        except Exception as e:  # show the real error (without any key), never fake success
            status.update(label=f"Extraction failed: {redact(e)}", state="error")
            return
        ss["ex"] = {"id": ss["ex_counter"], "pages": pages, "sent": [p["page"] for p in chosen], "raw": raw,
                    "product": product, "frames": frames, "conflicts": conflicts, "file": pdf.name,
                    "file_sha": hashlib.sha1(pdf.getvalue()).hexdigest(), "footnote": find_reg_footnote(pages)}
        status.update(label=f"Done in {time.time() - t0:.1f}s" + (" (from cache)" if from_cache else f" - answered by {used}"),
                      state="complete")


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


NUMERIC_CELLS = {"amount", "nrv_percent", "min_amount", "max_amount"}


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
    st.set_page_config(page_title="Remecure AI - COC + FPS + COA Generator", layout="wide")
    if st.sidebar.radio("Tool", TOOLS, key="tool") == TOOLS[1]:
        from shipping_ui import render_shipping_editor  # imported only here: the COC/FPS/COA flow never loads it
        render_shipping_editor()
        return
    st.title("Remecure AI - COC + FPS + COA Generator")
    st.caption("One TDS -> one extraction -> review -> Certificate of Composition, Finished Product Specification and "
               "Certificate of Analysis.")
    ss = st.session_state

    with st.sidebar:
        st.header("Setup")
        load_templates(st.sidebar)
        key = get_api_key()
        if key:
            st.success("GEMINI_API_KEY found")  # never show any part of the key on a public page
        else:
            st.error("GEMINI_API_KEY not found (.env or Colab Secrets).")
        st.caption(f"Model: {MODEL}")
        st.caption(f"If it is busy: {MAX_TRIES} attempts per model, then fallback: {', '.join(FALLBACK_MODELS) or 'none'}")
        st.header("Options")
        send_all = st.checkbox("Send ALL pages to the model (slower)", value=False)
        use_cache = st.checkbox("Reuse previous answer for the same TDS", value=True)
        strip_formula = st.checkbox("Remove trailing 'FORMULA' from the product name", value=True)

    pdf = st.file_uploader("1. Upload the TDS (PDF)", type="pdf")
    if pdf and st.button("2. Extract data", type="primary"):
        if not get_api_key():
            st.error("Cannot extract: no API key configured.")
        else:
            run_extraction(pdf, send_all, use_cache, strip_formula)

    ex = ss.get("ex")
    if not ex:
        st.info("Upload a TDS and click Extract to begin.")
        return
    xid = ex["id"]
    if pdf is not None and ex.get("file_sha") and hashlib.sha1(pdf.getvalue()).hexdigest() != ex["file_sha"]:
        st.warning(f"The uploaded file '{md_safe(pdf.name)}' has not been extracted yet. Everything below still belongs to "
                   f"'{md_safe(ex['file'])}' - click '2. Extract data' to work on the new file.")
    st.subheader(f"3. Review - {md_safe(ex['file'])}")
    st.caption("Everything below is editable. Fix what is red, check what is orange, then generate.")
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
    for group, fields in PRODUCT_GROUPS.items():
        rest = [(k, label) for k, label in fields if k not in focus]
        if not rest:
            continue
        st.markdown(f"**{group}**")
        cols = st.columns(4)
        for i, (key, label) in enumerate(rest):
            product[key] = cols[i % 4].text_input(label, value=ex["product"].get(key) or "", key=f"p_{key}_{xid}")

    # ---- ingredient tables (all columns): only needed to add / delete rows or to check details
    with st.expander("Ingredient tables - all values (open to add, delete or check rows)"):
        cfg_num = st.column_config.NumberColumn
        doc_name_col = st.column_config.TextColumn("name in documents", help="Printed in the COC/FPS. Proposed from the TDS "
                                                   "name (supplier codes and repeated functions removed); edit if needed.")
        st.markdown("**Active ingredients** (top-level ingredient as formulated, per unit)")
        actives = st.data_editor(
            ex["frames"]["actives"], num_rows="dynamic", width="stretch", key=f"act_{xid}", disabled=READONLY,
            column_config={"doc_name": doc_name_col, "amount": cfg_num("amount"), "nrv_percent": cfg_num("nrv_percent"),
                           "min_amount": cfg_num("min_amount"), "max_amount": cfg_num("max_amount"),
                           "amount_basis": st.column_config.SelectboxColumn(options=BASIS_OPTIONS)})
        st.markdown("**Standardized compounds / sub-components** (`parent` must match an active ingredient name)")
        subs = st.data_editor(
            ex["frames"]["subs"], num_rows="dynamic", width="stretch", key=f"sub_{xid}",
            disabled=["row_id", "page", "source_text"],
            column_config={"doc_name": doc_name_col, "amount": cfg_num("amount"), "min_amount": cfg_num("min_amount"),
                           "max_amount": cfg_num("max_amount")})
        st.markdown("**Excipients**")
        excs = st.data_editor(
            ex["frames"]["excipients"], num_rows="dynamic", width="stretch", key=f"exc_{xid}", disabled=READONLY,
            column_config={"doc_name": doc_name_col, "amount": cfg_num("amount"),
                           "amount_basis": st.column_config.SelectboxColumn(options=BASIS_OPTIONS)})
        st.markdown("**Microbiological specification (FPS)**")
        micro = st.data_editor(ex["frames"]["micro"], num_rows="dynamic", width="stretch", key=f"mic_{xid}",
                               disabled=["row_id", "page", "source_text"])
        st.markdown("**Quality-control parameters (COA)** - specifications printed in the TDS, never results")
        qc_orig = ex["frames"].get("qc", pd.DataFrame(columns=QC_COLS))  # extractions made before the COA existed have none
        qc = st.data_editor(qc_orig, num_rows="dynamic", width="stretch", key=f"qc_{xid}", disabled=["row_id", "page", "source_text"])
    tables = {"actives": actives, "subs": subs, "excipients": excs, "micro": micro, "qc": qc}

    evidence = product_evidence(product, ex["pages"])  # located by Python in the PDF, recomputed on the reviewed values

    # ---- conflicts (model + consistency rules): unresolved ones block generation -> shown in 'Needs your attention'
    conflicts = [c if c.get("id") else conflict(c.get("field"), c.get("description"), "model") for c in ex["conflicts"]]
    conflicts += detect_conflicts(product, actives, subs, excs)
    resolutions = {}
    for c in conflicts:
        k = f"{xid}_{c['id']}"
        with att_conf.container(border=True):
            origin = "reported by the model" if c["origin"] == "model" else "found by a consistency rule"
            title = st.empty()
            note = st.text_input("Resolution (what you checked in the TDS and decided)", key=f"cfn_{k}")
            done = st.checkbox("Resolved", key=f"cfo_{k}")
            if done and clean(note):
                resolutions[c["id"]] = clean(note)
                title.markdown(f":green[**Conflict resolved - {md_safe(c['field'] or 'General')}**] ({origin}): "
                               f"{md_safe(c['description'])}")
            else:
                title.markdown(f":red[**Conflict - {md_safe(c['field'] or 'General')}**] ({origin}): {md_safe(c['description'])}  \n"
                               "**What to do:** correct the value so the conflict disappears, OR write below what you checked "
                               "in the TDS and what you decided, then tick 'Resolved'.")
                if done:
                    st.warning("Write a resolution note to resolve this conflict.")

    # ---- COA analytical results: typed by the reviewer from the batch lab report (never extracted, never calculated)
    tests = coa_tests(product, actives, subs, micro, qc)
    store = ss.setdefault(f"coa_res_{xid}", {})
    n_entered = sum(1 for t in tests if clean((store.get(t["key"]) or {}).get("result")))
    with st.expander(f"COA analytical results - manual entry from the batch lab report ({n_entered} of {len(tests)} entered)"):
        st.caption("A TDS holds specifications only. Enter only results measured on the batch, each with its lab report "
                   "reference. Leave everything empty to issue the COA with a blank Result column.")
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
    shown_warn = [f for f in warn if not f["issue"].startswith("Function not stated")]  # blank functions are normal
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
        att_head.markdown(f"### Needs your attention\n:red[**{n_red} to fix**] (red - they block generation) and "
                          f":orange[**{n_orange} to check**] (orange - values I am not sure of). Each has an input to correct it.")
    else:
        att_head.markdown("### Needs your attention\n:green[**Nothing to fix.**] All values below can still be edited.")

    def message(f, h, note):
        red = f["severity"] == "CRITICAL"
        head = f":red[**{md_safe(f['where'])}: {md_safe(f['issue'])}**]" if red else \
            f":orange[**{md_safe(f['where'])}: {md_safe(f['issue'])}**]"
        return f"{head}{note}  \n**What to do:** {md_safe(h['action'])}"

    by_field = {}
    for f, h, note in issues:
        if h.get("field"):
            by_field.setdefault(h["field"], []).append((f, h, note))
    for key, slot in slots.items():
        items = by_field.get(key)
        slot.markdown("  \n".join(message(*it) for it in items) if items else
                      f":green[**{md_safe(FIELD_LABELS.get(key, key))}: fixed**]")

    rendered = set()
    for f, h, note in issues:
        if h.get("field"):
            continue
        box = att_cells if (h.get("table") or h.get("coa_test")) else att_other
        with box.container(border=True):
            st.markdown(message(f, h, note))
            if h.get("table"):
                cell_inputs(h, tables, xid, rendered)
            elif h.get("coa_test"):
                coa_input(h, tests, store, xid, rendered)
            else:
                st.caption(f"Where: {md_safe(h['location'])}")

    st.subheader("4. Validation")
    if crit:
        st.error(f"{len(crit)} critical issue(s) - nothing can be generated until they are fixed. They are listed in red "
                 "under 'Needs your attention' at the top of step 3, each with a box to correct it.")
    else:
        st.success("No critical issues.")
    if shown_warn:
        st.warning(f"{len(shown_warn)} value(s) to check - in orange under 'Needs your attention'. They do not block.")
    if any(f["issue"] == NO_RESULTS_WARNING for f in coa_flags):  # shown in the summary, not only inside 'COA checks'
        st.warning(f"COA: {NO_RESULTS_WARNING} This does not block the COA.")
    n_coa_warn = sum(1 for f in coa_flags if f["severity"] == "WARNING")
    with st.expander(f"COA checks ({len(coa_crit)} critical, {n_coa_warn} warning(s)) - apply to the COA only",
                     expanded=bool(coa_crit)):
        if coa_crit:
            show_critical(coa_crit, "COA critical issue(s) - only the COA is blocked.")
        if coa_flags:
            st.dataframe(with_fix_columns(coa_flags), width="stretch", hide_index=True)
        else:
            st.caption("No COA-specific issues.")
    with st.expander(f"Hormones-Steroids Free checks ({len(hsf_crit)} critical, {len(hsf_flags) - len(hsf_crit)} warning(s)) "
                     "- apply to that certificate only", expanded=bool(hsf_crit)):
        if hsf_crit:
            show_critical(hsf_crit, "critical issue(s) - only the Hormones-Steroids Free Certificate is blocked.")
        if hsf_flags:
            st.dataframe(with_fix_columns(hsf_flags), width="stretch", hide_index=True)
        else:
            st.caption("No ingredient in the TDS contradicts the declaration (hormones, steroids, psychotropic drugs, "
                       "alcohol, pork derivatives).")

    # ---- technical details (not needed for normal work)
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
    with st.expander("Technical details (evidence, all checks, corrections, model answer)"):
        st.caption(f"Pages sent to the model: {ex['sent']} (of {len(ex['pages'])})")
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

    # ---- generate
    st.subheader("5. Generate documents")
    reviewed = st.checkbox("I reviewed all warnings and the data matches the TDS", key=f"rev_{xid}")
    # Fingerprint of everything that goes into the documents: a document generated from other data is never offered.
    if "tpl_reg" in ss and ss.get("reg_tpl_hash") != hashlib.sha1(ss["tpl_reg"]).hexdigest():
        ss["reg_tpl_hash"] = hashlib.sha1(ss["tpl_reg"]).hexdigest()
        try:  # the countries already written in the template pre-fill the field
            ss["reg_default"] = ", ".join(registration_countries(ss["tpl_reg"]))
        except Exception:  # a wrong template is reported when generating
            ss["reg_default"] = ""
    countries = parse_countries(st.text_input(
        "Registration countries (Registration Declaration - not in the TDS, confirm them)",
        value=ss.get("reg_default", ""), key=f"reg_countries_{xid}", help="Comma-separated, e.g. Denmark, Spain, Portugal, Oman"))
    data_sig = hashlib.sha1(json.dumps({"data": report["corrected"], "resolutions": resolutions, "coa": coa_results,
                                        "countries": countries}, sort_keys=True, default=str).encode()).hexdigest()
    safe = re.sub(r"[^A-Za-z0-9]+", "_", clean(product["display_name"]) or "product")
    stamp = f"{datetime.date.today():%Y%m%d}"
    docx_mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    for col, kind in [(c, k) for row in (KINDS[:3], KINDS[3:]) for c, k in zip(st.columns(3), row)]:
        label = LABELS[kind]
        tpl_ok = f"tpl_{kind}" in ss
        if not tpl_ok:
            col.error(f"{label} template missing - cannot generate.")
        blocked = bool(crit) or (kind == "coa" and bool(coa_crit)) or (kind == "hsf" and bool(hsf_crit)) or \
            (kind == "reg" and not countries)
        if kind == "coa" and coa_crit:
            col.error(f"{len(coa_crit)} COA critical issue(s) - see 'COA checks'.")
        if kind == "hsf" and hsf_crit:
            col.error(f"{len(hsf_crit)} critical issue(s) - see 'Hormones-Steroids Free checks'.")
        if kind == "reg" and not countries:
            col.error("Enter at least one registration country.")
        if col.button(f"Generate {label}", disabled=blocked or not reviewed or not tpl_ok, key=f"gen_{kind}"):
            try:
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
        if f"{kind}_docx" in ss and (ss.get(f"{kind}_sig") != kind_sig or blocked):
            col.warning(f"The data changed after this {label} was generated (or its template was replaced), or it now has "
                        "critical issues. "
                        "The old file is no longer offered - fix any issues and click Generate again.")
        elif f"{kind}_docx" in ss:
            b1, b2 = col.columns(2)
            b1.download_button(f"Download {label} (.docx)", ss[f"{kind}_docx"], mime=docx_mime,
                               file_name=f"{FILE_PREFIX[kind]}_{safe}_{stamp}.docx", key=f"dl_{kind}")
            if f"{kind}_pdf" in ss:
                b2.download_button(f"Download {label} (.pdf)", ss[f"{kind}_pdf"], mime="application/pdf",
                                   file_name=f"{FILE_PREFIX[kind]}_{safe}_{stamp}.pdf", key=f"dlpdf_{kind}")
                col.caption(f"PDF: {pdf_pages(ss[f'{kind}_pdf'])} page(s)")
            elif f"{kind}_pdf_err" in ss:
                col.info(f"PDF not available: {ss[f'{kind}_pdf_err']}")
            for n in ss.get(f"{kind}_notes", []):
                col.warning(n)
            if ss.get(f"{kind}_preview"):
                with col.expander(f"Preview {label}"):
                    for img in ss[f"{kind}_preview"]:
                        st.image(img, width="stretch")
    st.caption("If you edit anything after generating, click Generate again.")


if __name__ == "__main__":
    main()
