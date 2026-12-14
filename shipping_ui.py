"""Streamlit page of the Shipping Document Editor (PDF logic lives in shipping_pdf.py)."""
import hashlib
import json
import os

import streamlit as st

from shipping_pdf import COMPANY_NAME, LOGO_PATH, ShippingDocError, ShippingValues, analyze, generate, render_pages, validate_values


def _lines(text):
    return [ln.rstrip() for ln in (text or "").splitlines() if ln.strip()]


def _values():
    ss = st.session_state
    return ShippingValues(tariff_code=ss.get("ship_tariff", "").strip(), consignee_name=_lines(ss.get("ship_name")),
                          consignee_lines=_lines(ss.get("ship_addr")), email=ss.get("ship_email", "").strip())


def _sig(values):
    return hashlib.sha256(json.dumps(values.__dict__, sort_keys=True).encode()).hexdigest()


def _reset(info, sig):
    ss = st.session_state
    ss["ship_sig"], ss["ship_info"], ss["ship_out"] = sig, info, None
    ss["ship_tariff"] = info.tariff_code
    ss["ship_name"] = "\n".join(info.consignee_name)
    ss["ship_addr"] = "\n".join(info.consignee_lines)
    ss["ship_email"] = info.email


def render_shipping_editor():
    ss = st.session_state
    st.title("Shipping Document Editor")
    st.caption("Edits a supplier packing list in place: Remecure logo and company name are applied automatically; the tariff code "
               "and the consignee (To/Destinaterio) box come from the form. Everything else in the PDF is left as it is.")

    up = st.file_uploader("1. Upload the original packing list (PDF)", type="pdf", key="ship_pdf")
    if not up:
        st.info("Upload the supplier's packing list PDF to begin.")
        return
    src = up.getvalue()
    sig = hashlib.sha256(src).hexdigest()
    if ss.get("ship_sig") != sig:
        try:
            info = analyze(src)
        except ShippingDocError as e:
            ss.pop("ship_sig", None)
            st.error(f"This PDF cannot be edited: {e}")
            return
        _reset(info, sig)
    info = ss["ship_info"]
    st.caption(f"Read from the PDF: packing list {info.number or '?'} - date {info.date or '?'} - {info.pages} page(s) - "
               f"supplier '{info.sender_name}'. These stay unchanged.")

    st.subheader("2. Document information")
    c1, c2 = st.columns(2)
    with c1:
        st.text_input("Tariff code (TARIF ITEM)", key="ship_tariff",
                      help=f"Replaces '{info.tariff_code}'. The description after it ('{info.tariff_rest}') is kept.")
        st.text_area("Consignee name (bold lines, one per line)", key="ship_name", height=80)
        st.text_input("Consignee email (optional, printed as 'EMAIL: ...')", key="ship_email")
    with c2:
        st.text_area("Consignee address / contact lines (one per line, long lines wrap automatically)", key="ship_addr",
                     height=170)
    if st.button("Restore the values read from the PDF"):
        _reset(info, sig)
        st.rerun()

    st.subheader("3. Applied automatically")
    c1, c2 = st.columns([1, 3])
    if os.path.exists(LOGO_PATH):
        c1.image(LOGO_PATH, width=180)
    else:
        c1.error("Remecure logo missing (assets/remecure_logo.jpg)")
    c2.markdown(f"- Supplier logo -> Remecure logo (same position, original proportions)\n"
                f"- '{info.sender_name}' -> **{COMPANY_NAME}**\n"
                "- Supplier address, packing list number, date, pallets, totals and page 2: unchanged")

    values = _values()
    if st.button("4. Generate PDF", type="primary"):
        errors = validate_values(values)
        if errors:
            for e in errors:
                st.error(e)
        else:
            try:
                merges = []
                ss["ship_out"] = (_sig(values), generate(src, values, merges), merges)
            except ShippingDocError as e:
                ss["ship_out"] = None
                st.error(f"Generation failed: {e}")

    out = ss.get("ship_out")
    if not out:
        return
    if out[0] != _sig(values):
        st.warning("The form changed after the last generation - click Generate PDF again.")
        return
    st.subheader("5. Preview and download")
    st.success("PDF generated. The uploaded original was not modified.")
    if len(out) > 2 and out[2]:
        st.info("The consignee box was full, so short address lines were joined to fit: "
                + "; ".join(f"'{m}'" for m in out[2]) + ". Check the preview; edit the lines above if you prefer another split.")
    name = os.path.splitext(up.name)[0] + "_Remecure.pdf"
    st.download_button("Download PDF", out[1], file_name=name, mime="application/pdf", type="primary")
    for i, png in enumerate(render_pages(out[1]), 1):
        st.image(png, caption=f"Page {i}", width="stretch")
