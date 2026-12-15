"""Certificate of Composition: fills the official COC template."""
import datetime
import io

from docx import Document
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph

import copy

from docx.oxml.ns import qn
from docx.shared import Pt

from common import clean, fmt_amount, iu_text, fmt_num, heading_text, norm, nrv_per_unit, printed_name, sub_label, to_float
from doc_config import COC_STATEMENTS, REGULATION_FOOTNOTE, SIGNATORY_NAME, SIGNATORY_TITLE, TEMPLATE_SIGNATORY_MARKER
from docx_utils import (apply_signatory, check_output, clone_rows, compact_layout, drop_row_height, fix_signature, keep_table_together,
                        merge_rows_visually, no_split_rows, normalize_typography, paragraph_copy_without_drawings, relocate_watermark,
                        remove_paragraph, replace_in_par, set_text)

BULLET_INDENT = Pt(29)  # text start of the statement lines (arrow bullet hangs to the left of it)


def _find(doc, marker, required=True):
    p = next((p for p in doc.paragraphs if marker in p.text), None)
    if p is None and required:
        raise RuntimeError(f"The COC template has no paragraph containing '{marker}'. Check that the right template is loaded.")
    return p


def _add_statements(doc, after_el, proto_p, statements):
    """Approved statements right after the excipients table, one '➢' bullet line each (font and size of the
    footnote lines; the arrow is the Wingdings bullet Word itself uses, wrapped lines align with the text)."""
    prev = after_el
    for i, text in enumerate(statements):
        if proto_p is not None:
            p = paragraph_copy_without_drawings(proto_p)
        else:
            p = Paragraph(OxmlElement("w:p"), doc._body)
        prev.addnext(p._p)
        set_text(p, text)
        pf = p.paragraph_format
        pf.left_indent, pf.first_line_indent = BULLET_INDENT, -Pt(18)
        pf.space_before, pf.space_after = Pt(6 if i == 0 else 2), Pt(0)
        pf.tab_stops.add_tab_stop(BULLET_INDENT)
        text_run = p.runs[0]._r
        bullet = copy.deepcopy(text_run)
        for child in list(bullet):
            if child.tag != qn("w:rPr"):
                bullet.remove(child)
        sym = OxmlElement("w:sym")
        sym.set(qn("w:font"), "Wingdings")
        sym.set(qn("w:char"), "F0D8")
        bullet.append(sym)
        bullet.append(OxmlElement("w:tab"))
        text_run.addprevious(bullet)
        prev = p._p


def build_coc(template_bytes, product, actives, subs, excs, reg_footnote=None):
    """Returns (docx_bytes, notes). notes = things the user should know about (template / TDS gaps, output checks)."""
    doc = Document(io.BytesIO(template_bytes))
    notes = []
    if not relocate_watermark(doc):  # first: before any text is written into paragraphs that host the watermark
        notes.append("No watermark picture was found in the COC template.")
    normalize_typography(doc)
    form = clean(product["dosage_form"])
    form_title = form[:1].upper() + form[1:]
    unit_lower = form.lower()

    set_text(_find(doc, "[Product Name]"), heading_text(product))
    set_text(_find(doc, "Date:"), "Date: " + datetime.date.today().strftime("%d/%m/%Y"))  # issue date, not the TDS date
    tol = to_float(product["tolerance"])
    weight_p = _find(doc, "Weight:")
    # The tolerance is printed only when the TDS gives one for THIS unit weight (a drop has none; its bottle has one).
    set_text(weight_p, f"{form_title} Weight: {fmt_num(to_float(product['unit_weight_value']))} "
                       f"{clean(product['unit_weight_unit'])}" + (f" ± {fmt_num(tol)}%" if tol is not None else ""))
    weight_p.paragraph_format.space_before = Pt(12)  # a clear line between the date and the weight, as on approved COCs
    weight_p.paragraph_format.space_after = Pt(6)

    # Footnotes: the '**Regulation...' sentence explains the '**' of the table header. It is copied verbatim from the TDS
    # when the TDS prints it, otherwise the standard wording the FPS and COA templates print as fixed text is used, so the
    # three documents never disagree (it cites the regulation, it is not product data).
    all_text = "\n".join(p.text for p in doc.paragraphs)
    nrv_p = _find(doc, "NRV:", required=False)
    if "Guidance document for competent authorities" not in all_text and nrv_p is not None:
        new_p = paragraph_copy_without_drawings(nrv_p)
        nrv_p._p.addnext(new_p._p)
        set_text(new_p, reg_footnote or REGULATION_FOOTNOTE)

    t_act, t_exc = doc.tables[0], doc.tables[1]
    replace_in_par(t_act.rows[0].cells[2].paragraphs[0], "[unit]", unit_lower)
    replace_in_par(t_exc.rows[0].cells[2].paragraphs[0], "[unit]", unit_lower)

    # --- active ingredients: the LAST template row (no decorative shapes) is the prototype. Each ingredient gets one
    # row and each sub-component its OWN row (bullet line + amount line of the prototype), drawn without the line in
    # between, so a sub amount is always level with its label however many lines the ingredient name wraps to.
    groups = [(a, subs[subs["parent"].map(norm) == norm(a["name"])]) for _, a in actives.iterrows()]
    rows = iter(clone_rows(t_act, sum(1 + len(m) for _, m in groups)))
    for a, mine in groups:
        row = next(rows)
        c0, c1, c2, c3 = row.cells
        pname = printed_name(a)
        set_text(c0.paragraphs[0], pname)
        remove_paragraph(c0.paragraphs[1])
        set_text(c1.paragraphs[0], clean(a["function"]))  # TDS-stated function only (validated before generation)
        set_text(c2.paragraphs[0], "\n".join(t for t in (fmt_amount(a["amount"], a["unit"]), iu_text(a)) if t))
        remove_paragraph(c2.paragraphs[1])
        nrv = nrv_per_unit(a["nrv_percent"], product.get("nrv_basis"), product.get("daily_dose"))  # per ONE unit
        set_text(c3.paragraphs[0], "" if nrv is None else f"{fmt_num(nrv)}%")
        group = [row._tr]
        for _, s in mine.iterrows():
            sub_row = next(rows)
            d0, d1, d2, d3 = sub_row.cells
            remove_paragraph(d0.paragraphs[0])  # keep the bullet paragraph
            set_text(d0.paragraphs[0], sub_label(s, pname))
            set_text(d1.paragraphs[0], "")
            remove_paragraph(d2.paragraphs[0])  # keep the indented sub-amount paragraph
            set_text(d2.paragraphs[0], fmt_amount(s["amount"], s["unit"]))
            set_text(d3.paragraphs[0], "")
            drop_row_height(sub_row._tr)
            group.append(sub_row._tr)
        if len(group) > 1:
            drop_row_height(row._tr)
            merge_rows_visually(group)

    # --- excipients
    for row, (_, e) in zip(clone_rows(t_exc, len(excs)), excs.iterrows()):
        c0, c1, c2 = row.cells
        set_text(c0.paragraphs[0], printed_name(e))
        set_text(c1.paragraphs[0], clean(e["function"]))
        unit, amt = clean(e["unit"]), to_float(e["amount"])
        set_text(c2.paragraphs[0], "" if amt is None else (fmt_num(amt) if unit.lower() == "mg" else f"{fmt_num(amt)} {unit}"))

    # --- company-approved statements (configurable, empty until confirmed)
    if COC_STATEMENTS:
        _add_statements(doc, t_exc._tbl, nrv_p, COC_STATEMENTS)
    else:
        notes.append("No company-approved COC statements are configured (doc_config.py / REMECURE_COC_STATEMENTS), "
                     "so none were printed under the excipients table.")

    no_split_rows(t_act)
    no_split_rows(t_exc)
    fix_signature(doc, TEMPLATE_SIGNATORY_MARKER)
    notes += apply_signatory(doc, TEMPLATE_SIGNATORY_MARKER, SIGNATORY_NAME, SIGNATORY_TITLE)
    compact_layout(doc)
    keep_table_together(t_exc)

    out = io.BytesIO()
    doc.save(out)
    data = out.getvalue()
    expected = [heading_text(product)] + [printed_name(r) for _, r in actives.iterrows()] + [printed_name(r) for _, r in excs.iterrows()]
    expected += COC_STATEMENTS
    notes += [f"Output check: {p}" for p in check_output(data, expected)]
    return data, notes
