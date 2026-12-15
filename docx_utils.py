"""python-docx helpers shared by the COC and FPS generators. The official templates are filled, never rebuilt.

The master templates were converted from PDF, so they carry conversion artefacts (one watermark copy per page in the
body, condensed character spacing, exact line heights). Those are corrected on the in-memory copy at generation time;
the master .docx files on disk are never modified."""
import copy
import io
import os
import re
import shlex
import shutil
import subprocess
import tempfile
from pathlib import Path

from lxml import etree
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.table import _Row
from docx.text.paragraph import Paragraph

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def xp(el, query):
    return etree.ElementBase.xpath(el, query, namespaces=NS)


def _has_drawing(r_el):
    return bool(xp(r_el, ".//w:drawing | .//mc:AlternateContent | .//w:pict"))


def set_text(paragraph, text):
    """Write text in the first TEXT run (keeps its formatting) and blank the other text runs. '\\n' becomes a line break.
    Runs holding pictures are never touched: writing into them would delete the picture (this used to erase the FPS
    page-1 watermark, which shares a paragraph with the 'Denomination' value)."""
    runs = [r for r in paragraph.runs if not _has_drawing(r._r)]
    if not runs:
        runs = [paragraph.add_run("")]
    runs[0].text = text
    for r in runs[1:]:
        r.text = ""


def par_text(paragraph):
    return "".join(r.text for r in paragraph.runs)


def replace_in_par(paragraph, old, new):
    full = par_text(paragraph)
    if old in full:
        set_text(paragraph, full.replace(old, new))


def fill_placeholders(paragraph, value):
    """Replace every [...] placeholder in the paragraph with value ('' leaves just the label)."""
    full = par_text(paragraph)
    set_text(paragraph, re.sub(r"\s*\[[^\]]*\]", (" " + value) if value else "", full).rstrip())


def remove_paragraph(paragraph):
    paragraph._p.getparent().remove(paragraph._p)




def paragraph_copy_without_drawings(paragraph):
    new_p = copy.deepcopy(paragraph._p)
    for r in xp(new_p, ".//w:r[.//w:drawing or .//mc:AlternateContent]"):
        r.getparent().remove(r)
    return Paragraph(new_p, paragraph._parent)


def _set_trpr_flag(tr, tag):
    trpr = tr.find(qn("w:trPr"))
    if trpr is None:
        trpr = OxmlElement("w:trPr")
        tr.insert(1 if tr.find(qn("w:tblPrEx")) is not None else 0, trpr)
    if trpr.find(qn(tag)) is None:
        trpr.append(OxmlElement(tag))


def no_split_rows(table, header_rows=1):
    """Rows never break across pages; the header row repeats on a new page."""
    for i, row in enumerate(table.rows):
        _set_trpr_flag(row._tr, "w:cantSplit")
        if i < header_rows:
            _set_trpr_flag(row._tr, "w:tblHeader")


_TCPR_HEAD = ("cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge")  # elements that must precede w:tcBorders
_BORDER_ORDER = ("top", "start", "left", "bottom", "end", "right", "insideH", "insideV", "tl2br", "tr2bl")


def set_cell_border(tc, side, val="nil"):
    """Cell-level border override (e.g. 'nil' removes the table's inside line on that side)."""
    tcpr = tc.get_or_add_tcPr()
    b = tcpr.find(qn("w:tcBorders"))
    if b is None:
        b = OxmlElement("w:tcBorders")
        head = [el for el in tcpr if etree.QName(el).localname in _TCPR_HEAD]
        (head[-1].addnext(b) if head else tcpr.insert(0, b))
    el = b.find(qn(f"w:{side}"))
    if el is None:
        el = OxmlElement(f"w:{side}")
        b.append(el)
    for k in list(el.attrib):
        del el.attrib[k]
    el.set(qn("w:val"), val)
    for name in _BORDER_ORDER:  # schema order
        found = b.find(qn(f"w:{name}"))
        if found is not None:
            b.remove(found)
            b.append(found)


def clear_cell_border(tc, side):
    """Drop a cell-level override on one side, so the table's own border applies again."""
    tcpr = tc.find(qn("w:tcPr"))
    b = tcpr.find(qn("w:tcBorders")) if tcpr is not None else None
    el = b.find(qn(f"w:{side}")) if b is not None else None
    if el is not None:
        b.remove(el)


def merge_rows_visually(trs):
    """Several table rows that must read as ONE cell (an ingredient and its sub-components): no line between them,
    the table's normal lines around the group, and the group kept on one page."""
    for i, tr in enumerate(trs):
        for tc in tr.findall(qn("w:tc")):
            if i > 0:
                set_cell_border(tc, "top")
            if i < len(trs) - 1:
                set_cell_border(tc, "bottom")
                for p in tc.findall(qn("w:p")):
                    Paragraph(p, None).paragraph_format.keep_with_next = True


def drop_row_height(tr):
    trpr = tr.find(qn("w:trPr"))
    if trpr is not None:
        for h in trpr.findall(qn("w:trHeight")):
            trpr.remove(h)


def clone_rows(table, n, proto_idx=-1, keep=1):
    """Use one template row as prototype: drop rows after `keep`, return n fresh copies of the prototype."""
    proto = copy.deepcopy(table.rows[proto_idx]._tr)
    for row in list(table.rows)[keep:]:
        table._tbl.remove(row._tr)
    new = []
    for _ in range(n):
        tr = copy.deepcopy(proto)
        table._tbl.append(tr)
        new.append(_Row(tr, table))
    return new


# ----------------------------------------------------------------------------
# Template clean-up (applied to the in-memory copy only)
# ----------------------------------------------------------------------------

# A watermark is a floating picture at least this big (EMU). The signature (2.6M x 3.3M) and the header logo are smaller.
WATERMARK_MIN_CX, WATERMARK_MIN_CY = 4_000_000, 4_500_000
WATERMARK_DOCPR_ID = "770001"


def _watermark_anchors(root):
    out = []
    for a in xp(root, ".//wp:anchor"):
        ext = a.find(qn("wp:extent"))
        try:
            cx, cy = int(ext.get("cx")), int(ext.get("cy"))
        except (AttributeError, TypeError, ValueError):
            continue
        if cx >= WATERMARK_MIN_CX and cy >= WATERMARK_MIN_CY and xp(a, ".//a:blip/@r:embed"):
            out.append(a)
    return out


def _remove_drawing(anchor):
    """Remove the whole drawing (incl. its mc:AlternateContent fallback) and the run if nothing else is left in it."""
    ac = xp(anchor, "ancestor::mc:AlternateContent[1]")
    container = ac[0] if ac else xp(anchor, "ancestor::w:drawing[1]")[0]
    run = container.getparent()
    run.remove(container)
    if run.tag == qn("w:r") and all(c.tag == qn("w:rPr") for c in run):
        run.getparent().remove(run)


def relocate_watermark(doc):
    """The templates hold one watermark copy per page in the BODY, each tied to a paragraph on 'its' page. Once the
    content grows or page breaks move, copies pile up on one page and other pages get none (and the FPS last-page copy
    is even set IN FRONT of the text). Replace them all with ONE behind-text copy of the same approved image in the page
    header, centred on the page, so it appears on every page whatever the content length. Returns True if a watermark
    was found."""
    body = doc.element.body
    anchors = _watermark_anchors(body)
    if not anchors:
        return False
    src = next((a for a in anchors if xp(a, "./a:graphic/a:graphicData/pic:pic")), anchors[0])
    rid = xp(src, ".//a:blip/@r:embed")[0]
    image_part = doc.part.related_parts[rid]
    new_anchor = copy.deepcopy(src)
    for a in anchors:
        _remove_drawing(a)

    new_anchor.set("behindDoc", "1")
    new_anchor.set("layoutInCell", "0")
    new_anchor.set("allowOverlap", "1")
    new_anchor.set("locked", "0")
    for side in ("distT", "distB", "distL", "distR"):
        new_anchor.set(side, "0")
    for tag, rel in (("wp:positionH", "margin"), ("wp:positionV", "page")):
        pos = new_anchor.find(qn(tag))
        for child in list(pos):
            pos.remove(child)
        pos.set("relativeFrom", rel)
        align = OxmlElement("wp:align")
        align.text = "center"
        pos.append(align)
    doc_pr = new_anchor.find(qn("wp:docPr"))
    if doc_pr is not None:
        doc_pr.set("id", WATERMARK_DOCPR_ID)
        doc_pr.set("name", "Watermark")

    for i, section in enumerate(doc.sections):
        header = section.header
        if i > 0 and header.is_linked_to_previous:
            continue  # inherits the first section's header
        created = header.is_linked_to_previous
        if created:
            header.is_linked_to_previous = False
        anchor = copy.deepcopy(new_anchor)
        new_rid = header.part.relate_to(image_part, RT.IMAGE)
        for blip in xp(anchor, ".//a:blip"):
            blip.set(qn("r:embed"), new_rid)
        if not header.paragraphs:
            header.add_paragraph()
        par = header.paragraphs[0]
        if created:  # a header that did not exist must not take vertical space (COC header distance is 0)
            pf = par.paragraph_format
            pf.space_before, pf.space_after, pf.line_spacing = Pt(0), Pt(0), Pt(1)
        run = OxmlElement("w:r")
        drawing = OxmlElement("w:drawing")
        drawing.append(anchor)
        run.append(drawing)
        par._p.append(run)
    return True


def normalize_typography(doc):
    """Undo two PDF-to-Word conversion artefacts that make the text look cramped and clip superscripts (e.g. 10⁶):
    - condensed character spacing (negative w:spacing w:val on runs) -> normal spacing;
    - exact line heights -> 'at least' the same height (same look for normal lines, never clipped)."""
    body = doc.element.body
    for sp in xp(body, ".//w:rPr/w:spacing[@w:val]"):
        try:
            if int(sp.get(qn("w:val"))) < 0:
                sp.getparent().remove(sp)
        except (TypeError, ValueError):
            pass
    for sp in xp(body, ".//w:pPr/w:spacing[@w:lineRule='exact']"):
        sp.set(qn("w:lineRule"), "atLeast")


# ----------------------------------------------------------------------------
# Signature block: keep it glued to the name, wherever the tables end
# ----------------------------------------------------------------------------


def _anchors_in(run_el):
    return xp(run_el, ".//wp:anchor")


SIG_OFFSET_EMU = -1092200  # signature picture top, relative to the signatory name paragraph (calibrated on the templates)


def _signatory_paragraph(doc, name_marker):
    return next((p for p in doc.paragraphs if name_marker in p.text.replace("\xa0", " ")), None)


def fix_signature(doc, name_marker="Andersen"):
    """In the templates the signature picture floats relative to a paragraph that sits BEFORE the last table, so it drifts
    when the tables grow. Anchor it to the signatory name paragraph instead and keep the whole block on one page."""
    name_p = _signatory_paragraph(doc, name_marker)
    if name_p is None:
        return
    for run in xp(doc.element.body, ".//w:r[.//wp:anchor]"):
        names = xp(run, ".//wp:docPr/@name")
        anchors = _anchors_in(run)
        if not names or not names[0].startswith("Picture") or not anchors or anchors[0].get("behindDoc") == "1":
            continue
        if run.getparent() is not name_p._p:
            name_p._p.append(run)  # move the whole run (with its drawing)
        for a in anchors:
            pv = a.find(qn("wp:positionV"))
            pv.set("relativeFrom", "paragraph")
            for child in list(pv):
                pv.remove(child)
            off = OxmlElement("wp:posOffset")
            off.text = str(SIG_OFFSET_EMU)
            pv.append(off)
    block = [name_p._p.getprevious(), name_p._p, name_p._p.getnext()]
    for el in block:
        if el is not None and el.tag == qn("w:p"):
            p = Paragraph(el, name_p._parent)
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.keep_together = True
    _reserve_signature_space(doc, name_p)


SIGNATURE_SPACE_MARK = "RemecureSignatureSpace"
TEXT_LINE_EMU = 190500  # ~15 pt: one line of the 12 pt signatory text
# The templates' own layout lets the stamp reach a little into the bottom margin; only a clear overflow (cut-off stamp,
# stamp over the footer) moves the signature block to the next page.
SIGNATURE_OVERHANG_EMU = 228600  # 18 pt


def _visible_bottom_fraction(blob):
    """Share of the picture height down to its last non-transparent pixel (signature PNGs have a lot of empty space)."""
    try:
        from PIL import Image

        im = Image.open(io.BytesIO(blob))
        if im.mode not in ("RGBA", "LA") and "transparency" not in im.info:
            return 1.0
        alpha = im.convert("RGBA").split()[-1]
        box = alpha.point(lambda a: 255 if a >= 64 else 0).getbbox()  # faint anti-alias / shadow pixels do not count
        return box[3] / im.height if box else 1.0
    except Exception:
        return 1.0


def _reserve_signature_space(doc, name_p):
    """The signature picture floats below the signatory's name, so the text flow does not 'see' it: near the end of a page
    it was drawn over the footer or cut off (live QA, FPS of a liquid product). An invisible spacer paragraph of the
    picture's visible height is added under the name/title lines and kept with them, so the whole block moves to the next
    page when it does not fit."""
    anchors = [a for a in xp(name_p._p, ".//wp:anchor") if a.get("behindDoc") != "1"]
    if not anchors:
        return
    a = anchors[0]
    try:
        off = int(xp(a, "./wp:positionV/wp:posOffset/text()")[0])
        cy = int(a.find(qn("wp:extent")).get("cy"))
        blob = doc.part.related_parts[xp(a, ".//a:blip/@r:embed")[0]].blob
    except (IndexError, KeyError, TypeError, ValueError, AttributeError):
        return
    title = name_p._p.getnext()
    if title is None or title.tag != qn("w:p"):
        return
    space = off + int(cy * _visible_bottom_fraction(blob)) - 2 * TEXT_LINE_EMU - SIGNATURE_OVERHANG_EMU  # below name+title
    if space <= 0:
        return
    spacer = OxmlElement("w:p")
    title.addnext(spacer)
    for tag in ("w:bookmarkStart", "w:bookmarkEnd"):
        bm = OxmlElement(tag)
        bm.set(qn("w:id"), "770077")
        if tag == "w:bookmarkStart":
            bm.set(qn("w:name"), SIGNATURE_SPACE_MARK)
        spacer.append(bm)
    pf = Paragraph(spacer, name_p._parent).paragraph_format
    pf.space_before, pf.space_after = Pt(0), Pt(0)
    pf.line_spacing = Pt(space / 12700)  # exact height (EMU -> pt)
    pf.keep_together = True
    Paragraph(title, name_p._parent).paragraph_format.keep_with_next = True


def apply_signatory(doc, name_marker, name=None, title=None):
    """Optionally overwrite the signatory name / title printed in the template (see doc_config.py).
    Returns notes for the user (the handwritten signature picture always stays the template's own)."""
    if not name and not title:
        return []
    name_p = _signatory_paragraph(doc, name_marker)
    if name_p is None:
        return [f"Signatory '{name_marker}' not found in the template, so the configured signatory was not applied."]
    if name:
        set_text(name_p, name)
    nxt = name_p._p.getnext()
    if title and nxt is not None and nxt.tag == qn("w:p"):
        set_text(Paragraph(nxt, name_p._parent), title)
    return ["Configured signatory applied. The signature PICTURE is still the template's - confirm it belongs to "
            "this signatory before issuing the document."]


def _is_blank_p(el):
    """Empty paragraph that can be dropped. A paragraph carrying a section break (w:sectPr: page setup, header and
    footer of the section, as in the COA template) is never blank."""
    return (el.tag == qn("w:p") and not "".join(xp(el, ".//w:t/text()")).strip()
            and not xp(el, ".//w:drawing | .//mc:AlternateContent | .//w:pict | ./w:pPr/w:sectPr")
            and not xp(el, f".//w:bookmarkStart[@w:name='{SIGNATURE_SPACE_MARK}']"))  # space reserved for the signature


def _only_floating_drawings(el):
    """Empty paragraph that only holds floating (anchored) pictures: its own height is wasted space."""
    return (el.tag == qn("w:p") and not "".join(xp(el, ".//w:t/text()")).strip()
            and xp(el, ".//wp:anchor") and not xp(el, ".//wp:inline"))


def compact_layout(doc, spacer_pt=None):
    """Stop wasting pages: no forced page breaks, no stacks of empty paragraphs, no empty paragraphs at the very end
    (they can create a blank last page). One spacer paragraph is kept between blocks WITH its template height
    (shrinking it made the documents look cramped); pass spacer_pt to force a height."""
    body = doc.element.body
    for el in xp(body, ".//w:pageBreakBefore"):
        el.getparent().remove(el)
    for br in xp(body, './/w:br[@w:type="page"]'):
        run = br.getparent()
        run.remove(br)
        if len(run) == 0 or (len(run) == 1 and run[0].tag == qn("w:rPr")):
            run.getparent().remove(run)
    kids = [c for c in body if c.tag != qn("w:sectPr")]
    while kids and _is_blank_p(kids[-1]):  # trailing empty paragraphs
        body.remove(kids.pop())
    prev_blank = False
    for el in list(kids):
        if _only_floating_drawings(el):
            pf = Paragraph(el, None).paragraph_format
            pf.space_before, pf.space_after, pf.line_spacing = Pt(0), Pt(0), Pt(2)
            prev_blank = False
            continue
        if not _is_blank_p(el):
            prev_blank = False
            continue
        if prev_blank:  # collapse stacks of empty paragraphs
            body.remove(el)
            continue
        if spacer_pt is not None:
            pf = Paragraph(el, None).paragraph_format
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.line_spacing = Pt(spacer_pt)
        prev_blank = True


def shrink_tall_rows(table, max_twips=700):
    """Template rows were sized for placeholder text (e.g. 11 lines in 'Primary packaging'). After filling, drop minimum
    heights above ~0.5 inch so each row only takes the space its real content needs."""
    for row in table.rows:
        trpr = row._tr.find(qn("w:trPr"))
        if trpr is None:
            continue
        for h in trpr.findall(qn("w:trHeight")):
            try:
                if int(h.get(qn("w:val"))) > max_twips:
                    trpr.remove(h)
            except (TypeError, ValueError):
                pass


def keep_last_row_with_next(table):
    """Ask Word to keep the last table row on the same page as what follows (the signature block)."""
    for cell in table.rows[-1].cells:
        for p in cell.paragraphs:
            p.paragraph_format.keep_with_next = True


def keep_first_rows_with_next(table, n):
    """Keep the first n rows (column headings + section title) on the same page as the row after them, so a table never
    starts with only its headings at the bottom of a page."""
    for row in list(table.rows)[:n]:
        for cell in row.cells:
            for p in cell.paragraphs:
                p.paragraph_format.keep_with_next = True


def keep_table_together(table):
    """Small table that sits right above the signature: keep every row with the next one so the table and the
    signature move to the next page together instead of leaving a single orphan row behind."""
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                p.paragraph_format.keep_with_next = True


# ----------------------------------------------------------------------------
# Independent check of the generated file (re-opened from bytes, not from the objects that built it)
# ----------------------------------------------------------------------------

PLACEHOLDER_RE = re.compile(r"\[[^\[\]]{1,80}\]")


def check_output(docx_bytes, required_texts=()):
    """Returns a list of problems found in the generated DOCX: leftover template placeholders, watermark missing from
    the header or still present in the body, expected values missing."""
    from docx import Document

    doc = Document(io.BytesIO(docx_bytes))
    body = doc.element.body
    problems = []
    leftovers = []
    for p in xp(body, ".//w:p"):
        leftovers += PLACEHOLDER_RE.findall("".join(xp(p, ".//w:t/text()")))
    if leftovers:
        problems.append("Template placeholders left in the document: " + ", ".join(sorted(set(leftovers))))
    if _watermark_anchors(body):
        problems.append("A watermark copy is still in the document body (it may overlap text or sit on the wrong page).")
    if not any(_watermark_anchors(s.header._element) for s in doc.sections if not s.header.is_linked_to_previous):
        problems.append("No watermark found in the page header.")
    full = " ".join("".join(xp(p, ".//w:t/text()")) for p in xp(body, ".//w:p"))
    for t in required_texts:
        if t and t not in full:
            problems.append(f"Expected text not found in the document: '{t}'")
    return problems


# ----------------------------------------------------------------------------
# PDF export (LibreOffice, Linux / Colab / Windows)
# ----------------------------------------------------------------------------


def _soffice_cmd():
    custom = os.getenv("SOFFICE_CMD", "").strip()
    if custom:
        return [t.strip('"') for t in shlex.split(custom, posix=(os.name != "nt"))]
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return [found]
    if os.name == "nt":  # LibreOffice does not add itself to PATH on Windows
        for base in (os.getenv("ProgramFiles"), os.getenv("ProgramFiles(x86)"), os.getenv("ProgramW6432")):
            if not base:
                continue
            prog = Path(base) / "LibreOffice" / "program"
            for exe in ("soffice.com", "soffice.exe"):  # soffice.com is the console variant that waits for the result
                if (prog / exe).exists():
                    return [str(prog / exe)]
    return None


def docx_to_pdf(docx_bytes, timeout=180):
    """DOCX -> PDF with LibreOffice (headless).
    Colab:   !apt-get -qq install -y libreoffice-writer fonts-crosextra-carlito   (Carlito = metric twin of Calibri)
    Windows: install LibreOffice; it is found in Program Files automatically. SOFFICE_CMD can point to a custom command."""
    cmd = _soffice_cmd()
    if not cmd:
        raise RuntimeError("LibreOffice is not installed, so no PDF can be made. Colab: !apt-get -qq install -y "
                           "libreoffice-writer fonts-crosextra-carlito ; Windows: install LibreOffice or set SOFFICE_CMD.")
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "document.docx")
        with open(src, "wb") as f:
            f.write(docx_bytes)
        profile = Path(tmp, "lo").as_uri()  # file:///C:/... on Windows, file:///tmp/... on Linux
        kwargs = {"creationflags": subprocess.CREATE_NO_WINDOW} if os.name == "nt" else {}
        try:
            res = subprocess.run(cmd + ["--headless", "--norestore", f"-env:UserInstallation={profile}", "--convert-to", "pdf",
                                        "--outdir", tmp, src], timeout=timeout, capture_output=True, **kwargs)
        except subprocess.TimeoutExpired:
            raise RuntimeError(f"LibreOffice did not finish within {timeout}s.") from None
        out = os.path.join(tmp, "document.pdf")
        if res.returncode != 0 or not os.path.exists(out):
            err = (res.stderr or res.stdout or b"").decode(errors="replace").strip()[-500:]
            raise RuntimeError(f"LibreOffice did not produce a PDF (exit code {res.returncode}). {err}")
        with open(out, "rb") as f:
            return f.read()
