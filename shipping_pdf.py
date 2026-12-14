"""
Shipping Document Editor - targeted edits of a supplier packing list PDF (no Streamlit code here).

Reference pair: PL2602088.pdf (original, Rioja Nature Pharma) -> "PL2602088 ... Edited Copy IT.pdf" (red-marked edits).
Only page 1 changes; everything else in the PDF is left byte-for-byte in its content stream.

Fixed (automatic):   supplier logo (top-left of the header) -> Remecure logo (assets/remecure_logo.jpg)
                     supplier company name (first line of the sender box) -> COMPANY_NAME
Dynamic (user):      tariff code (TARIF ITEM, first line; the " - description" after it is kept)
                     consignee block (To/Destinaterio box): bold name lines, address/contact lines, optional EMAIL line
Method: the uploaded PDF is opened with PyMuPDF, the exact old text is removed with redactions that keep all line art and
images, new text is written at the original baseline/position/size, and the logo image is swapped in its original box.
Fields are located from the PDF's own text labels and table rules - never from fixed coordinates.
"""
import os
import re
from dataclasses import dataclass, field

import pymupdf

ASSETS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
LOGO_PATH = os.path.join(ASSETS_DIR, "remecure_logo.jpg")
COMPANY_NAME = "RemeCure ApS"  # exactly as written in the modified reference
COMPANY_NAME_SIZE = 14.0  # the reference uses Arial 14 pt, regular

# labels that identify the supported layout (page 1)
TITLE_LABEL = "PACKING LIST"
TARIFF_LABEL = "TARIF ITEM:"
CONSIGNEE_LABEL = "To/Destinaterio:"
OBSERVATIONS_LABEL = "OBSERVACIONES:"
NUMBER_LABEL = "NUMBER"
DATE_LABEL = "DATE"
EMAIL_PREFIX = "EMAIL:"

TARIFF_RE = re.compile(r"^\s*(\d[\d.\s]*\d)\s*(-.*)?$")
TARIFF_INPUT_RE = re.compile(r"^\d[\d. ]{2,24}\d$")
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
MIN_TARIFF_SIZE = 6.5

_FONT_FILES = {
    False: ["C:/Windows/Fonts/arial.ttf", "/Library/Fonts/Arial.ttf", "/usr/share/fonts/truetype/msttcorefonts/Arial.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
            "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf"],
    True: ["C:/Windows/Fonts/arialbd.ttf", "/Library/Fonts/Arial Bold.ttf", "/usr/share/fonts/truetype/msttcorefonts/Arial_Bold.ttf",
           "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
           "/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf"],
}


class ShippingDocError(ValueError):
    """The PDF cannot be edited safely (unsupported layout, bad input, text does not fit...)."""


@dataclass
class ShippingValues:
    tariff_code: str
    consignee_name: list = field(default_factory=list)  # bold lines
    consignee_lines: list = field(default_factory=list)  # regular lines (address, contact, phone)
    email: str = ""


@dataclass
class PackingListInfo:
    """What was read from the uploaded PDF (used to pre-fill the form)."""
    number: str
    date: str
    tariff_code: str
    tariff_rest: str
    sender_name: str
    consignee_name: list
    consignee_lines: list
    email: str
    pages: int


# ---------------------------------------------------------------- reading the layout
@dataclass
class _Line:
    text: str
    bbox: pymupdf.Rect
    spans: list

    @property
    def blank(self):
        return not self.text.strip()


def _lines(page):
    out = []
    for block in page.get_text("dict")["blocks"]:
        for ln in block.get("lines", []):
            spans = [s for s in ln["spans"]]
            if spans:
                out.append(_Line("".join(s["text"] for s in spans), pymupdf.Rect(ln["bbox"]), spans))
    return out


def _bold(span):
    return bool(span["flags"] & 16) or "bold" in span["font"].lower()


def _find(lines, label):
    hits = [ln for ln in lines if ln.text.strip().startswith(label)]
    return min(hits, key=lambda ln: (ln.bbox.y0, ln.bbox.x0)) if hits else None


def _rules(page):
    """Thin rectangles / lines of the table grid: (horizontal, vertical) lists of Rects."""
    hor, ver = [], []
    for dr in page.get_drawings():
        for it in dr["items"]:
            if it[0] == "l":
                r = pymupdf.Rect(it[1], it[2])
            elif it[0] == "re":
                r = pymupdf.Rect(it[1])
            else:
                continue
            r.normalize()
            if r.height <= 2.5 and r.width >= 5:
                hor.append(r)
            elif r.width <= 2.5 and r.height >= 5:
                ver.append(r)
    return hor, ver


def _cell(rules, probe, fallback):
    """Inner bounds of the table cell around `probe` (fallback values where no rule is found)."""
    hor, ver = rules
    ys = lambda r: r.y0 < probe.y1 and r.y1 > probe.y0
    xs = lambda r: r.x0 < probe.x1 and r.x1 > probe.x0
    left = [r.x1 for r in ver if ys(r) and r.x1 <= probe.x0 + 0.5]
    right = [r.x0 for r in ver if ys(r) and r.x0 >= probe.x1 - 0.5]
    top = [r.y1 for r in hor if xs(r) and r.y1 <= probe.y0 + 0.5]
    bottom = [r.y0 for r in hor if xs(r) and r.y0 >= probe.y1 - 0.5]
    return pymupdf.Rect(max(left) if left else fallback.x0, max(top) if top else fallback.y0,
                        min(right) if right else fallback.x1, min(bottom) if bottom else fallback.y1)


def _value_right_of(lines, label_line):
    if not label_line:
        return ""
    cy = (label_line.bbox.y0 + label_line.bbox.y1) / 2
    cands = [ln for ln in lines if ln.bbox.x0 >= label_line.bbox.x1 - 1 and ln.bbox.y0 <= cy <= ln.bbox.y1 and not ln.blank]
    return min(cands, key=lambda ln: ln.bbox.x0).text.strip() if cands else ""


def _layout(doc):
    if doc.page_count < 1:
        raise ShippingDocError("The PDF has no pages.")
    page = doc[0]
    lines = _lines(page)
    if not any(not ln.blank for ln in lines):
        raise ShippingDocError("The PDF has no text layer (scanned image?) - it cannot be edited without rebuilding it.")
    labels = {lab: _find(lines, lab) for lab in (TITLE_LABEL, TARIFF_LABEL, CONSIGNEE_LABEL, OBSERVATIONS_LABEL)}
    missing = [lab for lab, ln in labels.items() if ln is None]
    if missing:
        raise ShippingDocError("This PDF does not match the supported packing-list layout (missing on page 1: "
                               + ", ".join(f"'{m}'" for m in missing) + ").")
    title, tariff_label, cons_label, obs = (labels[k] for k in (TITLE_LABEL, TARIFF_LABEL, CONSIGNEE_LABEL, OBSERVATIONS_LABEL))
    rules = _rules(page)
    L = {"page": page, "lines": lines, "rules": rules}

    # sender column label = text on the consignee label's row, right half of the page (e.g. SALPACKINGLIST_RNP)
    cy = (cons_label.bbox.y0 + cons_label.bbox.y1) / 2
    right_labels = [ln for ln in lines if ln is not cons_label and not ln.blank and ln.bbox.y0 <= cy <= ln.bbox.y1
                    and ln.bbox.x0 > page.rect.width * 0.35]
    if not right_labels:
        raise ShippingDocError("Sender column (right of 'To/Destinaterio:') not found on page 1.")
    sender_label = min(right_labels, key=lambda ln: ln.bbox.x0)

    # logo: image in the header, left of the title
    logo = []
    for img in page.get_images(full=True):
        for r in page.get_image_rects(img[0]):
            if r.y1 <= cons_label.bbox.y0 + 1 and r.x1 <= title.bbox.x0 + 1:
                logo.append((img[0], r))
    if not logo:
        raise ShippingDocError("Supplier logo not found in the header (top-left of page 1).")
    L["logo_xref"], L["logo_rect"] = logo[0]

    # tariff: first line right of TARIF ITEM:, at or above its row, that starts with a code
    tl = tariff_label.bbox
    cands = [ln for ln in lines if ln.bbox.x0 >= tl.x1 - 1 and ln.bbox.y0 < tl.y1 and ln.bbox.y1 > tl.y0 - 8
             and TARIFF_RE.match(ln.text)]
    if not cands:
        raise ShippingDocError("Tariff code next to 'TARIF ITEM:' not found.")
    tariff = min(cands, key=lambda ln: ln.bbox.y0)
    m = TARIFF_RE.match(tariff.text)
    L["tariff"], L["tariff_code"], L["tariff_rest"] = tariff, m.group(1).strip(), (m.group(2) or "").rstrip()
    L["header_cell"] = _cell(rules, tariff.bbox, pymupdf.Rect(tl.x0, tl.y0, page.rect.width - tl.x0 + 10, tl.y1))

    # sender name: first non-blank line under the sender label, plus following bold lines (same column)
    col = [ln for ln in lines if not ln.blank and ln.bbox.x0 >= sender_label.bbox.x0 - 3 and ln.bbox.y0 >= sender_label.bbox.y1 - 0.5
           and ln.bbox.y1 <= obs.bbox.y0]
    col.sort(key=lambda ln: ln.bbox.y0)
    if not col:
        raise ShippingDocError("Supplier company name (sender box) not found.")
    all_bold = lambda ln: all(_bold(s) for s in ln.spans if s["text"].strip())
    name = [col[0]]
    if all_bold(col[0]):
        for ln in col[1:]:
            if not all_bold(ln):
                break
            name.append(ln)
    L["sender"] = name

    # consignee box: everything under To/Destinaterio: in the left column, above OBSERVACIONES:
    cons = [ln for ln in lines if ln is not cons_label and ln.bbox.x1 <= sender_label.bbox.x0 + 1
            and ln.bbox.y0 >= cons_label.bbox.y1 - 0.5 and ln.bbox.y1 <= obs.bbox.y0 + 0.5 and ln.bbox.x0 < sender_label.bbox.x0]
    cons.sort(key=lambda ln: (ln.bbox.y0, ln.bbox.x0))
    filled = [ln for ln in cons if not ln.blank]
    if not filled:
        raise ShippingDocError("Consignee box under 'To/Destinaterio:' is empty.")
    probe = pymupdf.Rect(filled[0].bbox)
    for ln in filled[1:]:
        probe |= ln.bbox
    L["cons_lines"], L["cons_filled"] = cons, filled
    L["cons_cell"] = _cell(rules, probe, pymupdf.Rect(probe.x0 - 1, cons_label.bbox.y1, sender_label.bbox.x0 - 2, obs.bbox.y0 - 1))
    L["number"] = _value_right_of(lines, _find(lines, NUMBER_LABEL))
    L["date"] = _value_right_of(lines, _find(lines, DATE_LABEL))
    return L


def _split_consignee(filled):
    names, rest, email = [], [], ""
    for ln in filled:
        bold = " ".join(s["text"].strip() for s in ln.spans if _bold(s) and s["text"].strip())
        reg = " ".join(s["text"].strip() for s in ln.spans if not _bold(s) and s["text"].strip())
        if bold:
            names.append(bold)
        if reg:
            if reg.upper().startswith(EMAIL_PREFIX):
                email = reg[len(EMAIL_PREFIX):].strip()
            else:
                rest.append(reg)
    return names, rest, email


def open_pdf(pdf_bytes):
    if not pdf_bytes or not bytes(pdf_bytes[:1024]).lstrip().startswith(b"%PDF"):
        raise ShippingDocError("The uploaded file is not a PDF.")
    try:
        doc = pymupdf.open(stream=bytes(pdf_bytes), filetype="pdf")
    except Exception as e:  # corrupt file
        raise ShippingDocError(f"The PDF cannot be opened ({type(e).__name__}).") from e
    if doc.needs_pass or doc.is_encrypted:
        doc.close()
        raise ShippingDocError("The PDF is password-protected.")
    return doc


def analyze(pdf_bytes):
    """Read the uploaded packing list: the values that the form pre-fills. Raises ShippingDocError."""
    doc = open_pdf(pdf_bytes)
    try:
        L = _layout(doc)
        names, rest, email = _split_consignee(L["cons_filled"])
        return PackingListInfo(number=L["number"], date=L["date"], tariff_code=L["tariff_code"], tariff_rest=L["tariff_rest"],
                               sender_name=" ".join(ln.text.strip() for ln in L["sender"]), consignee_name=names,
                               consignee_lines=rest, email=email, pages=doc.page_count)
    finally:
        doc.close()


# ---------------------------------------------------------------- writing
class _Face:
    def __init__(self, bold):
        self.file = next((p for p in _FONT_FILES[bold] if os.path.exists(p)), None)
        if self.file:
            self.name = "RemeArialBd" if bold else "RemeArial"
            self.font = pymupdf.Font(fontfile=self.file)
        else:  # built-in Helvetica: same metrics as Arial
            self.name = "hebo" if bold else "helv"
            self.font = pymupdf.Font(self.name)

    def width(self, text, size):
        return self.font.text_length(text, fontsize=size)

    def missing(self, text):
        return sorted({c for c in text if not c.isspace() and not self.font.has_glyph(ord(c))})

    def write(self, page, x, baseline, text, size):
        kw = {"fontfile": self.file} if self.file else {}
        page.insert_text((x, baseline), text, fontsize=size, fontname=self.name, color=(0, 0, 0), **kw)
        self.used = getattr(self, "used", set()) | set(text)


def _fix_tounicode(doc, page, faces):
    """Arial maps U+0020/U+00A0 (and '-'/U+00AD) to one glyph; the generated ToUnicode CMap then reads spaces back as
    no-break spaces and hyphens as soft hyphens. Point each glyph we wrote back to the character we wrote, so copy/search
    of the new text gives exactly what the user typed."""
    by_name = {f.name: f for f in faces if f.file and getattr(f, "used", None)}
    for xref, _, _, _, refname, *_ in page.get_fonts(full=True):
        face = by_name.get(refname)
        if not face:
            continue
        kind, tu = doc.xref_get_key(xref, "ToUnicode")
        if kind != "xref":
            continue
        tu_xref = int(tu.split()[0])
        cmap = doc.xref_stream(tu_xref).decode("latin-1")
        new = cmap
        for ch in face.used:
            gid = face.font.has_glyph(ord(ch))
            if gid and ord(ch) <= 0xFFFF:
                new = re.sub(rf"(?im)^<{gid:04x}>\s*<[0-9a-f]{{4}}>$", f"<{gid:04x}> <{ord(ch):04x}>", new)
        if new != cmap:
            doc.update_stream(tu_xref, new.encode("latin-1"))


def _clean_lines(lines):
    return [re.sub(r"[\r\t]", " ", str(s)).rstrip() for s in (lines or []) if str(s).strip()]


def validate_values(values):
    """Errors that block generation (missing / malformed input)."""
    errors = []
    code = (values.tariff_code or "").strip()
    if not code:
        errors.append("Tariff code is required.")
    elif not TARIFF_INPUT_RE.match(code):
        errors.append("Tariff code: use digits (dots and spaces allowed), e.g. 21069099002.")
    if not _clean_lines(values.consignee_name):
        errors.append("Consignee name is required.")
    if not _clean_lines(values.consignee_lines):
        errors.append("Consignee address / contact lines are required.")
    email = (values.email or "").strip()
    if email and not EMAIL_RE.match(email):
        errors.append(f"Email '{email}' is not a valid address.")
    return errors


def _wrap(text, face, size, width):
    if face.width(text, size) <= width:
        return [text]
    out, cur = [], ""
    for tok in re.findall(r"\S+|\s+", text):
        if tok.isspace():
            cur += tok
            continue
        if face.width(cur + tok, size) <= width:
            cur += tok
            continue
        if cur.strip():
            out.append(cur.rstrip())
        cur = ""
        while face.width(tok, size) > width:  # a single word wider than the box: break it
            n = len(tok)
            while n > 1 and face.width(tok[:n], size) > width:
                n -= 1
            out.append(tok[:n])
            tok = tok[n:]
        cur = tok
    if cur.strip():
        out.append(cur.rstrip())
    return out


def _leading(filled):
    """Baseline distance / font size, measured on the original consignee lines."""
    ratios = []
    for a, b in zip(filled, filled[1:]):
        size = b.spans[0]["size"]
        d = b.spans[0]["origin"][1] - a.spans[0]["origin"][1]
        if size and d > 0:
            ratios.append(d / size)
    if not ratios:
        return 1.165
    ratios.sort()
    return min(max(ratios[len(ratios) // 2], 1.0), 1.6)


def _span_style(lines, bold):
    for ln in lines:
        for s in ln.spans:
            if s["text"].strip() and _bold(s) == bold:
                return s["size"]
    return None


def _redact(page, rect):
    r = pymupdf.Rect(rect)
    inset = r.height * 0.2
    page.add_redact_annot(pymupdf.Rect(r.x0 - 0.5, r.y0 + inset, r.x1 + 0.5, r.y1 - inset), fill=None, cross_out=False)


def _is_phone(line):
    """Phone / fax lines stay on their own line when lines are merged."""
    return len(re.findall(r"\d", line)) >= 6 and bool(re.search(r"(?i)^\s*(tlf|tel|phone|mob|fax|\+|\d)", line))


def generate(pdf_bytes, values, merges=None):
    """Return the edited PDF bytes. The input bytes are never modified. Raises ShippingDocError.
    If the consignee box is full, short neighbouring address lines are joined; each joined line is appended to `merges`."""
    merges = [] if merges is None else merges
    errors = validate_values(values)
    if errors:
        raise ShippingDocError(" ".join(errors))
    if not os.path.exists(LOGO_PATH):
        raise ShippingDocError(f"Remecure logo missing: {LOGO_PATH}")
    doc = open_pdf(pdf_bytes)
    try:
        L = _layout(doc)
        page = doc[0]
        regular, bold = _Face(False), _Face(True)

        # --- tariff line: new code + the original " - description"
        t = L["tariff"]
        ts = t.spans[0]
        tface = bold if _bold(ts) else regular
        ttext = f"{values.tariff_code.strip()} {L['tariff_rest']}".rstrip() if L["tariff_rest"] else values.tariff_code.strip()
        tsize, tmax = ts["size"], L["header_cell"].x1 - 1.5 - ts["origin"][0]
        while tface.width(ttext, tsize) > tmax and tsize > MIN_TARIFF_SIZE:
            tsize = round(tsize - 0.25, 2)
        if tface.width(ttext, tsize) > tmax:
            raise ShippingDocError("Tariff text does not fit in the header, even at the smallest font size.")

        # --- consignee block
        cell, filled = L["cons_cell"], L["cons_filled"]
        x0 = min(ln.spans[0]["origin"][0] for ln in filled)
        width = cell.x1 - 2 - x0
        nsize = _span_style(filled, True) or _span_style(filled, False)
        rsize = _span_style(filled, False) or nsize
        lead = _leading(filled)
        first_baseline, limit = filled[0].spans[0]["origin"][1], cell.y1 - 0.5

        def layout(addr):
            rows = []
            for s in _clean_lines(values.consignee_name):
                rows += [(bold, nsize, w) for w in _wrap(s, bold, nsize, width)]
            for s in addr:
                rows += [(regular, rsize, w) for w in _wrap(s, regular, rsize, width)]
            if (values.email or "").strip():
                rows += [(regular, rsize, w) for w in _wrap(f"{EMAIL_PREFIX} {values.email.strip()}", regular, rsize, width)]
            placed, baseline = [], first_baseline
            for i, (face, size, text) in enumerate(rows):
                if i:
                    baseline += size * lead
                placed.append((face, size, text, baseline))
            return placed

        fits = lambda placed: placed[-1][3] + placed[-1][1] * 0.212 <= limit
        addr = _clean_lines(values.consignee_lines)
        placed = layout(addr)
        while not fits(placed):  # box full: join the two shortest neighbouring address lines that still fit one line
            pairs = [(regular.width(f"{a} {b}", rsize), i) for i, (a, b) in enumerate(zip(addr, addr[1:]))
                     if not (_is_phone(a) or _is_phone(b)) and regular.width(f"{a} {b}", rsize) <= width]
            if not pairs:
                break
            i = min(pairs)[1]
            addr = addr[:i] + [f"{addr[i]} {addr[i + 1]}"] + addr[i + 2:]
            merges.append(addr[i])
            placed = layout(addr)
        if not fits(placed):
            fit = sum(1 for p in placed if p[3] + p[1] * 0.212 <= limit)
            raise ShippingDocError(f"Consignee block is too long: {len(placed)} lines, only {fit} fit in the box "
                                   "(short address lines were already merged). Shorten the text.")

        # --- characters the font cannot draw
        bad = set(tface.missing(ttext)) | set(regular.missing(COMPANY_NAME))
        for face, _, text, _ in placed:
            bad |= set(face.missing(text))
        if bad:
            raise ShippingDocError("Unsupported characters for the PDF font: " + " ".join(sorted(bad)))

        # --- remove old text (line art and images are kept)
        _redact(page, t.bbox)
        for ln in L["sender"]:
            _redact(page, ln.bbox)
        for ln in L["cons_lines"]:
            _redact(page, ln.bbox)
        page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE, graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                              text=pymupdf.PDF_REDACT_TEXT_REMOVE)

        # --- write new text
        tface.write(page, ts["origin"][0], ts["origin"][1], ttext, tsize)
        for face, size, text, y in placed:
            face.write(page, x0, y, text, size)
        sb = pymupdf.Rect(L["sender"][0].bbox)
        for ln in L["sender"][1:]:
            sb |= ln.bbox
        cw = regular.width(COMPANY_NAME, COMPANY_NAME_SIZE)
        cx = (sb.x0 + sb.x1) / 2 - cw / 2
        regular.write(page, cx, sb.y0 + regular.font.ascender * COMPANY_NAME_SIZE, COMPANY_NAME, COMPANY_NAME_SIZE)

        # --- logo: the supplier image is removed from the content stream (only inside its own box) and the Remecure
        #     logo is placed in the same box, keeping its own aspect ratio, centred (as in the reference)
        xref = L["logo_xref"]
        targets = [(p, r) for p in doc for r in p.get_image_rects(xref)]
        for p, r in targets:
            p.add_redact_annot(r, fill=None, cross_out=False)
            p.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_REMOVE, graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                               text=pymupdf.PDF_REDACT_TEXT_NONE)
            p.insert_image(r, filename=LOGO_PATH, keep_proportion=True)

        try:
            doc.subset_fonts()
        except Exception:  # subsetting is an optimisation only
            pass
        _fix_tounicode(doc, page, (regular, bold))
        return doc.tobytes(garbage=3, deflate=True)
    finally:
        doc.close()


def render_pages(pdf_bytes, zoom=1.5):
    """PNG bytes of every page (for the preview)."""
    doc = open_pdf(pdf_bytes)
    try:
        return [p.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), annots=False).tobytes("png") for p in doc]
    finally:
        doc.close()
