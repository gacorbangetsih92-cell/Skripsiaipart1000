import tempfile
from pathlib import Path

import streamlit as st

from pdf_engine import convert_to_pdf


# ===================== FORMATTER (satu file, tanpa formatter.py) =====================
import copy
import re
from collections import Counter

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH as ALIGN
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Emu, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph

DEFAULT_MARGINS = {"left": 4.0, "right": 3.0, "top": 3.0, "bottom": 3.0}

SMALL_WORDS = {
    "dan", "di", "ke", "dari", "yang", "untuk", "pada", "dengan", "atau",
    "terhadap", "dalam", "bagi", "oleh", "serta", "sebagai", "atas",
    "antara", "tentang",
}

FRONT_KEYS = {
    "ABSTRAK", "ABSTRACT", "KATA PENGANTAR", "DAFTAR ISI", "DAFTAR TABEL",
    "DAFTAR GAMBAR", "DAFTAR LAMPIRAN", "DAFTAR SINGKATAN", "DAFTAR ISTILAH",
    "DAFTAR PUSTAKA", "LEMBAR PERSETUJUAN", "LEMBAR PENGESAHAN",
    "HALAMAN PERSETUJUAN", "HALAMAN PENGESAHAN", "PERNYATAAN KEASLIAN",
    "HALAMAN PERNYATAAN", "MOTTO", "PERSEMBAHAN", "RIWAYAT HIDUP",
}

CHAPTER_RE = re.compile(r"^BAB\s+([IVXLC]+|\d+)\b[\s.:\-–]*(.*)$", re.IGNORECASE)
SUB_RE = re.compile(r"^(\d+(?:\.\d+)+)\.?\s+(\S.*)$")
LIST_RE = re.compile(r"^\(?(\d{1,2}|[A-Za-z])[.)]\s+\S")
LIST_MARK_RE = re.compile(r"^\s*\(?(?:\d{1,2}|[A-Za-z])[.)]\s+")
CAPTION_RE = re.compile(
    r"^(Tabel|Gambar|Grafik|Diagram|Bagan|TABEL|GAMBAR|GRAFIK)\s+(\d+(?:\.\d+)*)\s*[.:\-–]?\s*(.*)$"
)
NOTE_RE = re.compile(r"^(Sumber|Catatan|Keterangan)\s*:", re.IGNORECASE)
DATE_SIGN_RE = re.compile(r"^[A-Z][\w ]+,\s*\d{1,2}\s+\w+\s+\d{4}$")
TOC_ENTRY_RE = re.compile(r"(\.{3,}|…{2,}|\t+|\s{3,})\s*[0-9ivxlcdm]{1,5}\s*$", re.IGNORECASE)
REF_FIX_RE = re.compile(
    r"^([^,()\d]+),\s*([A-Za-z][A-Za-z. ]*?)\.?\s+\(?(\d{4})\)?[.,]?\s+(\S.*)$"
)


# ----------------------------------------------------------------- util kecil
class Report:
    def __init__(self):
        self.fixed = Counter()
        self.warnings = []

    def fix(self, msg, n=1):
        self.fixed[msg] += n

    def warn(self, msg):
        if msg not in self.warnings:
            self.warnings.append(msg)

    def as_dict(self):
        fixed = [f"{m} ({n}x)" if n > 1 else m for m, n in self.fixed.items()]
        return {"fixed": fixed, "warnings": self.warnings}


def _roman(s: str) -> int:
    vals = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100}
    total, prev = 0, 0
    for ch in reversed(s.upper()):
        v = vals.get(ch, 0)
        if v < prev:
            total -= v
        else:
            total += v
            prev = v
    return total


def _clean(s: str) -> str:
    return re.sub(r"\s+", " ", s.replace("\u00a0", " ")).strip()


def _is_blank(p: Paragraph) -> bool:
    if p.text.strip():
        return False
    return not p._p.xpath(".//w:drawing | .//w:pict | .//w:object")


def _is_heading_text(s: str) -> bool:
    words = s.split()
    if not words or len(words) > 14 or not s[0].isupper():
        return False
    if s.endswith((".", ",", ";", ":")):
        return False
    if s.isupper():
        return True
    return all(w[0].isupper() or w.lower() in SMALL_WORDS for w in words if w[0].isalpha())


def _title_case(s: str) -> str:
    s = _clean(s)
    upper = s.isupper()
    out = []
    for i, w in enumerate(s.split(" ")):
        core = w.lower()
        if upper:
            w = core
        if i > 0 and core.strip("(),:;") in SMALL_WORDS:
            out.append(core)
        else:
            out.append(re.sub(r"^(\W*)(\w)", lambda m: m.group(1) + m.group(2).upper(), w, count=1))
    return " ".join(out)


def _normalize_rfonts(rpr, name):
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for k in list(rf.attrib):
        del rf.attrib[k]
    for a in ("ascii", "hAnsi", "eastAsia", "cs"):
        rf.set(qn("w:" + a), name)


def _font_runs(p: Paragraph, name, size=None, bold=None, italic=None):
    for r in p.runs:
        r.font.name = name
        _normalize_rfonts(r._r.get_or_add_rPr(), name)
        if size:
            r.font.size = Pt(size)
        if bold is not None:
            r.font.bold = bold
        if italic is not None:
            r.font.italic = italic


def _simple_text_run(r) -> bool:
    return bool(r._r.xpath("./w:t")) and not r._r.xpath(
        "./w:drawing | ./w:br | ./w:tab | ./w:pict | ./w:fldChar"
    )


def _tidy_text(p: Paragraph) -> int:
    """Rapikan spasi ganda / spasi sebelum tanda baca, per run (format aman)."""
    n = 0
    for r in p.runs:
        if not _simple_text_run(r):
            continue
        new = re.sub(r"[ \t\u00a0]{2,}", " ", r.text)
        new = re.sub(r"\s+([,.;:])(?=\s|$)", r"\1", new)
        if new != r.text:
            r.text = new
            n += 1
    runs = [r for r in p.runs if _simple_text_run(r)]
    if runs:
        if runs[0].text != runs[0].text.lstrip():
            runs[0].text = runs[0].text.lstrip()
            n += 1
        if runs[-1].text != runs[-1].text.rstrip():
            runs[-1].text = runs[-1].text.rstrip()
            n += 1
    return n


def _strip_numpr(p: Paragraph):
    pPr = p._p.pPr
    if pPr is not None:
        for e in pPr.findall(qn("w:numPr")):
            pPr.remove(e)


# ------------------------------------------------------------ section & style
def _clean_sectpr(sp):
    for tag in ("w:headerReference", "w:footerReference", "w:pgNumType", "w:titlePg"):
        for e in sp.findall(qn(tag)):
            sp.remove(e)


def _reset_sections(doc):
    body = doc.element.body
    for sp in body.xpath("./w:p/w:pPr/w:sectPr"):
        sp.getparent().remove(sp)
    final = body.find(qn("w:sectPr"))
    if final is not None:
        _clean_sectpr(final)


def _set_pgnum(sectpr, fmt, start):
    for old in sectpr.findall(qn("w:pgNumType")):
        sectpr.remove(old)
    pg = OxmlElement("w:pgNumType")
    pg.set(qn("w:fmt"), fmt)
    pg.set(qn("w:start"), str(start))
    cols = sectpr.find(qn("w:cols"))
    if cols is not None:
        cols.addprevious(pg)
    else:
        mar = sectpr.find(qn("w:pgMar"))
        (mar.addnext(pg) if mar is not None else sectpr.append(pg))


def _break_before(doc, heading_p: Paragraph):
    """Pasang section break (halaman baru) tepat sebelum paragraf judul."""
    el = heading_p._p
    prev = el.getprevious()
    if prev is not None and prev.tag == qn("w:p") and prev.find(qn("w:pPr") + "/" + qn("w:sectPr")) is None:
        target = prev
    else:
        target = OxmlElement("w:p")
        el.addprevious(target)
    sp = copy.deepcopy(doc.element.body.find(qn("w:sectPr")))
    _clean_sectpr(sp)
    target.get_or_add_pPr().append(sp)


def _add_field(paragraph, instr, font, size):
    def run_with(child):
        r = paragraph.add_run()
        r._r.append(child)
        r.font.name = font
        r.font.size = Pt(size)
        _normalize_rfonts(r._r.get_or_add_rPr(), font)

    b = OxmlElement("w:fldChar"); b.set(qn("w:fldCharType"), "begin")
    t = OxmlElement("w:instrText"); t.set(qn("xml:space"), "preserve"); t.text = f" {instr} "
    s = OxmlElement("w:fldChar"); s.set(qn("w:fldCharType"), "separate")
    x = OxmlElement("w:t"); x.text = "1"
    e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), "end")
    for c in (b, t, s, x, e):
        run_with(c)


def _setup_footer(section, font, size, fmt, start):
    section.footer.is_linked_to_previous = False
    ftr = section.footer
    for extra in ftr.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    p = ftr.paragraphs[0]
    p.clear()
    p.alignment = ALIGN.CENTER
    _add_field(p, "PAGE", font, size)
    _set_pgnum(section._sectPr, fmt, start)


def _get_style(doc, name):
    try:
        return doc.styles[name]
    except KeyError:
        return doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)


def _style_font(style, name, size, bold=None, italic=False):
    f = style.font
    f.name = name
    f.size = Pt(size)
    f.italic = italic
    if bold is not None:
        f.bold = bold
    f.color.rgb = RGBColor(0, 0, 0)
    _normalize_rfonts(style.element.get_or_add_rPr(), name)


def _setup_styles(doc, font, size, spacing, mg):
    dd = doc.styles.element.find(qn("w:docDefaults"))
    if dd is not None:
        rf = dd.find(".//" + qn("w:rFonts"))
        if rf is not None:
            for k in list(rf.attrib):
                del rf.attrib[k]
            for a in ("ascii", "hAnsi", "eastAsia", "cs"):
                rf.set(qn("w:" + a), font)

    normal = doc.styles["Normal"]
    _style_font(normal, font, size, bold=False)
    pf = normal.paragraph_format
    pf.line_spacing = spacing
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.alignment = ALIGN.JUSTIFY
    pf.widow_control = True

    heads = {  # level: (align, before, after)
        1: (ALIGN.CENTER, 0, 12),
        2: (ALIGN.LEFT, 12, 6),
        3: (ALIGN.LEFT, 6, 6),
    }
    for lvl, (al, before, after) in heads.items():
        st = _get_style(doc, f"Heading {lvl}")
        st.base_style = normal
        st.next_paragraph_style = normal
        _style_font(st, font, size, bold=True)
        hp = st.paragraph_format
        hp.alignment = al
        hp.space_before = Pt(before)
        hp.space_after = Pt(after)
        hp.line_spacing = 1.0
        hp.keep_with_next = True
        hp.keep_together = True
        hp.first_line_indent = None
        hp.left_indent = None
        ppr = st.element.get_or_add_pPr()
        for e in ppr.findall(qn("w:outlineLvl")):
            ppr.remove(e)
        ol = OxmlElement("w:outlineLvl")
        ol.set(qn("w:val"), str(lvl - 1))
        ppr.append(ol)

    text_w = 21.0 - mg["left"] - mg["right"]
    for lvl, ind in ((1, 0.0), (2, 0.75), (3, 1.5)):
        st = _get_style(doc, f"TOC {lvl}")
        st.element.find(qn("w:name")).set(qn("w:val"), f"toc {lvl}")
        st.base_style = normal
        _style_font(st, font, size, bold=False)
        tp = st.paragraph_format
        tp.alignment = ALIGN.LEFT
        tp.line_spacing = 1.0
        tp.space_before = Pt(0)
        tp.space_after = Pt(6)
        tp.left_indent = Cm(ind)
        tp.tab_stops.add_tab_stop(Cm(text_w), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)


def _page_setup(doc, mg):
    for s in doc.sections:
        s.page_width, s.page_height = Cm(21.0), Cm(29.7)
        s.left_margin, s.right_margin = Cm(mg["left"]), Cm(mg["right"])
        s.top_margin, s.bottom_margin = Cm(mg["top"]), Cm(mg["bottom"])
        s.header_distance = s.footer_distance = Cm(1.25)


def _toc_paragraph(font, size):
    p = OxmlElement("w:p")

    def add(child):
        r = OxmlElement("w:r")
        r.append(child)
        p.append(r)

    b = OxmlElement("w:fldChar"); b.set(qn("w:fldCharType"), "begin")
    t = OxmlElement("w:instrText"); t.set(qn("xml:space"), "preserve")
    t.text = ' TOC \\o "1-3" \\h \\z \\u '
    s = OxmlElement("w:fldChar"); s.set(qn("w:fldCharType"), "separate")
    x = OxmlElement("w:t")
    x.text = "Daftar isi akan terisi otomatis. Jika kosong: klik kanan di sini > Update Field > Update entire table."
    e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), "end")
    for c in (b, t, s, x, e):
        add(c)
    return p


# -------------------------------------------------------------------- tabel
def _shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), fill)
    nxt = None
    for tag in ("w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark"):
        nxt = tcPr.find(qn(tag))
        if nxt is not None:
            break
    (nxt.addprevious(shd) if nxt is not None else tcPr.append(shd))


def _format_table(tbl: Table, font, size, text_w_cm):
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = tbl._tbl.tblPr
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement("w:" + edge)
        e.set(qn("w:val"), "single"); e.set(qn("w:sz"), "4")
        e.set(qn("w:space"), "0"); e.set(qn("w:color"), "000000")
        borders.append(e)
    nxt = None
    for tag in ("w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook"):
        nxt = tblPr.find(qn(tag))
        if nxt is not None:
            break
    (nxt.addprevious(borders) if nxt is not None else tblPr.append(borders))

    # lebar tidak boleh melebihi area teks
    grid = tbl._tbl.find(qn("w:tblGrid"))
    cols = grid.findall(qn("w:gridCol")) if grid is not None else []
    max_tw = int(text_w_cm / 2.54 * 1440)
    widths = [int(c.get(qn("w:w"), 0)) for c in cols]
    if cols and sum(widths) > max_tw:
        f = max_tw / sum(widths)
        widths = [int(w * f) for w in widths]
        for c, w in zip(cols, widths):
            c.set(qn("w:w"), str(w))
        for tr in tbl._tbl.tr_lst:
            idx = 0
            for tc in tr.tc_lst:
                span = tc.grid_span
                tc.width = Emu(sum(widths[idx: idx + span]) * 635)
                idx += span
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is not None and tblW.get(qn("w:type")) == "pct":
        tblW.set(qn("w:type"), "auto"); tblW.set(qn("w:w"), "0")

    cell_size = max(size - 1, 9)
    for ri, row in enumerate(tbl.rows):
        trPr = row._tr.get_or_add_trPr()
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))
        if ri == 0 and trPr.find(qn("w:tblHeader")) is None:
            trPr.append(OxmlElement("w:tblHeader"))
        for cell in row.cells:
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if ri == 0:
                _shade(cell, "D9D9D9")
            for par in cell.paragraphs:
                _tidy_text(par)
                pf = par.paragraph_format
                pf.first_line_indent = None
                pf.left_indent = None
                pf.space_before = Pt(2)
                pf.space_after = Pt(2)
                pf.line_spacing = 1.0
                txt = par.text.strip()
                numeric = bool(re.fullmatch(r"[\d.,%\s-]+", txt)) if txt else False
                pf.alignment = ALIGN.CENTER if (ri == 0 or numeric) else ALIGN.LEFT
                _font_runs(par, font, cell_size, bold=True if ri == 0 else None)


# --------------------------------------------------------------- daftar pustaka
def _fix_reference(text: str):
    m = REF_FIX_RE.match(text)
    if not m or any(x in m.group(1) for x in ("&", " dan ", ";")):
        return text
    surname, given, year, rest = m.groups()
    initials = " ".join(f"{w[0].upper()}." for w in re.findall(r"[A-Za-z]+", given))
    return f"{surname.strip()}, {initials} ({year}). {rest}"


def _check_references(refs, body_text, rep: Report):
    parsed = []
    for t in refs:
        m = re.match(r"^([^,.(\d]+)", t)
        y = re.search(r"\b(19|20)\d{2}\b", t)
        if m and y:
            parsed.append((m.group(1).strip().lower(), y.group(0), t))
    for t in refs:
        short = _clean(t)[:45]
        if not re.search(r"\(\d{4}[a-z]?\)", t):
            rep.warn(f"Daftar pustaka: tahun tidak dalam tanda kurung → \"{short}…\"")
        elif re.search(r"[\"“”]", t):
            rep.warn(f"Daftar pustaka: judul dalam tanda kutip, gaya tidak seragam → \"{short}…\"")

    cited = set()
    name = r"[A-Z][a-zA-Z'\-]+"
    narrative = re.compile(
        rf"({name})(?:\s+(?:dan|&|and)\s+{name}|\s+et al\.?)?\s*\((\d{{4}})[a-z]?\)"
    )
    inparen = re.compile(
        rf"^\s*(?:lihat\s+|dalam\s+)?({name})(?:\s+(?:dan|&|and)\s+{name}|\s+et al\.?)?,?\s+(\d{{4}})"
    )
    for t in body_text:
        for m in narrative.finditer(t):
            cited.add((m.group(1).lower(), m.group(2)))
        for grp in re.findall(r"\(([^()]*\d{4}[^()]*)\)", t):
            for part in grp.split(";"):
                m = inparen.match(part)
                if m:
                    cited.add((m.group(1).lower(), m.group(2)))
    ref_keys = {(s, y) for s, y, _ in parsed}
    for s, y in sorted(cited - ref_keys):
        rep.warn(f"Dikutip di teks tapi tidak ada di daftar pustaka: {s.title()} ({y})")
    for s, y, _ in parsed:
        if (s, y) not in cited:
            rep.warn(f"Ada di daftar pustaka tapi tidak dikutip di teks: {s.title()} ({y})")


# --------------------------------------------------------------------- utama
def format_document(input_path, output_path, font="Times New Roman",
                    font_size=12, spacing=1.5, margins=None):
    mg = {**DEFAULT_MARGINS, **(margins or {})}
    font_size, spacing = int(font_size), float(spacing)
    text_w = 21.0 - mg["left"] - mg["right"]
    rep = Report()

    doc = Document(str(input_path))
    body = doc.element.body
    _reset_sections(doc)
    _setup_styles(doc, font, font_size, spacing, mg)

    items = []
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            items.append(("p", Paragraph(child, doc._body)))
        elif child.tag == qn("w:tbl"):
            items.append(("t", Table(child, doc._body)))

    # ---------------- 1) klasifikasi struktur ----------------
    roles, delete, skip = [], [], set()
    body_text, refs = [], []
    region, chapter_no = "cover", None
    first_front = first_chapter = toc_heading = None
    cover_has_content = False

    def next_nonblank(start):
        for j in range(start, len(items)):
            if items[j][0] == "t" or not _is_blank(items[j][1]):
                return j
        return None

    i = 0
    while i < len(items):
        if i in skip:
            i += 1
            continue
        kind, obj = items[i]
        if kind == "t":
            roles.append(("table", obj))
            for row in obj.rows:
                for c in row.cells:
                    body_text.append(c.text)
            i += 1
            continue

        p = obj
        for br in p._p.xpath('.//w:br[@w:type="page"]'):
            br.getparent().remove(br)
        text = _clean(p.text)

        if region == "toc":
            if _is_blank(p) or TOC_ENTRY_RE.search(text):
                delete.append(p)
                i += 1
                continue
            region = "front"

        if _is_blank(p):
            if region == "cover":
                roles.append(("cover_blank", p))
            else:
                delete.append(p)
            i += 1
            continue
        if not text:  # paragraf berisi gambar
            roles.append(("figure", p))
            i += 1
            continue

        key = re.sub(r"[\s:]+$", "", text).upper()
        if key in FRONT_KEYS or re.fullmatch(r"LAMPIRAN(\s+\d+)?", key):
            if first_front is None and first_chapter is None:
                first_front = p
            region = ("toc" if key == "DAFTAR ISI" else "pustaka" if key == "DAFTAR PUSTAKA"
                      else "lampiran" if key.startswith("LAMPIRAN")
                      else "abstrak" if key in ("ABSTRAK", "ABSTRACT") else "front")
            if key == "DAFTAR ISI":
                toc_heading = p
            roles.append(("h1", p, key, key == "DAFTAR ISI"))
            i += 1
            continue

        cm = CHAPTER_RE.match(text) if region not in ("pustaka", "lampiran") else None
        if cm:
            num, rest = cm.group(1), cm.group(2).strip(" .:-–")
            title, ok = None, True
            if rest:
                if _is_heading_text(rest):
                    title = rest
                else:
                    ok = False
            else:
                j = next_nonblank(i + 1)
                if j is not None and items[j][0] == "p":
                    nt = _clean(items[j][1].text)
                    if nt and nt.isupper() and _is_heading_text(nt) and not SUB_RE.match(nt):
                        title = nt
                        skip.add(j)
                        delete.append(items[j][1])
            if ok:
                if first_chapter is None:
                    first_chapter = p
                region = "body"
                chapter_no = _roman(num) if not num.isdigit() else int(num)
                roles.append(("chapter", p, f"BAB {num.upper()}", title))
                i += 1
                continue

        sm = SUB_RE.match(text) if region == "body" else None
        if (sm and len(text) <= 150 and not text.endswith((".", ",", ";", ":"))
                and (chapter_no is None or sm.group(1).split(".")[0] == str(chapter_no))):
            level = min(sm.group(1).count(".") + 1, 3)
            roles.append(("sub", p, sm.group(1), sm.group(2), level))
            i += 1
            continue

        if region == "pustaka":
            refs.append(p)
            roles.append(("ref", p))
            i += 1
            continue

        if region == "cover":
            cover_has_content = True
            roles.append(("cover", p))
            i += 1
            continue

        capm = CAPTION_RE.match(text) if region in ("body", "lampiran") else None
        if capm and capm.group(3) and capm.group(3)[0].isupper() and len(capm.group(3)) <= 200 \
                and not capm.group(3).endswith("."):
            roles.append(("caption", p, capm.group(1).capitalize(), capm.group(2), capm.group(3).strip()))
            i += 1
            continue

        if region in ("body", "lampiran", "front") and LIST_RE.match(text) and not SUB_RE.match(text):
            group, last, pending = [], i, []
            j = i
            while j < len(items) and items[j][0] == "p":
                pj = items[j][1]
                if _is_blank(pj):
                    pending.append(pj)
                    j += 1
                    continue
                if not LIST_RE.match(_clean(pj.text)) or SUB_RE.match(_clean(pj.text)):
                    break
                group.append(pj)
                delete.extend(pending)
                pending = []
                last = j
                j += 1
            if len(group) >= 2:
                first_mark = LIST_MARK_RE.match(_clean(group[0].text)).group(0).strip(" ().")
                roles.append(("list", group, first_mark.isdigit()))
                for g in group:
                    body_text.append(g.text)
                i = last + 1
                continue

        if NOTE_RE.match(text):
            roles.append(("note", p))
        elif region == "front" and (DATE_SIGN_RE.match(text) or key in ("PENULIS", "PENYUSUN")):
            roles.append(("sign", p))
        elif region == "abstrak" and re.match(r"^Kata kunci\s*:", text, re.IGNORECASE):
            roles.append(("keywords", p))
        else:
            roles.append(("body", p, region))
            body_text.append(p.text)
        i += 1

    # ---------------- 2) struktur dokumen (bagian & daftar isi) ----------------
    for p in delete:
        if p._p.getparent() is not None:
            p._p.getparent().remove(p._p)
    if delete:
        rep.fix("Paragraf kosong / daftar isi manual lama dibersihkan", len(delete))

    if toc_heading is not None:
        toc_heading._p.addnext(_toc_paragraph(font, font_size))
        st = doc.settings.element
        uf = OxmlElement("w:updateFields")
        uf.set(qn("w:val"), "true")
        st.append(uf)
        rep.fix("Daftar isi manual diganti daftar isi otomatis (berbasis judul BAB/subbab)")

    first_head = first_front or first_chapter
    kinds = []
    if cover_has_content and first_head is not None:
        kinds.append("cover")
        _break_before(doc, first_head)
    if first_front is not None:
        kinds.append("front")
        if first_chapter is not None:
            _break_before(doc, first_chapter)
    if first_chapter is not None:
        kinds.append("body")
    section_starts = {id(x._p) for x in (first_front, first_chapter) if x is not None}

    if first_chapter is None:
        rep.warn("Judul BAB tidak terdeteksi. Pastikan ditulis seperti \"BAB I\" lalu judulnya.")

    # ---------------- 3) format per jenis paragraf ----------------
    def fmt(p, style="Normal", align=None, first=None, left=None, before=0, after=0,
            line=None, keep_next=None, page_break=None):
        p.style = doc.styles[style]
        pf = p.paragraph_format
        pf.alignment = align
        pf.first_line_indent = first
        pf.left_indent = left
        pf.right_indent = None
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        pf.line_spacing = line
        pf.keep_with_next = keep_next
        pf.page_break_before = page_break
        pf.widow_control = True

    def set_text(p, text):
        p.clear()
        p.add_run(text)

    for role in roles:
        k = role[0]
        if k == "table":
            _format_table(role[1], font, font_size, text_w)
            rep.fix("Tabel diberi garis, header, dan lebar disesuaikan")
        elif k == "cover_blank":
            fmt(role[1], align=ALIGN.CENTER, line=1.0)
        elif k == "cover":
            p = role[1]
            _tidy_text(p)
            fmt(p, align=ALIGN.CENTER, line=1.0)
            _font_runs(p, font, font_size)
        elif k == "h1":
            _, p, key, is_toc = role
            _strip_numpr(p)
            set_text(p, key)
            fmt(p, style="Heading 1", page_break=(False if id(p._p) in section_starts else True))
            if is_toc:  # judul daftar isi tidak ikut masuk ke daftar isi
                ppr = p._p.get_or_add_pPr()
                ol = OxmlElement("w:outlineLvl"); ol.set(qn("w:val"), "9")
                ppr.append(ol)
            rep.fix("Judul bagian depan/belakang diseragamkan (huruf kapital, tengah)")
        elif k == "chapter":
            _, p, label, title = role
            _strip_numpr(p)
            p.clear()
            r = p.add_run(label)
            if title:
                r.add_break()
                r.add_text(title.upper())
            fmt(p, style="Heading 1", page_break=(False if id(p._p) in section_starts else True))
            rep.fix("Judul BAB diseragamkan (2 baris, kapital, mulai halaman baru)")
        elif k == "sub":
            _, p, num, title, level = role
            _strip_numpr(p)
            set_text(p, f"{num} {_title_case(title)}")
            fmt(p, style=f"Heading {level}")
            rep.fix("Judul subbab diseragamkan (nomor tanpa titik akhir, huruf kapital tiap kata)")
        elif k == "caption":
            _, p, label, num, title = role
            _strip_numpr(p)
            set_text(p, f"{label} {num} {_title_case(title) if title.isupper() else title}")
            is_table = label in ("Tabel",)
            fmt(p, align=ALIGN.CENTER, before=6 if is_table else 0, after=6 if is_table else 12,
                line=1.0, keep_next=True if is_table else None)
            _font_runs(p, font, font_size, bold=True)
            rep.fix("Caption tabel/gambar diseragamkan (\"Tabel 4.1 Judul\", tebal, tengah)")
        elif k == "list":
            _, group, numeric = role
            for n, g in enumerate(group, start=1):
                marker = f"{n}." if numeric else f"{chr(96 + n)}."
                runs = [r for r in g.runs if r.text.strip()]
                if runs and LIST_MARK_RE.match(runs[0].text):
                    runs[0].text = LIST_MARK_RE.sub(f"{marker}\t", runs[0].text, count=1)
                else:
                    txt = LIST_MARK_RE.sub("", _clean(g.text), count=1)
                    set_text(g, f"{marker}\t{txt}")
                _tidy_text(g)
                fmt(g, align=ALIGN.JUSTIFY, left=Cm(1.75), first=Cm(-0.75), line=spacing)
                g.paragraph_format.tab_stops.add_tab_stop(Cm(1.75))
                _font_runs(g, font, font_size)
            rep.fix("Penomoran daftar diseragamkan (1. 2. 3. / a. b. c.)", len(group))
        elif k == "figure":
            fmt(role[1], align=ALIGN.CENTER, line=1.0, after=6, keep_next=True)
        elif k == "note":
            p = role[1]
            _tidy_text(p)
            fmt(p, align=ALIGN.LEFT, after=8, line=1.0)
            _font_runs(p, font, max(font_size - 1, 9))
        elif k == "sign":
            p = role[1]
            _tidy_text(p)
            fmt(p, align=ALIGN.RIGHT, line=spacing)
            _font_runs(p, font, font_size)
        elif k == "keywords":
            p = role[1]
            _tidy_text(p)
            fmt(p, align=ALIGN.JUSTIFY, before=6, line=1.0)
            _font_runs(p, font, font_size)
            prev = p._p.getprevious()
            if prev is not None and prev.tag == qn("w:p"):
                Paragraph(prev, p._parent).paragraph_format.keep_with_next = True
        elif k == "ref":
            p = role[1]
            fixed = _fix_reference(_clean(p.text))
            if fixed != _clean(p.text):
                set_text(p, fixed)
                rep.fix("Entri daftar pustaka disesuaikan ke gaya APA (nama, inisial, (tahun).)")
            _tidy_text(p)
            fmt(p, align=ALIGN.LEFT, left=Cm(1.0), first=Cm(-1.0), after=8, line=1.0)
            _font_runs(p, font, font_size)
        else:  # body
            _, p, reg = role
            _tidy_text(p)
            if _is_blank(p):
                continue
            if reg == "abstrak":
                fmt(p, align=ALIGN.JUSTIFY, first=Cm(1.0), after=6, line=1.0)
            else:
                fmt(p, align=ALIGN.JUSTIFY, first=Cm(1.0), line=spacing)
            _font_runs(p, font, font_size)

    # daftar pustaka: urut abjad
    ref_paras = [r[1] for r in roles if r[0] == "ref"]
    if ref_paras:
        order = sorted(ref_paras, key=lambda p: re.sub(r"[^a-z0-9 ]", "", p.text.lower()))
        if [id(p._p) for p in order] != [id(p._p) for p in ref_paras]:
            anchor = ref_paras[0]._p.getprevious()
            for p in order:
                anchor.addnext(p._p)
                anchor = p._p
            rep.fix("Daftar pustaka diurutkan sesuai abjad")
        _check_references([p.text for p in order], body_text, rep)
    else:
        rep.warn("Daftar Pustaka tidak ditemukan.")

    rep.fix("Font, ukuran, spasi, rata kiri-kanan, dan indentasi paragraf diseragamkan")

    # ---------------- 4) halaman & nomor halaman ----------------
    _page_setup(doc, mg)
    secs = doc.sections
    if len(secs) == len(kinds):
        has_cover = "cover" in kinds
        for sec, kd in zip(secs, kinds):
            if kd == "cover":
                _set_pgnum(sec._sectPr, "lowerRoman", 1)
            elif kd == "front":
                _setup_footer(sec, font, font_size, "lowerRoman", 2 if has_cover else 1)
            else:
                _setup_footer(sec, font, font_size, "decimal", 1)
        rep.fix("Nomor halaman: sampul tanpa nomor, bagian awal romawi, BAB I dst. angka mulai 1")
    elif len(secs) == 1:
        _setup_footer(secs[0], font, font_size, "decimal", 1)

    doc.save(str(output_path))
    return rep.as_dict()


# ===================== APLIKASI =====================
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

st.set_page_config(page_title="SkripsiRapi AI", page_icon="📚", layout="centered")

st.title("📚 SkripsiRapi AI")
st.write("Upload Word mentah Anda. Sistem akan merapikan dokumen secara otomatis.")

uploaded_file = st.file_uploader("Upload dokumen skripsi", type=["docx"])

st.subheader("Pengaturan format")
col1, col2, col3 = st.columns(3)
font = col1.selectbox("Jenis font", ["Times New Roman", "Arial"])
font_size = col2.selectbox("Ukuran font", [12, 11])
spacing = col3.selectbox("Spasi", [1.5, 2.0, 1.0])

with st.expander("Margin halaman (cm)"):
    m1, m2, m3, m4 = st.columns(4)
    margins = {
        "left": m1.number_input("Kiri", 1.0, 6.0, 4.0, 0.5),
        "right": m2.number_input("Kanan", 1.0, 6.0, 3.0, 0.5),
        "top": m3.number_input("Atas", 1.0, 6.0, 3.0, 0.5),
        "bottom": m4.number_input("Bawah", 1.0, 6.0, 3.0, 0.5),
    }
    st.caption("Ukuran kertas A4. Sesuaikan dengan panduan kampus Anda.")

# Hasil disimpan di session_state supaya tombol download kedua
# tidak hilang saat Streamlit menjalankan ulang halaman.
if "result" not in st.session_state:
    st.session_state.result = None

if uploaded_file:
    file_id = (uploaded_file.name, uploaded_file.size)
    if st.session_state.get("file_id") != file_id:
        st.session_state.file_id = file_id
        st.session_state.result = None

    if uploaded_file.size > 20 * 1024 * 1024:
        st.error("Ukuran file maksimal 20 MB.")
    elif st.button("PROSES SKRIPSI SEKARANG"):
        try:
            with st.spinner("Memproses dokumen..."):
                with tempfile.TemporaryDirectory() as temp:
                    folder = Path(temp)
                    input_path = folder / "input.docx"
                    output_path = folder / "SkripsiRapi.docx"
                    input_path.write_bytes(uploaded_file.getvalue())

                    report = format_document(
                        str(input_path), str(output_path),
                        font=font, font_size=font_size,
                        spacing=spacing, margins=margins,
                    )
                    docx_data = output_path.read_bytes()

                    pdf_data, pdf_error = None, None
                    try:
                        pdf_path = convert_to_pdf(output_path, folder)
                        pdf_data = Path(pdf_path).read_bytes()
                    except Exception as e:  # Word tetap bisa diunduh
                        pdf_error = str(e)

            st.session_state.result = {
                "docx": docx_data, "pdf": pdf_data,
                "pdf_error": pdf_error, "report": report,
            }
        except Exception as error:
            st.session_state.result = None
            st.error("Proses gagal: " + str(error))

result = st.session_state.result
if result:
    st.success("Dokumen selesai diproses!")

    st.download_button("⬇️ Download Word", data=result["docx"],
                       file_name="SkripsiRapi.docx", mime=DOCX_MIME)
    if result["pdf"]:
        st.download_button("⬇️ Download PDF", data=result["pdf"],
                           file_name="SkripsiRapi.pdf", mime="application/pdf")
    elif result["pdf_error"]:
        st.warning("PDF gagal dibuat, tapi file Word tetap tersedia: " + result["pdf_error"])

    st.info(
        "Daftar isi dibuat otomatis. Saat membuka file Word, klik **Yes/Ya** jika diminta "
        "memperbarui field, supaya nomor halaman daftar isi terisi. "
        "Jika perlu PDF dengan daftar isi lengkap, perbarui di Word lalu Save As PDF."
    )

    rep = result["report"]
    if rep["warnings"]:
        with st.expander(f"⚠️ Perlu dicek manual ({len(rep['warnings'])})", expanded=True):
            for w in rep["warnings"]:
                st.write("• " + w)
    with st.expander("✅ Yang sudah dirapikan"):
        for f in rep["fixed"]:
            st.write("• " + f)
