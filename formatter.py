from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.text.run import Run
import re

BLACK = RGBColor(0, 0, 0)
CAPTION_BOLD = True          # ubah ke False kalau caption tabel/gambar tidak ingin tebal

# ----------------------------------------------------------------------
# Pola deteksi
# ----------------------------------------------------------------------
# Judul tanpa nomor (harus SATU baris penuh, jadi baris daftar isi tidak ikut kena)
FRONT_RE = re.compile(
    r"^(abstrak|abstract|kata\s+pengantar|prakata|ucapan\s+terima\s+kasih|"
    r"halaman\s+(pengesahan|persetujuan|pernyataan)|pernyataan\s+keaslian|"
    r"daftar\s+(isi|tabel|gambar|lampiran|singkatan|pustaka|referensi)|"
    r"lampiran(\s+\d+)?|riwayat\s+hidup)\s*$",
    re.I,
)
TOC_TITLES = {"daftar isi", "daftar tabel", "daftar gambar", "daftar lampiran"}
BAB_RE = re.compile(r"^BAB\s+([IVXLCDM]+|\d+)\b", re.I)
BAB_ONLY_RE = re.compile(r"^BAB\s+([IVXLCDM]+|\d+)\s*$", re.I)
SUB_RE = re.compile(r"^\d+\.\d+(\.\d+)*\.?\s+\S")
SUB3_RE = re.compile(r"^\d+\.\d+\.\d+")
CAPTION_RE = re.compile(r"^(tabel|gambar|diagram|bagan|table|figure)\s+\d+([.\-]\d+)*", re.I)
LIST_RE = re.compile(r"^(\d+[\.\)]|[a-zA-Z][\.\)]|[-\u2022\u2013])\s+\S")
KEYWORD_RE = re.compile(r"^(kata\s+kunci|keywords?)\s*:", re.I)
# baris daftar isi: titik-titik/tab lalu nomor halaman
LEADER_RE = re.compile(r"(\.{3,}|\u2026|\t)\s*[0-9ivxlcdm]+\s*$", re.I)
TRAILING_PAGE_RE = re.compile(r"\S\s+\d+\s*$")


# ----------------------------------------------------------------------
# Helper font & style
# ----------------------------------------------------------------------
def _force_rfonts(rpr, name):
    """Set semua slot font dan buang atribut theme (theme font menimpa nama font)."""
    rfonts = rpr.get_or_add_rFonts()
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), name)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rfonts.get(qn(attr)) is not None:
            del rfonts.attrib[qn(attr)]


def set_font(run, name="Times New Roman", size=12):
    run.font.name = name
    run.font.size = Pt(size)
    _force_rfonts(run._element.get_or_add_rPr(), name)


def _style_font(style, name, size=None):
    style.font.name = name
    if size is not None:
        style.font.size = Pt(size)
    _force_rfonts(style.element.get_or_add_rPr(), name)


def get_style(doc, name):
    """Ambil style; kalau tidak ada (mis. dokumen dari Google Docs/WPS) buat baru."""
    try:
        return doc.styles[name]
    except KeyError:
        pass
    for st in doc.styles:  # cocokkan tanpa peduli huruf besar/kecil
        if st.name and st.name.lower() == name.lower():
            return st
    style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    style.base_style = doc.styles["Normal"]
    return style


def _ensure_outline(style, level):
    ppr = style.element.get_or_add_pPr()
    if ppr.find(qn("w:outlineLvl")) is None:
        el = OxmlElement("w:outlineLvl")
        el.set(qn("w:val"), str(level - 1))
        ppr.append(el)


def setup_styles(doc, font, size, spacing):
    # default dokumen (sering memakai theme font Calibri)
    defaults = doc.styles.element.find(qn("w:docDefaults"))
    if defaults is not None:
        rpr = defaults.find(qn("w:rPrDefault") + "/" + qn("w:rPr"))
        if rpr is not None:
            _force_rfonts(rpr, font)

    # semua style paragraf/karakter: samakan nama font
    for st in doc.styles:
        if st.type in (WD_STYLE_TYPE.PARAGRAPH, WD_STYLE_TYPE.CHARACTER):
            try:
                _style_font(st, font)
            except Exception:
                pass

    normal = doc.styles["Normal"]
    _style_font(normal, font, size)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = spacing

    for level in (1, 2, 3):
        st = get_style(doc, f"Heading {level}")
        _style_font(st, font, size)
        st.font.bold = True
        st.font.italic = False
        st.font.underline = False
        st.font.color.rgb = BLACK          # buang warna biru bawaan Word
        st.font.all_caps = level == 1
        pf = st.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.LEFT
        pf.keep_with_next = True
        pf.keep_together = True
        pf.space_before = Pt(0)
        pf.space_after = Pt(12 if level == 1 else 0)
        pf.line_spacing = spacing
        pf.first_line_indent = Cm(0)
        _ensure_outline(st, level)


def all_runs(paragraph):
    """Semua run, termasuk yang ada di dalam hyperlink (paragraph.runs melewatkannya)."""
    return [Run(r, paragraph) for r in paragraph._p.iter(qn("w:r"))]


# ----------------------------------------------------------------------
# Nomor halaman
# ----------------------------------------------------------------------
def _field_run(paragraph, font, size, fld_type=None, instr=None, text=None):
    run = paragraph.add_run()
    if fld_type:
        el = OxmlElement("w:fldChar")
        el.set(qn("w:fldCharType"), fld_type)
        run._r.append(el)
    if instr:
        el = OxmlElement("w:instrText")
        el.set(qn("xml:space"), "preserve")
        el.text = instr
        run._r.append(el)
    if text:
        run.text = text
    set_font(run, font, size)


def add_page_number(paragraph, font="Times New Roman", size=12):
    # bersihkan isi lama supaya nomor tidak dobel kalau dijalankan berkali-kali
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _field_run(paragraph, font, size, fld_type="begin")
    _field_run(paragraph, font, size, instr=" PAGE ")
    _field_run(paragraph, font, size, fld_type="separate")
    _field_run(paragraph, font, size, text="1")
    _field_run(paragraph, font, size, fld_type="end")


# ----------------------------------------------------------------------
# Klasifikasi paragraf
# ----------------------------------------------------------------------
def _is_bab(t):
    return bool(BAB_RE.match(t)) and len(t) <= 120 and not t.endswith((".", ";", ","))


def _is_sub(t):
    return (
        bool(SUB_RE.match(t))
        and len(t) <= 150
        and len(t.split()) <= 20
        and not t.endswith((".", ";", ":", ","))
    )


def _has_numbering(p):
    ppr = p._p.pPr
    return ppr is not None and ppr.numPr is not None


def classify(paragraphs):
    texts = [re.sub(r"\s+", " ", p.text.replace("\t", "\t")).strip() for p in paragraphs]
    # pertahankan tab asli untuk deteksi daftar isi
    raw = [p.text.strip() for p in paragraphs]

    # --- cover = semua teks sebelum judul struktural pertama
    first_struct = None
    for i, t in enumerate(texts):
        if t and (FRONT_RE.match(t) or _is_bab(t)):
            first_struct = i
            break
    cover_end = None
    if first_struct:
        n_text = sum(1 for t in texts[:first_struct] if t)
        if 0 < n_text <= 30:
            cover_end = first_struct

    kinds = []
    in_toc = False
    in_pustaka = False
    pending_title = False

    for i, (p, t) in enumerate(zip(paragraphs, texts)):
        if not t:
            kinds.append("empty")
            continue
        if cover_end is not None and i < cover_end:
            kinds.append("cover")
            continue

        style_name = p.style.name if p.style is not None and p.style.name else ""

        # --- baris daftar isi
        if style_name.lower().startswith("toc"):
            kinds.append("toc")
            continue
        toc_like = bool(LEADER_RE.search(raw[i])) or (
            in_toc and bool(TRAILING_PAGE_RE.search(t)) and not BAB_ONLY_RE.match(t)
        )
        if toc_like:
            kinds.append("toc")
            continue

        # --- judul tanpa nomor (Abstrak, Kata Pengantar, Daftar Pustaka, dst.)
        if FRONT_RE.match(t):
            low = t.lower()
            in_toc = low in TOC_TITLES
            in_pustaka = bool(re.match(r"daftar\s+(pustaka|referensi)", low))
            pending_title = False
            kinds.append("front")
            continue

        # --- BAB
        if _is_bab(t):
            in_toc = False
            in_pustaka = False
            if BAB_ONLY_RE.match(t):
                pending_title = True
                kinds.append("bab_only")
            else:
                pending_title = False
                kinds.append("bab")
            continue

        # --- baris judul setelah "BAB I" (mis. PENDAHULUAN)
        if pending_title:
            pending_title = False
            if len(t) <= 100 and not t.endswith("."):
                kinds.append("chapter_title")
                continue

        # --- subbab bernomor
        if _is_sub(t):
            kinds.append("h3" if SUB3_RE.match(t) else "h2")
            continue

        # --- paragraf yang sudah bergaya Heading di dokumen asal
        m = re.match(r"heading\s*(\d)", style_name, re.I)
        if m and len(t) <= 150:
            lvl = int(m.group(1))
            kinds.append("h1_other" if lvl == 1 else ("h2" if lvl == 2 else "h3"))
            continue

        # --- caption tabel/gambar
        if CAPTION_RE.match(t) and len(t) <= 150 and not t.endswith("."):
            kinds.append("caption")
            continue

        if KEYWORD_RE.match(t):
            kinds.append("keywords")
            continue

        if in_pustaka:
            kinds.append("pustaka")
            continue

        if _has_numbering(p) or style_name.lower().startswith("list") or LIST_RE.match(t):
            kinds.append("list")
            continue

        kinds.append("body")

    return kinds, cover_end


# ----------------------------------------------------------------------
# Tabel
# ----------------------------------------------------------------------
def _fit_table(t_el, usable):
    """Kecilkan tabel yang lebih lebar dari area teks supaya tidak keluar margin."""
    tbl_pr = t_el.find(qn("w:tblPr"))
    tbl_w = tbl_pr.find(qn("w:tblW")) if tbl_pr is not None else None
    if tbl_w is not None and tbl_w.get(qn("w:type")) == "pct":
        return
    grid = t_el.find(qn("w:tblGrid"))
    cols = grid.findall(qn("w:gridCol")) if grid is not None else []
    total = sum(int(c.get(qn("w:w"), 0) or 0) for c in cols)
    if total <= usable:
        return
    f = usable / total
    for c in cols:
        c.set(qn("w:w"), str(int(int(c.get(qn("w:w"), 0) or 0) * f)))
    for tcw in t_el.iter(qn("w:tcW")):
        if tcw.get(qn("w:type")) == "dxa":
            tcw.set(qn("w:w"), str(int(int(tcw.get(qn("w:w"), 0) or 0) * f)))
    if tbl_pr is not None:
        if tbl_w is None:
            tbl_w = OxmlElement("w:tblW")
            tbl_pr.append(tbl_w)
        tbl_w.set(qn("w:w"), str(usable))
        tbl_w.set(qn("w:type"), "dxa")


def format_tables(doc, font, size, usable_twips):
    body = doc.element.body
    for t_el in body.findall(qn("w:tbl")):
        _fit_table(t_el, usable_twips)
    for t_el in body.iter(qn("w:tbl")):
        tbl = Table(t_el, doc._body)
        for p_el in t_el.iter(qn("w:p")):
            p = Paragraph(p_el, tbl)
            pf = p.paragraph_format
            pf.first_line_indent = Cm(0)
            pf.line_spacing = 1.0
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            if p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            for r in all_runs(p):
                set_font(r, font, size)


# ----------------------------------------------------------------------
# Utama
# ----------------------------------------------------------------------
def _layout(p, align, first=0.0, left=0.0, line=1.5, before=0, after=0,
            keep_next=None, page_break=None):
    pf = p.paragraph_format
    p.alignment = align
    pf.first_line_indent = Cm(first)
    pf.left_indent = Cm(left)
    pf.right_indent = Cm(0)
    pf.line_spacing = line
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.widow_control = True
    pf.keep_with_next = keep_next
    if page_break is True:
        pf.page_break_before = True
    elif page_break is False:
        pf.page_break_before = None


def _is_removable_empty(p):
    el = p._p
    return not el.xpath(
        ".//w:drawing | .//w:pict | .//w:object | .//w:fldChar | .//w:sectPr"
    )


def format_document(
    input_path,
    output_path,
    font="Times New Roman",
    font_size=12,
    spacing=1.5,
    margin_left=4,
    margin_right=3,
    margin_top=3,
    margin_bottom=3,
    table_font_size=None,
):
    font_size = float(font_size)
    spacing = float(spacing)
    if table_font_size is None:
        table_font_size = max(font_size - 1, 10)

    doc = Document(input_path)
    setup_styles(doc, font, font_size, spacing)

    paragraphs = list(doc.paragraphs)
    kinds, cover_end = classify(paragraphs)
    first_text_idx = next((i for i, k in enumerate(kinds) if k != "empty"), None)

    JUST = WD_ALIGN_PARAGRAPH.JUSTIFY
    LEFT = WD_ALIGN_PARAGRAPH.LEFT
    CENTER = WD_ALIGN_PARAGRAPH.CENTER

    for i, (p, kind) in enumerate(zip(paragraphs, kinds)):
        if kind == "empty":
            continue

        runs = all_runs(p)

        if kind in ("bab", "bab_only", "front", "chapter_title", "h1_other"):
            p.style = get_style(doc, "Heading 1")
            _layout(
                p, CENTER, line=spacing,
                after=0 if kind == "bab_only" else 12,
                keep_next=True,
                page_break=True if (kind in ("bab", "bab_only", "front") and i != first_text_idx) else False,
            )
        elif kind in ("h2", "h3"):
            p.style = get_style(doc, "Heading 2" if kind == "h2" else "Heading 3")
            _layout(p, LEFT, line=spacing, keep_next=True, page_break=False)

        if kind in ("bab", "bab_only", "front", "chapter_title", "h1_other", "h2", "h3"):
            for r in runs:
                set_font(r, font, font_size)
                r.font.bold = True
                r.font.italic = False
                r.font.underline = False
                r.font.all_caps = None
                r.font.small_caps = None
                r.font.color.rgb = BLACK
            continue

        if kind == "cover":
            _layout(p, CENTER, line=1.0)
        elif kind == "toc":
            if not (p.style is not None and p.style.name.lower().startswith("toc")):
                _layout(p, LEFT, line=1.0)
            else:
                p.paragraph_format.line_spacing = 1.0
        elif kind == "caption":
            nxt = p._p.getnext()
            keep = (nxt is not None and nxt.tag == qn("w:tbl")) or p.text.strip().lower().startswith("tabel")
            _layout(p, CENTER, line=1.0, after=6, keep_next=True if keep else None)
            for r in runs:
                r.font.bold = CAPTION_BOLD
                r.font.italic = False
        elif kind == "keywords":
            _layout(p, LEFT, line=spacing)
        elif kind == "pustaka":
            _layout(p, JUST, first=-1.25, left=1.25, line=1.0, after=8)
            used = [r for r in runs if r.text.strip()]
            if used and all(r.italic for r in used):   # seluruh entri miring = tidak konsisten
                for r in used:
                    r.italic = False
        elif kind == "list":
            if _has_numbering(p):
                p.alignment = JUST
                p.paragraph_format.line_spacing = spacing
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
            else:
                _layout(p, JUST, first=-0.65, left=1.9, line=spacing)
        else:  # body
            _layout(p, JUST, first=1.25, line=spacing)

        for r in runs:
            set_font(r, font, font_size)

    # ---- buang paragraf kosong (pengganti enter/page break manual)
    for idx in range(len(paragraphs) - 1, -1, -1):
        if kinds[idx] != "empty":
            continue
        p = paragraphs[idx]
        if not _is_removable_empty(p):
            continue
        in_cover = cover_end is not None and idx < cover_end
        if in_cover:
            # di cover spasi kosong dipertahankan, kecuali yang menumpuk di ujung
            tail = all(k == "empty" for k in kinds[idx:cover_end])
            if not tail:
                continue
        el = p._p
        prev, nxt = el.getprevious(), el.getnext()
        prev_tbl = prev is not None and prev.tag == qn("w:tbl")
        next_tbl = nxt is not None and nxt.tag == qn("w:tbl")
        if prev_tbl and (next_tbl or nxt is None or nxt.tag == qn("w:sectPr")):
            continue  # jangan sampai dua tabel menyatu / tabel jadi elemen terakhir
        if el.xpath('.//w:br[@w:type="page"]'):
            nxt_kind = next((k for k in kinds[idx + 1:] if k != "empty"), None)
            if nxt_kind not in ("bab", "bab_only", "front"):
                continue
        el.getparent().remove(el)

    # ---- beri jarak untuk paragraf yang tepat berada di bawah tabel
    for p, kind in zip(paragraphs, kinds):
        if kind in ("empty", "cover") or p._p.getparent() is None:
            continue
        prev = p._p.getprevious()
        if prev is not None and prev.tag == qn("w:tbl"):
            p.paragraph_format.space_before = Pt(12)

    # ---- tabel
    usable_twips = int((21.0 - float(margin_left) - float(margin_right)) / 2.54 * 1440)
    format_tables(doc, font, table_font_size, usable_twips)

    # ---- halaman & nomor halaman
    for idx, section in enumerate(doc.sections):
        section.page_width = Cm(21)
        section.page_height = Cm(29.7)
        section.left_margin = Cm(margin_left)
        section.right_margin = Cm(margin_right)
        section.top_margin = Cm(margin_top)
        section.bottom_margin = Cm(margin_bottom)

        footer = section.footer
        if idx > 0 and footer.is_linked_to_previous:
            continue
        add_page_number(footer.paragraphs[0], font, font_size)

        if idx == 0 and cover_end is not None:
            # cover tanpa nomor halaman
            section.different_first_page_header_footer = True
            first_footer = section.first_page_footer
            first_footer.is_linked_to_previous = False
            for child in list(first_footer.paragraphs[0]._p):
                if child.tag != qn("w:pPr"):
                    first_footer.paragraphs[0]._p.remove(child)

    doc.save(output_path)
    return output_path
