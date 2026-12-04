from python-docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from python-docx.oxml import OxmlElement
from docx.oxml.ns import qn
import re


def set_font(run, name="Times New Roman", size=12):
    run.font.name = name
    run.font.size = Pt(size)

    rpr = run._element.get_or_add_rPr()
    fonts = rpr.rFonts
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)

    fonts.set(qn("w:eastAsia"), name)


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")

    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "

    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")

    text = OxmlElement("w:t")
    text.text = "1"

    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")

    run._r.extend([
        begin, instruction, separate, text, end
    ])


def format_document(
    input_path,
    output_path,
    font="Times New Roman",
    font_size=12,
    spacing=1.5,
    margin_left=4,
    margin_right=3,
    margin_top=3,
    margin_bottom=3
):
    doc = Document(input_path)

    for section in doc.sections:
        section.page_width = Cm(21)
        section.page_height = Cm(29.7)

        section.left_margin = Cm(margin_left)
        section.right_margin = Cm(margin_right)
        section.top_margin = Cm(margin_top)
        section.bottom_margin = Cm(margin_bottom)

        add_page_number(section.footer.paragraphs[0])

    for paragraph in doc.paragraphs:
        content = paragraph.text.strip()

        if not content:
            continue

        is_bab = bool(re.match(
            r"^(BAB\s+[IVXLCDM]+|BAB\s+\d+)",
            content, re.I
        ))

        is_sub = bool(re.match(
            r"^\d+\.\d+(\.\d+)?\s+",
            content
        ))

        if is_bab:
            paragraph.style = doc.styles["Heading 1"]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif is_sub:
            paragraph.style = (
                doc.styles["Heading 3"]
                if re.match(r"^\d+\.\d+\.\d+", content)
                else doc.styles["Heading 2"]
            )
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        else:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            paragraph.paragraph_format.first_line_indent = Cm(1.25)

        paragraph.paragraph_format.line_spacing = spacing
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)

        for run in paragraph.runs:
            set_font(run, font, font_size)

    for style_name in [
        "Normal", "Heading 1", "Heading 2", "Heading 3"
    ]:
        style = doc.styles[style_name]
        style.font.name = font
        style.font.size = Pt(font_size)
        style.font.bold = style_name != "Normal"

    doc.save(output_path)
    return output_path
  
