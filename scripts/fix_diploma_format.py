from pathlib import Path
import re

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


BASE = Path(__file__).resolve().parents[1]
SOURCE = next(
    p for p in BASE.rglob("*.docx")
    if p.name == "Шаблон КВАЛІФІКАЦІЙНОЇ РОБОТИ_розділ_IV.docx"
)
OUTPUT = SOURCE.with_name("Шаблон КВАЛІФІКАЦІЙНОЇ РОБОТИ_розділ_IV_оформлено.docx")


SECTION_TITLES = {
    "РОЗДІЛ І.": "РОЗДІЛ 1",
    "РОЗДІЛ ІІ.": "РОЗДІЛ 2",
    "РОЗДІЛ ІІІ.": "РОЗДІЛ 3",
    "РОЗДІЛ ІV.": "РОЗДІЛ 4",
    "РОЗДІЛ IV.": "РОЗДІЛ 4",
}


def set_run_font(run, size=14, bold=None):
    run.font.name = "Times New Roman"
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:ascii"), "Times New Roman")
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:hAnsi"), "Times New Roman")
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:cs"), "Times New Roman")
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold


def replace_paragraph_text(paragraph, text):
    runs = paragraph.runs
    if runs:
        for run in runs[1:]:
            run.text = ""
        runs[0].text = text
        set_run_font(runs[0])
    else:
        run = paragraph.add_run(text)
        set_run_font(run)


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for run in paragraph.runs:
        run.text = ""
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "1"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, text, fld_end])
    set_run_font(run)


def normalize_styles(doc):
    for style_name in ["Normal", "Body Text", "Normal (Web)", "List Paragraph"]:
        if style_name in doc.styles:
            style = doc.styles[style_name]
            style.font.name = "Times New Roman"
            style._element.rPr.rFonts.set(qn("w:ascii"), "Times New Roman")
            style._element.rPr.rFonts.set(qn("w:hAnsi"), "Times New Roman")
            style._element.rPr.rFonts.set(qn("w:cs"), "Times New Roman")
            style.font.size = Pt(14)
            pf = style.paragraph_format
            pf.line_spacing = 1.5
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)

    for style_name in ["Heading 1", "Heading 2"]:
        if style_name in doc.styles:
            style = doc.styles[style_name]
            style.font.name = "Times New Roman"
            style._element.rPr.rFonts.set(qn("w:ascii"), "Times New Roman")
            style._element.rPr.rFonts.set(qn("w:hAnsi"), "Times New Roman")
            style._element.rPr.rFonts.set(qn("w:cs"), "Times New Roman")
            style.font.size = Pt(14)
            style.font.bold = True
            pf = style.paragraph_format
            pf.line_spacing = 1.5
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            if style_name == "Heading 2":
                ppr = style._element.get_or_add_pPr()
                num_pr = ppr.find(qn("w:numPr"))
                if num_pr is not None:
                    ppr.remove(num_pr)


def normalize_section(section):
    section.start_type = WD_SECTION_START.NEW_PAGE
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(1.0)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.header_distance = Cm(1.25)
    section.footer_distance = Cm(1.25)
    section.different_first_page_header_footer = True
    header_paragraph = section.header.paragraphs[0]
    add_page_number(header_paragraph)


def normalize_paragraphs(doc):
    in_front_matter = True
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if not text:
            paragraph.paragraph_format.line_spacing = 1.0 if in_front_matter else 1.5
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            continue

        if text == "ВСТУП":
            in_front_matter = False

        for run in paragraph.runs:
            if run.text:
                set_run_font(run)

        for old, new in SECTION_TITLES.items():
            if text.startswith(old):
                text = text.replace(old, new, 1)
                replace_paragraph_text(paragraph, text)
                break

        if text.startswith("Рисунок") or text.startswith("Таблиця"):
            text = re.sub(r"^((?:Рисунок|Таблиця)\s+\d+\.\d+)\s*[-–]\s*", r"\1 – ", text)
            replace_paragraph_text(paragraph, text)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.first_line_indent = Cm(0)
            paragraph.paragraph_format.line_spacing = 1.5
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            continue

        if paragraph.style and paragraph.style.name == "Heading 1":
            replace_paragraph_text(paragraph, text.upper())
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.first_line_indent = Cm(0)
            paragraph.paragraph_format.line_spacing = 1.5
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.page_break_before = True
            paragraph.paragraph_format.keep_with_next = True
            for run in paragraph.runs:
                set_run_font(run, bold=True)
            continue

        if paragraph.style and paragraph.style.name == "Heading 2":
            text = text.replace("\t", " ")
            text = re.sub(r"^(\d+\.\d+)\s*", r"\1 ", text)
            replace_paragraph_text(paragraph, text)
            ppr = paragraph._p.get_or_add_pPr()
            num_pr = ppr.find(qn("w:numPr"))
            if num_pr is not None:
                ppr.remove(num_pr)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            paragraph.paragraph_format.first_line_indent = Cm(1.25)
            paragraph.paragraph_format.line_spacing = 1.5
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.keep_with_next = True
            for run in paragraph.runs:
                set_run_font(run, bold=True)
            continue

        if paragraph.alignment == WD_ALIGN_PARAGRAPH.CENTER:
            paragraph.paragraph_format.first_line_indent = Cm(0)
        elif paragraph.alignment != WD_ALIGN_PARAGRAPH.RIGHT:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            paragraph.paragraph_format.first_line_indent = Cm(1.25)

        paragraph.paragraph_format.line_spacing = 1.0 if in_front_matter else 1.5
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)


def normalize_tables(doc):
    for table_index, table in enumerate(doc.tables, 1):
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    paragraph.paragraph_format.space_before = Pt(0)
                    paragraph.paragraph_format.space_after = Pt(0)
                    paragraph.paragraph_format.line_spacing = 1.0 if table_index <= 5 else 1.15
                    for run in paragraph.runs:
                        if run.text:
                            set_run_font(run, size=12 if table_index <= 6 else 14)


def main():
    doc = Document(str(SOURCE))
    normalize_styles(doc)
    for section in doc.sections:
        normalize_section(section)
    normalize_paragraphs(doc)
    normalize_tables(doc)
    doc.save(str(OUTPUT))
    print(OUTPUT)


if __name__ == "__main__":
    main()
