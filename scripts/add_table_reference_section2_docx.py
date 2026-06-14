from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph


ROOT = Path.cwd()
DOCS_DIR = [
    p for p in ROOT.iterdir()
    if p.is_dir() and p.name not in ("screenshots", "scripts", "docx_render_section1", "docx_render_section2")
][0]
DOCX = [
    p for p in DOCS_DIR.glob("*.docx")
    if p.name.endswith("_II.docx") and not p.name.startswith("~$")
][0]

REFERENCE_TEXT = (
    "Призначення кожної таблиці та основні ключові поля, що використовуються "
    "для ідентифікації записів і побудови зв’язків, наведено в табл. 2.1."
)


def insert_paragraph_after(paragraph, text):
    new_p = OxmlElement("w:p")
    paragraph._element.addnext(new_p)
    new_paragraph = Paragraph(new_p, paragraph._parent)
    new_paragraph.style = "Normal"
    new_paragraph.add_run(text)
    return new_paragraph


def format_body(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Cm(1.25)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run.font.size = Pt(14)


def main():
    doc = Document(str(DOCX))
    for paragraph in doc.paragraphs:
        if paragraph.text.strip().startswith("Рисунок 2.1"):
            # Avoid duplicate insertion if the script is rerun.
            next_text = ""
            found = False
            for candidate in doc.paragraphs:
                if found:
                    next_text = candidate.text.strip()
                    break
                if candidate._element is paragraph._element:
                    found = True
            if "табл. 2.1" not in next_text:
                inserted = insert_paragraph_after(paragraph, REFERENCE_TEXT)
                format_body(inserted)
            break
    else:
        raise RuntimeError("Caption 'Рисунок 2.1' not found")

    doc.save(str(DOCX))
    print(DOCX)


if __name__ == "__main__":
    main()
