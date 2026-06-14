from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt


ROOT = Path.cwd()
DOCS_DIR = [p for p in ROOT.iterdir() if p.is_dir() and p.name not in ("screenshots", "scripts", "docx_render_section1")][0]
DOCX = [p for p in DOCS_DIR.glob("*.docx") if p.name.endswith("_I.docx")][0]

SOURCES = [
    "1. Двірничук К. В., Вацек Д. О. Веб-програмування та веб-дизайн : навч. посіб. Чернівці : Чернівец. нац. ун-т ім. Ю. Федьковича, 2022. 472 с.",
    "2. Чемерис Г. Ю. UX/UI дизайн : навчальний посібник для здобувачів ступеня вищої освіти бакалавра спеціальності «Дизайн» освітньо-професійної програми «Графічний дизайн». Запоріжжя : ЗНУ, 2021. 290 с.",
    "3. Пасічник О. В., Пасічник В. В. Веб-дизайн : підручник. 2-ге вид., стер. Львів : Магнолія 2006, 2024. 520 с.",
    "4. Web-технології. Лабораторний практикум : навч. посіб. / уклад. О. С. Бунке. 2-ге вид. Київ : КПІ ім. Ігоря Сікорського, 2022. 28 с.",
    "5. Панкратова Н. Д. Системний аналіз: теорія та застосування : підручник. Київ : Наукова думка, 2018. 347 с.",
]

REPLACEMENTS = {
    "[2; 3]": "[2; 3]",
    "[4; 5]": "[1; 4]",
    "[6; 10]": "[5]",
    "[9]": "[5]",
}


def insert_paragraph_after(paragraph, text="", style=None):
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    new_paragraph = paragraph._parent.add_paragraph()
    new_paragraph._p = new_p
    new_paragraph._element = new_p
    if style is not None:
        new_paragraph.style = style
    if text:
        new_paragraph.add_run(text)
    return new_paragraph


def delete_paragraph(paragraph):
    element = paragraph._element
    element.getparent().remove(element)
    paragraph._p = paragraph._element = None


def format_biblio(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.left_indent = Cm(0)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run.font.size = Pt(14)


def main():
    doc = Document(str(DOCX))

    for para in doc.paragraphs:
        if para.text:
            for old, new in REPLACEMENTS.items():
                if old in para.text:
                    for run in para.runs:
                        run.text = run.text.replace(old, new)

    heading = None
    for para in doc.paragraphs:
        if para.text.strip().startswith("СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ"):
            heading = para
            break
    if heading is None:
        raise RuntimeError("Bibliography heading not found")

    after_heading = False
    for para in list(doc.paragraphs):
        if para._element is heading._element:
            after_heading = True
            continue
        if after_heading:
            delete_paragraph(para)

    anchor = heading
    for source in reversed(SOURCES):
        para = insert_paragraph_after(anchor, source, style=doc.styles["Normal"])
        format_biblio(para)

    doc.save(str(DOCX))
    print(DOCX)


if __name__ == "__main__":
    main()
