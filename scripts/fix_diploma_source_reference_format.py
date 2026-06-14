from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


ROOT = Path.cwd()
DOCS_DIR = next(
    p
    for p in ROOT.iterdir()
    if p.is_dir() and p.name not in {"screenshots", "scripts"} and "документы" in p.name
)
DOCX = next(p for p in DOCS_DIR.glob("*.docx") if p.name.startswith("КР_"))

REPLACEMENTS = {
    "51 стор., 18 рис., 6 табл., 20 бібліографічних посилань": "50 стор., 18 рис., 6 табл., 20 бібліографічних посилань",
    "[5-7]": "[5, с. 41-65; 6, с. 12-25; 7, с. 18-36]",
    "[8; 13-18]": "[8; 13; 14; 15; 16; 17; 18]",
    "[1]": "[1, с. 22-70, 110-150, 279-375]",
    "[2; 3]": "[2, с. 2-15; 3, с. 483-494]",
    "[1; 4]": "[1, с. 22-70, 110-150, 279-375; 4, с. 3-12]",
    "[2; 20]": "[2, с. 2-15; 20]",
    "[15-17]": "[15; 16; 17]",
    "[6; 7]": "[6, с. 18-35; 7, с. 42-58]",
    (
        "Робота з SQL-запитами виконується через серверний рівень, що дозволяє "
        "централізовано контролювати доступ до бази та зменшувати ризики "
        "некоректної обробки введених даних [19]. Робота з SQL-запитами "
        "виконується через серверний рівень, що дозволяє централізовано "
        "контролювати доступ до бази та зменшувати ризики некоректної обробки "
        "введених даних [19]."
    ): (
        "Робота з SQL-запитами виконується через серверний рівень, що дозволяє "
        "централізовано контролювати доступ до бази та зменшувати ризики "
        "некоректної обробки введених даних [19]."
    ),
}


def format_paragraph(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Cm(1.25)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        run.font.size = Pt(14)


def main():
    doc = Document(str(DOCX))

    for paragraph in doc.paragraphs:
        text = paragraph.text
        new_text = text
        for old, new in REPLACEMENTS.items():
            new_text = new_text.replace(old, new)
        if new_text != text:
            paragraph.text = new_text
            format_paragraph(paragraph)

    doc.save(str(DOCX))
    print(DOCX)


if __name__ == "__main__":
    main()
