from pathlib import Path

from docx import Document


ROOT = Path.cwd()
DOCS_DIR = [p for p in ROOT.iterdir() if p.is_dir() and p.name not in ("screenshots", "scripts", "docx_render_section1")][0]
DOCX = [p for p in DOCS_DIR.glob("*.docx") if p.name.endswith("_I.docx")][0]

HEADINGS = {
    "Огляд науково-технічної літератури та електронних джерел": "1.1\tОгляд науково-технічної літератури та електронних джерел",
    "Аналіз об’єкта автоматизації та існуючих аналогів програмного забезпечення": "1.2\tАналіз об’єкта автоматизації та існуючих аналогів програмного забезпечення",
    "Огляд сучасного інструментарію розробки ПЗ та обґрунтування вибору для реалізації індивідуального завдання": "1.3\tОгляд сучасного інструментарію розробки ПЗ та обґрунтування вибору для реалізації індивідуального завдання",
}


def replace_paragraph_text(paragraph, text):
    if not paragraph.runs:
        paragraph.add_run(text)
        return
    paragraph.runs[0].text = text
    for run in paragraph.runs[1:]:
        run.text = ""


def main():
    doc = Document(str(DOCX))
    for para in doc.paragraphs:
        current = para.text.strip()
        if current in HEADINGS:
            replace_paragraph_text(para, HEADINGS[current])
    doc.save(str(DOCX))
    print(DOCX)


if __name__ == "__main__":
    main()
