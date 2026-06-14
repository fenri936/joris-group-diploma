from pathlib import Path

from docx import Document


ROOT = Path.cwd()
DOCS_DIR = [
    p for p in ROOT.iterdir()
    if p.is_dir() and p.name not in ("screenshots", "scripts", "docx_render_section1", "docx_render_section2")
][0]
DOCX = [
    p for p in DOCS_DIR.glob("*.docx")
    if p.name.endswith("_III.docx") and not p.name.startswith("~$")
][0]

OLD = "На відміну від первинного прототипу, актуальна реалізація не використовує проміжні CSV-файли або ручне перенесення даних."
NEW = "На відміну від первинного прототипу, актуальна реалізація не використовує проміжне ручне перенесення даних."


def replace_paragraph_text(paragraph, text):
    if not paragraph.runs:
        paragraph.add_run(text)
        return
    paragraph.runs[0].text = text
    for run in paragraph.runs[1:]:
        run.text = ""


def main():
    doc = Document(str(DOCX))
    changed = False
    for paragraph in doc.paragraphs:
        if OLD in paragraph.text:
            replace_paragraph_text(paragraph, paragraph.text.replace(OLD, NEW))
            changed = True
    if not changed:
        raise RuntimeError("Legacy sentence not found")
    doc.save(str(DOCX))
    print(DOCX)


if __name__ == "__main__":
    main()
