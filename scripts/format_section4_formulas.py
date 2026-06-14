from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


BASE = Path(__file__).resolve().parents[1]
SOURCE = max(
    (p for p in BASE.rglob("*.docx") if "перероблено" in p.name and "формули" not in p.name),
    key=lambda p: p.stat().st_mtime,
)
OUTPUT = SOURCE.with_name(SOURCE.stem + "_формули.docx")

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def set_run_font(run, size=14, bold=None):
    run.font.name = "Times New Roman"
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:ascii"), "Times New Roman")
    rfonts.set(qn("w:hAnsi"), "Times New Roman")
    rfonts.set(qn("w:cs"), "Times New Roman")
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold


def replace_paragraph_text(paragraph, text):
    for run in paragraph.runs:
        run.text = ""
    run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
    run.text = text
    set_run_font(run)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Cm(1.25)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)


def tab_run():
    run = OxmlElement("w:r")
    run_pr = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    fonts.set(qn("w:ascii"), "Times New Roman")
    fonts.set(qn("w:hAnsi"), "Times New Roman")
    fonts.set(qn("w:cs"), "Times New Roman")
    run_pr.append(fonts)
    size = OxmlElement("w:sz")
    size.set(qn("w:val"), "28")
    run_pr.append(size)
    run.append(run_pr)
    run.append(OxmlElement("w:tab"))
    return run


def number_run(number):
    run = tab_run()
    text = OxmlElement("w:t")
    text.text = number
    run.append(text)
    return run


def set_formula_paragraph_layout(paragraph, number):
    p = paragraph._p
    ppr = p.get_or_add_pPr()

    for child in list(ppr):
        if child.tag in {qn("w:jc"), qn("w:tabs"), qn("w:ind"), qn("w:spacing")}:
            ppr.remove(child)

    tabs = OxmlElement("w:tabs")
    center = OxmlElement("w:tab")
    center.set(qn("w:val"), "center")
    center.set(qn("w:pos"), "4961")
    right = OxmlElement("w:tab")
    right.set(qn("w:val"), "right")
    right.set(qn("w:pos"), "9921")
    tabs.extend([center, right])
    ppr.append(tabs)

    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:line"), "360")
    spacing.set(qn("w:lineRule"), "auto")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    ppr.append(spacing)

    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "left")
    ppr.append(jc)

    for child in list(p):
        if child.tag == qn("w:r"):
            texts = [t.text or "" for t in child.findall(".//w:t", namespaces={"w": W_NS})]
            joined = "".join(texts)
            if not joined.strip() or number in joined:
                p.remove(child)

    first_content = next((child for child in list(p) if child.tag != qn("w:pPr")), None)
    if first_content is not None:
        p.insert(p.index(first_content), tab_run())
    else:
        p.append(tab_run())
    p.append(number_run(number))


def update_references(doc):
    replacements = {
        "Базовий прогрес доставки визначається через відношення виконаних етапів до загальної кількості етапів:":
            "Базовий прогрес доставки визначається через відношення виконаних етапів до загальної кількості етапів за формулою (4.1):",
        "Для контролю відповідності вантажу можливостям автомобіля використовуються два окремі показники: за масою та за об’ємом.":
            "Для контролю відповідності вантажу можливостям автомобіля використовуються два окремі показники: за масою (4.2) та за об’ємом (4.3). Узагальнений критичний показник завантаження визначається за формулою (4.4).",
        "Підсумкова оцінка виконання замовлення визначається як прогрес із урахуванням штрафів:":
            "Підсумкова оцінка виконання замовлення визначається як прогрес із урахуванням штрафів за формулою (4.5):",
        "де F_delay – штраф за прострочення строку доставки, F_load – штраф за перевантаження автомобіля, F_assignment – штраф за відсутність призначеного транспорту. Після розрахунку значення S обмежується інтервалом від 0 до 100 %, тому результат завжди залишається зручним для інтерпретації.":
            "У формулі (4.5) F_delay означає штраф за прострочення строку доставки, F_load – штраф за перевантаження автомобіля, F_assignment – штраф за відсутність призначеного транспорту. Після розрахунку значення S обмежується інтервалом від 0 до 100 %, тому результат завжди залишається зручним для інтерпретації.",
    }

    contains_replacements = [
        (
            "Після цього сервер обчислює відсоток прогресу за формулою P =",
            "Після цього сервер обчислює відсоток прогресу за формулою (4.1).",
        ),
        (
            "користувач бачить формулу S =",
            "користувач бачить формулу (4.5) та окремі складові оцінки.",
        ),
        (
            "система показує формулу S =",
            "система показує формулу (4.5), значення P = 25 % за формулою (4.1), відсутність штрафів за перевантаження та відсутність штрафу за призначення транспорту.",
        ),
    ]

    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if text in replacements:
            replace_paragraph_text(paragraph, replacements[text])
            continue
        for needle, replacement in contains_replacements:
            if needle in text:
                if needle.startswith("Після цього"):
                    new_text = "Функція calculateProgress(orderId) звертається до таблиці «Етапи_Доставки», підраховує загальну кількість етапів, кількість виконаних етапів і кількість етапів, що залишилися. Після цього сервер обчислює відсоток прогресу за формулою (4.1)."
                elif needle.startswith("користувач"):
                    new_text = "У файлі main.js функція renderOrder(o) формує HTML-картку замовлення. У ній відображаються маршрут, статус, транспорт, водій, кількість виконаних етапів і кнопка «Показати розширений розрахунок». Після натискання цієї кнопки користувач бачить формулу (4.5) та окремі складові оцінки."
                else:
                    new_text = "Другим сценарієм є відкриття розширеного розрахунку для ORD-006. Очікуваний результат: система показує формулу (4.5), значення P = 25 % за формулою (4.1), відсутність штрафів за перевантаження та відсутність штрафу за призначення транспорту. Підсумкова оцінка повинна дорівнювати 25 %, що збігається з ручним розрахунком у таблиці 4.2."
                replace_paragraph_text(paragraph, new_text)
                break


def format_tables(doc):
    for table in doc.tables:
        if not table.rows:
            continue
        first_cell = table.rows[0].cells[0].text.strip()
        if first_cell != "Показник":
            continue

        replacements = {
            "Штраф за строк\nF_delay": "Штраф F_delay",
            "Штраф за завантаження\nF_load": "Штраф F_load",
            "Штраф за призначення\nF_assignment": "Штраф F_assignment",
        }

        for row in table.rows:
            tr_pr = row._tr.get_or_add_trPr()
            if tr_pr.find(qn("w:cantSplit")) is None:
                tr_pr.append(OxmlElement("w:cantSplit"))
            for cell in row.cells:
                cleaned = cell.text.strip()
                if cleaned in replacements:
                    cell.text = replacements[cleaned]
                for paragraph in cell.paragraphs:
                    paragraph.paragraph_format.line_spacing = 1.0
                    paragraph.paragraph_format.space_before = Pt(0)
                    paragraph.paragraph_format.space_after = Pt(0)
                    paragraph.paragraph_format.first_line_indent = Cm(0)
                    for run in paragraph.runs:
                        set_run_font(run, size=11)


def main():
    doc = Document(str(SOURCE))
    update_references(doc)
    format_tables(doc)

    for paragraph in doc.paragraphs:
        text = paragraph.text
        stripped = text.strip()
        if stripped in {"(4.1)", "(4.2)", "(4.3)", "(4.4)", "(4.5)"}:
            set_formula_paragraph_layout(paragraph, stripped)

    doc.save(str(OUTPUT))
    print(OUTPUT)


if __name__ == "__main__":
    main()
