from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.table import Table
from docx.text.paragraph import Paragraph


BASE = Path(__file__).resolve().parents[1]
SOURCE = max(BASE.rglob("*_оформлено.docx"), key=lambda p: p.stat().st_mtime)
OUTPUT = SOURCE.with_name("Шаблон КВАЛІФІКАЦІЙНОЇ РОБОТИ_розділ_IV_оформлено_перероблено.docx")


def set_run_font(run, size=14, bold=None, italic=None):
    run.font.name = "Times New Roman"
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:ascii"), "Times New Roman")
    rfonts.set(qn("w:hAnsi"), "Times New Roman")
    rfonts.set(qn("w:cs"), "Times New Roman")
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def format_paragraph(paragraph, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_indent=True, keep_next=False):
    paragraph.alignment = align
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.first_line_indent = Cm(1.25) if first_indent else Cm(0)
    paragraph.paragraph_format.keep_with_next = keep_next
    for run in paragraph.runs:
        set_run_font(run)


def add_paragraph_after(after_element, body, text="", style=None):
    new_p = OxmlElement("w:p")
    after_element.addnext(new_p)
    paragraph = Paragraph(new_p, body)
    if style:
        paragraph.style = style
    if text:
        run = paragraph.add_run(text)
        set_run_font(run)
    return paragraph


def add_text(after_element, body, text, style="Normal", align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_indent=True):
    paragraph = add_paragraph_after(after_element, body, text, style)
    format_paragraph(paragraph, align=align, first_indent=first_indent)
    return paragraph._p


def add_heading(after_element, body, text, level):
    paragraph = add_paragraph_after(after_element, body, text, f"Heading {level}")
    if level == 1:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.first_line_indent = Cm(0)
        paragraph.paragraph_format.page_break_before = True
    else:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        paragraph.paragraph_format.first_line_indent = Cm(1.25)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.keep_with_next = True
    ppr = paragraph._p.get_or_add_pPr()
    num_pr = ppr.find(qn("w:numPr"))
    if num_pr is not None:
        ppr.remove(num_pr)
    for run in paragraph.runs:
        set_run_font(run, bold=True)
    return paragraph._p


def add_formula(after_element, body, text):
    paragraph = add_paragraph_after(after_element, body, text, "Normal")
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    for run in paragraph.runs:
        set_run_font(run, bold=True)
    return paragraph._p


def add_table_after(after_element, doc, rows, widths_cm=None):
    table = doc.add_table(rows=0, cols=len(rows[0]))
    table.style = "Table Grid"
    for row_values in rows:
        cells = table.add_row().cells
        for idx, value in enumerate(row_values):
            cells[idx].text = value
            for paragraph in cells[idx].paragraphs:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if idx == 0 else WD_ALIGN_PARAGRAPH.LEFT
                paragraph.paragraph_format.line_spacing = 1.15
                paragraph.paragraph_format.space_before = Pt(0)
                paragraph.paragraph_format.space_after = Pt(0)
                paragraph.paragraph_format.first_line_indent = Cm(0)
                for run in paragraph.runs:
                    set_run_font(run, size=12, bold=(row_values is rows[0]))
        if row_values is rows[0]:
            for cell in cells:
                tc_pr = cell._tc.get_or_add_tcPr()
                shd = OxmlElement("w:shd")
                shd.set(qn("w:fill"), "EDEDED")
                tc_pr.append(shd)
    if widths_cm:
        for row in table.rows:
            for idx, width in enumerate(widths_cm):
                row.cells[idx].width = Cm(width)
    after_element.addnext(table._tbl)
    return table._tbl


def remove_between(start_paragraph, end_paragraph):
    current = start_paragraph._p.getnext()
    end = end_paragraph._p
    while current is not None and current is not end:
        nxt = current.getnext()
        current.getparent().remove(current)
        current = nxt


def main():
    doc = Document(str(SOURCE))
    body = doc._body
    paragraphs = doc.paragraphs
    start = next(p for p in paragraphs if p.text.strip().startswith("РОЗДІЛ 4"))
    end = next(p for p in paragraphs if p.text.strip() == "ВИСНОВКИ")

    remove_between(start, end)
    cursor = start._p

    cursor = add_paragraph_after(cursor, body, "", "Normal")._p
    cursor = add_paragraph_after(cursor, body, "", "Normal")._p
    cursor = add_heading(cursor, body, "4.1 Математична постановка та алгоритм розв’язання прикладної задачі", 2)
    cursor = add_paragraph_after(cursor, body, "", "Normal")._p
    cursor = add_text(cursor, body, "Прикладний аналітичний модуль призначений для оцінювання поточного стану логістичного замовлення. На відміну від простого відображення статусу, модуль поєднує кількість виконаних етапів, наявність призначеного автомобіля, завантаження транспорту та дотримання строків. Завдяки цьому користувач бачить не лише текстовий статус, а й числову оцінку виконання.")
    cursor = add_text(cursor, body, "Основні вхідні параметри моделі подано в таблиці 4.1. Такий запис робить подальші формули зрозумілішими, оскільки кожне позначення має однозначне тлумачення.")
    cursor = add_text(cursor, body, "Таблиця 4.1 – Основні показники аналітичного модуля", align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=False)
    cursor = add_table_after(cursor, doc, [
        ["Позначення", "Зміст показника", "Одиниця"],
        ["N_total", "загальна кількість етапів доставки", "етапи"],
        ["N_done", "кількість виконаних етапів доставки", "етапи"],
        ["P", "прогрес виконання замовлення", "%"],
        ["W%", "використання вантажопідйомності автомобіля", "%"],
        ["V%", "використання корисного об’єму кузова", "%"],
        ["L", "критичний показник завантаження автомобіля", "%"],
        ["S", "підсумкова оцінка виконання замовлення", "%"],
    ], widths_cm=[3.0, 12.0, 3.0])
    cursor = add_text(cursor, body, "Базовий прогрес доставки визначається через відношення виконаних етапів до загальної кількості етапів:")
    cursor = add_formula(cursor, body, "P = (N_done / N_total) × 100 %")
    cursor = add_text(cursor, body, "Якщо для замовлення ще не сформовано жодного етапу, значення P приймається рівним 0 %. Це запобігає діленню на нуль і дозволяє коректно обробляти нові або неповні заявки.")
    cursor = add_text(cursor, body, "Для контролю відповідності вантажу можливостям автомобіля використовуються два окремі показники: за масою та за об’ємом.")
    cursor = add_formula(cursor, body, "W% = (W_cargo / W_capacity) × 100 %")
    cursor = add_formula(cursor, body, "V% = (V_cargo / V_body) × 100 %")
    cursor = add_formula(cursor, body, "L = max(W%, V%)")
    cursor = add_text(cursor, body, "Показник L бере більше з двох значень, тому система реагує і на перевищення вантажопідйомності, і на перевищення корисного об’єму кузова. Це важливо для логістики, оскільки легкий, але об’ємний вантаж також може зробити рейс неможливим.")
    cursor = add_text(cursor, body, "Підсумкова оцінка виконання замовлення визначається як прогрес із урахуванням штрафів:")
    cursor = add_formula(cursor, body, "S = P − F_delay − F_load − F_assignment")
    cursor = add_text(cursor, body, "де F_delay – штраф за прострочення строку доставки, F_load – штраф за перевантаження автомобіля, F_assignment – штраф за відсутність призначеного транспорту. Після розрахунку значення S обмежується інтервалом від 0 до 100 %, тому результат завжди залишається зручним для інтерпретації.")
    cursor = add_text(cursor, body, "Для контрольного ручного розрахунку обрано замовлення ORD-006, оскільки воно не є завершеним і тому краще демонструє роботу моделі. У цьому замовленні виконано лише 1 етап із 4, статус заявки – «Нова заявка», маршрут – Вінниця – Тернопіль, призначений автомобіль – TRK-002.")
    cursor = add_text(cursor, body, "Таблиця 4.2 – Ручний розрахунок для незавершеного замовлення ORD-006", align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=False)
    cursor = add_table_after(cursor, doc, [
        ["Показник", "Розрахунок", "Результат"],
        ["Прогрес P", "(1 / 4) × 100 %", "25 %"],
        ["Вага W%", "(6400 / 18000) × 100 %", "35,6 %"],
        ["Об’єм V%", "(32 / 86) × 100 %", "37,2 %"],
        ["Завантаження L", "max(35,6 %; 37,2 %)", "37,2 %"],
        ["Штраф за строк F_delay", "строк уточнюється, прострочення не визначено", "0"],
        ["Штраф за завантаження F_load", "L не перевищує 100 %", "0"],
        ["Штраф за призначення F_assignment", "автомобіль TRK-002 призначено", "0"],
        ["Підсумкова оцінка S", "25 − 0 − 0 − 0", "25 %"],
    ], widths_cm=[4.2, 10.0, 3.8])
    cursor = add_text(cursor, body, "Отриманий результат S = 25 % показує, що модуль не просто підтверджує повністю виконані замовлення, а й коректно відображає проміжний стан заявки. Для диспетчера це означає, що замовлення вже зареєстроване, але більшість етапів доставки ще не виконано.")

    cursor = add_heading(cursor, body, "4.2 Технічна реалізація прикладного модуля", 2)
    cursor = add_paragraph_after(cursor, body, "", "Normal")._p
    cursor = add_text(cursor, body, "Технічна реалізація прикладного модуля виконана у файлах server.js та main.js. Серверна частина отримує дані з SQLite-бази joris_group.db, виконує розрахунки та передає результат клієнтській частині у форматі JSON. Клієнтська частина відповідає за відображення картки замовлення, шкали прогресу, етапів доставки та розширеного аналітичного блоку.")
    cursor = add_text(cursor, body, "Функція calculateProgress(orderId) звертається до таблиці «Етапи_Доставки», підраховує загальну кількість етапів, кількість виконаних етапів і кількість етапів, що залишилися. Після цього сервер обчислює відсоток прогресу за формулою P = (N_done / N_total) × 100 %.")
    cursor = add_text(cursor, body, "Функція calculateOrderAnalytics(order, progress) виконує розширену оцінку. Вона перевіряє строк доставки, визначає наявність призначеного автомобіля, розраховує завантаження за масою та об’ємом, формує штрафні складові F_delay, F_load і F_assignment, після чого обчислює підсумкову оцінку fulfillmentScore.")
    cursor = add_text(cursor, body, "API-маршрут GET /api/orders/{номер} повертає не лише основні дані замовлення, а й два службові блоки: progress та analytics. Блок progress містить простий відсоток виконання, а блок analytics пояснює, чому підсумкова оцінка має саме таке значення.")
    cursor = add_text(cursor, body, "У файлі main.js функція renderOrder(o) формує HTML-картку замовлення. У ній відображаються маршрут, статус, транспорт, водій, кількість виконаних етапів і кнопка «Показати розширений розрахунок». Після натискання цієї кнопки користувач бачить формулу S = P − F_delay − F_load − F_assignment та окремі складові оцінки.")
    cursor = add_text(cursor, body, "Таким чином, технічна реалізація забезпечує прозорість розрахунку: користувач бачить не тільки фінальний відсоток, а й логіку його формування.")

    cursor = add_heading(cursor, body, "4.3 Функціональні можливості та тестування прикладного модуля", 2)
    cursor = add_paragraph_after(cursor, body, "", "Normal")._p
    cursor = add_text(cursor, body, "Функціональні можливості прикладного модуля охоплюють пошук замовлення за номером, відображення поточного прогресу, розрахунок підсумкової оцінки, контроль завантаження автомобіля та обробку помилкових запитів. Для перевірки роботи модуля обрано сценарії, які показують не лише успішне завершення, а й проміжний стан замовлення.")
    cursor = add_text(cursor, body, "Першим тестовим сценарієм є пошук незавершеного замовлення ORD-006. Очікуваний результат: система знаходить замовлення в базі даних, відображає маршрут Вінниця – Тернопіль, статус «Нова заявка», призначений автомобіль TRK-002, 1 виконаний етап із 4 та прогрес 25 %. Такий результат є показовішим за повністю виконаний приклад, оскільки демонструє роботу модуля в реальному проміжному стані.")
    cursor = add_text(cursor, body, "Рисунок 4.1 – Результат тестування пошуку незавершеного замовлення ORD-006", align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=False)
    cursor = add_text(cursor, body, "Другим сценарієм є відкриття розширеного розрахунку для ORD-006. Очікуваний результат: система показує формулу S = P − F_delay − F_load − F_assignment, значення P = 25 %, відсутність штрафів за перевантаження та відсутність штрафу за призначення транспорту. Підсумкова оцінка повинна дорівнювати 25 %, що збігається з ручним розрахунком у таблиці 4.2.")
    cursor = add_text(cursor, body, "Рисунок 4.2 – Розширений розрахунок виконання замовлення ORD-006", align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=False)
    cursor = add_text(cursor, body, "Третім сценарієм є введення неіснуючого номера замовлення. Очікуваний результат: система не виконує розрахунок для відсутніх даних і виводить повідомлення про те, що замовлення не знайдено. Така перевірка підтверджує коректну обробку помилкових або випадкових запитів користувача.")
    cursor = add_text(cursor, body, "Рисунок 4.3 – Тестування обробки неіснуючого замовлення", align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=False)
    cursor = add_text(cursor, body, "Порівняння програмного результату з ручним розрахунком для ORD-006 підтверджує коректність реалізації: система повинна показати 1 виконаний етап із 4, прогрес 25 % і підсумкову оцінку 25 %. Отже, прикладний модуль придатний для оперативного контролю не тільки завершених, а й поточних логістичних замовлень.")

    for paragraph in doc.paragraphs:
        if paragraph.text.strip().startswith("Побудовано математичну модель"):
            for run in paragraph.runs:
                run.text = ""
            run = paragraph.add_run(
                "Побудовано математичну модель та алгоритм оцінювання стану логістичного замовлення. "
                "Прикладний програмний модуль пройшов тестування на незавершеному замовленні ORD-006: "
                "ручний розрахунок показав 1 виконаний етап із 4, прогрес 25 % і підсумкову оцінку 25 %, "
                "що збігається з очікуваною логікою роботи аналітичного блоку."
            )
            set_run_font(run)
            format_paragraph(paragraph)
            break

    doc.save(str(OUTPUT))
    print(OUTPUT)


if __name__ == "__main__":
    main()
